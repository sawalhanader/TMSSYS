Imports System
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports System.Collections.Generic
Imports System.Linq
Imports System.Configuration
Imports System.Globalization
Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Text.RegularExpressions
Imports System.Security.Cryptography
Imports System.Web
Imports System.Web.UI.WebControls

Partial Public Class CabinCrewArrival
    Inherits System.Web.UI.Page
    Private ReadOnly Property Cs As String
        Get
            Return ConfigurationManager.ConnectionStrings("constr").ConnectionString
        End Get
    End Property
    ' Main TMS permission codes: 2 Control Room, 5 Super Control Room, 3 Admin.
    Protected ReadOnly Property CanViewCrewPhone As Boolean
        Get
            Dim permission As Integer
            Integer.TryParse(Convert.ToString(Session("per")), permission)
            Return permission = 2 OrElse permission = 5 OrElse permission = 3
        End Get
    End Property

    ' Admin may upload from any office. Other users must be assigned to
    ' Control Room (Office = 2) in dbo.userr and have permission 2 or 5.
    ' Check the database, not just the role or a browser-visible control.
    Protected ReadOnly Property CanUploadArrival As Boolean
        Get
            Dim permission As Integer = 0
            Integer.TryParse(Convert.ToString(Session("per")), permission)
            If permission = 3 Then Return True
            If permission <> 2 AndAlso permission <> 5 Then Return False

            Dim employeeId As String = Convert.ToString(Session("UserID")).Trim()
            If employeeId.Length = 0 Then Return False

            Using cn As New SqlConnection(Cs)
                Using cmd As New SqlCommand("SELECT TOP (1) Office FROM dbo.userr WHERE ID = @ID", cn)
                    cmd.Parameters.Add("@ID", SqlDbType.NVarChar, 50).Value = employeeId
                    cn.Open()
                    Dim officeValue As Object = cmd.ExecuteScalar()
                    Dim officeNumber As Integer = 0
                    Return officeValue IsNot Nothing AndAlso officeValue IsNot DBNull.Value AndAlso
                           Integer.TryParse(Convert.ToString(officeValue), officeNumber) AndAlso officeNumber = 2
                End Using
            End Using
        End Get
    End Property

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        If Session("per") Is Nothing Then
            Response.StatusCode = 403
            Response.End()
            Return
        End If
        arrivalUploadGroup.Visible = CanUploadArrival
        If Not IsPostBack Then
            txtDate.Text = Date.Today.ToString("dd/MM/yyyy")
            BindGrid()
        End If
    End Sub
    Protected Sub Load_Click(ByVal sender As Object, ByVal e As EventArgs)
        HttpRuntime.Cache.Remove("CabinArrivalRJLive")
        BindGrid()
    End Sub
    Private Function SelectedDate() As DateTime
        Dim d As DateTime
        If Not DateTime.TryParseExact(txtDate.Text.Trim(), New String() {"dd/MM/yyyy", "d/M/yyyy"}, CultureInfo.InvariantCulture, DateTimeStyles.None, d) Then
            Throw New Exception("Enter a valid date in dd/MM/yyyy format.")
        End If
        Return d.Date
    End Function
    Private Sub BindGrid()
        Try
            Dim t As New DataTable()
            Using c As New SqlConnection(Cs)
                Dim sql As String = _
                    "SELECT a.ArrivalID,a.Bus,a.Driver,a.CrewID,a.POS,a.DutyType,a.Station,a.ArrivalDate,a.PickupTime," & _
                    "a.FromLocation,a.ToLocation,a.Duty,a.DutySTA,a.TransportCompany," & _
                    "COALESCE(NULLIF(LTRIM(RTRIM(fr.CEnName)),N''),a.CrewName) AS EnglishName," & _
                    "CASE WHEN @CanViewPhone=1 THEN ISNULL(m.Phone,N'') ELSE N'' END AS Mobile, ISNULL(m.Name,N'') AS ArabicName," & _
                    "COALESCE(NULLIF(LTRIM(RTRIM(m.HomeAddress)),N''),a.ToLocation) AS HomeAddress," & _
                    "ISNULL(CONVERT(nvarchar(15),m.areaa),N'') AS Area," & _
                    "ISNULL(fr.DMnote,N'') AS DMnote " & _
                    "FROM dbo.CabinCrewArrival a " & _
                    "OUTER APPLY (SELECT TOP 1 Name,Phone,HomeAddress,areaa FROM dbo.mobile " & _
                    "WHERE CONVERT(nvarchar(30),ID)=a.CrewID) m " & _
                    "OUTER APPLY (SELECT TOP 1 CEnName,DMnote FROM dbo.FullRoster " & _
                    "WHERE CONVERT(nvarchar(30),CID)=a.CrewID AND DAtee>=DATEADD(day,-1,a.ArrivalDate) AND DAtee<DATEADD(day,1,a.ArrivalDate) " & _
                    "AND NULLIF(LTRIM(RTRIM(CEnName)),N'') IS NOT NULL " & _
                    "ORDER BY DAtee DESC,RID DESC) fr " & _
                    "WHERE (a.ArrivalDate=@d OR (a.ArrivalDate=DATEADD(day,-1,@d) " & _
                    "AND LEFT(LTRIM(RTRIM(a.DutySTA)),5)>='18:00'  " & _
                    "AND LEFT(LTRIM(RTRIM(a.PickupTime)),5)<'08:00' " & _
                    "AND NOT EXISTS (SELECT 1 FROM dbo.CabinCrewArrival newer WHERE newer.ArrivalDate=@d " & _
                    "AND newer.CrewID=a.CrewID AND newer.Duty=a.Duty))) " & _
                    "ORDER BY a.PickupTime,a.Duty,a.DutySTA,a.CrewName"
                Using a As New SqlDataAdapter(sql, c)
                    a.SelectCommand.Parameters.Add("@d", SqlDbType.Date).Value = SelectedDate()
                    a.SelectCommand.Parameters.Add("@CanViewPhone", SqlDbType.Bit).Value = CanViewCrewPhone
                    a.Fill(t)
                End Using
            End Using
            If Not t.Columns.Contains("DepartureDate") Then t.Columns.Add("DepartureDate", GetType(String))
            ' The merge writes the verified FullRoster GPSNote into this column.
            ' It must exist before MergeVerifiedRosterInserts executes.
            If Not t.Columns.Contains("RosterGPSNote") Then t.Columns.Add("RosterGPSNote", GetType(String))
            MergeVerifiedRosterInserts(t)
            ' Area 3 remains visible for roster reconciliation, but has no drop-off requirement.
            If Not t.Columns.Contains("DisplayDropOffStatus") Then t.Columns.Add("DisplayDropOffStatus", GetType(String))
            lblLive.Text = "RJ live status: checking independently (every 5 minutes)."
            For Each carry As DataRow In t.Rows
                Dim originalDate As DateTime = Convert.ToDateTime(carry("ArrivalDate"))
                If originalDate.Date = SelectedDate().AddDays(-1).Date Then
                    carry("ArrivalDate") = SelectedDate()
                End If
            Next
            If Not t.Columns.Contains("GPSNote") Then t.Columns.Add("GPSNote", GetType(String))
            If Not t.Columns.Contains("FlightDisplay") Then t.Columns.Add("FlightDisplay", GetType(String))
            If Not t.Columns.Contains("FlightStatus") Then t.Columns.Add("FlightStatus", GetType(String))
            For Each r As DataRow In t.Rows
                ' The Duty column of the arrival workbook is authoritative (RJ166, not RJ165).
                ' Never substitute the departure flight from FullRoster.
                Dim dm As String = Convert.ToString(r("DMnote"))
                r("GPSNote") = If(dm.IndexOf("drop off", StringComparison.OrdinalIgnoreCase) >= 0 OrElse _
                                  dm.IndexOf("drop-off", StringComparison.OrdinalIgnoreCase) >= 0, "Alone", "")
                Dim flight As String = Convert.ToString(r("Duty")).Trim()
                Dim sta As String = Convert.ToString(r("DutySTA")).Trim()
                Dim flightKey As String = Regex.Replace(flight.ToUpperInvariant(), "[^A-Z0-9]", "")
                Dim liveValue As String = Nothing
                r("FlightDisplay") = flight & If(sta.Length > 0, "  STA " & sta, "")
                r("FlightStatus") = ""
                r("DisplayDropOffStatus") = If(Convert.ToString(r("Area")).Trim() = "3" AndAlso Not RequiresTransport(Convert.ToString(r("DMnote")), Convert.ToString(r("RosterGPSNote"))), "No Drop-off Required", "Drop-off Required")
            Next
            ' Sort flight groups chronologically by Drop-off Time (HH:mm).
            ' Sort numerically, not alphabetically, even if PickupTime is stored as text.
            ' Keep all crew of the same flight together.
            t.Columns.Add("ArrivalSortMinutes", GetType(Integer))
            For Each r As DataRow In t.Rows
                Dim raw As String = Convert.ToString(r("PickupTime")).Trim()
                Dim parsed As DateTime
                If DateTime.TryParseExact(raw, New String() {"HH:mm", "H:mm", "HH:mm:ss", "H:mm:ss", "h:mm tt", "hh:mm tt"}, CultureInfo.InvariantCulture, DateTimeStyles.None, parsed) Then
                    r("ArrivalSortMinutes") = parsed.Hour * 60 + parsed.Minute
                ElseIf DateTime.TryParse(raw, CultureInfo.InvariantCulture, DateTimeStyles.None, parsed) Then
                    r("ArrivalSortMinutes") = parsed.Hour * 60 + parsed.Minute
                Else
                    r("ArrivalSortMinutes") = 9999
                End If
            Next
            Dim sorted As New DataView(t)
            sorted.Sort = "ArrivalSortMinutes ASC, Duty ASC, DutySTA ASC, EnglishName ASC"
            lblCount.Text = t.Rows.Count.ToString() & " arrival records for " & SelectedDate().ToString("dd/MM/yyyy")
            gvArrival.DataSource = sorted
            gvArrival.DataBind()
        Catch ex As Exception
            lblStatus.Text = Server.HtmlEncode(ex.Message)
        End Try
    End Sub
    ' Airportia requires both route cities. A flight-number-only URL returns 404.
    ' Extend this list only with verified route-specific Airportia URLs.
    ' Unknown routes open a flight-specific search restricted to Airportia results.
    ' Resolve route when clicked, rather than inventing an Airportia URL.
    ' Read-only overlay of crew added to the verified departure roster.
    ' Never writes synthetic rows to CabinCrewArrival or changes transport assignments.
    Private Sub MergeVerifiedRosterInserts(ByVal arrivals As DataTable)
        If arrivals.Rows.Count = 0 Then Return
        Dim flightGroups As New Dictionary(Of String, List(Of DataRow))(StringComparer.OrdinalIgnoreCase)
        For Each r As DataRow In arrivals.Rows
            Dim m As Match = Regex.Match(Convert.ToString(r("Duty")), "^\s*RJ\s*0*(\d{1,4})\s*$", RegexOptions.IgnoreCase)
            If Not m.Success Then Continue For
            Dim key As String = Convert.ToDateTime(r("ArrivalDate")).ToString("yyyyMMdd") & "|" & m.Groups(1).Value
            If Not flightGroups.ContainsKey(key) Then flightGroups.Add(key, New List(Of DataRow)())
            flightGroups(key).Add(r)
        Next
        If flightGroups.Count = 0 Then Return
        Dim roster As New DataTable()
        Dim query As String = "SELECT f.RID,f.DAtee,ISNULL(f.Flight,N'') Flight,ISNULL(CONVERT(nvarchar(30),f.CID),N'') CID," & _
            "ISNULL(f.CEnName,N'') CEnName,ISNULL(f.CArName,N'') CArName,ISNULL(f.CAdd,N'') CAdd," & _
            "ISNULL(f.CMobile,N'') CMobile,ISNULL(f.GPSNote,N'') GPSNote,ISNULL(f.DMnote,N'') DMnote," & _
            "ISNULL(CONVERT(nvarchar(20),m.areaa),N'') Area,ISNULL(m.Name,N'') ArabicName," & _
            "ISNULL(m.HomeAddress,N'') HomeAddress,ISNULL(m.Phone,N'') Phone,ISNULL(m.note,N'') CrewType " & _
            "FROM dbo.FullRoster f OUTER APPLY (SELECT TOP 1 Name,HomeAddress,Phone,areaa,note FROM dbo.mobile " & _
            "WHERE CONVERT(nvarchar(30),ID)=CONVERT(nvarchar(30),f.CID)) m " & _
            "WHERE f.DAtee>=DATEADD(day,-14,@day) AND f.DAtee<DATEADD(day,1,@day) " & _
            "AND LTRIM(RTRIM(ISNULL(f.Flight,N''))) LIKE N'RJ%' ORDER BY f.DAtee DESC,f.RID DESC"
        Using cn As New SqlConnection(Cs)
            Using cmd As New SqlCommand(query, cn)
                cmd.Parameters.Add("@day", SqlDbType.Date).Value = SelectedDate()
                Using da As New SqlDataAdapter(cmd)
                    da.Fill(roster)
                End Using
            End Using
        End Using
        Dim flightRx As New Regex("^\s*RJ\s*0*(\d{1,4})(?!\d)", RegexOptions.IgnoreCase)
        Dim timeRx As New Regex("\bdep\s+(\d{1,2}:\d{2})\b", RegexOptions.IgnoreCase)
        Dim occurrences As New Dictionary(Of String, List(Of DataRow))(StringComparer.OrdinalIgnoreCase)
        For Each r As DataRow In roster.Rows
            Dim fm As Match = flightRx.Match(Convert.ToString(r("Flight")))
            Dim tm As Match = timeRx.Match(Convert.ToString(r("Flight")))
            If Not fm.Success OrElse Not tm.Success Then Continue For
            Dim key As String = fm.Groups(1).Value & "|" & Convert.ToDateTime(r("DAtee")).ToString("yyyyMMdd") & "|" & tm.Groups(1).Value
            If Not occurrences.ContainsKey(key) Then occurrences.Add(key, New List(Of DataRow)())
            occurrences(key).Add(r)
        Next
        Dim nextSyntheticId As Long = -1
        For Each pair As KeyValuePair(Of String, List(Of DataRow)) In flightGroups
            Dim original As List(Of DataRow) = pair.Value
            Dim number As Integer = Integer.Parse(pair.Key.Split("|"c)(1), CultureInfo.InvariantCulture)
            If number <= 1 Then Continue For
            Dim departure As String = (number - 1).ToString(CultureInfo.InvariantCulture) & "|"
            Dim expected As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
            For Each r As DataRow In original
                Dim id As String = Convert.ToString(r("CrewID")).Trim()
                If id <> "" Then expected.Add(id)
            Next
            Dim best As List(Of DataRow) = Nothing
            Dim bestScore As Integer = 0
            Dim bestDate As DateTime = DateTime.MinValue
            Dim tied As Boolean = False
            For Each candidate As KeyValuePair(Of String, List(Of DataRow)) In occurrences
                If Not candidate.Key.StartsWith(departure, StringComparison.OrdinalIgnoreCase) Then Continue For
                Dim active As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
                Dim seen As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
                For Each r As DataRow In candidate.Value
                    Dim cid As String = Convert.ToString(r("CID")).Trim()
                    If cid = "" OrElse Not seen.Add(cid) Then Continue For
                    Dim status As String = Convert.ToString(r("GPSNote")).Trim()
                    If Not IsInactiveRosterStatus(status) Then active.Add(cid)
                Next
                Dim score As Integer = 0
                For Each cid As String In active
                    If expected.Contains(cid) Then score += 1
                Next
                Dim candidateDate As DateTime = Convert.ToDateTime(candidate.Value(0)("DAtee"))
                If score > bestScore OrElse (score = bestScore AndAlso score > 0 AndAlso candidateDate > bestDate) Then
                    best = candidate.Value
                    bestScore = score
                    bestDate = candidateDate
                    tied = False
                ElseIf score = bestScore AndAlso score > 0 AndAlso candidateDate = bestDate Then
                    tied = True
                End If
            Next
            ' Only display the departure date when the outbound occurrence has been
            ' verified against the arrival crew. Do not guess from the arrival date.
            If best Is Nothing OrElse tied OrElse bestScore < 2 OrElse bestScore * 2 < expected.Count Then Continue For
            Dim verifiedDepartureDate As String = bestDate.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
            For Each arrivalRow As DataRow In original
                arrivalRow("DepartureDate") = verifiedDepartureDate
                Dim existingCrewId As String = Convert.ToString(arrivalRow("CrewID")).Trim()
                For Each verifiedRow As DataRow In best
                    If Convert.ToString(verifiedRow("CID")).Trim().Equals(existingCrewId, StringComparison.OrdinalIgnoreCase) Then
                        arrivalRow("DMnote") = Convert.ToString(verifiedRow("DMnote"))
                        arrivalRow("RosterGPSNote") = Convert.ToString(verifiedRow("GPSNote"))
                        Exit For
                    End If
                Next
            Next
            ' Capture the arrival flight template BEFORE removing any rows.
            ' Removed DataRows cannot be read again (DeletedRowInaccessibleException).
            Dim flightArrivalDate As Object = original(0)("ArrivalDate")
            Dim flightPickupTime As Object = original(0)("PickupTime")
            Dim flightDuty As Object = original(0)("Duty")
            Dim flightSTA As Object = original(0)("DutySTA")
            Dim flightStation As Object = original(0)("Station")
            ' The most recent RID is authoritative for each crew within this occurrence.
            ' Remove original Excel rows that are no longer active on this departure.
            best.Sort(Function(a, b) Convert.ToInt64(b("RID")).CompareTo(Convert.ToInt64(a("RID"))))
            Dim latestByCrew As New Dictionary(Of String, DataRow)(StringComparer.OrdinalIgnoreCase)
            For Each rosterRow As DataRow In best
                Dim rosterId As String = Convert.ToString(rosterRow("CID")).Trim()
                If rosterId <> "" AndAlso Not latestByCrew.ContainsKey(rosterId) Then latestByCrew.Add(rosterId, rosterRow)
            Next
            For Each arrivalRow As DataRow In original
                Dim arrivalCrewId As String = Convert.ToString(arrivalRow("CrewID")).Trim()
                If latestByCrew.ContainsKey(arrivalCrewId) Then
                    Dim latest As DataRow = latestByCrew(arrivalCrewId)
                    If IsInactiveRosterStatus(Convert.ToString(latest("GPSNote"))) Then
                        arrivals.Rows.Remove(arrivalRow)
                    End If
                End If
            Next
            Dim seenBest As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
            For Each r As DataRow In best
                Dim cid As String = Convert.ToString(r("CID")).Trim()
                If cid = "" OrElse Not seenBest.Add(cid) OrElse expected.Contains(cid) Then Continue For
                Dim status As String = Convert.ToString(r("GPSNote")).Trim()
                If IsInactiveRosterStatus(status) Then Continue For
                Dim added As DataRow = arrivals.NewRow()
                added("ArrivalID") = nextSyntheticId
                nextSyntheticId -= 1
                added("CrewID") = cid
                added("ArrivalDate") = flightArrivalDate
                added("DepartureDate") = verifiedDepartureDate
                added("PickupTime") = flightPickupTime
                added("Duty") = flightDuty
                added("DutySTA") = flightSTA
                added("Station") = flightStation
                added("POS") = ""
                added("DutyType") = ""
                added("TransportCompany") = ""
                added("FromLocation") = ""
                added("ToLocation") = ""
                added("Bus") = ""
                added("Driver") = ""
                added("EnglishName") = Convert.ToString(r("CEnName"))
                added("ArabicName") = If(Convert.ToString(r("ArabicName")).Trim() <> "", Convert.ToString(r("ArabicName")), Convert.ToString(r("CArName")))
                added("Mobile") = If(CanViewCrewPhone, If(Convert.ToString(r("Phone")).Trim() <> "", Convert.ToString(r("Phone")), Convert.ToString(r("CMobile"))), "")
                added("HomeAddress") = If(Convert.ToString(r("HomeAddress")).Trim() <> "", Convert.ToString(r("HomeAddress")), Convert.ToString(r("CAdd")))
                added("Area") = Convert.ToString(r("Area"))
                added("DMnote") = Convert.ToString(r("DMnote"))
                added("RosterGPSNote") = Convert.ToString(r("GPSNote"))
                arrivals.Rows.Add(added)
            Next
        Next
    End Sub

    Private Function RequiresTransport(ByVal dmNote As String, ByVal gpsNote As String) As Boolean
        Return If(dmNote, "").IndexOf("نقليات", StringComparison.OrdinalIgnoreCase) >= 0 OrElse _
               If(gpsNote, "").IndexOf("نقليات", StringComparison.OrdinalIgnoreCase) >= 0
    End Function

    Private Function IsInactiveRosterStatus(ByVal note As String) As Boolean
        Dim value As String = If(note, "").Trim()
        Return Regex.IsMatch(value, "^(Deleted|Switched)(?:\b|\s|\-|:)", RegexOptions.IgnoreCase)
    End Function

    Private Function AirportiaFlightUrl(ByVal flightNumber As Integer) As String
        Return "ArrivalAirportiaLink.ashx?flight=RJ" & flightNumber.ToString(CultureInfo.InvariantCulture) & "&date=" & HttpUtility.UrlEncode(SelectedDate().ToString("dd/MM/yyyy"))
    End Function

    Protected Sub Arrival_RowDataBound(ByVal sender As Object, ByVal e As GridViewRowEventArgs)
        If e.Row.RowType = DataControlRowType.Header Then
            ViewState("ArrivalPreviousGroup") = Nothing
            ViewState("ArrivalGroupIndex") = -1
            Return
        End If
        If e.Row.RowType <> DataControlRowType.DataRow Then Return
        Dim duty As String = Convert.ToString(DataBinder.Eval(e.Row.DataItem, "Duty")).Trim()
        Dim sta As String = Convert.ToString(DataBinder.Eval(e.Row.DataItem, "DutySTA")).Trim()
        Dim pickup As String = Convert.ToString(DataBinder.Eval(e.Row.DataItem, "PickupTime")).Trim()
        Dim dateText As String = Convert.ToString(DataBinder.Eval(e.Row.DataItem, "ArrivalDate"))
        Dim groupKey As String = dateText & "|" & pickup & "|" & duty & "|" & sta
        Dim previous As String = Convert.ToString(ViewState("ArrivalPreviousGroup"))
        Dim index As Integer = -1
        If ViewState("ArrivalGroupIndex") IsNot Nothing Then
            Integer.TryParse(Convert.ToString(ViewState("ArrivalGroupIndex")), index)
        End If
        Dim first As Boolean = (e.Row.RowIndex = 0 OrElse Not String.Equals(previous, groupKey, StringComparison.OrdinalIgnoreCase))
        If first Then index += 1
        e.Row.CssClass = If(index Mod 2 = 0, "flight-group-even", "flight-group-odd")
        e.Row.Attributes("data-flight") = Regex.Replace(duty.ToUpperInvariant(), "[^A-Z0-9]", "")
        Dim arrivalKey As Long = Convert.ToInt64(DataBinder.Eval(e.Row.DataItem, "ArrivalID"))
        If arrivalKey < 0 Then
            e.Row.CssClass &= " roster-inserted"
            e.Row.Attributes("title") = "Additional active crew from verified departure roster; read-only until assigned"
            Dim busBox As TextBox = TryCast(e.Row.FindControl("txtArrivalBus"), TextBox)
            If busBox IsNot Nothing Then
                busBox.Enabled = False
                busBox.ToolTip = "Roster insert: no arrival assignment record"
            End If
        End If
        ' Area 3 is displayed for audit only and cannot receive a drop-off bus assignment.
        Dim rowArea As String = Convert.ToString(DataBinder.Eval(e.Row.DataItem, "Area")).Trim()
        Dim needsDropOff As Boolean = RequiresTransport(Convert.ToString(DataBinder.Eval(e.Row.DataItem, "DMnote")), Convert.ToString(DataBinder.Eval(e.Row.DataItem, "RosterGPSNote")))
        If needsDropOff Then e.Row.Attributes("data-transport-override") = "1"
        If rowArea = "3" AndAlso Not needsDropOff Then
            e.Row.CssClass &= " no-dropoff-required"
            e.Row.Attributes("data-no-dropoff") = "1"
            Dim area3Bus As TextBox = TryCast(e.Row.FindControl("txtArrivalBus"), TextBox)
            If area3Bus IsNot Nothing Then
                area3Bus.Enabled = False
                area3Bus.ToolTip = "Area 3: No Drop-off Required"
            End If
        End If
        e.Row.Attributes("data-station") = Convert.ToString(DataBinder.Eval(e.Row.DataItem, "Station")).Trim()
        If first Then
            e.Row.CssClass &= " first-flight-row"
            ' Only the flight number is clickable. Do not append an Airportia label.
            ' Link the flight number itself. Route metadata is often empty in the
            ' imported arrival workbook, so do not require ADJ in those fields.
            Dim flightMatch As Match = Regex.Match(duty, "^\s*RJ\s*0*(\d{1,4})\s*$", RegexOptions.IgnoreCase)
            If flightMatch.Success Then
                Dim flightNumber As Integer = Integer.Parse(flightMatch.Groups(1).Value, CultureInfo.InvariantCulture)
                Dim url As String = AirportiaFlightUrl(flightNumber)
                Dim label As String = Convert.ToString(DataBinder.Eval(e.Row.DataItem, "FlightDisplay"))
                Dim flightPart As String = duty
                Dim remaining As String = If(label.StartsWith(flightPart, StringComparison.OrdinalIgnoreCase), label.Substring(flightPart.Length), "")
                Dim html As String = "<span class=""flight-live-label""><a href=""" & System.Web.HttpUtility.HtmlAttributeEncode(url) & """ target=""_blank"" rel=""noopener noreferrer"" title=""Open Airportia flight status"">" & Server.HtmlEncode(flightPart) & "</a>" & " <span class=""flight-origin"" style=""font-weight:bold""></span>" & Server.HtmlEncode(remaining) & "</span><span class=""flight-live-status""></span>"
                e.Row.Cells(2).Controls.Clear()
                e.Row.Cells(2).Controls.Add(New LiteralControl(html))
            End If
        Else
            ' Match the main Roster: date, pickup time and flight only on the first crew row.
            For i As Integer = 0 To 2
                e.Row.Cells(i).Text = "&nbsp;"
            Next
        End If
        ' Mobile and Arabic name retain their own emphasis as in the main Roster.
        Dim flightStatus As String = Convert.ToString(DataBinder.Eval(e.Row.DataItem, "FlightStatus")).Trim()
        Dim gpsNote As String = Convert.ToString(DataBinder.Eval(e.Row.DataItem, "GPSNote")).Trim()
        ' Alone applies only to that individual crew member, not the whole flight.
        If String.Equals(gpsNote, "Alone", StringComparison.OrdinalIgnoreCase) Then
            e.Row.CssClass &= " arrival-alone"
        End If
        ' Arrived overrides Alone so every crew row on the arrived flight is light blue.
        If String.Equals(flightStatus, "Arrived", StringComparison.OrdinalIgnoreCase) Then
            e.Row.CssClass &= " arrival-arrived"
        ElseIf String.Equals(flightStatus, "Delayed", StringComparison.OrdinalIgnoreCase) Then
            e.Row.CssClass &= " arrival-delayed"
        End If
        e.Row.Cells(5).CssClass = "mobile-cell"
        e.Row.Cells(6).CssClass = "arabic-cell"
        ViewState("ArrivalGroupIndex") = index
        ViewState("ArrivalPreviousGroup") = groupKey
    End Sub
    Protected Sub ArrivalBus_TextChanged(ByVal sender As Object, ByVal e As EventArgs)
        Dim box As TextBox = TryCast(sender, TextBox)
        If box Is Nothing Then Return
        Dim row As GridViewRow = TryCast(box.NamingContainer, GridViewRow)
        If row Is Nothing Then Return
        Dim id As Long
        If Not Long.TryParse(Convert.ToString(gvArrival.DataKeys(row.RowIndex).Value), id) Then Return
        SaveArrivalBus(id, box.Text)
    End Sub

    Protected Sub Arrival_RowCommand(ByVal sender As Object, ByVal e As GridViewCommandEventArgs)
        If e.CommandName <> "SaveBus" Then Return
        Dim id As Long
        If Not Long.TryParse(Convert.ToString(e.CommandArgument), id) Then Return
        Dim btn As LinkButton = TryCast(e.CommandSource, LinkButton)
        If btn Is Nothing Then Return
        Dim row As GridViewRow = TryCast(btn.NamingContainer, GridViewRow)
        If row Is Nothing Then Return
        Dim box As TextBox = TryCast(row.FindControl("txtArrivalBus"), TextBox)
        If box Is Nothing Then Return
        SaveArrivalBus(id, box.Text)
    End Sub

    Private Sub SaveArrivalBus(ByVal arrivalId As Long, ByVal inputBus As String)
        Dim entered As String = If(inputBus, "").Trim()
        Try
            If arrivalId <= 0 Then Throw New Exception("Roster-only records cannot receive bus assignments.")
            Using areaCn As New SqlConnection(Cs)
                Using areaCmd As New SqlCommand("SELECT TOP 1 CONVERT(nvarchar(15),m.areaa) FROM dbo.CabinCrewArrival a INNER JOIN dbo.mobile m ON CONVERT(nvarchar(30),m.ID)=a.CrewID WHERE a.ArrivalID=@id", areaCn)
                    areaCmd.Parameters.Add("@id", SqlDbType.BigInt).Value = arrivalId
                    areaCn.Open()
                    If Convert.ToString(areaCmd.ExecuteScalar()).Trim() = "3" Then
                        Dim transportOverride As Boolean = False
                        Using noteCmd As New SqlCommand("SELECT TOP 1 ISNULL(f.DMnote,N'') AS DMnote,ISNULL(f.GPSNote,N'') AS GPSNote FROM dbo.FullRoster f INNER JOIN dbo.CabinCrewArrival a ON CONVERT(nvarchar(30),f.CID)=a.CrewID WHERE a.ArrivalID=@id AND f.DAtee>=DATEADD(day,-14,a.ArrivalDate) AND f.DAtee<DATEADD(day,1,a.ArrivalDate) AND f.Flight LIKE N'RJ%' ORDER BY f.DAtee DESC,f.RID DESC", areaCn)
                            noteCmd.Parameters.Add("@id", SqlDbType.BigInt).Value = arrivalId
                            Using noteReader As SqlDataReader = noteCmd.ExecuteReader()
                                If noteReader.Read() Then transportOverride = RequiresTransport(Convert.ToString(noteReader("DMnote")), Convert.ToString(noteReader("GPSNote")))
                            End Using
                        End Using
                        If Not transportOverride Then Throw New Exception("Area 3: No Drop-off Required. Bus assignment is disabled.")
                    End If
                End Using
            End Using
            Dim fullBus As String = ""
            Dim driver As String = ""
            If entered <> "" Then
                If Not entered.Contains("-") AndAlso Not Regex.IsMatch(entered, "^\d{1,3}$") Then
                    Throw New Exception("Enter the last 1 to 3 digits or the full bus number.")
                End If
                Using c As New SqlConnection(Cs)
                    ' Identical lookup fields to the main TMS Roster: Buss for short number,
                    ' Bus for full plate, drname for the driver.
                    Dim sql As String = If(entered.Contains("-"), _
                        "SELECT TOP 1 Bus,drname FROM dbo.bus WHERE LTRIM(RTRIM(Bus))=@b", _
                        "SELECT TOP 1 Bus,drname FROM dbo.bus WHERE RIGHT(N'000'+LTRIM(RTRIM(CONVERT(NVARCHAR(50),Buss))),3)=RIGHT(N'000'+@b,3)")
                    Using cmd As New SqlCommand(sql, c)
                        cmd.Parameters.Add("@b", SqlDbType.NVarChar, 50).Value = entered
                        c.Open()
                        Using rd As SqlDataReader = cmd.ExecuteReader()
                            If Not rd.Read() Then Throw New Exception("Bus '" & entered & "' was not found in the bus table.")
                            fullBus = Convert.ToString(rd("Bus")).Trim()
                            driver = Convert.ToString(rd("drname")).Trim()
                        End Using
                    End Using
                End Using
                If fullBus = "" Then Throw New Exception("The bus record has no full bus number.")
                If driver = "" Then Throw New Exception("Bus '" & fullBus & "' has no driver assigned in the bus table.")
            End If
            Using c As New SqlConnection(Cs)
                Using cmd As New SqlCommand("UPDATE dbo.CabinCrewArrival SET Bus=@bus,Driver=@driver WHERE ArrivalID=@id", c)
                    cmd.Parameters.Add("@bus", SqlDbType.NVarChar, 100).Value = fullBus
                    cmd.Parameters.Add("@driver", SqlDbType.NVarChar, 100).Value = driver
                    cmd.Parameters.Add("@id", SqlDbType.BigInt).Value = arrivalId
                    c.Open()
                    If cmd.ExecuteNonQuery() <> 1 Then Throw New Exception("Arrival record not found.")
                End Using
            End Using
            lblStatus.Text = Server.HtmlEncode(If(entered = "", "Bus and driver cleared.", "Bus " & fullBus & " assigned. Driver: " & driver))
        Catch ex As Exception
            lblStatus.Text = "Bus assignment failed: " & Server.HtmlEncode(ex.Message)
        End Try
        BindGrid()
    End Sub

    Protected Sub Upload_Click(ByVal sender As Object, ByVal e As EventArgs)
        If Not CanUploadArrival Then
            Response.StatusCode = 403
            lblStatus.Text = "You are not authorized to upload arrival schedules."
            Return
        End If
        If Not fuArrival.HasFile OrElse Not Path.GetExtension(fuArrival.FileName).Equals(".xlsx", StringComparison.OrdinalIgnoreCase) Then
            lblStatus.Text = "Select an .xlsx file."
            Return
        End If
        If fuArrival.PostedFile.ContentLength > 10485760 Then
            lblStatus.Text = "File exceeds 10 MB."
            Return
        End If
        Dim uploadIdentity As String = ""
        Try
            Dim uploadBytes As Byte()
            Using buffer As New MemoryStream()
                Dim input As Stream = fuArrival.PostedFile.InputStream
                If input.CanSeek Then input.Position = 0
                input.CopyTo(buffer)
                uploadBytes = buffer.ToArray()
            End Using
            If uploadBytes.Length = 0 OrElse uploadBytes.Length <> fuArrival.PostedFile.ContentLength Then
                Throw New ApplicationException("The uploaded arrival file could not be read completely.")
            End If
            Dim hash As String = ""
            Using sha As SHA256 = SHA256.Create()
                hash = BitConverter.ToString(sha.ComputeHash(uploadBytes)).Replace("-", "").Substring(0, 16)
            End Using
            uploadIdentity = "File: " & Path.GetFileName(fuArrival.FileName) & "; bytes: " & uploadBytes.Length.ToString() & "; SHA256 prefix: " & hash
            ' Use the same Open XML SDK already deployed for the main Roster upload.
            Dim sheet As DataTable
            Using uploadStream As New MemoryStream(uploadBytes, False)
                sheet = ReadArrivalWorkbook(uploadStream)
            End Using
            Dim required As String() = {"Name", "ID", "POS", "Type", "Station", "Date", "Pick Up Time", "From", "To", "Duty", "Duty STD/STA", "Transport Company"}
            For Each col As String In required
                If Not sheet.Columns.Contains(col) Then Throw New Exception("Missing Excel column: " & col)
            Next
            Dim added As Integer = 0, skipped As Integer = 0
            Dim wrongDirection As Integer = 0, missingFields As Integer = 0, invalidDates As Integer = 0
            Dim firstType As String = ""
            Dim firstDuty As String = ""
            Using c As New SqlConnection(Cs)
                c.Open()
                Using tx As SqlTransaction = c.BeginTransaction()
                    Try
                        For Each r As DataRow In sheet.Rows
                            Dim id As String = Convert.ToString(r("ID")).Trim()
                            Dim duty As String = Convert.ToString(r("Duty")).Trim()
                            Dim direction As String = Convert.ToString(r("Type")).Trim()
                            If firstType = "" Then
                                firstType = direction
                                firstDuty = duty
                            End If
                            If id = "" OrElse duty = "" Then
                                missingFields += 1
                                skipped += 1
                                Continue For
                            End If
                            ' Never import departure movements into the arrival table.
                            Dim normalizedDirection As String = Regex.Replace(direction.ToLowerInvariant(), "[^a-z]", "")
                            Dim isArrival As Boolean = normalizedDirection.Contains("airporttocrewaddress") OrElse normalizedDirection.Contains("airporttohome")
                            If Not isArrival Then
                                wrongDirection += 1
                                skipped += 1
                                Continue For
                            End If
                            Dim dt As DateTime
                            Dim raw As Object = r("Date")
                            If TypeOf raw Is DateTime Then
                                dt = DirectCast(raw, DateTime).Date
                            ElseIf Not DateTime.TryParseExact(Convert.ToString(raw).Trim(), New String() {"dd/MM/yyyy", "d/M/yyyy", "dd/MM/yy", "d/M/yy", "yyyy-MM-dd", "MM/dd/yyyy"}, CultureInfo.InvariantCulture, DateTimeStyles.None, dt) Then
                                invalidDates += 1
                                skipped += 1
                                Continue For
                            End If
                            Using cmd As New SqlCommand("IF EXISTS(SELECT 1 FROM dbo.CabinCrewArrival WHERE CrewID=@id AND Duty=@duty AND ArrivalDate=@dt) BEGIN UPDATE dbo.CabinCrewArrival SET CrewName=@name,POS=@pos,DutyType=@type,Station=@station,PickupTime=@pickup,FromLocation=@from,ToLocation=@to,DutySTA=@sta,TransportCompany=@company WHERE CrewID=@id AND Duty=@duty AND ArrivalDate=@dt END ELSE IF (SELECT COUNT(*) FROM dbo.CabinCrewArrival WHERE CrewID=@id AND ArrivalDate=@dt)=1 BEGIN UPDATE dbo.CabinCrewArrival SET CrewName=@name,POS=@pos,DutyType=@type,Station=@station,PickupTime=@pickup,FromLocation=@from,ToLocation=@to,Duty=@duty,DutySTA=@sta,TransportCompany=@company WHERE CrewID=@id AND ArrivalDate=@dt END ELSE BEGIN INSERT INTO dbo.CabinCrewArrival(CrewName,CrewID,POS,DutyType,Station,ArrivalDate,PickupTime,FromLocation,ToLocation,Duty,DutySTA,TransportCompany) VALUES(@name,@id,@pos,@type,@station,@dt,@pickup,@from,@to,@duty,@sta,@company) END", c, tx)
                                cmd.Parameters.Add("@name", SqlDbType.NVarChar, 250).Value = Convert.ToString(r("Name"))
                                cmd.Parameters.Add("@id", SqlDbType.NVarChar, 30).Value = id
                                cmd.Parameters.Add("@pos", SqlDbType.NVarChar, 30).Value = Convert.ToString(r("POS"))
                                cmd.Parameters.Add("@type", SqlDbType.NVarChar, 120).Value = Convert.ToString(r("Type"))
                                cmd.Parameters.Add("@station", SqlDbType.NVarChar, 30).Value = Convert.ToString(r("Station"))
                                cmd.Parameters.Add("@dt", SqlDbType.Date).Value = dt.Date
                                cmd.Parameters.Add("@pickup", SqlDbType.NVarChar, 10).Value = Convert.ToString(r("Pick Up Time"))
                                cmd.Parameters.Add("@from", SqlDbType.NVarChar, 300).Value = Convert.ToString(r("From"))
                                cmd.Parameters.Add("@to", SqlDbType.NVarChar, 500).Value = Convert.ToString(r("To"))
                                cmd.Parameters.Add("@duty", SqlDbType.NVarChar, 40).Value = duty
                                cmd.Parameters.Add("@sta", SqlDbType.NVarChar, 10).Value = Convert.ToString(r("Duty STD/STA"))
                                cmd.Parameters.Add("@company", SqlDbType.NVarChar, 150).Value = Convert.ToString(r("Transport Company"))
                                cmd.ExecuteNonQuery()
                                ' Read back what SQL actually saved, within the same transaction.
                                Using check As New SqlCommand("SELECT COUNT(*) FROM dbo.CabinCrewArrival WHERE CrewID=@id AND ArrivalDate=@dt AND Duty=@duty AND DutySTA=@sta AND PickupTime=@pickup", c, tx)
                                    check.Parameters.Add("@id", SqlDbType.NVarChar, 30).Value = id
                                    check.Parameters.Add("@dt", SqlDbType.Date).Value = dt.Date
                                    check.Parameters.Add("@duty", SqlDbType.NVarChar, 40).Value = duty
                                    check.Parameters.Add("@sta", SqlDbType.NVarChar, 10).Value = Convert.ToString(r("Duty STD/STA")).Trim()
                                    check.Parameters.Add("@pickup", SqlDbType.NVarChar, 10).Value = Convert.ToString(r("Pick Up Time")).Trim()
                                    If CInt(check.ExecuteScalar()) = 0 Then
                                        Throw New Exception("Database verification failed for Crew ID " & id & ": expected " & duty & " STA " & Convert.ToString(r("Duty STD/STA")) & " Drop-off " & Convert.ToString(r("Pick Up Time")) & ". Upload rolled back.")
                                    End If
                                End Using
                                added += 1
                            End Using
                        Next
                        If added = 0 Then
                            Throw New Exception("No arrival rows imported. " & wrongDirection.ToString() & " rows rejected as non-arrival; " & invalidDates.ToString() & " invalid dates; " & missingFields.ToString() & " missing Crew ID/flight. First Excel row: Duty=" & firstDuty & ", Type=" & firstType & ". Check that the selected file is the ARRIVAL report, not the departure roster.")
                        End If
                        tx.Commit()
                    Catch
                        tx.Rollback()
                        Throw
                    End Try
                End Using
            End Using
            Dim sample As DataRow = sheet.Rows.Cast(Of DataRow)().FirstOrDefault(Function(x) Convert.ToString(x("ID")).Trim() = "15600")
            Dim sampleInfo As String = If(sample Is Nothing, "", " | Excel check ID 15600: " & Convert.ToString(sample("Duty")).Trim() & " STA " & Convert.ToString(sample("Duty STD/STA")).Trim() & " Drop-off " & Convert.ToString(sample("Pick Up Time")).Trim())
            lblStatus.Text = Server.HtmlEncode(uploadIdentity) & " | " & String.Format("Upload verified: {0} records; {1} skipped ({2} non-arrival, {3} invalid date, {4} missing ID/flight).", added, skipped, wrongDirection, invalidDates, missingFields) & Server.HtmlEncode(sampleInfo)
            BindGrid()
        Catch ex As Exception
            lblStatus.Text = "Upload failed: " & Server.HtmlEncode(uploadIdentity & " | " & ex.Message)
        End Try
    End Sub
    Private Function ReadArrivalWorkbook(uploadStream As Stream) As DataTable
        Dim result As New DataTable()
        If uploadStream Is Nothing OrElse Not uploadStream.CanRead Then Throw New ApplicationException("The uploaded arrival file could not be read.")
        If uploadStream.CanSeek Then uploadStream.Position = 0
        Using doc As SpreadsheetDocument = SpreadsheetDocument.Open(uploadStream, False)
            Dim wb = doc.WorkbookPart
            If wb Is Nothing OrElse wb.Workbook Is Nothing Then Throw New Exception("Invalid Excel workbook.")
            Dim sheets = wb.Workbook.Sheets.Elements(Of Sheet)()
            Dim ws As WorksheetPart = Nothing
            Dim required As String() = {"Name", "ID", "POS", "Type", "Station", "Date", "Pick Up Time", "From", "To", "Duty", "Duty STD/STA", "Transport Company"}
            For Each sh As Sheet In sheets
                Dim candidate = TryCast(wb.GetPartById(sh.Id.Value), WorksheetPart)
                If candidate Is Nothing OrElse candidate.Worksheet Is Nothing Then Continue For
                Dim data = candidate.Worksheet.GetFirstChild(Of SheetData)()
                If data Is Nothing Then Continue For
                For Each rr As Row In data.Elements(Of Row)()
                    Dim vals As New List(Of String)()
                    For Each cc As Cell In rr.Elements(Of Cell)()
                        vals.Add(NormalizeHeader(ExcelCellText(wb, cc)))
                    Next
                    If required.All(Function(n) vals.Contains(NormalizeHeader(n))) Then
                        ws = candidate
                        Exit For
                    End If
                Next
                If ws IsNot Nothing Then Exit For
            Next
            If ws Is Nothing Then Throw New Exception("No worksheet with data was found.")
            Dim rows = ws.Worksheet.GetFirstChild(Of SheetData)().Elements(Of Row)().ToList()
            Dim headerRow As Row = Nothing
            Dim headers As New Dictionary(Of Integer, String)()
            ' Search every populated row; the report header can appear anywhere.
            For Each candidate As Row In rows
                Dim found As New Dictionary(Of Integer, String)()
                For Each cell As Cell In candidate.Elements(Of Cell)()
                    Dim value As String = ExcelCellText(wb, cell).Trim()
                    If value <> "" AndAlso cell.CellReference IsNot Nothing Then
                        found(ExcelColumnIndex(cell.CellReference.Value)) = value
                    End If
                Next
                If required.All(Function(n) found.Values.Any(Function(v) NormalizeHeader(v) = NormalizeHeader(n))) Then
                    headerRow = candidate
                    headers = found
                    Exit For
                End If
            Next
            If headerRow Is Nothing Then
                Throw New Exception("Arrival header row not found. Expected: " & String.Join(", ", required))
            End If
            For Each name As String In required
                result.Columns.Add(name, GetType(String))
            Next
            Dim indices As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
            For Each pair In headers
                indices(NormalizeHeader(pair.Value)) = pair.Key
            Next
            ' The standard report has exactly 12 columns, but blank/merged cells
            ' may cause a header to be omitted from the underlying XML.
            If indices.Count < required.Length Then
                Dim missing = required.Where(Function(n) Not indices.ContainsKey(NormalizeHeader(n))).ToArray()
                Throw New Exception("Unrecognized Excel header(s): " & String.Join(", ", missing))
            End If
            For Each row As Row In rows
                If row.RowIndex.Value <= headerRow.RowIndex.Value Then Continue For
                Dim values As New Dictionary(Of Integer, String)()
                For Each cell As Cell In row.Elements(Of Cell)()
                    values(ExcelColumnIndex(cell.CellReference.Value)) = ExcelCellText(wb, cell)
                Next
                Dim record = result.NewRow()
                Dim nonempty As Boolean = False
                For Each name As String In required
                    Dim v As String = ""
                    Dim columnNumber As Integer
                    If indices.TryGetValue(NormalizeHeader(name), columnNumber) Then
                        values.TryGetValue(columnNumber, v)
                    End If
                    record(name) = If(v, "").Trim()
                    If v IsNot Nothing AndAlso v.Trim() <> "" Then nonempty = True
                Next
                ' Ignore repeated report headings within the data section.
                Dim repeatedHeader As Boolean = required.All(Function(n) NormalizeHeader(Convert.ToString(record(n))) = NormalizeHeader(n))
                If nonempty AndAlso Not repeatedHeader Then result.Rows.Add(record)
            Next
        End Using
        Return result
    End Function

    Private Function NormalizeHeader(value As String) As String
        If value Is Nothing Then Return ""
        Dim t As String = value.Replace(ChrW(160), " ").Replace(vbCr, " ").Replace(vbLf, " ").Replace(vbTab, " ").Trim().ToLowerInvariant()
        t = System.Text.RegularExpressions.Regex.Replace(t, "\s+", "")
        t = t.Replace("/", "").Replace("-", "")
        Return t
    End Function

    Private Function ExcelColumnIndex(reference As String) As Integer
        Dim number As Integer = 0
        For Each ch As Char In reference.ToUpperInvariant()
            If ch < "A"c OrElse ch > "Z"c Then Exit For
            number = number * 26 + (AscW(ch) - AscW("A"c) + 1)
        Next
        Return number - 1
    End Function

    Private Function ExcelCellText(wb As WorkbookPart, cell As Cell) As String
        If cell Is Nothing Then Return ""
        If cell.DataType IsNot Nothing AndAlso cell.DataType.Value = CellValues.InlineString Then
            Return If(cell.InlineString Is Nothing, "", cell.InlineString.InnerText)
        End If
        Dim raw As String = If(cell.CellValue Is Nothing, "", cell.CellValue.InnerText)
        If cell.DataType IsNot Nothing AndAlso cell.DataType.Value = CellValues.SharedString Then
            Dim index As Integer
            If Integer.TryParse(raw, index) AndAlso wb.SharedStringTablePart IsNot Nothing Then
                Dim entries = wb.SharedStringTablePart.SharedStringTable.Elements(Of SharedStringItem)().ToList()
                If index >= 0 AndAlso index < entries.Count Then Return entries(index).InnerText
            End If
        End If
        If cell.DataType Is Nothing AndAlso cell.StyleIndex IsNot Nothing AndAlso raw <> "" Then
            Dim styleIndex As Integer = CInt(cell.StyleIndex.Value)
            Dim styles = wb.WorkbookStylesPart
            If styles IsNot Nothing AndAlso styles.Stylesheet IsNot Nothing AndAlso styles.Stylesheet.CellFormats IsNot Nothing Then
                Dim formats = styles.Stylesheet.CellFormats.Elements(Of CellFormat)().ToList()
                If styleIndex >= 0 AndAlso styleIndex < formats.Count Then
                    Dim formatId As UInteger = formats(styleIndex).NumberFormatId.Value
                    Dim customFormat As String = ""
                    If styles.Stylesheet.NumberingFormats IsNot Nothing Then
                        For Each nf As NumberingFormat In styles.Stylesheet.NumberingFormats.Elements(Of NumberingFormat)()
                            If nf.NumberFormatId.Value = formatId Then customFormat = nf.FormatCode.Value
                        Next
                    End If
                    Dim isDate = (formatId >= 14UI AndAlso formatId <= 22UI) OrElse (formatId >= 45UI AndAlso formatId <= 47UI) OrElse (customFormat <> "" AndAlso (customFormat.ToLowerInvariant().Contains("yy") OrElse customFormat.ToLowerInvariant().Contains("dd") OrElse customFormat.ToLowerInvariant().Contains("h:")))
                    If isDate Then
                        Dim serial As Double
                        If Double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, serial) Then
                            Dim d = DateTime.FromOADate(serial)
                            If formatId = 20UI OrElse formatId = 21UI OrElse formatId = 45UI OrElse formatId = 46UI OrElse formatId = 47UI OrElse (customFormat.ToLowerInvariant().Contains("h") AndAlso Not customFormat.ToLowerInvariant().Contains("dd")) Then Return d.ToString("HH:mm")
                            Return d.ToString("dd/MM/yyyy")
                        End If
                    End If
                End If
            End If
        End If
        Return raw
    End Function
End Class
