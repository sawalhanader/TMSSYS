Imports System
Imports System.IO
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Collections.Generic
Imports System.Linq
Imports System.Text.RegularExpressions
Imports System.Globalization
Imports System.Configuration
Imports Spire.Xls
Imports Spire.Xls.Core.Spreadsheet

Partial Public Class rosterwebAPP
    Inherits System.Web.UI.Page

    Private Property PreviewTable As DataTable
        Get
            Return TryCast(Session("RosterPreview"), DataTable)
        End Get
        Set(ByVal value As DataTable)
            Session("RosterPreview") = value
        End Set
    End Property

    Private Property OutputFileName As String
        Get
            Return TryCast(Session("OutputFileName"), String)
        End Get
        Set(ByVal value As String)
            Session("OutputFileName") = value
        End Set
    End Property

    Private ReadOnly Property ConnectionString As String
        Get
            Return ConfigurationManager.ConnectionStrings("constr").ConnectionString
        End Get
    End Property

    'Jordan has used UTC+3 throughout the year since 2022.
    'The new Ground Transportation report is UTC, not Jordan local time.
    Private Const JordanUtcOffsetHours As Integer = 3

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        If Not IsPostBack Then
            rbGMT3.Checked = True
            rbGMT2.Checked = False
            rbGMT2.Enabled = False
            btnDownload.Enabled = Not String.IsNullOrWhiteSpace(OutputFileName) AndAlso RosterWorkFileExists(OutputFileName)
            lblMsg.Text = ""
            BindRosterPreview()
        End If
    End Sub

    Protected Sub btnRun_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRun.Click
        PreviewTable = Nothing
        gvRoster.PageIndex = 0
        BindRosterPreview()
        Try
            DeleteRosterWorkFiles()
            If Not fuFleet.HasFile Then Throw New Exception("Please upload Fleet text file.")
            If Not fuAircraft.HasFile Then Throw New Exception("Please upload Aircraft text file.")
            If Not fuRoster.HasFile Then Throw New Exception("Please upload Roster Excel file.")
            If Not System.IO.Path.GetExtension(fuRoster.FileName).Equals(".xlsx", StringComparison.OrdinalIgnoreCase) Then
                Throw New Exception("Roster must be an .xlsx Excel file.")
            End If
            Dim fleetBytes As Byte() = SaveUpload(fuFleet, "fleet.txt")
            Dim aircraftBytes As Byte() = SaveUpload(fuAircraft, "aircraft.txt")
            Dim rosterBytes As Byte() = SaveUpload(fuRoster, "roster_input.xlsx")
            Dim fleetMap As Dictionary(Of String, FleetInfo) = ParseFleetFile(fleetBytes)
            Dim augmentedSet As HashSet(Of String) = ParseAircraftAugmentedFlights(aircraftBytes)
            Dim sourceDate As DateTime = Date.Today.AddDays(1)
            Dim newFormat As Boolean = False
            Dim rows As List(Of RosterRow) = ParseRosterInputToRows(rosterBytes, fleetMap, augmentedSet, sourceDate, newFormat)
            If rows.Count = 0 Then Throw New Exception("No valid crew records found. Check the roster layout and column headers.")
            'Export the same complete table used by GridView (including all pages).
            PreviewTable = CreateRosterPreviewTable(rows)
            Dim filename As String = "roster" & sourceDate.ToString("dd-MM-yyyy", CultureInfo.InvariantCulture) & ".xlsx"
            Dim outputBytes As Byte() = ExportGridViewDataToXlsx(PreviewTable)
            If outputBytes.Length = 0 Then
                Throw New Exception("Excel output was not generated.")
            End If
            StoreRosterWorkFile(filename, outputBytes)
            OutputFileName = filename
            BindRosterPreview()
            btnDownload.Enabled = True
            ShowOk("Done. " & rows.Count.ToString() & " crew records exported and grouped by pickup date, pickup time and flight/duty. " &
                   If(newFormat, "Flight pickups: 3h / 3h30; non-flight duty pickups: 1h30 / 2h, all based on Jordan local duty time (UTC+3).", "Legacy roster times preserved."))
        Catch ex As Exception
            btnDownload.Enabled = False
            OutputFileName = Nothing
            PreviewTable = Nothing
            BindRosterPreview()
            ShowErr(ex.Message)
        End Try
    End Sub

    'Independent test mode. Original btnRun_Click is not modified.
    Protected Sub btnRunAllDuties_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRunAllDuties.Click
        PreviewTable = Nothing
        gvRoster.PageIndex = 0
        BindRosterPreview()
        btnDownload.Enabled = False
        OutputFileName = Nothing
        Try
            DeleteRosterWorkFiles()
            If Not fuAllDuties.HasFile Then Throw New Exception("Please upload the All Crew Duties Excel report.")
            If Not System.IO.Path.GetExtension(fuAllDuties.FileName).Equals(".xlsx", StringComparison.OrdinalIgnoreCase) Then
                Throw New Exception("All Crew Duties must be an .xlsx file.")
            End If
            'Fleet and Aircraft may be uploaded to enrich flight descriptions.
            'Do not reuse files from another run silently.
            Dim fleet As New Dictionary(Of String, FleetInfo)(StringComparer.OrdinalIgnoreCase)
            Dim augmented As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
            If fuFleet.HasFile Then fleet = ParseFleetFile(SaveUpload(fuFleet, "fleet_duties.txt"))
            If fuAircraft.HasFile Then augmented = ParseAircraftAugmentedFlights(SaveUpload(fuAircraft, "aircraft_duties.txt"))
            Dim reportBytes As Byte() = SaveUpload(fuAllDuties, "all_crew_duties.xlsx")
            Dim rosterDate As DateTime = Date.Today
            Dim inputIsUtc As Boolean = rbDutiesUTC.Checked
            Dim rows As List(Of RosterRow) = ParseAllCrewDutiesToRows(reportBytes, fleet, augmented, rosterDate, inputIsUtc)
            If rows.Count = 0 Then Throw New Exception("No eligible AMM/ADJ outbound flights or ground duties found in the Duty Sheet.")
            PreviewTable = CreateRosterPreviewTable(rows)
            Dim filename As String = "AllCrewDuties_" & rosterDate.ToString("dd-MM-yyyy", CultureInfo.InvariantCulture) & ".xlsx"
            Dim outputBytes As Byte() = ExportGridViewDataToXlsx(PreviewTable)
            If outputBytes.Length = 0 Then
                Throw New Exception("All Crew Duties Excel output was not generated.")
            End If
            StoreRosterWorkFile(filename, outputBytes)
            OutputFileName = filename
            BindRosterPreview()
            btnDownload.Enabled = True
            ShowOk("TEST roster generated. " & rows.Count.ToString(CultureInfo.InvariantCulture) & " crew rows. " & If(inputIsUtc, "UTC converted to Jordan local time (+3). ", "Local report times used as provided. ") & "DATE follows the duty report date; sorted by pickup time within that date.")
        Catch ex As Exception
            OutputFileName = Nothing
            PreviewTable = Nothing
            btnDownload.Enabled = False
            BindRosterPreview()
            ShowErr(ex.Message)
        End Try
    End Sub

    Protected Sub btnDownload_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnDownload.Click
        If String.IsNullOrWhiteSpace(OutputFileName) Then
            btnDownload.Enabled = False
            ShowErr("Output not found. Click RUN first.")
            Return
        End If
        Dim outputBytes As Byte() = GetRosterWorkFile(OutputFileName)
        If outputBytes Is Nothing OrElse outputBytes.Length = 0 Then
            btnDownload.Enabled = False
            ShowErr("Output not found. Click RUN first.")
            Return
        End If
        'Clear the preview after a successful download request.
        'Keep OutputFileName so the user can download the generated workbook again.
        PreviewTable = Nothing
        gvRoster.PageIndex = 0
        BindRosterPreview()

        'Send the real XLSX bytes, not XML or HTML.
        Response.Clear()
        Response.ClearHeaders()
        Response.BufferOutput = True
        Response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        Response.AddHeader("Content-Disposition", "attachment; filename=""" & OutputFileName & """")
        Response.AddHeader("Content-Length", outputBytes.Length.ToString(CultureInfo.InvariantCulture))
        Response.BinaryWrite(outputBytes)
        Response.End()
    End Sub

    Protected Sub btnClear_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnClear.Click
        btnDownload.Enabled = False
        OutputFileName = Nothing
        PreviewTable = Nothing
        gvRoster.PageIndex = 0
        BindRosterPreview()
        lblMsg.Text = ""
        DeleteRosterWorkFiles()
    End Sub

    'Create a preview of the FINAL merged output (not the source roster).
    'Repeated group columns are blank, exactly as in the exported worksheet.
    Private Function CreateRosterPreviewTable(ByVal rows As List(Of RosterRow)) As DataTable
        Dim dt As New DataTable("RosterPreview")
        For Each heading As String In New String() {"DATE", "Time", "Flight", "#", "Pos", "ID", "NAME", "Transport Company"}
            dt.Columns.Add(heading, GetType(String))
        Next
        Dim previousKey As String = Nothing
        For Each item As RosterRow In rows
            Dim key As String = item.Date.ToString("yyyyMMdd", CultureInfo.InvariantCulture) & "|" & item.PickupTime & "|" & item.FlightText
            Dim firstInGroup As Boolean = Not String.Equals(key, previousKey, StringComparison.Ordinal)
            Dim record As DataRow = dt.NewRow()
            record("DATE") = If(firstInGroup, item.Date.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture), "")
            record("Time") = If(firstInGroup, item.PickupTime, "")
            record("Flight") = If(firstInGroup, item.FlightText, "")
            record("#") = If(firstInGroup, item.CrewCount.ToString(CultureInfo.InvariantCulture), "")
            record("Pos") = item.Pos
            record("ID") = item.CrewId
            record("NAME") = Regex.Replace(If(item.Name, ""), "(?i)\.T\.", "").Trim()
            record("Transport Company") = item.TransportCompany
            dt.Rows.Add(record)
            previousKey = key
        Next
        Return dt
    End Function

    Private Sub BindRosterPreview()
        Dim dt As DataTable = PreviewTable
        pnlRosterPreview.Visible = (dt IsNot Nothing AndAlso dt.Rows.Count > 0)
        gvRoster.DataSource = dt
        gvRoster.DataBind()
        If dt IsNot Nothing Then
            lblPreviewCount.Text = dt.Rows.Count.ToString("N0", CultureInfo.InvariantCulture) & " crew records"
        Else
            lblPreviewCount.Text = ""
        End If
    End Sub

    Protected Sub gvRoster_PageIndexChanging(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.GridViewPageEventArgs) Handles gvRoster.PageIndexChanging
        gvRoster.PageIndex = e.NewPageIndex
        BindRosterPreview()
    End Sub

    Private Class FleetInfo
        Public Property AircraftType As String
        Public Property Dest As String
    End Class

    Public Class RosterRow
        Public Property [Date] As DateTime
        Public Property PickupTime As String
        Public Property FlightText As String
        Public Property CrewCount As Integer
        Public Property Pos As String
        Public Property CrewId As String
        Public Property Name As String
        Public Property TransportCompany As String
    End Class

    Private Function ParseFleetFile(ByVal content As Byte()) As Dictionary(Of String, FleetInfo)
        Dim result As New Dictionary(Of String, FleetInfo)(StringComparer.OrdinalIgnoreCase)
        For Each line As String In ReadTextLines(content)
            If String.IsNullOrWhiteSpace(line) Then Continue For
            'Expected columns: Date, FltId, AcType, Version, AcReg, STD,... Routing.
            Dim fields As String() = line.Split(ControlChars.Tab)
            Dim flight As String = ""
            Dim ac As String = ""
            Dim destination As String = ""
            If fields.Length >= 10 Then
                Dim m As Match = Regex.Match(fields(1), "\bRJ\s*0*(\d{1,4})\b", RegexOptions.IgnoreCase)
                If m.Success Then
                    flight = NormalizeFlightNumber(m.Groups(1).Value)
                    ac = fields(2).Trim()
                    destination = fields(fields.Length - 1).Trim()
                End If
            End If
            If flight = "" Then
                Dim m As Match = Regex.Match(line, "^\s*\d{2}[A-Za-z]{3}\d{2}\s+RJ\s*0*(\d{1,4})\s+(\S+)", RegexOptions.IgnoreCase)
                If Not m.Success Then Continue For
                flight = NormalizeFlightNumber(m.Groups(1).Value)
                ac = m.Groups(2).Value
                Dim columns As String() = Regex.Split(line.Trim(), "\s{2,}")
                destination = columns(columns.Length - 1).Trim()
            End If
            Select Case ac.ToUpperInvariant()
                Case "342" : ac = "340"
                Case "323" : ac = "321"
                Case "31F" : ac = "310"
            End Select
            'For multi-sector routes, take the first destination (e.g. YUL, YYZ).
            destination = destination.Split(","c)(0).Trim()
            If destination.Length > 3 Then destination = destination.Substring(destination.Length - 3)
            If flight <> "" Then result(flight) = New FleetInfo With {.AircraftType = ac, .Dest = destination}
        Next
        Return result
    End Function

    Private Function ParseAircraftAugmentedFlights(ByVal content As Byte()) As HashSet(Of String)
        Dim augmented As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        For Each line As String In ReadTextLines(content)
            If String.IsNullOrWhiteSpace(line) Then Continue For
            'Preserve the previous explicit B marker logic; do not treat arbitrary
            'B characters in the aircraft route report as augmented flights.
            Dim isAug As Boolean = False
            If line.Length > 189 Then
                isAug = line.Substring(189, 1).Equals("B", StringComparison.OrdinalIgnoreCase)
            End If
            If Not isAug Then Continue For
            Dim fields As String() = line.Split(ControlChars.Tab)
            For Each token As String In fields
                Dim flt As Match = Regex.Match(token.Trim(), "^RJ?\s*0*(\d{2,4})[CD]?$", RegexOptions.IgnoreCase)
                If flt.Success Then augmented.Add(NormalizeFlightNumber(flt.Groups(1).Value))
            Next
        Next
        Return augmented
    End Function

    Private Function ParseRosterInputToRows(ByVal content As Byte(),
                                             ByVal fleet As Dictionary(Of String, FleetInfo),
                                             ByVal augmented As HashSet(Of String),
                                             ByRef rosterDate As DateTime,
                                             ByRef newFormat As Boolean) As List(Of RosterRow)
        Dim wb As New Workbook()
        Using stream As New MemoryStream(content, False)
            wb.LoadFromStream(stream)
        End Using
        Dim ws As Worksheet = wb.Worksheets(0)
        Dim headerRow As Integer = 0
        For r As Integer = 1 To Math.Min(ws.LastRow, 30)
            If SameHeader(GetCellText(ws, r, 1), "Name") AndAlso SameHeader(GetCellText(ws, r, 2), "ID") AndAlso
               SameHeader(GetCellText(ws, r, 7), "Date") Then
                headerRow = r
                newFormat = True
                Exit For
            End If
            If SameHeader(GetCellText(ws, r, 1), "DATE") AndAlso SameHeader(GetCellText(ws, r, 2), "Time") AndAlso
               SameHeader(GetCellText(ws, r, 8), "ID") Then
                headerRow = r
                newFormat = False
                Exit For
            End If
        Next
        If headerRow = 0 Then Throw New Exception("Unrecognized roster headings. Expected new Home Transfer report or old Crew Pick-Up report.")
        Dim rows As New List(Of RosterRow)()
        'Use the roster reporting period, not the first crew pickup date, for the filename.
        Dim reportPeriod As Match = Regex.Match(GetCellText(ws, 4, 4), "(\d{1,2}/\d{1,2}/\d{2,4})")
        Dim reportDay As DateTime
        Dim dateFound As Boolean = reportPeriod.Success AndAlso TryParseRosterDate(reportPeriod.Groups(1).Value, reportDay)
        If dateFound Then rosterDate = reportDay.Date
        For r As Integer = headerRow + 1 To ws.LastRow
            Dim id As String = If(newFormat, GetCellText(ws, r, 2), GetCellText(ws, r, 8)).Trim()
            Dim crewName As String = If(newFormat, GetCellText(ws, r, 1), GetCellText(ws, r, 9)).Trim()
            If String.IsNullOrWhiteSpace(id) OrElse String.IsNullOrWhiteSpace(crewName) Then Continue For
            If Not Regex.IsMatch(id, "^\d+$") Then Continue For
            Dim dateText As String = If(newFormat, GetCellText(ws, r, 7), GetCellText(ws, r, 1))
            Dim pickup As String = If(newFormat, GetCellText(ws, r, 8), GetCellText(ws, r, 2))
            Dim duty As String = If(newFormat, GetCellText(ws, r, 12), GetCellText(ws, r, 5))
            Dim position As String = If(newFormat, GetCellText(ws, r, 3), GetCellText(ws, r, 7))
            Dim company As String = If(newFormat, GetCellText(ws, r, 15), GetCellText(ws, r, 10))
            'The source report uses "Auto Created" as a system-generated placeholder.
            'Leave Transport Company blank for these rows in both GridView and Excel.
            If company.Trim().Equals("Auto Created", StringComparison.OrdinalIgnoreCase) Then
                company = ""
            End If
            Dim rosterDay As DateTime
            If Not TryParseRosterDate(dateText, rosterDay) Then Continue For
            If Not dateFound Then
                rosterDate = rosterDay.Date
                dateFound = True
            End If
            Dim timeOfDay As TimeSpan
            If Not TryParseTime(pickup, timeOfDay) Then Continue For
            Dim movementDateTime As DateTime = rosterDay.Date.Add(timeOfDay)
            If newFormat Then movementDateTime = movementDateTime.AddHours(JordanUtcOffsetHours)
            Dim flightText As String
            If newFormat Then
                Dim dutySchedule As String = GetCellText(ws, r, 14)
                Dim scheduleUtc As DateTime
                Dim scheduleDisplay As String = ""
                duty = duty.Trim()
                Dim isFlight As Boolean = Regex.IsMatch(duty, "^RJ\s*0*\d{1,4}(?!\d)", RegexOptions.IgnoreCase)
                If TryParseDutyDateTime(dutySchedule, rosterDay, scheduleUtc) Then
                    'A time-only STD earlier than the source pickup belongs to the next UTC day.
                    If Not dutySchedule.Contains("/") AndAlso scheduleUtc < rosterDay.Date.Add(timeOfDay) Then
                        scheduleUtc = scheduleUtc.AddDays(1)
                    End If
                    Dim localSchedule As DateTime = scheduleUtc.AddHours(JordanUtcOffsetHours)
                    If isFlight Then
                        'Flight duty: calculate pickup from LOCAL departure time.
                        '22:00-07:58 = 3 hours; 07:59-21:59 = 3 hours 30 minutes.
                        Dim advanceMinutes As Integer = GetPickupLeadMinutes(localSchedule.TimeOfDay)
                        movementDateTime = localSchedule.AddMinutes(-advanceMinutes)
                    Else
                        'Non-flight duty: Duty STD/STA is UTC. Convert it to Jordan
                        'local time first, then calculate the pickup from LOCAL duty time.
                        '22:00-07:58 = 1 hour 30 minutes before duty.
                        '07:59-21:59 = 2 hours before duty.
                        Dim advanceMinutes As Integer = GetNonFlightPickupLeadMinutes(localSchedule.TimeOfDay)
                        movementDateTime = localSchedule.AddMinutes(-advanceMinutes)
                    End If
                    scheduleDisplay = " dep " & localSchedule.ToString("HH:mm", CultureInfo.InvariantCulture)
                    If localSchedule.Date <> movementDateTime.Date Then
                        scheduleDisplay &= " " & localSchedule.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
                    End If
                End If
                'If Duty STD/STA is missing or invalid, retain the reported UTC pickup
                'converted to Jordan time as a fallback for both duty types.
                'Show Jordan local duty start time beside non-flight duties too.
                'Keep the existing "dep HH:mm" notation for flight duties.
                If isFlight Then
                    flightText = duty & scheduleDisplay
                ElseIf Not String.IsNullOrWhiteSpace(scheduleDisplay) Then
                    flightText = duty & " duty time: " & scheduleDisplay.Replace(" dep ", "").Trim()
                Else
                    flightText = duty
                End If
            Else
                flightText = duty.Trim()
            End If
            flightText = EnrichFlightText(flightText, fleet, augmented)
            rows.Add(New RosterRow With {
                .Date = movementDateTime.Date,
                .PickupTime = movementDateTime.ToString("HH:mm", CultureInfo.InvariantCulture),
                .FlightText = flightText,
                .CrewCount = 0,
                .Pos = position.Trim(),
                .CrewId = id,
                .Name = CleanCrewName(crewName),
                .TransportCompany = company.Trim()
            })
        Next
        'Group all crew on the same local pickup date, time and flight/duty together.
        'Sort before counting so different flights at identical pickup times cannot
        'split one flight into multiple groups. Original order is kept within each group.
        'Sort by report/duty date and displayed pickup time, then duty/flight.
        'HH:mm is zero-padded, so ordinal sort is chronological within each date.
        rows = rows.Select(Function(x, index) New With {.Item = x, .Index = index}).
                    OrderBy(Function(x) x.Item.Date).
                    ThenBy(Function(x) x.Item.PickupTime, StringComparer.OrdinalIgnoreCase).
                    ThenBy(Function(x) x.Item.FlightText, StringComparer.OrdinalIgnoreCase).
                    ThenBy(Function(x) CrewNamePriority(x.Item.Name)).
                    ThenBy(Function(x) x.Index).
                    Select(Function(x) x.Item).ToList()
        'Count every contiguous group rather than trusting the old F marker.
        Dim i As Integer = 0
        While i < rows.Count
            Dim j As Integer = i + 1
            While j < rows.Count AndAlso SameGroup(rows(i), rows(j))
                j += 1
            End While
            For n As Integer = i To j - 1
                rows(n).CrewCount = j - i
            Next
            i = j
        End While
        Return rows
    End Function

    'All Crew Duties may contain either UTC or local times, selected in the UI.
    'Convert UTC to Jordan local time before calculating pickup offsets.
    'Read the Duty Sheet as flight/duty BLOCKS, not as one continuous crew list.
    'An outbound AMM or ADJ departure starts an eligible block. Consecutive connected legs are
    'return/onward legs within that same block. Inbound-only groups are excluded.
    'A different flight after crew rows, or after returning to AMM, starts a NEW block.
    'Parse one flight duty at a time. Header rows never terminate an active flight.
    'Crew counts are audited against the source rows independently of export.
    Private Function ParseAllCrewDutiesToRows(ByVal content As Byte(),
                                             ByVal fleet As Dictionary(Of String, FleetInfo),
                                             ByVal augmented As HashSet(Of String),
                                             ByRef reportDay As DateTime,
                                             ByVal inputIsUtc As Boolean) As List(Of RosterRow)
        Dim wb As New Workbook()
        Using stream As New MemoryStream(content, False)
            wb.LoadFromStream(stream)
        End Using
        Dim ws As Worksheet = wb.Worksheets(0)
        Dim rows As New List(Of RosterRow)()
        Dim dayValue As DateTime = Date.Today
        Dim foundDate As Boolean = False
        Dim duty As String = ""
        Dim dutySTD As String = ""
        Dim dutyReportTime As String = ""
        Dim dutyRoute As String = ""
        Dim lastArrival As String = ""
        Dim previousWasLeg As Boolean = False
        Dim allowed As Boolean = False
        Dim blockId As Integer = 0
        Dim sourceIDs As New List(Of String)()
        Dim outputIDs As New List(Of String)()
        Dim blockDate As DateTime = dayValue

        For r As Integer = 1 To ws.LastRow
            Dim flightValue As String = GetCellText(ws, r, 2).Trim()
            Dim rawDepartureOrDate As String = GetCellText(ws, r, 3).Trim()
            Dim dep As String = NormalizeStation(rawDepartureOrDate)
            Dim arr As String = NormalizeStation(GetCellText(ws, r, 5))
            Dim stdValue As String = GetCellText(ws, r, 6).Trim()
            Dim reportValue As String = GetCellText(ws, r, 16).Trim()
            Dim idValue As String = GetCellText(ws, r, 13).Trim()
            Dim crewPosition As String = GetCellText(ws, r, 12).Trim()
            Dim crewName As String = GetCellText(ws, r, 14).Trim()

            If flightValue.Equals("Date:", StringComparison.OrdinalIgnoreCase) Then
                Dim parsedDate As DateTime
                If TryParseRosterDate(rawDepartureOrDate, parsedDate) Then
                    'A date section is a new report block, not a crew continuation.
                    CheckDutyCrewBlock(sourceIDs, outputIDs, duty, blockId)
                    sourceIDs.Clear() : outputIDs.Clear()
                    duty = "" : lastArrival = "" : previousWasLeg = False : allowed = False
                    dayValue = parsedDate.Date
                    If Not foundDate Then reportDay = dayValue
                    foundDate = True
                End If
                Continue For
            End If
            'Repeated page headers should NOT split a flight block.
            If flightValue.Equals("FLT", StringComparison.OrdinalIgnoreCase) Then Continue For

            Dim isLeg As Boolean = Regex.IsMatch(flightValue, "^\d{2,4}[A-Za-z]?$")
            Dim isDuty As Boolean = flightValue <> "" AndAlso Not isLeg AndAlso
                (dep = "AMM" OrElse dep = "ADJ") AndAlso
                Regex.IsMatch(flightValue, "^[A-Za-z][A-Za-z0-9 /-]*$")
            If isLeg OrElse isDuty Then
                'A connected return/onward flight is part of the same duty only
                'when it begins where the immediately preceding flight leg ended.
                'The flight rows themselves may ALSO carry crew IDs.
                Dim connection As Boolean = isLeg AndAlso duty <> "" AndAlso
                    previousWasLeg AndAlso lastArrival <> "" AndAlso
                    dep.Equals(lastArrival, StringComparison.OrdinalIgnoreCase) AndAlso
                    Not dep.Equals("AMM", StringComparison.OrdinalIgnoreCase)
                If Not connection Then
                    CheckDutyCrewBlock(sourceIDs, outputIDs, duty, blockId)
                    sourceIDs.Clear() : outputIDs.Clear()
                    blockId += 1
                    duty = flightValue
                    dutySTD = stdValue
                    dutyReportTime = reportValue
                    blockDate = dayValue
                    dutyRoute = If(isLeg, BuildAllDutiesRoute(ws, r), "")
                    allowed = Not isLeg OrElse dep = "AMM" OrElse dep = "ADJ"
                End If
                previousWasLeg = isLeg
                If isLeg Then
                    lastArrival = arr
                Else
                    lastArrival = ""
                End If
            ElseIf flightValue = "" Then
                previousWasLeg = False
            End If

            'Crew rows are identified independently from whether export is allowed.
            'This prevents the audit from comparing two identically filtered lists.
            If idValue = "" OrElse crewName = "" Then Continue For
            If Not Regex.IsMatch(idValue, "^\d+$") Then Continue For
            If duty = "" Then
                Throw New Exception("Unassigned crew ID " & idValue & " at Duty Sheet row " & r.ToString() &
                                    ". Check the duty-block heading and report columns.")
            End If
            If Not allowed Then Continue For
            sourceIDs.Add(idValue)

            Dim isFlightDuty As Boolean = Regex.IsMatch(duty, "^\d{2,4}[A-Za-z]?$")
            Dim localTime As TimeSpan
            Dim rawTime As String = If(isFlightDuty, dutySTD, dutyReportTime)
            If Not TryParseTime(rawTime, localTime) Then
                Throw New Exception("Invalid duty time for " & duty & ", crew " & idValue &
                                    " at Excel row " & r.ToString())
            End If
            Dim dutyDateTime As DateTime = blockDate.Add(localTime)
            If inputIsUtc Then dutyDateTime = dutyDateTime.AddHours(JordanUtcOffsetHours)
            Dim lead As Integer = If(isFlightDuty, GetPickupLeadMinutes(dutyDateTime.TimeOfDay),
                                     GetNonFlightPickupLeadMinutes(dutyDateTime.TimeOfDay))
            Dim pickup As DateTime = dutyDateTime.AddMinutes(-lead)
            Dim description As String
            If isFlightDuty Then
                description = "RJ" & NormalizeFlightNumber(duty) & " dep " &
                              dutyDateTime.ToString("HH:mm", CultureInfo.InvariantCulture)
                If dutyRoute <> "" Then description &= " (" & dutyRoute & ")"
            Else
                description = duty & " duty time: " & dutyDateTime.ToString("HH:mm", CultureInfo.InvariantCulture)
            End If
            description = EnrichFlightText(description, fleet, augmented)
            rows.Add(New RosterRow With {
                .Date = blockDate,
                .PickupTime = pickup.ToString("HH:mm", CultureInfo.InvariantCulture),
                .FlightText = description,
                .CrewCount = 0,
                .Pos = crewPosition,
                .CrewId = idValue,
                .Name = CleanCrewName(crewName),
                .TransportCompany = ""
            })
            outputIDs.Add(idValue)
        Next
        CheckDutyCrewBlock(sourceIDs, outputIDs, duty, blockId)
        If Not foundDate Then Throw New Exception("Duty Sheet date not found (Date: heading).")

        rows = rows.Select(Function(x, index) New With {.Item = x, .Index = index}).
                    OrderBy(Function(x) x.Item.Date).
                    ThenBy(Function(x) x.Item.PickupTime, StringComparer.OrdinalIgnoreCase).
                    ThenBy(Function(x) x.Item.FlightText, StringComparer.OrdinalIgnoreCase).
                    ThenBy(Function(x) CrewNamePriority(x.Item.Name)).
                    ThenBy(Function(x) x.Index).
                    Select(Function(x) x.Item).ToList()
        Dim i As Integer = 0
        While i < rows.Count
            Dim j As Integer = i + 1
            While j < rows.Count AndAlso SameGroup(rows(i), rows(j))
                j += 1
            End While
            For n As Integer = i To j - 1
                rows(n).CrewCount = j - i
            Next
            i = j
        End While
        Return rows
    End Function

    Private Sub CheckDutyCrewBlock(ByVal sourceIds As List(Of String),
                                   ByVal exportedIds As List(Of String),
                                   ByVal duty As String,
                                   ByVal blockNumber As Integer)
        If sourceIds.Count = 0 AndAlso exportedIds.Count = 0 Then Return
        If sourceIds.Count <> exportedIds.Count OrElse
           Not sourceIds.OrderBy(Function(x) x).SequenceEqual(exportedIds.OrderBy(Function(x) x)) Then
            Throw New Exception("CREW COUNT MISMATCH in duty block " & blockNumber.ToString() &
                " (" & duty & "): source " & sourceIds.Count.ToString() &
                ", exported " & exportedIds.Count.ToString())
        End If
        If sourceIds.Distinct(StringComparer.OrdinalIgnoreCase).Count() <> sourceIds.Count Then
            Throw New Exception("Duplicate crew ID in duty block " & blockNumber.ToString() & " (" & duty & ")")
        End If
    End Sub

    'Place crew with a standalone CM or PU marker in their NAME first within each flight.
    'Do not match these letters when they are part of another word.
    'Remove the report prefix ".T." from crew names only when it appears at the start.
    Private Function CleanCrewName(ByVal rawName As String) As String
        Dim value As String = If(rawName, "").Trim()
        Return Regex.Replace(value, "^\.T\.\s*", "", RegexOptions.IgnoreCase).Trim()
    End Function

    Private Function CrewNamePriority(ByVal crewName As String) As Integer
        If Regex.IsMatch(If(crewName, ""), "(?<![A-Za-z])(?:CM|PU)(?![A-Za-z])", RegexOptions.IgnoreCase) Then
            Return 0
        End If
        Return 1
    End Function

    Private Function GetPickupLeadMinutes(ByVal localDepartureTime As TimeSpan) As Integer
        'This time rule is evaluated against LOCAL departure time, not UTC.
        If localDepartureTime >= New TimeSpan(22, 0, 0) OrElse
           localDepartureTime < New TimeSpan(7, 59, 0) Then
            Return 180
        End If
        Return 210
    End Function

    Private Function GetNonFlightPickupLeadMinutes(ByVal localDutyTime As TimeSpan) As Integer
        'Apply the threshold to Jordan local duty time AFTER converting UTC + 3.
        If localDutyTime >= New TimeSpan(22, 0, 0) OrElse
           localDutyTime < New TimeSpan(7, 59, 0) Then
            Return 90 '1 hour 30 minutes
        End If
        Return 120 '2 hours
    End Function

    Private Function SameHeader(ByVal value As String, ByVal expected As String) As Boolean
        Return Regex.Replace(If(value, ""), "\s+", " ").Trim().Equals(expected, StringComparison.OrdinalIgnoreCase)
    End Function

    Private Function TryParseRosterDate(ByVal raw As String, ByRef result As DateTime) As Boolean
        Dim formats As String() = {"dd/MM/yy", "d/M/yy", "dd/MM/yyyy", "d/M/yyyy", "dd-MM-yyyy", "d-M-yyyy", "yyyy-MM-dd", "ddMMMyy"}
        If DateTime.TryParseExact(raw.Trim(), formats, CultureInfo.InvariantCulture, DateTimeStyles.None, result) Then Return True
        Dim n As Double
        If Double.TryParse(raw.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, n) AndAlso n > 20000 AndAlso n < 90000 Then
            result = DateTime.FromOADate(n)
            Return True
        End If
        Return False
    End Function

    Private Function TryParseTime(ByVal raw As String, ByRef timeOfDay As TimeSpan) As Boolean
        Dim s As String = If(raw, "").Trim()
        Dim dt As DateTime
        If DateTime.TryParseExact(s, {"H:mm", "HH:mm", "H:mm:ss", "HH:mm:ss", "h:mm tt", "hh:mm tt"},
                                  CultureInfo.InvariantCulture, DateTimeStyles.None, dt) Then
            timeOfDay = dt.TimeOfDay
            Return True
        End If
        Dim numeric As Double
        If Double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, numeric) AndAlso numeric >= 0 AndAlso numeric < 1 Then
            timeOfDay = TimeSpan.FromDays(numeric)
            Return True
        End If
        Return False
    End Function

    Private Function TryParseDutyDateTime(ByVal raw As String, ByVal pickupUtcDay As DateTime, ByRef result As DateTime) As Boolean
        Dim s As String = If(raw, "").Trim()
        If s = "" Then Return False
        Dim formats As String() = {"dd/MM/yy H:mm", "d/M/yy H:mm", "dd/MM/yyyy H:mm", "d/M/yyyy H:mm",
                                    "dd/MM/yy HH:mm", "dd/MM/yyyy HH:mm", "dd-MM-yyyy HH:mm", "yyyy-MM-dd HH:mm"}
        If DateTime.TryParseExact(s, formats, CultureInfo.InvariantCulture, DateTimeStyles.None, result) Then Return True
        Dim tod As TimeSpan
        If Not TryParseTime(s, tod) Then Return False
        result = pickupUtcDay.Date.Add(tod)
        'An STD earlier than pickup time belongs to the next UTC day.
        'The input pickup time is retrieved from the row in the calling function,
        'so this special case is handled there when passing a time-only duty.
        Return True
    End Function

    Private Function GetCellText(ByVal ws As Worksheet, ByVal r As Integer, ByVal c As Integer) As String
        Try
            Return If(ws.Range(r, c).DisplayedText, "").Trim()
        Catch
            Return ""
        End Try
    End Function

    'Build the full station sequence from the consecutive flight legs in a duty block.
    'Example: RJ850 AMM-ADJ, RJ852 ADJ-SSH, RJ853 SSH-ADJ
    'becomes AMM-ADJ-SSH-ADJ. Only ADJ routes are customized.
    'Station codes in the Duty Sheet may have operational markers (e.g. AMM*, DXB*).
    'Normalize them before comparing the departure/arrival and connecting legs.
    Private Function NormalizeStation(ByVal rawStation As String) As String
        Dim station As String = If(rawStation, "").Trim().ToUpperInvariant()
        Return Regex.Replace(station, "[^A-Z]", "")
    End Function

    Private Function BuildAllDutiesRoute(ByVal ws As Worksheet, ByVal startRow As Integer) As String
        Dim stations As New List(Of String)()
        For rr As Integer = startRow To ws.LastRow
            Dim leg As String = GetCellText(ws, rr, 2).Trim()
            If Not Regex.IsMatch(leg, "^\d{2,4}[A-Za-z]?$") Then Exit For
            Dim dep As String = NormalizeStation(GetCellText(ws, rr, 3))
            Dim dest As String = NormalizeStation(GetCellText(ws, rr, 5))
            If Not Regex.IsMatch(dep, "^[A-Z]{3}$") OrElse Not Regex.IsMatch(dest, "^[A-Z]{3}$") Then Exit For
            If stations.Count = 0 Then
                stations.Add(dep)
            ElseIf Not stations(stations.Count - 1).Equals(dep, StringComparison.OrdinalIgnoreCase) Then
                Exit For
            End If
            stations.Add(dest)
            'A flight ending at AMM completes its outbound duty. Do not append
            'a later departure from AMM to the same routing string.
            If dest.Equals("AMM", StringComparison.OrdinalIgnoreCase) Then Exit For
        Next
        If stations.Contains("ADJ") AndAlso stations.Count >= 2 Then
            Return String.Join("-", stations.ToArray())
        End If
        Return ""
    End Function

    Private Function NormalizeFlightNumber(ByVal value As String) As String
        Dim s As String = New String(If(value, "").Where(Function(ch) Char.IsDigit(ch)).ToArray()).TrimStart("0"c)
        Return If(s = "", "0", s)
    End Function

    Private Function EnrichFlightText(ByVal source As String,
                                      ByVal fleet As Dictionary(Of String, FleetInfo),
                                      ByVal augmented As HashSet(Of String)) As String
        Dim t As String = If(source, "").Trim()
        Dim matchFlight As Match = Regex.Match(t, "^RJ\s*0*(\d{1,4})(?!\d)", RegexOptions.IgnoreCase)
        If Not matchFlight.Success Then Return t
        Dim id As String = NormalizeFlightNumber(matchFlight.Groups(1).Value)
        If Not t.Contains("(") AndAlso fleet.ContainsKey(id) Then
            Dim f As FleetInfo = fleet(id)
            t &= " ( " & f.AircraftType & "-" & f.Dest & " )"
        End If
        If augmented.Contains(id) AndAlso Not t.StartsWith("AUGMENTED", StringComparison.OrdinalIgnoreCase) Then
            t = "AUGMENTED - " & t
        End If
        Return t
    End Function

    Private Function SameGroup(ByVal a As RosterRow, ByVal b As RosterRow) As Boolean
        Return a.Date.Date = b.Date.Date AndAlso
               a.PickupTime.Equals(b.PickupTime, StringComparison.OrdinalIgnoreCase) AndAlso
               a.FlightText.Equals(b.FlightText, StringComparison.OrdinalIgnoreCase)
    End Function

    'Create a genuine Office Open XML .xlsx workbook from ALL GridView data.
    'Uses only System.IO and System.Xml. No Spire XLSX writer or Compression DLLs.
    Private Function ExportGridViewDataToXlsx(ByVal table As DataTable) As Byte()
        If table Is Nothing OrElse table.Rows.Count = 0 Then
            Throw New Exception("No roster data available to export.")
        End If

        Dim payload As New List(Of KeyValuePair(Of String, Byte()))()
        AddXlsxPart(payload, "[Content_Types].xml", "<?xml version=""1.0"" encoding=""UTF-8""?>" &
            "<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">" &
            "<Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>" &
            "<Default Extension=""xml"" ContentType=""application/xml""/>" &
            "<Override PartName=""/xl/workbook.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml""/>" &
            "<Override PartName=""/xl/worksheets/sheet1.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>" &
            "<Override PartName=""/xl/styles.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml""/>" &
            "</Types>")
        AddXlsxPart(payload, "_rels/.rels", "<?xml version=""1.0"" encoding=""UTF-8""?>" &
            "<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">" &
            "<Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"" Target=""xl/workbook.xml""/>" &
            "</Relationships>")
        AddXlsxPart(payload, "xl/workbook.xml", "<?xml version=""1.0"" encoding=""UTF-8""?>" &
            "<workbook xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"" " &
            "xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships"">" &
            "<sheets><sheet name=""Roster"" sheetId=""1"" r:id=""rId1""/></sheets></workbook>")
        AddXlsxPart(payload, "xl/_rels/workbook.xml.rels", "<?xml version=""1.0"" encoding=""UTF-8""?>" &
            "<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">" &
            "<Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet1.xml""/>" &
            "<Relationship Id=""rId2"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"" Target=""styles.xml""/>" &
            "</Relationships>")
        'Border styles: every cell has LEFT and RIGHT medium-black borders.
        'Header and group boundaries add TOP and/or BOTTOM borders.
        'Empty DATE/Time/Flight/# cells must retain their border style.
        Dim verticalBorder As String = "<left style=""medium""><color rgb=""FF000000""/></left>" &
            "<right style=""medium""><color rgb=""FF000000""/></right>"
        Dim topBorder As String = "<top style=""medium""><color rgb=""FF000000""/></top>"
        Dim bottomBorder As String = "<bottom style=""medium""><color rgb=""FF000000""/></bottom>"
        Dim borderEmpty As String = "<border><left/><right/><top/><bottom/><diagonal/></border>"
        Dim borderNormal As String = "<border>" & verticalBorder & "<top/><bottom/><diagonal/></border>"
        Dim borderBoth As String = "<border>" & verticalBorder & topBorder & bottomBorder & "<diagonal/></border>"
        Dim borderFirst As String = "<border>" & verticalBorder & topBorder & "<bottom/><diagonal/></border>"
        Dim borderLast As String = "<border>" & verticalBorder & "<top/>" & bottomBorder & "<diagonal/></border>"
        'Match the GridView palette: dark teal/white header and alternating light crew rows.
        'Retain a separate border style for each position within a flight group.
        Dim styleXml As String = "<?xml version=""1.0"" encoding=""UTF-8""?>" &
          "<styleSheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">" &
          "<fonts count=""2""><font><sz val=""11""/><name val=""Segoe UI""/></font>" &
          "<font><b/><sz val=""12""/><color rgb=""FFFFFFFF""/><name val=""Segoe UI""/></font></fonts>" &
          "<fills count=""4""><fill><patternFill patternType=""none""/></fill>" &
          "<fill><patternFill patternType=""gray125""/></fill>" &
          "<fill><patternFill patternType=""solid""><fgColor rgb=""FF0B3A3F""/><bgColor indexed=""64""/></patternFill></fill>" &
          "<fill><patternFill patternType=""solid""><fgColor rgb=""FFF8FAFC""/><bgColor indexed=""64""/></patternFill></fill></fills>" &
          "<borders count=""5"">" & borderEmpty & borderNormal & borderBoth & borderFirst & borderLast & "</borders>" &
          "<cellStyleXfs count=""1""><xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""0""/></cellStyleXfs>" &
          "<cellXfs count=""10"">" &
          "<xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""0"" xfId=""0""/>" &
          "<xf numFmtId=""0"" fontId=""1"" fillId=""2"" borderId=""2"" xfId=""0"" applyFont=""1"" applyFill=""1"" applyBorder=""1""/>" &
          "<xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""3"" xfId=""0"" applyBorder=""1""/>" &
          "<xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""4"" xfId=""0"" applyBorder=""1""/>" &
          "<xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""2"" xfId=""0"" applyBorder=""1""/>" &
          "<xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""1"" xfId=""0"" applyBorder=""1""/>" &
          "<xf numFmtId=""0"" fontId=""0"" fillId=""3"" borderId=""3"" xfId=""0"" applyFill=""1"" applyBorder=""1""/>" &
          "<xf numFmtId=""0"" fontId=""0"" fillId=""3"" borderId=""4"" xfId=""0"" applyFill=""1"" applyBorder=""1""/>" &
          "<xf numFmtId=""0"" fontId=""0"" fillId=""3"" borderId=""2"" xfId=""0"" applyFill=""1"" applyBorder=""1""/>" &
          "<xf numFmtId=""0"" fontId=""0"" fillId=""3"" borderId=""1"" xfId=""0"" applyFill=""1"" applyBorder=""1""/>" &
          "</cellXfs><cellStyles count=""1""><cellStyle name=""Normal"" xfId=""0"" builtinId=""0""/></cellStyles></styleSheet>"
        AddXlsxPart(payload, "xl/styles.xml", styleXml)

        Dim sheet As New System.Text.StringBuilder()
        sheet.Append("<?xml version=""1.0"" encoding=""UTF-8""?>")
        sheet.Append("<worksheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main""><sheetViews><sheetView workbookViewId=""0""/></sheetViews>")
        sheet.Append("<sheetFormatPr defaultRowHeight=""20""/><cols>")
        Dim widths() As Integer = {14, 10, 60, 5, 7, 10, 42, 20}
        For c As Integer = 1 To 8
            sheet.Append("<col min=""").Append(c).Append(""" max=""").Append(c).Append(""" width=""").Append(widths(c - 1)).Append(""" customWidth=""1""/>")
        Next
        sheet.Append("</cols><sheetData>")
        sheet.Append("<row r=""1"" ht=""22"" customHeight=""1"">")
        For c As Integer = 0 To 7
            AppendXlsxCell(sheet, 1, c, table.Columns(c).ColumnName, 1)
        Next
        sheet.Append("</row>")
        For i As Integer = 0 To table.Rows.Count - 1
            Dim firstRow As Boolean = Not String.IsNullOrWhiteSpace(Convert.ToString(table.Rows(i)("Flight")))
            Dim lastRow As Boolean = (i = table.Rows.Count - 1)
            If Not lastRow Then lastRow = Not String.IsNullOrWhiteSpace(Convert.ToString(table.Rows(i + 1)("Flight")))
            Dim styleIndex As Integer = 5  ' Interior crew row: explicit vertical-border style (NOT default style 0)
            If firstRow AndAlso lastRow Then
                styleIndex = 4
            ElseIf firstRow Then
                styleIndex = 2
            ElseIf lastRow Then
                styleIndex = 3
            End If
            'The GridView alternates background by row (not by flight).
            If (i Mod 2) = 1 Then styleIndex += 4
            Dim excelRow As Integer = i + 2
            sheet.Append("<row r=""").Append(excelRow).Append(""" ht=""20"" customHeight=""1"">")
            For c As Integer = 0 To 7
                AppendXlsxCell(sheet, excelRow, c, Convert.ToString(table.Rows(i)(c)), styleIndex)
            Next
            sheet.Append("</row>")
        Next
        sheet.Append("</sheetData></worksheet>")
        AddXlsxPart(payload, "xl/worksheets/sheet1.xml", sheet.ToString())
        Return WriteStoredZip(payload)
    End Function

    Private Sub AppendXlsxCell(ByVal builder As System.Text.StringBuilder, ByVal rowNumber As Integer, ByVal columnZeroBased As Integer,
                                ByVal value As String, ByVal styleIndex As Integer)
        Dim address As String = ChrW(65 + columnZeroBased).ToString() & rowNumber.ToString(CultureInfo.InvariantCulture)
        If String.IsNullOrEmpty(value) Then
            'A styled blank cell keeps the vertical lines visible across the entire crew group.
            builder.Append("<c r=""").Append(address).Append(""" s=""").Append(styleIndex).Append("""/>")
            Return
        End If
        builder.Append("<c r=""").Append(address).Append(""" s=""").Append(styleIndex).Append(""" t=""inlineStr""><is><t xml:space=""preserve"">")
        builder.Append(System.Security.SecurityElement.Escape(value))
        builder.Append("</t></is></c>")
    End Sub

    Private Sub AddXlsxPart(ByVal parts As List(Of KeyValuePair(Of String, Byte())), ByVal fileName As String, ByVal content As String)
        parts.Add(New KeyValuePair(Of String, Byte())(fileName, New System.Text.UTF8Encoding(False).GetBytes(content)))
    End Sub

    'ZIP "stored" format, supported by Excel. No ZIP libraries or extra assemblies.
    Private Function WriteStoredZip(ByVal parts As List(Of KeyValuePair(Of String, Byte()))) As Byte()
        Using stream As New MemoryStream()
            Using writer As New BinaryWriter(stream)
                Dim directory As New MemoryStream()
                Dim entryCount As Integer = 0
                Using dirWriter As New BinaryWriter(directory)
                    For Each part As KeyValuePair(Of String, Byte()) In parts
                        Dim nameBytes As Byte() = System.Text.Encoding.UTF8.GetBytes(part.Key)
                        Dim content As Byte() = part.Value
                        Dim crc As UInteger = CalculateZipCrc32(content)
                        Dim offset As UInteger = CUInt(stream.Position)
                        writer.Write(&H4034B50UI)
                        writer.Write(CUShort(20))
                        writer.Write(CUShort(0))
                        writer.Write(CUShort(0))
                        writer.Write(CUShort(0))
                        writer.Write(CUShort(0))
                        writer.Write(crc)
                        writer.Write(CUInt(content.Length))
                        writer.Write(CUInt(content.Length))
                        writer.Write(CUShort(nameBytes.Length))
                        writer.Write(CUShort(0))
                        writer.Write(nameBytes)
                        writer.Write(content)

                        dirWriter.Write(&H2014B50UI)
                        dirWriter.Write(CUShort(20))
                        dirWriter.Write(CUShort(20))
                        dirWriter.Write(CUShort(0))
                        dirWriter.Write(CUShort(0))
                        dirWriter.Write(CUShort(0))
                        dirWriter.Write(CUShort(0))
                        dirWriter.Write(crc)
                        dirWriter.Write(CUInt(content.Length))
                        dirWriter.Write(CUInt(content.Length))
                        dirWriter.Write(CUShort(nameBytes.Length))
                        dirWriter.Write(CUShort(0))
                        dirWriter.Write(CUShort(0))
                        dirWriter.Write(CUShort(0))
                        dirWriter.Write(CUShort(0))
                        dirWriter.Write(CUInt(0))
                        dirWriter.Write(offset)
                        dirWriter.Write(nameBytes)
                        entryCount += 1
                    Next
                    dirWriter.Flush()
                    Dim dirOffset As UInteger = CUInt(stream.Position)
                    Dim dirSize As UInteger = CUInt(directory.Length)
                    writer.Write(directory.ToArray())
                    writer.Write(&H6054B50UI)
                    writer.Write(CUShort(0))
                    writer.Write(CUShort(0))
                    writer.Write(CUShort(entryCount))
                    writer.Write(CUShort(entryCount))
                    writer.Write(dirSize)
                    writer.Write(dirOffset)
                    writer.Write(CUShort(0))
                End Using
            End Using
            Return stream.ToArray()
        End Using
    End Function

    Private Function CalculateZipCrc32(ByVal data As Byte()) As UInteger
        Dim crc As Long = &HFFFFFFFFL
        For Each octet As Byte In data
            crc = crc Xor CLng(octet)
            For bit As Integer = 0 To 7
                If (crc And 1L) <> 0L Then
                    crc = ((crc \ 2L) Xor &HEDB88320L) And &HFFFFFFFFL
                Else
                    crc = crc \ 2L
                End If
            Next
        Next
        Return CUInt((crc Xor &HFFFFFFFFL) And &HFFFFFFFFL)
    End Function

    Private Function SaveUpload(ByVal fu As FileUpload, ByVal filename As String) As Byte()
        If fu Is Nothing OrElse Not fu.HasFile Then Throw New ApplicationException("The selected upload is empty.")
        Using buffer As New MemoryStream()
            Dim input As Stream = fu.PostedFile.InputStream
            If input.CanSeek Then input.Position = 0
            input.CopyTo(buffer)
            Dim content As Byte() = buffer.ToArray()
            If content.Length = 0 OrElse content.Length <> fu.PostedFile.ContentLength Then
                Throw New ApplicationException("The uploaded file could not be read completely.")
            End If
            StoreRosterWorkFile(filename, content)
            Return content
        End Using
    End Function

    Private Function ReadTextLines(ByVal content As Byte()) As String()
        Using input As New MemoryStream(content, False)
            Using reader As New StreamReader(input, System.Text.Encoding.UTF8, True)
                Dim lines As New List(Of String)()
                While Not reader.EndOfStream
                    lines.Add(reader.ReadLine())
                End While
                Return lines.ToArray()
            End Using
        End Using
    End Function

    Private Sub StoreRosterWorkFile(ByVal fileName As String, ByVal content As Byte())
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand("UPDATE dbo.TmsRosterWorkFiles SET FileContent=@Content WHERE SessionID=@SessionID AND FileName=@FileName; IF @@ROWCOUNT=0 INSERT INTO dbo.TmsRosterWorkFiles (SessionID,FileName,FileContent) VALUES (@SessionID,@FileName,@Content);", con)
                cmd.Parameters.Add("@SessionID", SqlDbType.NVarChar, 128).Value = Session.SessionID
                cmd.Parameters.Add("@FileName", SqlDbType.NVarChar, 260).Value = fileName
                cmd.Parameters.Add("@Content", SqlDbType.VarBinary, -1).Value = content
                con.Open()
                cmd.ExecuteNonQuery()
            End Using
        End Using
    End Sub

    Private Function GetRosterWorkFile(ByVal fileName As String) As Byte()
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand("SELECT FileContent FROM dbo.TmsRosterWorkFiles WHERE SessionID=@SessionID AND FileName=@FileName", con)
                cmd.Parameters.Add("@SessionID", SqlDbType.NVarChar, 128).Value = Session.SessionID
                cmd.Parameters.Add("@FileName", SqlDbType.NVarChar, 260).Value = fileName
                con.Open()
                Dim value As Object = cmd.ExecuteScalar()
                If value Is Nothing OrElse value Is DBNull.Value Then Return Nothing
                Return DirectCast(value, Byte())
            End Using
        End Using
    End Function

    Private Function RosterWorkFileExists(ByVal fileName As String) As Boolean
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand("SELECT CASE WHEN EXISTS (SELECT 1 FROM dbo.TmsRosterWorkFiles WHERE SessionID=@SessionID AND FileName=@FileName) THEN 1 ELSE 0 END", con)
                cmd.Parameters.Add("@SessionID", SqlDbType.NVarChar, 128).Value = Session.SessionID
                cmd.Parameters.Add("@FileName", SqlDbType.NVarChar, 260).Value = fileName
                con.Open()
                Return Convert.ToInt32(cmd.ExecuteScalar(), CultureInfo.InvariantCulture) = 1
            End Using
        End Using
    End Function

    Private Sub DeleteRosterWorkFiles()
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand("DELETE FROM dbo.TmsRosterWorkFiles WHERE SessionID=@SessionID", con)
                cmd.Parameters.Add("@SessionID", SqlDbType.NVarChar, 128).Value = Session.SessionID
                con.Open()
                cmd.ExecuteNonQuery()
            End Using
        End Using
    End Sub

    Private Sub ShowErr(ByVal msg As String)
        lblMsg.Text = "<span style='color:#b00020;font-weight:800;'>" & Server.HtmlEncode(msg) & "</span>"
    End Sub

    Private Sub ShowOk(ByVal msg As String)
        lblMsg.Text = "<span style='color:#0b7a2a;font-weight:800;'>" & Server.HtmlEncode(msg) & "</span>"
    End Sub
End Class
