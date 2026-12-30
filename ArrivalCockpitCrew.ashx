<%@ WebHandler Language="VB" Class="ArrivalCockpitCrew" %>
Imports System
Imports System.Web
Imports System.Web.SessionState
Imports System.Web.Script.Serialization
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Configuration
Imports System.Globalization
Imports System.Text.RegularExpressions
Imports System.Collections.Generic

Public Class ArrivalCockpitCrew
    Implements IHttpHandler, IReadOnlySessionState

    Public Sub ProcessRequest(ByVal ctx As HttpContext) Implements IHttpHandler.ProcessRequest
        ctx.Response.ContentType = "application/json; charset=utf-8"
        ctx.Response.Cache.SetCacheability(HttpCacheability.NoCache)
        Dim json As New JavaScriptSerializer()
        Dim permission As Integer = 0
        If ctx.Session Is Nothing OrElse Not Integer.TryParse(Convert.ToString(ctx.Session("per")), permission) OrElse (permission <> 2 AndAlso permission <> 3 AndAlso permission <> 4 AndAlso permission <> 5) Then
            Fail(ctx, json, 403, "Not authorized")
            Return
        End If

        Dim fm As Match = Regex.Match(If(ctx.Request.QueryString("arrival"), ""), "^RJ\s*0*(\d{1,4})$", RegexOptions.IgnoreCase)
        Dim day As DateTime
        If Not fm.Success OrElse Not DateTime.TryParseExact(If(ctx.Request.QueryString("date"), ""), New String() {"dd/MM/yyyy", "d/M/yyyy", "yyyy-MM-dd"}, CultureInfo.InvariantCulture, DateTimeStyles.None, day) Then
            Fail(ctx, json, 400, "Invalid flight or date")
            Return
        End If
        Dim arrivalNumber As Integer = Integer.Parse(fm.Groups(1).Value, CultureInfo.InvariantCulture)
        Dim arrival As String = "RJ" & arrivalNumber.ToString(CultureInfo.InvariantCulture)
        Dim departureNumber As Integer = arrivalNumber - 1
        If departureNumber < 1 Then
            ctx.Response.Write(json.Serialize(New With {.ok = True, .matched = False, .reason = "No departure candidate", .cockpit = New Object() {}}))
            Return
        End If
        Dim departure As String = "RJ" & departureNumber.ToString(CultureInfo.InvariantCulture)
        Dim canPhone As Boolean = (permission = 2 OrElse permission = 3 OrElse permission = 5)

        Try
            Dim setting As ConnectionStringSettings = ConfigurationManager.ConnectionStrings("constr")
            If setting Is Nothing Then Throw New ApplicationException("Missing constr connection string")
            Dim cockpit As New List(Of Object)()
            Dim unverified As New List(Of Object)()
            Dim sourceFlight As String = ""
            Dim sourceDate As String = ""
            Dim sourceTime As String = ""
            Dim bestScore As Integer = 0
            Dim warnings As New List(Of String)()

            Using cn As New SqlConnection(setting.ConnectionString)
                cn.Open()
                Dim expected As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
                Using cmd As New SqlCommand("SELECT DISTINCT LTRIM(RTRIM(CrewID)) FROM dbo.CabinCrewArrival WHERE ArrivalDate=@day AND UPPER(REPLACE(LTRIM(RTRIM(Duty)),N' ',N''))=@flight", cn)
                    cmd.Parameters.Add("@day", SqlDbType.Date).Value = day.Date
                    cmd.Parameters.Add("@flight", SqlDbType.NVarChar, 20).Value = arrival
                    Using rd As SqlDataReader = cmd.ExecuteReader()
                        While rd.Read()
                            Dim cid As String = Convert.ToString(rd(0)).Trim()
                            If cid <> "" Then expected.Add(cid)
                        End While
                    End Using
                End Using
                If expected.Count = 0 Then
                    ctx.Response.Write(json.Serialize(New With {.ok = True, .matched = False, .reason = "No arrival crew IDs to verify", .cockpit = cockpit}))
                    Return
                End If

                Dim dt As New DataTable()
                Dim sql As String = "SELECT f.RID,f.DAtee,ISNULL(f.PickupTime,N'') AS PickupTime,ISNULL(f.Flight,N'') AS Flight," & _
                    "ISNULL(CONVERT(nvarchar(30),f.CID),N'') AS CID,ISNULL(f.CEnName,N'') AS CEnName," & _
                    "ISNULL(f.CArName,N'') AS CArName,ISNULL(f.CAdd,N'') AS CAdd,ISNULL(f.CMobile,N'') AS CMobile," & _
                    "ISNULL(f.GPSNote,N'') AS GPSNote,ISNULL(m.note,N'') AS CrewType " & _
                    "FROM dbo.FullRoster f OUTER APPLY (SELECT TOP 1 note FROM dbo.mobile WHERE CONVERT(nvarchar(30),ID)=CONVERT(nvarchar(30),f.CID)) m " & _
                    "WHERE f.DAtee>=DATEADD(day,-14,@day) AND f.DAtee<DATEADD(day,1,@day) " & _
                    "AND UPPER(LTRIM(RTRIM(ISNULL(f.Flight,N'')))) LIKE @prefix ORDER BY f.DAtee DESC,f.RID DESC"
                Using cmd As New SqlCommand(sql, cn)
                    cmd.Parameters.Add("@day", SqlDbType.Date).Value = day.Date
                    cmd.Parameters.Add("@prefix", SqlDbType.NVarChar, 20).Value = departure & "%"
                    Using da As New SqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using
                End Using

                Dim flightRx As New Regex("^\s*RJ\s*0*" & departureNumber.ToString(CultureInfo.InvariantCulture) & "(?!\d)", RegexOptions.IgnoreCase)
                Dim timeRx As New Regex("\bdep\s+(\d{1,2}:\d{2})\b", RegexOptions.IgnoreCase)
                Dim groups As New Dictionary(Of String, List(Of DataRow))(StringComparer.OrdinalIgnoreCase)
                Dim timesByDate As New Dictionary(Of String, HashSet(Of String))(StringComparer.OrdinalIgnoreCase)

                For Each r As DataRow In dt.Rows
                    Dim flight As String = Convert.ToString(r("Flight"))
                    If Not flightRx.IsMatch(flight) Then Continue For
                    Dim tm As Match = timeRx.Match(flight)
                    If Not tm.Success Then Continue For
                    Dim dateKey As String = Convert.ToDateTime(r("DAtee")).ToString("yyyyMMdd", CultureInfo.InvariantCulture)
                    Dim clock As String = NormalizeClock(tm.Groups(1).Value)
                    If clock = "" Then Continue For
                    Dim key As String = dateKey & "|" & clock
                    If Not groups.ContainsKey(key) Then groups.Add(key, New List(Of DataRow)())
                    groups(key).Add(r)
                    If Not timesByDate.ContainsKey(dateKey) Then timesByDate.Add(dateKey, New HashSet(Of String)(StringComparer.OrdinalIgnoreCase))
                    timesByDate(dateKey).Add(clock)
                Next

                Dim best As List(Of DataRow) = Nothing
                Dim bestDate As DateTime = DateTime.MinValue
                Dim bestKey As String = ""
                Dim tie As Boolean = False
                For Each pair As KeyValuePair(Of String, List(Of DataRow)) In groups
                    Dim ids As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
                    Dim seenForScore As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
                    Dim sorted As New List(Of DataRow)(pair.Value)
                    sorted.Sort(Function(a, b) Convert.ToInt64(b("RID")).CompareTo(Convert.ToInt64(a("RID"))))
                    For Each r As DataRow In sorted
                        Dim cid As String = Convert.ToString(r("CID")).Trim()
                        If cid = "" OrElse Not seenForScore.Add(cid) Then Continue For
                        Dim note As String = Convert.ToString(r("GPSNote")).Trim()
                        If Not IsInactive(note) Then ids.Add(cid)
                    Next
                    Dim score As Integer = 0
                    For Each cid As String In ids
                        If expected.Contains(cid) Then score += 1
                    Next
                    If score = 0 Then Continue For
                    Dim d As DateTime = Convert.ToDateTime(pair.Value(0)("DAtee"))
                    If score > bestScore OrElse (score = bestScore AndAlso d > bestDate) Then
                        best = pair.Value
                        bestScore = score
                        bestDate = d
                        bestKey = pair.Key
                        tie = False
                    ElseIf score = bestScore AndAlso d = bestDate AndAlso pair.Key <> bestKey Then
                        tie = True
                    End If
                Next
                If best Is Nothing Then
                    ctx.Response.Write(json.Serialize(New With {.ok = True, .matched = False, .reason = "No crew-ID-verified departure occurrence", .cockpit = cockpit}))
                    Return
                End If
                If tie Then
                    ctx.Response.Write(json.Serialize(New With {.ok = True, .matched = False, .reason = "Ambiguous departure occurrence with equal crew-ID overlap", .cockpit = cockpit}))
                    Return
                End If

                sourceDate = bestDate.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
                sourceTime = bestKey.Split("|"c)(1)
                sourceFlight = Convert.ToString(best(0)("Flight"))
                Dim selectedDateKey As String = bestDate.ToString("yyyyMMdd", CultureInfo.InvariantCulture)
                Dim uniqueTimeOnDate As Boolean = timesByDate.ContainsKey(selectedDateKey) AndAlso timesByDate(selectedDateKey).Count = 1
                Dim selected As New List(Of DataRow)()

                ' Fetch cockpit candidates explicitly from the verified roster departure date only.
                ' This prevents a later or earlier RJ flight from supplying cockpit crew.
                Dim cockpitRows As New DataTable()
                Dim cockpitSql As String = "SELECT f.RID,f.DAtee,ISNULL(f.PickupTime,N'') AS PickupTime,ISNULL(f.Flight,N'') AS Flight," & _
                    "ISNULL(CONVERT(nvarchar(30),f.CID),N'') AS CID,ISNULL(f.CEnName,N'') AS CEnName," & _
                    "ISNULL(f.CArName,N'') AS CArName,ISNULL(f.CAdd,N'') AS CAdd,ISNULL(f.CMobile,N'') AS CMobile," & _
                    "ISNULL(f.GPSNote,N'') AS GPSNote,ISNULL(m.note,N'') AS CrewType " & _
                    "FROM dbo.FullRoster f OUTER APPLY (SELECT TOP 1 note FROM dbo.mobile " & _
                    "WHERE CONVERT(nvarchar(30),ID)=CONVERT(nvarchar(30),f.CID)) m " & _
                    "WHERE f.DAtee>=@sourceDay AND f.DAtee<DATEADD(day,1,@sourceDay) " & _
                    "AND UPPER(LTRIM(RTRIM(ISNULL(f.Flight,N'')))) LIKE @prefix " & _
                    "ORDER BY f.RID DESC"
                Using cockpitCmd As New SqlCommand(cockpitSql, cn)
                    cockpitCmd.Parameters.Add("@sourceDay", SqlDbType.Date).Value = bestDate.Date
                    cockpitCmd.Parameters.Add("@prefix", SqlDbType.NVarChar, 20).Value = departure & "%"
                    Using adapter As New SqlDataAdapter(cockpitCmd)
                        adapter.Fill(cockpitRows)
                    End Using
                End Using
                For Each r As DataRow In cockpitRows.Rows
                    If Convert.ToDateTime(r("DAtee")).Date <> bestDate.Date Then Continue For
                    If Not flightRx.IsMatch(Convert.ToString(r("Flight"))) Then Continue For
                    Dim tm As Match = timeRx.Match(Convert.ToString(r("Flight")))
                    If tm.Success Then
                        If NormalizeClock(tm.Groups(1).Value) <> sourceTime Then Continue For
                    Else
                        ' Time missing: include only if the verified date has one known flight occurrence.
                        If Not uniqueTimeOnDate Then Continue For
                    End If
                    selected.Add(r)
                Next
                selected.Sort(Function(a, b) Convert.ToInt64(b("RID")).CompareTo(Convert.ToInt64(a("RID"))))
                Dim seen As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
                For Each r As DataRow In selected
                    Dim cid As String = Convert.ToString(r("CID")).Trim()
                    If cid = "" OrElse Not seen.Add(cid) Then Continue For
                    Dim status As String = Convert.ToString(r("GPSNote")).Trim()
                    If IsInactive(status) Then Continue For
                    Dim typ As String = Convert.ToString(r("CrewType")).Trim()
                    If Not typ.Equals("cockpit crew", StringComparison.OrdinalIgnoreCase) Then
                        ' Masked roster names are candidates only, never confirmed cockpit crew.
                        Dim en As String = Convert.ToString(r("CEnName")).Trim()
                        If Not expected.Contains(cid) AndAlso en.Contains("****") Then
                            unverified.Add(New With {.crewId = cid, .sourceDate = Convert.ToDateTime(r("DAtee")).ToString("dd/MM/yyyy", CultureInfo.InvariantCulture), .role = "Unverified cockpit candidate", .englishName = en, .arabicName = Convert.ToString(r("CArName")), .address = Convert.ToString(r("CAdd")), .mobile = If(canPhone, Convert.ToString(r("CMobile")), "")})
                        End If
                        Continue For
                    End If
                    cockpit.Add(New With {.crewId = cid, .sourceDate = Convert.ToDateTime(r("DAtee")).ToString("dd/MM/yyyy", CultureInfo.InvariantCulture), .role = "Cockpit crew", .englishName = Convert.ToString(r("CEnName")), .arabicName = Convert.ToString(r("CArName")), .address = Convert.ToString(r("CAdd")), .mobile = If(canPhone, Convert.ToString(r("CMobile")), "")})
                Next
                If cockpit.Count = 0 Then warnings.Add("No classified cockpit crew found for the verified flight occurrence. Unverified masked-name candidates are listed separately; check mobile.note.")
            End Using

            ctx.Response.Write(json.Serialize(New With {.ok = True, .matched = True, .arrival = arrival, .departure = departure, .sourceDate = sourceDate, .sourceFlight = sourceFlight, .departureTime = sourceTime, .crewOverlap = bestScore, .cockpit = cockpit, .unverified = unverified, .warning = If(warnings.Count > 0, warnings(0), "Cockpit listing is read-only; transport assignments remain separate.")}))
        Catch ex As Exception
            Fail(ctx, json, 500, "Cockpit lookup failed: " & ex.Message)
        End Try
    End Sub

    Private Function IsInactive(ByVal status As String) As Boolean
        Return Regex.IsMatch(If(status, "").Trim(), "^(Deleted|Switched)(\s|\-|$)", RegexOptions.IgnoreCase)
    End Function

    Private Function NormalizeClock(ByVal value As String) As String
        Dim parsed As DateTime
        If DateTime.TryParseExact(value, New String() {"H:mm", "HH:mm"}, CultureInfo.InvariantCulture, DateTimeStyles.None, parsed) Then
            Return parsed.ToString("HH:mm", CultureInfo.InvariantCulture)
        End If
        Return ""
    End Function

    Private Sub Fail(ByVal ctx As HttpContext, ByVal json As JavaScriptSerializer, ByVal code As Integer, ByVal message As String)
        ctx.Response.StatusCode = code
        ctx.Response.Write(json.Serialize(New With {.ok = False, .error = message}))
    End Sub

    Public ReadOnly Property IsReusable As Boolean Implements IHttpHandler.IsReusable
        Get
            Return False
        End Get
    End Property
End Class
