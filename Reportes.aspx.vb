Imports System
Imports System.Collections.Generic
Imports System.Configuration
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Globalization
Imports System.Text
Imports System.Threading
Imports System.Web
Imports System.Web.Security
Imports System.Web.UI
Imports System.Web.UI.WebControls

Partial Class Reportes
    Inherits System.Web.UI.Page

    Private Const CaseCondition As String = "(LTRIM(RTRIM(ISNULL(fr.GPSNote,N'')))=N'NO SHOW' OR LTRIM(RTRIM(ISNULL(fr.GPSNote,N'')))=N'CANCEL ON CALL')"
    Private Const ResolvedCrewNameSql As String = "CASE WHEN ISNULL(fr.CEnName,N'') COLLATE Latin1_General_BIN LIKE N'%[A-Za-z]%' THEN fr.CEnName ELSE ISNULL((SELECT TOP 1 frn.CEnName FROM FullRoster frn WHERE frn.CID=fr.CID AND ISNULL(frn.CEnName,N'') COLLATE Latin1_General_BIN LIKE N'%[A-Za-z]%' ORDER BY frn.DAtee DESC),fr.CEnName) END"

    Private ReadOnly Property CurrentConnectionString As String
        Get
            Dim configured As ConnectionStringSettings = ConfigurationManager.ConnectionStrings("constr")
            If configured Is Nothing OrElse String.IsNullOrWhiteSpace(configured.ConnectionString) Then
                Throw New ApplicationException("Connection string 'constr' is missing or empty.")
            End If
            Return configured.ConnectionString
        End Get
    End Property

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        Response.ContentEncoding = Encoding.UTF8
        Response.Charset = "utf-8"
        Dim permission As Integer
        Integer.TryParse(Convert.ToString(Session("PER")), permission)
        If String.IsNullOrWhiteSpace(Convert.ToString(Session("UserName"))) OrElse
           (permission <> 3 AndAlso permission <> 5) Then
            Response.Redirect("login.aspx", False)
            Context.ApplicationInstance.CompleteRequest()
            Return
        End If
        lblUserName.Text = Server.HtmlEncode(Convert.ToString(Session("UserName")))
        If Not IsPostBack Then
            InitializeDefaultDates()
            ClearResults()
        End If
    End Sub

    Private Sub InitializeDefaultDates()
        Dim currentSunday As DateTime = DateTime.Today.AddDays(-CInt(DateTime.Today.DayOfWeek))
        txtFromDate.Text = currentSunday.AddDays(-7).ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
        txtToDate.Text = currentSunday.AddDays(-1).ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
    End Sub

    Protected Sub btnGenerate_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnGenerate.Click
        Dim fromDate As DateTime, toDate As DateTime
        If Not TryGetPeriod(fromDate, toDate) Then Return
        Try
            BindReport(fromDate, toDate)
            SetStatus("Weekly report generated for " & FormatDate(fromDate) & " to " & FormatDate(toDate) & ".", False)
        Catch ex As Exception
            ClearResults()
            SetStatus("The report could not be generated. " & ex.Message, True)
        End Try
    End Sub

    ' Searches the selected weekly period by Crew ID, English name, or Arabic name.
    Protected Sub btnSearchCases_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnSearchCases.Click
        Dim fromDate As DateTime, toDate As DateTime
        If Not TryGetPeriod(fromDate, toDate) Then Return

        Dim searchText As String = txtCrewSearch.Text.Trim()

        If searchText = "" Then
            SetStatus("Enter a Crew ID or name to search.", True)
            Return
        End If

        Try
            BindReport(fromDate, toDate)
            SetStatus(
                "Search completed for """ & searchText & """ from " &
                FormatDate(fromDate) & " to " & FormatDate(toDate) & ".",
                False
            )
        Catch ex As Exception
            ClearResults()
            SetStatus("The search could not be completed. " & ex.Message, True)
        End Try
    End Sub

    ' Clears only the Crew ID/name filter and reloads the full selected weekly period.
    Protected Sub btnClearSearch_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnClearSearch.Click
        txtCrewSearch.Text = ""

        Dim fromDate As DateTime, toDate As DateTime
        If Not TryGetPeriod(fromDate, toDate) Then
            ClearResults()
            Return
        End If

        Try
            BindReport(fromDate, toDate)
            SetStatus(
                "Search cleared. Weekly report restored for " &
                FormatDate(fromDate) & " to " & FormatDate(toDate) & ".",
                False
            )
        Catch ex As Exception
            ClearResults()
            SetStatus("The report could not be reloaded. " & ex.Message, True)
        End Try
    End Sub

    Protected Sub btnClear_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnClear.Click
        InitializeDefaultDates()
        txtCrewSearch.Text = ""
        ClearResults()
        ClearStatus()
    End Sub

    Protected Sub btnLogout_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnLogout.Click
        Session.Clear()
        Session.Abandon()
        Response.Redirect("login.aspx", False)
        Context.ApplicationInstance.CompleteRequest()
    End Sub

    Private Function TryGetPeriod(ByRef fromDate As DateTime, ByRef toDate As DateTime) As Boolean
        If Not DateTime.TryParseExact(txtFromDate.Text.Trim(), "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, fromDate) Then
            SetStatus("Enter a valid From date in dd/MM/yyyy format.", True)
            Return False
        End If
        If Not DateTime.TryParseExact(txtToDate.Text.Trim(), "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, toDate) Then
            SetStatus("Enter a valid To date in dd/MM/yyyy format.", True)
            Return False
        End If
        If toDate < fromDate Then
            SetStatus("To date must be on or after From date.", True)
            Return False
        End If
        Return True
    End Function

    ' Loads weekly NO SHOW / CANCEL ON CALL cases with an optional crew ID/name filter.
    Private Function LoadWeeklyCases(
        ByVal fromDate As DateTime,
        ByVal toDate As DateTime,
        Optional ByVal crewSearch As String = ""
    ) As DataTable

        crewSearch = Convert.ToString(crewSearch).Trim()

        Dim weeklyFilter As String = ""

        If crewSearch <> "" Then
            weeklyFilter =
                " AND (" &
                "CONVERT(NVARCHAR(50),fr.CID) LIKE @CrewSearch " &
                "OR " & ResolvedCrewNameSql & " LIKE @CrewSearch " &
                "OR ISNULL(fr.CArName,N'') LIKE @CrewSearch" &
                ")"
        End If

        Dim sql As String =
            "WITH Weekly AS (" &
            " SELECT fr.DAtee AS CaseDate,fr.PickupTime,fr.Flight,fr.CID," &
            ResolvedCrewNameSql &
            " AS CEnName,fr.CArName,fr.CMobile,fr.CAdd,fr.GPSCallTime,fr.Bus,fr.Driver," &
            "LTRIM(RTRIM(fr.GPSNote)) AS GPSNote,fr.DMnote," &
            " COUNT(*) OVER(PARTITION BY fr.CID) AS WeeklyCaseCount FROM FullRoster fr" &
            " WHERE fr.DAtee>=@FromDate AND fr.DAtee<DATEADD(day,1,@ToDate) AND " &
            CaseCondition &
            weeklyFilter &
            "), History AS (" &
            " SELECT fr.CID,COUNT(*) AS PreviousCaseCount,MAX(fr.DAtee) AS LastPreviousDate FROM FullRoster fr" &
            " WHERE fr.DAtee>=@HistoryStart AND fr.DAtee<@FromDate AND " &
            CaseCondition &
            " GROUP BY fr.CID)" &
            " SELECT w.*,ISNULL(h.PreviousCaseCount,0) AS PreviousCaseCount,h.LastPreviousDate," &
            " CASE WHEN ISNULL(h.PreviousCaseCount,0)>0 OR w.WeeklyCaseCount>1 THEN 1 ELSE 0 END AS IsRepeated" &
            " FROM Weekly w LEFT JOIN History h ON h.CID=w.CID " &
            "ORDER BY w.CaseDate,w.PickupTime,w.Flight,w.CID"

        Dim table As New DataTable()

        Using connection As New SqlConnection(CurrentConnectionString)
            Using command As New SqlCommand(sql, connection)

                command.Parameters.Add("@FromDate", SqlDbType.DateTime).Value =
                    fromDate.Date

                command.Parameters.Add("@ToDate", SqlDbType.DateTime).Value =
                    toDate.Date

                command.Parameters.Add("@HistoryStart", SqlDbType.DateTime).Value =
                    fromDate.Date.AddMonths(-24)

                If crewSearch <> "" Then
                    command.Parameters.Add(
                        "@CrewSearch",
                        SqlDbType.NVarChar,
                        120
                    ).Value = "%" & crewSearch & "%"
                End If

                Using adapter As New SqlDataAdapter(command)
                    adapter.Fill(table)
                End Using

            End Using
        End Using

        Return table

    End Function

    Private Sub BindReport(ByVal fromDate As DateTime, ByVal toDate As DateTime)
        Dim weekly As DataTable =
            LoadWeeklyCases(fromDate, toDate, txtCrewSearch.Text.Trim())
        Dim firstTime As DataTable = weekly.Clone()
        Dim noShows As Integer = 0, cancellations As Integer = 0
        For Each row As DataRow In weekly.Rows
            Dim note As String = Convert.ToString(row("GPSNote"))
            If String.Equals(note, "NO SHOW", StringComparison.OrdinalIgnoreCase) Then noShows += 1
            If String.Equals(note, "CANCEL ON CALL", StringComparison.OrdinalIgnoreCase) Then cancellations += 1
            If Convert.ToInt32(row("IsRepeated"), CultureInfo.InvariantCulture) = 0 Then firstTime.ImportRow(row)
        Next
        Dim repeated As DataTable = BuildRepeatedSummary(weekly)
        gvFirstTimeCases.DataSource = firstTime
        gvFirstTimeCases.DataBind()
        gvRepeatedCases.DataSource = repeated
        gvRepeatedCases.DataBind()
        lblTotalCases.Text = weekly.Rows.Count.ToString(CultureInfo.InvariantCulture)
        lblNoShowCount.Text = noShows.ToString(CultureInfo.InvariantCulture)
        lblCancelCount.Text = cancellations.ToString(CultureInfo.InvariantCulture)
        lblFirstTimeCount.Text = firstTime.Rows.Count.ToString(CultureInfo.InvariantCulture)
        lblRepeatedCount.Text = repeated.Rows.Count.ToString(CultureInfo.InvariantCulture)
        btnOpenManagementEmail.Enabled = firstTime.Rows.Count > 0
        btnExportWeekly.Enabled = weekly.Rows.Count > 0
        pnlResults.Visible = True
    End Sub

    Private Function BuildRepeatedSummary(ByVal weekly As DataTable) As DataTable
        Dim result As New DataTable()
        result.Columns.Add("CID", GetType(String))
        result.Columns.Add("CEnName", GetType(String))
        result.Columns.Add("CArName", GetType(String))
        result.Columns.Add("WeeklyCaseCount", GetType(Integer))
        result.Columns.Add("PreviousCaseCount", GetType(Integer))
        result.Columns.Add("TotalCaseCount", GetType(Integer))
        result.Columns.Add("CurrentCases", GetType(String))
        result.Columns.Add("LastPreviousDate", GetType(DateTime))
        result.Columns.Add("HistoryUrl", GetType(String))
        Dim index As New Dictionary(Of String, DataRow)(StringComparer.OrdinalIgnoreCase)
        For Each source As DataRow In weekly.Rows
            If Convert.ToInt32(source("IsRepeated"), CultureInfo.InvariantCulture) = 0 Then Continue For
            Dim cid As String = Convert.ToString(source("CID")).Trim()
            Dim target As DataRow = Nothing
            If Not index.TryGetValue(cid, target) Then
                target = result.NewRow()
                target("CID") = cid
                target("CEnName") = Convert.ToString(source("CEnName"))
                target("CArName") = Convert.ToString(source("CArName"))
                Dim weekCount As Integer = Convert.ToInt32(source("WeeklyCaseCount"), CultureInfo.InvariantCulture)
                Dim oldCount As Integer = Convert.ToInt32(source("PreviousCaseCount"), CultureInfo.InvariantCulture)
                target("WeeklyCaseCount") = weekCount
                target("PreviousCaseCount") = oldCount
                target("TotalCaseCount") = weekCount + oldCount
                target("CurrentCases") = String.Empty
                If source("LastPreviousDate") IsNot DBNull.Value Then target("LastPreviousDate") = source("LastPreviousDate")
                Dim historyDate As DateTime
                If DateTime.TryParseExact(txtFromDate.Text.Trim(), "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, historyDate) Then
                    target("HistoryUrl") = BuildHistoryRelativeUrl(cid, historyDate)
                End If
                result.Rows.Add(target)
                index.Add(cid, target)
            End If
            Dim current As String = Convert.ToString(target("CurrentCases"))
            If current.Length > 0 Then current &= "; "
            target("CurrentCases") = current & FormatDate(source("CaseDate")) & " - " & Convert.ToString(source("GPSNote"))
        Next
        Return result
    End Function

    Protected Sub btnOpenManagementEmail_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnOpenManagementEmail.Click
        Dim fromDate As DateTime, toDate As DateTime
        If Not TryGetPeriod(fromDate, toDate) Then Return
        Try
            Dim weekly As DataTable = LoadWeeklyCases(fromDate, toDate)
            Dim rows As New List(Of DataRow)()
            For Each row As DataRow In weekly.Rows
                If Convert.ToInt32(row("IsRepeated"), CultureInfo.InvariantCulture) = 0 Then rows.Add(row)
            Next
            If rows.Count = 0 Then
                SetStatus("There are no crew members without previous cases in this period.", True)
                Return
            End If
            Dim subject As String = "Weekly No Show Report - No Previous Cases - " & FormatDate(fromDate) & " to " & FormatDate(toDate)
            Dim body As New StringBuilder()
            body.AppendLine("Dear Crew Management,").AppendLine()
            body.AppendLine("Kindly note the below crew transportation cases recorded during " & FormatDate(fromDate) & " to " & FormatDate(toDate) & ":").AppendLine()
            body.AppendLine("No. | Date | Crew ID | Name | Status | Flight | Pickup Time | GPS Call Time | Address")
            body.AppendLine(New String("-"c, 110))
            Dim number As Integer = 1
            For Each row As DataRow In rows
                body.AppendLine(number.ToString(CultureInfo.InvariantCulture) & " | " & FormatDate(row("CaseDate")) & " | " & Convert.ToString(row("CID")) & " | " & Convert.ToString(row("CEnName")) & " | " & Convert.ToString(row("GPSNote")) & " | " & Convert.ToString(row("Flight")) & " | " & FormatTime(row("PickupTime")) & " | " & FormatTime(row("GPSCallTime")) & " | " & Convert.ToString(row("CAdd")))
                number += 1
            Next
            body.AppendLine().AppendLine("Based on transportation records, the listed crew members have no previous NO SHOW or CANCEL ON CALL cases before this period.")
            body.AppendLine().AppendLine("Kindly take the necessary action.").AppendLine().AppendLine("Regards,").AppendLine("Transportation Section")
            Dim htmlBody As String = BuildManagementCaseHtml(rows, fromDate, toDate)
            DownloadOutlookDraft(subject, htmlBody, "Weekly_No_Show")
        Catch ex As ThreadAbortException
        Catch ex As Exception
            SetStatus("The management email could not be prepared. " & ex.Message, True)
        End Try
    End Sub

    Protected Sub gvRepeatedCases_RowCommand(ByVal sender As Object, ByVal e As GridViewCommandEventArgs) Handles gvRepeatedCases.RowCommand
        If Not String.Equals(e.CommandName, "OpenEmail", StringComparison.OrdinalIgnoreCase) Then Return
        Dim cid As String = Convert.ToString(e.CommandArgument).Trim()
        Dim fromDate As DateTime, toDate As DateTime
        If cid.Length = 0 OrElse Not TryGetPeriod(fromDate, toDate) Then Return
        Try
            Dim history As DataTable = LoadCrewHistory(cid, fromDate, toDate)
            If history.Rows.Count = 0 Then
                SetStatus("No case history was found for crew " & cid & ".", True)
                Return
            End If
            Dim name As String = Convert.ToString(history.Rows(0)("CEnName"))
            Dim currentRows As New List(Of DataRow)(), previousRows As New List(Of DataRow)()
            For Each row As DataRow In history.Rows
                Dim caseDate As DateTime = Convert.ToDateTime(row("CaseDate"), CultureInfo.InvariantCulture)
                If caseDate.Date >= fromDate.Date Then currentRows.Add(row) Else previousRows.Add(row)
            Next
            Dim subject As String = "No Show ID:" & cid & " " & name
            Dim body As New StringBuilder()
            body.AppendLine("Dear Manager,").AppendLine()
            body.AppendLine("Please note that the following crew member has a repeated transportation attendance case:").AppendLine()
            body.AppendLine("Crew ID: " & cid).AppendLine("Crew Name: " & name)
            body.AppendLine("Current period: " & FormatDate(fromDate) & " to " & FormatDate(toDate))
            body.AppendLine("Cases this period: " & currentRows.Count.ToString(CultureInfo.InvariantCulture))
            body.AppendLine("Previous cases: " & previousRows.Count.ToString(CultureInfo.InvariantCulture))
            AppendCaseSection(body, "Current period cases", currentRows)
            AppendCaseSection(body, "Previous cases", previousRows)
            body.AppendLine().AppendLine("Kindly take the necessary action.").AppendLine().AppendLine("Regards,").AppendLine("Transportation Section")
            Dim htmlBody As String = BuildRepeatedCaseHtml(currentRows, previousRows, fromDate)
            DownloadOutlookDraft(subject, htmlBody, cid)
        Catch ex As ThreadAbortException
        Catch ex As Exception
            SetStatus("The crew email could not be prepared. " & ex.Message, True)
        End Try
    End Sub

    Private Function LoadCrewHistory(ByVal cid As String, ByVal fromDate As DateTime, ByVal toDate As DateTime) As DataTable
        Dim sql As String = "SELECT fr.DAtee AS CaseDate,fr.PickupTime,fr.Flight,fr.CID," & ResolvedCrewNameSql & " AS CEnName,fr.CArName,fr.CAdd,fr.GPSCallTime,LTRIM(RTRIM(fr.GPSNote)) AS GPSNote,fr.DMnote FROM FullRoster fr WHERE fr.CID=@CID AND fr.DAtee>=@EmailHistoryStart AND fr.DAtee<DATEADD(day,1,@ToDate) AND " & CaseCondition & " ORDER BY fr.DAtee DESC,fr.PickupTime DESC"
        Dim table As New DataTable()
        Using connection As New SqlConnection(CurrentConnectionString)
            Using command As New SqlCommand(sql, connection)
                command.Parameters.Add("@CID", SqlDbType.NVarChar, 50).Value = cid
                command.Parameters.Add("@EmailHistoryStart", SqlDbType.DateTime).Value = New DateTime(fromDate.Year, 1, 1)
                command.Parameters.Add("@ToDate", SqlDbType.DateTime).Value = toDate.Date
                Using adapter As New SqlDataAdapter(command)
                    adapter.Fill(table)
                End Using
            End Using
        End Using
        Return table
    End Function

    Private Sub AppendCaseSection(ByVal body As StringBuilder, ByVal title As String, ByVal rows As List(Of DataRow))
        body.AppendLine().AppendLine(title & ":")
        If rows.Count = 0 Then
            body.AppendLine("None")
            Return
        End If
        body.AppendLine("Date | Status | Flight | Pickup Time | GPS Call Time | Address | DM Note")
        body.AppendLine(New String("-"c, 100))
        For Each row As DataRow In rows
            body.AppendLine(FormatDate(row("CaseDate")) & " | " & Convert.ToString(row("GPSNote")) & " | " & Convert.ToString(row("Flight")) & " | " & FormatTime(row("PickupTime")) & " | " & FormatTime(row("GPSCallTime")) & " | " & Convert.ToString(row("CAdd")) & " | " & Convert.ToString(row("DMnote")))
        Next
    End Sub

    Private Function BuildRepeatedCaseHtml(ByVal currentRows As List(Of DataRow), ByVal previousRows As List(Of DataRow), ByVal fromDate As DateTime) As String
        Dim html As New StringBuilder()
        html.Append("<html><body><div style='font-family:Calibri,Arial,sans-serif;font-size:11pt;color:#000'>")
        html.Append("<p>Dear Manager,</p><p>Kindly find below:</p>")
        html.Append(BuildCaseHtmlTable(currentRows, fromDate, True))
        html.Append("<p style='margin-top:20px'>Previous cases:</p>")
        If previousRows.Count > 0 Then
            html.Append(BuildCaseHtmlTable(previousRows, fromDate, True))
        Else
            html.Append("<p>None</p>")
        End If
        html.Append("<p style='margin-top:28px'>Best Regards</p><p><strong>Transportation Section</strong></p></div></body></html>")
        Return html.ToString()
    End Function

    Private Function BuildManagementCaseHtml(ByVal rows As List(Of DataRow), ByVal fromDate As DateTime, ByVal toDate As DateTime) As String
        Dim html As New StringBuilder()
        html.Append("<html><body><div style='font-family:Calibri,Arial,sans-serif;font-size:11pt;color:#000'>")
        html.Append("<p>Dear Crew Management,</p><p>Kindly find below the crew transportation cases recorded during ")
        html.Append(HttpUtility.HtmlEncode(FormatDate(fromDate))).Append(" to ").Append(HttpUtility.HtmlEncode(FormatDate(toDate))).Append(":</p>")
        html.Append(BuildCaseHtmlTable(rows, fromDate, True))
        html.Append("<p style='margin-top:20px'>Based on transportation records, the listed crew members have no previous NO SHOW or CANCEL ON CALL cases before this period.</p>")
        html.Append("<p>Kindly take the necessary action.</p><p style='margin-top:28px'>Best Regards</p><p><strong>Transportation Section</strong></p></div></body></html>")
        Return html.ToString()
    End Function

    Private Function BuildCaseHtmlTable(ByVal rows As List(Of DataRow), ByVal fromDate As DateTime, ByVal includeHistoryLinks As Boolean) As String
        Dim html As New StringBuilder()
        html.Append("<table cellpadding='4' cellspacing='0' style='border-collapse:collapse;font-family:Calibri,Arial,sans-serif;font-size:10.5pt'>")
        html.Append("<tr style='background:#e64a0c;color:#fff;font-weight:bold;text-align:center'>")
        Dim headings() As String = {"Date", "Pickup Time", "Flight", "CID", "CEnName", "CArName", "Add", "Call Time", "Note"}
        If includeHistoryLinks Then html.Append("<th style='border:1px solid #000;padding:4px 9px'>History Link</th>")
        For Each heading As String In headings
            html.Append("<th style='border:1px solid #000;padding:4px 9px'>").Append(HttpUtility.HtmlEncode(heading)).Append("</th>")
        Next
        html.Append("</tr>")
        For Each row As DataRow In rows
            html.Append("<tr style='color:#1a0dab'>")
            If includeHistoryLinks Then
                Dim historyUrl As String = BuildAbsoluteHistoryUrl(Convert.ToString(row("CID")).Trim(), fromDate)
                html.Append("<td style='border:1px solid #000;padding:3px 8px;white-space:nowrap'><a href='").Append(HttpUtility.HtmlAttributeEncode(historyUrl)).Append("' style='color:#0563c1;font-weight:bold'>View history</a></td>")
            End If
            AppendHtmlCell(html, FormatDate(row("CaseDate")))
            AppendHtmlCell(html, FormatTime(row("PickupTime")))
            AppendHtmlCell(html, Convert.ToString(row("Flight")))
            AppendHtmlCell(html, Convert.ToString(row("CID")))
            AppendHtmlCell(html, Convert.ToString(row("CEnName")))
            AppendHtmlCell(html, Convert.ToString(row("CArName")))
            AppendHtmlCell(html, Convert.ToString(row("CAdd")))
            AppendHtmlCell(html, FormatTime(row("GPSCallTime")))
            AppendHtmlCell(html, Convert.ToString(row("GPSNote")))
            html.Append("</tr>")
        Next
        html.Append("</table>")
        Return html.ToString()
    End Function

    Private Sub AppendHtmlCell(ByVal html As StringBuilder, ByVal value As String)
        html.Append("<td style='border:1px solid #000;padding:3px 8px;white-space:nowrap'>").Append(HttpUtility.HtmlEncode(value)).Append("</td>")
    End Sub

    Private Function BuildHistoryRelativeUrl(ByVal cid As String, ByVal fromDate As DateTime) As String
        Dim tokenData As String = fromDate.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
        Dim ticket As New FormsAuthenticationTicket(1, cid, DateTime.Now, DateTime.Now.AddDays(30), False, tokenData)
        Return "CrewCaseHistory.aspx?t=" & HttpUtility.UrlEncode(FormsAuthentication.Encrypt(ticket))
    End Function

    Private Function BuildAbsoluteHistoryUrl(ByVal cid As String, ByVal fromDate As DateTime) As String
        Return Request.Url.GetLeftPart(UriPartial.Authority) & ResolveUrl("~/" & BuildHistoryRelativeUrl(cid, fromDate))
    End Function

    Private Sub DownloadOutlookDraft(ByVal subject As String, ByVal htmlBody As String, ByVal cid As String)
        Dim encodedSubject As String = Convert.ToBase64String(Encoding.UTF8.GetBytes(subject))
        Dim encodedBody As String = Convert.ToBase64String(Encoding.UTF8.GetBytes(htmlBody))
        Dim eml As New StringBuilder()
        eml.Append("To:").Append(vbCrLf)
        eml.Append("Cc:").Append(vbCrLf)
        eml.Append("Subject: =?utf-8?B?").Append(encodedSubject).Append("?=").Append(vbCrLf)
        eml.Append("MIME-Version: 1.0").Append(vbCrLf)
        eml.Append("X-Unsent: 1").Append(vbCrLf)
        eml.Append("Content-Type: text/html; charset=utf-8").Append(vbCrLf)
        eml.Append("Content-Transfer-Encoding: base64").Append(vbCrLf).Append(vbCrLf)
        For position As Integer = 0 To encodedBody.Length - 1 Step 76
            eml.Append(encodedBody.Substring(position, Math.Min(76, encodedBody.Length - position))).Append(vbCrLf)
        Next
        Response.Clear()
        Response.Buffer = True
        Response.ContentType = "message/rfc822"
        Response.AddHeader("Content-Disposition", "attachment; filename=No_Show_" & cid.Replace(Chr(34), String.Empty) & ".eml")
        Response.BinaryWrite(Encoding.ASCII.GetBytes(eml.ToString()))
        Response.Flush()
        Response.End()
    End Sub

    Protected Sub btnExportWeekly_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnExportWeekly.Click
        Dim fromDate As DateTime, toDate As DateTime
        If Not TryGetPeriod(fromDate, toDate) Then Return
        Try
            Dim table As DataTable = LoadWeeklyCases(fromDate, toDate)
            If table.Rows.Count = 0 Then
                SetStatus("There are no cases to export for this period.", True)
                Return
            End If
            ExportTable(table, fromDate, toDate)
        Catch ex As ThreadAbortException
        Catch ex As Exception
            SetStatus("The weekly list could not be exported. " & ex.Message, True)
        End Try
    End Sub

    Private Sub ExportTable(ByVal table As DataTable, ByVal fromDate As DateTime, ByVal toDate As DateTime)
        Dim columns() As String = {"CaseDate", "PickupTime", "Flight", "CID", "CEnName", "CArName", "CMobile", "CAdd", "GPSCallTime", "Bus", "Driver", "GPSNote", "DMnote", "PreviousCaseCount"}
        Dim headings() As String = {"Date", "Pickup Time", "Flight", "Crew ID", "English Name", "Arabic Name", "Mobile", "Address", "GPS Call Time", "Bus", "Driver", "Status", "DM Note", "Previous Cases"}
        Dim html As New StringBuilder("<html><head><meta charset='utf-8' /></head><body><table border='1'><tr>")
        For Each heading As String In headings
            html.Append("<th style='background:#172033;color:#fff'>").Append(HttpUtility.HtmlEncode(heading)).Append("</th>")
        Next
        html.Append("</tr>")
        For Each row As DataRow In table.Rows
            html.Append("<tr>")
            For Each column As String In columns
                Dim value As String
                If column = "CaseDate" Then
                    value = FormatDate(row(column))
                ElseIf column = "PickupTime" OrElse column = "GPSCallTime" Then
                    value = FormatTime(row(column))
                Else
                    value = Convert.ToString(row(column), CultureInfo.InvariantCulture)
                End If
                html.Append("<td>").Append(HttpUtility.HtmlEncode(value)).Append("</td>")
            Next
            html.Append("</tr>")
        Next
        html.Append("</table></body></html>")
        Response.Clear()
        Response.Buffer = True
        Response.ContentEncoding = Encoding.UTF8
        Response.BinaryWrite(Encoding.UTF8.GetPreamble())
        Response.AddHeader("content-disposition", "attachment;filename=Weekly_No_Show_" & fromDate.ToString("yyyyMMdd") & "_" & toDate.ToString("yyyyMMdd") & ".xls")
        Response.ContentType = "application/vnd.ms-excel"
        Response.Write(html.ToString())
        Response.Flush()
        Context.ApplicationInstance.CompleteRequest()
    End Sub

    Private Function FormatDate(ByVal value As Object) As String
        If value Is Nothing OrElse value Is DBNull.Value Then Return String.Empty
        If TypeOf value Is DateTime Then Return DirectCast(value, DateTime).ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
        Dim parsed As DateTime
        If DateTime.TryParse(Convert.ToString(value, CultureInfo.InvariantCulture), CultureInfo.InvariantCulture, DateTimeStyles.None, parsed) Then Return parsed.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
        Return Convert.ToString(value, CultureInfo.InvariantCulture)
    End Function

    Private Function FormatTime(ByVal value As Object) As String
        If value Is Nothing OrElse value Is DBNull.Value Then Return String.Empty
        If TypeOf value Is TimeSpan Then Return DirectCast(value, TimeSpan).ToString("hh\:mm")
        If TypeOf value Is DateTime Then Return DirectCast(value, DateTime).ToString("HH:mm", CultureInfo.InvariantCulture)
        Dim parsed As DateTime
        If DateTime.TryParse(Convert.ToString(value, CultureInfo.InvariantCulture), CultureInfo.InvariantCulture, DateTimeStyles.None, parsed) Then Return parsed.ToString("HH:mm", CultureInfo.InvariantCulture)
        Return Convert.ToString(value, CultureInfo.InvariantCulture)
    End Function

    Private Sub ClearResults()
        pnlResults.Visible = False
        gvFirstTimeCases.DataSource = Nothing
        gvFirstTimeCases.DataBind()
        gvRepeatedCases.DataSource = Nothing
        gvRepeatedCases.DataBind()
    End Sub

    Private Sub SetStatus(ByVal message As String, ByVal isError As Boolean)
        lblStatus.Text = Server.HtmlEncode(message)
        lblStatus.CssClass = If(isError, "status status-error", "status status-ok")
        lblStatus.Visible = True
    End Sub

    Private Sub ClearStatus()
        lblStatus.Text = String.Empty
        lblStatus.Visible = False
    End Sub
End Class
