Imports System
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Configuration
Imports System.Globalization
Imports System.Collections.Generic
Imports System.Linq
Imports System.Web

Partial Class CityTerminalRegistration
    Inherits System.Web.UI.Page

    Private Function HasCityTerminalAccess() As Boolean
        Dim permissionValue As Integer = 0
        Dim userID As Integer = 0
        If Session("per") Is Nothing OrElse Not Integer.TryParse(Convert.ToString(Session("per")), permissionValue) Then Return False
        If permissionValue = 3 Then Return True
        If Session("UserID") Is Nothing OrElse Not Integer.TryParse(Convert.ToString(Session("UserID")), userID) OrElse userID <= 0 Then Return False
        Try
            Using con As New SqlConnection(ConfigurationManager.ConnectionStrings("constr").ConnectionString)
                con.Open()
                Using cmd As New SqlCommand("SELECT TOP 1 ISNULL(CityTerminalRegistrationAccess,0) FROM dbo.userr WHERE ID=@ID AND per=@Per", con)
                    cmd.Parameters.Add("@ID", SqlDbType.Int).Value = userID
                    cmd.Parameters.Add("@Per", SqlDbType.Int).Value = permissionValue
                    Dim result As Object = cmd.ExecuteScalar()
                    Return result IsNot Nothing AndAlso result IsNot DBNull.Value AndAlso Convert.ToBoolean(result)
                End Using
            End Using
        Catch
            Return False
        End Try
    End Function

    Private Sub RequireCityTerminalAccess()
        If Not HasCityTerminalAccess() Then
            Throw New UnauthorizedAccessException("City Terminal registration access is not granted.")
        End If
    End Sub

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        If Not HasCityTerminalAccess() Then
            Response.StatusCode = 403
            Response.TrySkipIisCustomErrors = True
            Response.Write("City Terminal registration access denied.")
            Context.ApplicationInstance.CompleteRequest()
            Return
        End If
        If String.Equals(Convert.ToString(Request.QueryString("notification")), "count", StringComparison.OrdinalIgnoreCase) Then
            SendNotificationCount()
            Return
        End If
        If Not IsPostBack Then
            Dim initialDate As DateTime = Date.Today
            Dim requestedDate As DateTime
            If DateTime.TryParseExact(Convert.ToString(Request.QueryString("date")), "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, requestedDate) Then initialDate = requestedDate
            txtDate.Text = initialDate.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
            BindRegistrations()
        End If
    End Sub

    Protected Sub btnRefresh_Click(ByVal sender As Object, ByVal e As EventArgs)
        RequireCityTerminalAccess()
        BindRegistrations()
    End Sub

    Private Function SelectedDate() As Date
        Dim d As DateTime
        If Not DateTime.TryParseExact(txtDate.Text.Trim(), "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, d) Then
            Throw New ApplicationException("Invalid date. Please enter dd/MM/yyyy.")
        End If
        Return d.Date
    End Function

    Private _importDiagnostic As String = ""

    Private Function GetRegistrations() As DataTable
        Dim result As New DataTable()
        result.Columns.Add("ResponseId", GetType(String))
        result.Columns.Add("RegisteredAt", GetType(DateTime))
        result.Columns.Add("CrewID", GetType(String))
        result.Columns.Add("CrewName", GetType(String))
        result.Columns.Add("Address", GetType(String))
        result.Columns.Add("OrderNumber", GetType(String))
        result.Columns.Add("Status", GetType(String))
        result.Columns.Add("Source", GetType(String))
        result.Columns.Add("ValidCrew", GetType(Boolean))
        Dim wantedDate = SelectedDate()
        Dim raw As New List(Of Dictionary(Of String, String))()
        Dim registered As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        Dim validDates As Integer = 0
        Dim matchingDates As Integer = 0
        Dim missingIds As Integer = 0
        Dim invalidDates As Integer = 0
        Dim firstDate As String = ""
        Dim headersSeen As String = If(raw.Count > 0, String.Join(", ", raw(0).Keys.ToArray()), "No data rows")
        Dim firstRowDebug As String = "none"
        If raw.Count > 0 Then
            Dim first As Dictionary(Of String, String) = raw(0)
            Dim a As String = Cell(first, "ResponseID", "$A")
            Dim b As String = Cell(first, "CompletionTime", "$B")
            Dim c As String = Cell(first, "EmployeeID", "$C")
            firstRowDebug = String.Format(CultureInfo.InvariantCulture, "A present={0}, B present={1}, C present={2}; B sample={3}",
                                          Not String.IsNullOrWhiteSpace(a), Not String.IsNullOrWhiteSpace(b),
                                          Not String.IsNullOrWhiteSpace(c), SafeDateSample(b))
        End If
        Using con As New SqlConnection(ConfigurationManager.ConnectionStrings("constr").ConnectionString)
            con.Open()
            For Each cells As Dictionary(Of String, String) In raw
                Dim responseId = Cell(cells, "ResponseID", "$A")
                If responseId = "" Then responseId = Cell(cells, "Id", "$A")
                Dim id = Cell(cells, "EmployeeID", "$C").Trim()
                If id = "" Then id = Cell(cells, "RJ Employee ID", "$C").Trim()
                Dim ts = Cell(cells, "CompletionTime", "$B")
                If ts = "" Then ts = Cell(cells, "Completion time", "$B")
                Dim completed As DateTime
                If String.IsNullOrEmpty(id) Then
                    missingIds += 1
                    Continue For
                End If
                If Not ParseExcelDate(ts, completed) Then
                    invalidDates += 1
                    Continue For
                End If
                validDates += 1
                If firstDate = "" Then firstDate = completed.ToString("dd/MM/yyyy HH:mm", CultureInfo.InvariantCulture)
                If completed.Date <> wantedDate Then Continue For
                matchingDates += 1
                If Not registered.Add(responseId) Then Continue For
                If Not String.IsNullOrWhiteSpace(txtSearch.Text) AndAlso Not id.Contains(txtSearch.Text.Trim()) Then
                    ' Search by name after lookup below.
                End If
                Dim crewName = ""
                Dim address = ""
                Dim n As Integer
                If Integer.TryParse(id, n) Then
                    Using cmd As New SqlCommand("SELECT TOP 1 Name, HomeAddress FROM dbo.mobile WHERE ID=@ID", con)
                        cmd.Parameters.Add("@ID", SqlDbType.Int).Value = n
                        Using rdr = cmd.ExecuteReader()
                            If rdr.Read() Then
                                crewName = Convert.ToString(rdr("Name")).Trim()
                                address = Convert.ToString(rdr("HomeAddress")).Trim()
                            End If
                        End Using
                    End Using
                End If
                Dim searchText = txtSearch.Text.Trim()
                If searchText <> "" AndAlso id.IndexOf(searchText, StringComparison.OrdinalIgnoreCase) < 0 AndAlso crewName.IndexOf(searchText, StringComparison.OrdinalIgnoreCase) < 0 Then Continue For
                Dim valid = crewName <> "" AndAlso address <> "" AndAlso responseId <> ""
                Dim row = result.NewRow()
                row("ResponseId") = responseId
                row("RegisteredAt") = completed
                row("CrewID") = id
                row("CrewName") = crewName
                row("Address") = address
                row("OrderNumber") = ""
                row("Status") = If(valid, "Pending", If(responseId = "", "Missing Response ID", "Not found / missing address"))
                row("Source") = "Forms"
                row("ValidCrew") = valid
                result.Rows.Add(row)
            Next
            AddManualRegistrations(result, con, wantedDate)
            ApplyExistingOrderAssignments(result, con)
        End Using
        _importDiagnostic = String.Format(CultureInfo.InvariantCulture, "Excel rows: {0}; dates parsed: {1}; matching date: {2}; missing ID: {3}; unrecognized dates: {4}; first parsed date: {5}; columns: {6}; first data row: {7}", raw.Count, validDates, matchingDates, missingIds, invalidDates, If(firstDate = "", "none", firstDate), headersSeen, firstRowDebug)
        result.DefaultView.Sort = "RegisteredAt DESC"
        Return result.DefaultView.ToTable()
    End Function


    ' The Excel workbook is read-only; movement-order IDs are stored in SQL.
    Private Sub ApplyExistingOrderAssignments(ByVal rows As DataTable, ByVal con As SqlConnection)
        Using cmd As New SqlCommand("SELECT TOP 1 a.OrderID FROM dbo.CityTerminalOrderAssignments a " & _
                                    "WHERE a.ResponseID=@ResponseID AND a.CrewID=@CrewID " & _
                                    "AND EXISTS (SELECT 1 FROM dbo.ORDERARRIVAL ar " & _
                                    "WHERE ar.orderID=a.OrderID AND LTRIM(RTRIM(CONVERT(NVARCHAR(50),ar.ID)))=a.CrewID)", con)
            cmd.Parameters.Add("@ResponseID", SqlDbType.NVarChar, 100)
            cmd.Parameters.Add("@CrewID", SqlDbType.NVarChar, 50)
            For Each row As DataRow In rows.Rows
                cmd.Parameters("@ResponseID").Value = Convert.ToString(row("ResponseId")).Trim()
                cmd.Parameters("@CrewID").Value = Convert.ToString(row("CrewID")).Trim()
                Dim existing As Object = cmd.ExecuteScalar()
                If existing IsNot Nothing AndAlso existing IsNot DBNull.Value Then
                    Dim number As String = Convert.ToString(existing, CultureInfo.InvariantCulture)
                    row("OrderNumber") = number
                    row("Status") = "Assigned"
                    row("ValidCrew") = False
                End If
            Next
        End Using
    End Sub


    ' Manual additions are stored separately from Microsoft Forms/Excel.
    Private Sub AddManualRegistrations(ByVal rows As DataTable, ByVal con As SqlConnection, ByVal day As DateTime)
        Using cmd As New SqlCommand("SELECT m.ManualRegistrationID, m.CrewID, m.CreatedAt, c.Name, c.HomeAddress " &
                                    "FROM dbo.CityTerminalManualRegistrations m " &
                                    "LEFT JOIN dbo.mobile c ON CONVERT(NVARCHAR(50),c.ID)=m.CrewID " &
                                    "WHERE m.WorkDate=@Day ORDER BY m.CreatedAt", con)
            cmd.Parameters.Add("@Day", SqlDbType.Date).Value = day.Date
            Using rdr As SqlDataReader = cmd.ExecuteReader()
                While rdr.Read()
                    Dim crewID As String = Convert.ToString(rdr("CrewID")).Trim()
                    Dim crewName As String = If(rdr("Name") Is DBNull.Value, "", Convert.ToString(rdr("Name")).Trim())
                    Dim address As String = If(rdr("HomeAddress") Is DBNull.Value, "", Convert.ToString(rdr("HomeAddress")).Trim())
                    Dim row As DataRow = rows.NewRow()
                    row("ResponseId") = "MAN-" & Convert.ToString(rdr("ManualRegistrationID"), CultureInfo.InvariantCulture)
                    row("RegisteredAt") = Convert.ToDateTime(rdr("CreatedAt"))
                    row("CrewID") = crewID
                    row("CrewName") = crewName
                    row("Address") = address
                    row("Source") = "Manual"
                    row("OrderNumber") = ""
                    row("ValidCrew") = (crewName <> "" AndAlso address <> "")
                    row("Status") = If(Convert.ToBoolean(row("ValidCrew")), "Pending", "Crew not found / missing address")
                    Dim searchText As String = If(txtSearch.Text, "").Trim()
                    If searchText = "" OrElse crewID.IndexOf(searchText, StringComparison.OrdinalIgnoreCase) >= 0 OrElse crewName.IndexOf(searchText, StringComparison.OrdinalIgnoreCase) >= 0 Then rows.Rows.Add(row)
                End While
            End Using
        End Using
    End Sub

    Protected Sub btnAddCrew_Click(ByVal sender As Object, ByVal e As EventArgs)
        RequireCityTerminalAccess()
        Try
            Dim day As DateTime = SelectedDate()
            Dim crewID As Integer = 0
            If Not Integer.TryParse(txtManualCrewID.Text.Trim(), crewID) OrElse crewID <= 0 Then Throw New ApplicationException("Enter a valid numeric employee ID.")
            Dim currentUser As Integer = 0
            If Not Integer.TryParse(Convert.ToString(Session("UserID")), currentUser) OrElse currentUser <= 0 Then Throw New UnauthorizedAccessException("Please sign in again.")
            Using con As New SqlConnection(ConfigurationManager.ConnectionStrings("constr").ConnectionString)
                con.Open()
                Using tran As SqlTransaction = con.BeginTransaction(IsolationLevel.Serializable)
                    Try
                        Using lookup As New SqlCommand("SELECT TOP 1 Name, HomeAddress FROM dbo.mobile WHERE ID=@ID", con, tran)
                            lookup.Parameters.Add("@ID", SqlDbType.Int).Value = crewID
                            Using rdr As SqlDataReader = lookup.ExecuteReader()
                                If Not rdr.Read() Then Throw New ApplicationException("Employee ID was not found in the crew database.")
                                If rdr("Name") Is DBNull.Value OrElse rdr("HomeAddress") Is DBNull.Value OrElse Convert.ToString(rdr("Name")).Trim() = "" OrElse Convert.ToString(rdr("HomeAddress")).Trim() = "" Then
                                    Throw New ApplicationException("Crew name or home address is missing. Update the crew database first.")
                                End If
                            End Using
                        End Using
                        Using cmd As New SqlCommand("IF EXISTS (SELECT 1 FROM dbo.CityTerminalManualRegistrations WITH (UPDLOCK,HOLDLOCK) WHERE WorkDate=@Day AND CrewID=@Crew) " &
                                                    "RAISERROR('This employee has already been manually registered for the selected date.',16,1); " &
                                                    "ELSE INSERT INTO dbo.CityTerminalManualRegistrations(WorkDate,CrewID,CreatedByUserID) VALUES(@Day,@Crew,@User)", con, tran)
                            cmd.Parameters.Add("@Day", SqlDbType.Date).Value = day.Date
                            cmd.Parameters.Add("@Crew", SqlDbType.NVarChar, 50).Value = crewID.ToString(CultureInfo.InvariantCulture)
                            cmd.Parameters.Add("@User", SqlDbType.Int).Value = currentUser
                            cmd.ExecuteNonQuery()
                        End Using
                        tran.Commit()
                    Catch
                        tran.Rollback()
                        Throw
                    End Try
                End Using
            End Using
            txtManualCrewID.Text = ""
            BindRegistrations()
            lblMessage.Text = "Crew successfully added to the selected date."
        Catch ex As Exception
            lblMessage.Text = Server.HtmlEncode(ex.Message)
        End Try
    End Sub

    ' Count registrations still unassigned to a movement order for one selected date only.
    ' This uses the same ResponseID + CrewID assignment key as the displayed list.
    Private Function GetNotificationCount(ByVal forDate As DateTime) As Integer
        Dim assigned As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        Dim pending As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        Using con As New SqlConnection(ConfigurationManager.ConnectionStrings("constr").ConnectionString)
            con.Open()
            Using cmd As New SqlCommand("SELECT a.ResponseID, a.CrewID FROM dbo.CityTerminalOrderAssignments a " & _
                                                "WHERE EXISTS (SELECT 1 FROM dbo.ORDERARRIVAL ar WHERE ar.orderID=a.OrderID " & _
                                                "AND LTRIM(RTRIM(CONVERT(NVARCHAR(50),ar.ID)))=a.CrewID)", con)
                Using rd As SqlDataReader = cmd.ExecuteReader()
                    While rd.Read()
                        Dim responseID As String = Convert.ToString(rd("ResponseID")).Trim()
                        Dim crewID As String = Convert.ToString(rd("CrewID")).Trim()
                        assigned.Add(responseID & vbTab & crewID)
                    End While
                End Using
            End Using

            ' Count manual entries for the requested date, excluding assigned rows.
            Using cmd As New SqlCommand("SELECT ManualRegistrationID, CrewID FROM dbo.CityTerminalManualRegistrations WHERE WorkDate=@Day", con)
                cmd.Parameters.Add("@Day", SqlDbType.Date).Value = forDate.Date
                Using rd As SqlDataReader = cmd.ExecuteReader()
                    While rd.Read()
                        Dim responseID As String = "MAN-" & Convert.ToString(rd("ManualRegistrationID"), CultureInfo.InvariantCulture)
                        Dim crewID As String = Convert.ToString(rd("CrewID")).Trim()
                        Dim key As String = responseID & vbTab & crewID
                        If crewID <> "" AndAlso Not assigned.Contains(key) Then pending.Add(key)
                    End While
                End Using
            End Using
        End Using

        Return pending.Count
    End Function

    Private Sub SendNotificationCount()
        Response.Clear()
        Response.ContentType = "application/json; charset=utf-8"
        Response.Cache.SetCacheability(HttpCacheability.NoCache)
        Dim requestedDate As DateTime = Date.Today
        Dim dateText As String = Convert.ToString(Request.QueryString("date")).Trim()
        If dateText <> "" AndAlso Not DateTime.TryParseExact(dateText, "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, requestedDate) Then
            Response.StatusCode = 400
            Response.Write("{""error"":""Invalid date. Use dd/MM/yyyy.""}")
        Else
            Try
                Response.Write("{""count"":" & GetNotificationCount(requestedDate).ToString(CultureInfo.InvariantCulture) & "}")
            Catch
                Response.StatusCode = 503
                Response.Write("{""error"":""Count unavailable""}")
            End Try
        End If
        Response.Flush()
        Response.SuppressContent = True
        Context.ApplicationInstance.CompleteRequest()
    End Sub

    ' Only registrations without a current order assignment are displayed in the selection grid.
    ' The separate, collapsed history is grouped by the order number.
    Private _assignedHistoryRows As DataTable

    Private Sub BindRegistrations()
        Try
            Dim allRows As DataTable = GetRegistrations()
            Dim pendingRows As DataTable = allRows.Clone()
            Dim assignedRows As DataTable = allRows.Clone()
            For Each sourceRow As DataRow In allRows.Rows
                If Convert.ToString(sourceRow("OrderNumber")).Trim() = "" Then
                    pendingRows.ImportRow(sourceRow)
                Else
                    assignedRows.ImportRow(sourceRow)
                End If
            Next

            ' Session rows and GridView rows MUST be in the same order: used for selection.
            Session("CityTerminalRows") = pendingRows
            gvCrew.DataSource = pendingRows
            gvCrew.DataBind()

            _assignedHistoryRows = assignedRows
            Dim orderCounts As New Dictionary(Of Integer, Integer)()
            For Each assigned As DataRow In assignedRows.Rows
                Dim number As Integer
                If Integer.TryParse(Convert.ToString(assigned("OrderNumber")), number) AndAlso number > 0 Then
                    If Not orderCounts.ContainsKey(number) Then orderCounts.Add(number, 0)
                    orderCounts(number) += 1
                End If
            Next
            Dim orders As New DataTable()
            orders.Columns.Add("OrderNumber", GetType(String))
            orders.Columns.Add("CrewCount", GetType(Integer))
            orders.Columns.Add("EditUrl", GetType(String))
            Dim numbers As New List(Of Integer)(orderCounts.Keys)
            numbers.Sort()
            numbers.Reverse()
            For Each number As Integer In numbers
                ' The existing AmendMovementOrder page loads the order directly with these keys.
                orders.Rows.Add(number.ToString(CultureInfo.InvariantCulture), orderCounts(number),
                    ResolveUrl("AmendMovementOrder.aspx") & "?src=UnclosedOrders&orderID=" & number.ToString(CultureInfo.InvariantCulture))
            Next
            rptOrderHistory.DataSource = orders
            rptOrderHistory.DataBind()
            lblAssignedCount.Text = assignedRows.Rows.Count.ToString(CultureInfo.InvariantCulture)
            lblNoAssigned.Visible = (assignedRows.Rows.Count = 0)

            lblInfo.Text = String.Format("{0} pending | {1} assigned",
                                         pendingRows.Rows.Count, assignedRows.Rows.Count)
            lblMessage.Text = If(allRows.Rows.Count = 0, Server.HtmlEncode(_importDiagnostic), "")
            ClientScript.RegisterStartupScript(Me.GetType(), "ctCountRefresh", "notifyTmsTabCounts();", True)
        Catch ex As Exception
            gvCrew.DataSource = Nothing
            gvCrew.DataBind()
            rptOrderHistory.DataSource = Nothing
            rptOrderHistory.DataBind()
            lblAssignedCount.Text = "0"
            lblMessage.Text = Server.HtmlEncode(ex.Message)
        End Try
    End Sub

    Protected Sub rptOrderHistory_ItemDataBound(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.RepeaterItemEventArgs)
        If e.Item.ItemType <> System.Web.UI.WebControls.ListItemType.Item AndAlso
           e.Item.ItemType <> System.Web.UI.WebControls.ListItemType.AlternatingItem Then Return
        Dim crewGrid As System.Web.UI.WebControls.GridView =
            TryCast(e.Item.FindControl("gvAssignedCrew"), System.Web.UI.WebControls.GridView)
        If crewGrid Is Nothing OrElse _assignedHistoryRows Is Nothing Then Return
        Dim number As String = Convert.ToString(System.Web.UI.DataBinder.Eval(e.Item.DataItem, "OrderNumber"))
        Dim matching As DataTable = _assignedHistoryRows.Clone()
        For Each sourceRow As DataRow In _assignedHistoryRows.Rows
            If String.Equals(Convert.ToString(sourceRow("OrderNumber")), number, StringComparison.Ordinal) Then
                matching.ImportRow(sourceRow)
            End If
        Next
        crewGrid.DataSource = matching
        crewGrid.DataBind()
    End Sub

    Protected Sub btnTransfer_Click(ByVal sender As Object, ByVal e As EventArgs)
        RequireCityTerminalAccess()
        Try
            Dim dt = TryCast(Session("CityTerminalRows"), DataTable)
            If dt Is Nothing Then Throw New ApplicationException("Please refresh the registrations and try again.")
            Dim selected As New DataTable()
            selected.Columns.Add("ResponseID", GetType(String))
            selected.Columns.Add("CrewID", GetType(String))
            selected.Columns.Add("CrewName", GetType(String))
            selected.Columns.Add("Address", GetType(String))
            Dim seen As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
            For i As Integer = 0 To gvCrew.Rows.Count - 1
                Dim chk = TryCast(gvCrew.Rows(i).FindControl("chkSelect"), System.Web.UI.WebControls.CheckBox)
                If chk IsNot Nothing AndAlso chk.Checked Then
                    Dim id = Convert.ToString(dt.Rows(i)("CrewID"))
                    If Not Convert.ToBoolean(dt.Rows(i)("ValidCrew")) Then Continue For
                    If Not seen.Add(id) Then Throw New ApplicationException("The same employee is selected more than once. Select only one registration per employee.")
                    selected.Rows.Add(Convert.ToString(dt.Rows(i)("ResponseId")), id, Convert.ToString(dt.Rows(i)("CrewName")), Convert.ToString(dt.Rows(i)("Address")))
                End If
            Next
            If selected.Rows.Count = 0 Then Throw New ApplicationException("Select at least one valid crew member.")
            If selected.Rows.Count > 10 Then Throw New ApplicationException("A movement order supports a maximum of 10 drop-off crew.")
            RemoveStaleAssignmentsForSelection(selected)
            Session("CityTerminalOrderCrew") = selected
            Session("CityTerminalOrderDate") = SelectedDate()
            Response.Redirect("order.aspx?source=cityterminal", False)
            Context.ApplicationInstance.CompleteRequest()
        Catch ex As Exception
            lblMessage.Text = Server.HtmlEncode(ex.Message)
        End Try
    End Sub

    ' Old assignments can become stale when an existing order is amended to remove a crew.
    ' Releasing only selected stale entries permits re-assigning them to a new order.
    Private Sub RemoveStaleAssignmentsForSelection(ByVal selected As DataTable)
        Using con As New SqlConnection(ConfigurationManager.ConnectionStrings("constr").ConnectionString)
            con.Open()
            Using tran As SqlTransaction = con.BeginTransaction()
                Try
                    For Each crew As DataRow In selected.Rows
                        Using cmd As New SqlCommand(
                            "DELETE a FROM dbo.CityTerminalOrderAssignments a " & _
                            "WHERE a.ResponseID=@ResponseID AND a.CrewID=@CrewID " & _
                            "AND NOT EXISTS (SELECT 1 FROM dbo.ORDERARRIVAL ar " & _
                            "WHERE ar.orderID=a.OrderID " & _
                            "AND LTRIM(RTRIM(CONVERT(NVARCHAR(50),ar.ID)))=a.CrewID)", con, tran)
                            cmd.Parameters.Add("@ResponseID", SqlDbType.NVarChar, 100).Value = Convert.ToString(crew("ResponseID"))
                            cmd.Parameters.Add("@CrewID", SqlDbType.NVarChar, 50).Value = Convert.ToString(crew("CrewID"))
                            cmd.ExecuteNonQuery()
                        End Using
                    Next
                    tran.Commit()
                Catch
                    tran.Rollback()
                    Throw
                End Try
            End Using
        End Using
    End Sub

    Private Function NormalizeHeader(ByVal value As String) As String
        Return If(value, "").Replace(ChrW(160), " ").Replace(ChrW(&HFEFF), "").Replace(vbCr, " ").Replace(vbLf, " ").Trim()
    End Function

    Private Function Cell(ByVal values As Dictionary(Of String, String), ByVal key As String, ByVal fallbackColumn As String) As String
        ' Prefer the named column, but Forms files may have damaged or altered headers.
        For Each kv As KeyValuePair(Of String, String) In values
            If String.Equals(NormalizeHeader(kv.Key), key, StringComparison.OrdinalIgnoreCase) AndAlso Not String.IsNullOrWhiteSpace(kv.Value) Then
                Return kv.Value
            End If
        Next
        ' Power Automate workbook: A=response ID, B=completion time, C=crew ID.
        If values.ContainsKey(fallbackColumn) Then Return If(values(fallbackColumn), "")
        Return ""
    End Function

    Private Function SafeDateSample(ByVal input As String) As String
        ' Dates are non-sensitive; never include employee IDs in diagnostics.
        Dim s As String = If(input, "").Trim()
        If s.Length > 50 Then s = s.Substring(0, 50)
        Return s
    End Function

    Private Function ParseExcelDate(ByVal input As String, ByRef output As DateTime) As Boolean
        Dim value As String = If(input, "").Trim().Replace(ChrW(160), " ")
        If value = "" Then Return False
        Dim serial As Double
        If Double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, serial) AndAlso serial > 1000 AndAlso serial < 2958465 Then
            Try
                output = DateTime.FromOADate(serial)
                Return True
            Catch
            End Try
        End If
        Dim formats As String() = {
            "dd/MM/yyyy H:mm", "dd/MM/yyyy HH:mm", "dd/MM/yyyy HH:mm:ss",
            "MM/dd/yyyy H:mm", "MM/dd/yyyy HH:mm", "MM/dd/yyyy HH:mm:ss",
            "d/M/yyyy H:mm", "d/M/yyyy H:mm:ss", "M/d/yyyy H:mm", "M/d/yyyy H:mm:ss",
            "dd/MM/yyyy h:mm tt", "MM/dd/yyyy h:mm tt", "M/d/yyyy h:mm tt",
            "yyyy-MM-dd HH:mm:ss", "yyyy-MM-dd HH:mm", "yyyy-MM-ddTHH:mm:ss", "yyyy-MM-ddTHH:mm:ss.fff", "yyyy-MM-ddTHH:mm:ssZ",
            "dd/MM/yyyy", "MM/dd/yyyy", "yyyy-MM-dd"
        }
        If DateTime.TryParseExact(value, formats, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, output) Then Return True
        If DateTime.TryParse(value, CultureInfo.GetCultureInfo("en-GB"), DateTimeStyles.AllowWhiteSpaces, output) Then Return True
        If DateTime.TryParse(value, CultureInfo.GetCultureInfo("en-US"), DateTimeStyles.AllowWhiteSpaces, output) Then Return True
        Dim dto As DateTimeOffset
        If DateTimeOffset.TryParse(value, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, dto) Then
            output = dto.DateTime
            Return True
        End If
        Return False
    End Function

End Class

