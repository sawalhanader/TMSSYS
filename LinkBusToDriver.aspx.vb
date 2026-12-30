Imports System
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Configuration
Imports System.Text
Imports System.Web.UI
Imports System.Web.UI.WebControls

Partial Public Class LinkBusToDriver
    Inherits Page

    Protected Sub RequireSignIn(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Init
        If Session("UserID") Is Nothing Then Response.Redirect("login.aspx", True)
    End Sub

    Private ReadOnly Property ConnectionString As String
        Get
            Dim setting As ConnectionStringSettings =
                ConfigurationManager.ConnectionStrings("constr")

            If setting Is Nothing Then
                Throw New ApplicationException(
                    "Connection string 'constr' was not found in Web.config.")
            End If

            Return setting.ConnectionString
        End Get
    End Property

    Protected Sub Page_Load(ByVal sender As Object,
                            ByVal e As EventArgs) Handles Me.Load

        Response.ContentEncoding = Encoding.UTF8
        Response.Charset = "utf-8"

        If Not IsPostBack Then
            LoadAssignments()
        End If

    End Sub

    Protected Sub btnSearch_Click(ByVal sender As Object,
                                  ByVal e As EventArgs) Handles btnSearch.Click

        ClearMessage()
        LoadAssignments()

    End Sub

    Protected Sub btnClearSearch_Click(ByVal sender As Object,
                                       ByVal e As EventArgs) Handles btnClearSearch.Click

        txtSearch.Text = ""
        ddlArea.SelectedValue = ""
        ddlStatus.SelectedValue = ""
        ClearMessage()
        LoadAssignments()

    End Sub

    Protected Sub btnRefresh_Click(ByVal sender As Object,
                                   ByVal e As EventArgs) Handles btnRefresh.Click

        ClearMessage()
        LoadAssignments()
        ShowSuccess("Assignments were refreshed.")

    End Sub

    Private Sub LoadAssignments()

        Try

            Dim data As DataTable =
                GetAssignmentData(
                    txtSearch.Text.Trim(),
                    ddlArea.SelectedValue,
                    ddlStatus.SelectedValue)

            gvAssignments.DataSource = data
            gvAssignments.DataBind()

            LoadSummary()

        Catch ex As Exception

            gvAssignments.DataSource = Nothing
            gvAssignments.DataBind()

            lblTotalDrivers.Text = "0"
            lblAssignedDrivers.Text = "0"
            lblUnassignedDrivers.Text = "0"

            ShowError(
                "Unable to load driver assignments: " &
                ex.Message)

        End Try

    End Sub

    Private Function GetAssignmentData(ByVal searchText As String,
                                       ByVal areaFilter As String,
                                       ByVal statusFilter As String) As DataTable

        Dim dt As New DataTable()

        Using con As New SqlConnection(ConnectionString)

            Dim sql As String =
                ";WITH DriverList AS " &
                "( " &
                "    SELECT DISTINCT " &
                "        LTRIM(RTRIM(CONVERT(NVARCHAR(200), [Driver]))) AS DriverName " &
                "    FROM [bus] " &
                "    WHERE LTRIM(RTRIM(ISNULL(CONVERT(NVARCHAR(200), [Driver]), N''))) <> N'' " &
                "), AssignmentData AS " &
                "( " &
                "    SELECT " &
                "        D.DriverName, " &
                "        ISNULL(A.AssignedBus, N'') AS AssignedBus, " &
                "        ISNULL(A.AssignedLast3, N'') AS AssignedLast3, " &
                "        ISNULL(A.AreaValue, 0) AS AreaValue, " &
                "        CASE ISNULL(A.AreaValue, 0) " &
                "            WHEN 1 THEN N'Eastern Area' " &
                "            WHEN 2 THEN N'Western Area' " &
                "            WHEN 3 THEN N'Alone' " &
                "            ELSE N'-' " &
                "        END AS AreaText, " &
                "        CASE WHEN A.AssignedBus IS NULL " &
                "             THEN N'Unassigned' " &
                "             ELSE N'Assigned' END AS StatusText, " &
                "        CASE WHEN A.AssignedBus IS NULL " &
                "             THEN N'status-badge status-unassigned' " &
                "             ELSE N'status-badge status-assigned' END AS StatusCss " &
                "    FROM DriverList D " &
                "    OUTER APPLY " &
                "    ( " &
                "        SELECT TOP 1 " &
                "            LTRIM(RTRIM(CONVERT(NVARCHAR(100), B.[Bus]))) AS AssignedBus, " &
                "            LTRIM(RTRIM(CONVERT(NVARCHAR(20), B.[Buss]))) AS AssignedLast3, " &
                "            ISNULL(B.[areaa], 0) AS AreaValue " &
                "        FROM [bus] B " &
                "        WHERE LTRIM(RTRIM(ISNULL(CONVERT(NVARCHAR(200), B.[drname]), N''))) " &
                "              = D.DriverName " &
                "        ORDER BY B.[tdid] " &
                "    ) A " &
                ") " &
                "SELECT " &
                "    DriverName, " &
                "    AssignedBus, " &
                "    AssignedLast3, " &
                "    AreaValue, " &
                "    AreaText, " &
                "    StatusText, " &
                "    StatusCss " &
                "FROM AssignmentData " &
                "WHERE " &
                "( " &
                "    @Search = N'' " &
                "    OR DriverName LIKE @SearchLike " &
                "    OR AssignedBus LIKE @SearchLike " &
                "    OR AssignedLast3 LIKE @SearchLike " &
                ") " &
                "AND " &
                "( " &
                "    @Area = N'' " &
                "    OR CONVERT(NVARCHAR(10), AreaValue) = @Area " &
                ") " &
                "AND " &
                "( " &
                "    @Status = N'' " &
                "    OR (@Status = N'ASSIGNED' AND AssignedBus <> N'') " &
                "    OR (@Status = N'UNASSIGNED' AND AssignedBus = N'') " &
                ") " &
                "ORDER BY DriverName"

            Using cmd As New SqlCommand(sql, con)

                cmd.Parameters.Add(
                    "@Search",
                    SqlDbType.NVarChar,
                    200).Value = searchText

                cmd.Parameters.Add(
                    "@SearchLike",
                    SqlDbType.NVarChar,
                    220).Value = "%" & searchText & "%"

                cmd.Parameters.Add(
                    "@Area",
                    SqlDbType.NVarChar,
                    10).Value = areaFilter

                cmd.Parameters.Add(
                    "@Status",
                    SqlDbType.NVarChar,
                    20).Value = statusFilter

                Using da As New SqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using

            End Using

        End Using

        Return dt

    End Function

    Private Sub LoadSummary()

        Using con As New SqlConnection(ConnectionString)

            Dim sql As String =
                ";WITH DriverList AS " &
                "( " &
                "    SELECT DISTINCT " &
                "        LTRIM(RTRIM(CONVERT(NVARCHAR(200), [Driver]))) AS DriverName " &
                "    FROM [bus] " &
                "    WHERE LTRIM(RTRIM(ISNULL(CONVERT(NVARCHAR(200), [Driver]), N''))) <> N'' " &
                "), DriverStatus AS " &
                "( " &
                "    SELECT " &
                "        D.DriverName, " &
                "        CASE WHEN EXISTS " &
                "        ( " &
                "            SELECT 1 " &
                "            FROM [bus] B " &
                "            WHERE LTRIM(RTRIM(ISNULL(CONVERT(NVARCHAR(200), B.[drname]), N''))) " &
                "                  = D.DriverName " &
                "        ) THEN 1 ELSE 0 END AS IsAssigned " &
                "    FROM DriverList D " &
                ") " &
                "SELECT " &
                "    COUNT(*) AS TotalDrivers, " &
                "    SUM(IsAssigned) AS AssignedDrivers, " &
                "    COUNT(*) - SUM(IsAssigned) AS UnassignedDrivers " &
                "FROM DriverStatus"

            Using cmd As New SqlCommand(sql, con)

                con.Open()

                Using reader As SqlDataReader =
                    cmd.ExecuteReader()

                    If reader.Read() Then

                        lblTotalDrivers.Text =
                            SafeInteger(reader("TotalDrivers")).ToString()

                        lblAssignedDrivers.Text =
                            SafeInteger(reader("AssignedDrivers")).ToString()

                        lblUnassignedDrivers.Text =
                            SafeInteger(reader("UnassignedDrivers")).ToString()

                    Else

                        lblTotalDrivers.Text = "0"
                        lblAssignedDrivers.Text = "0"
                        lblUnassignedDrivers.Text = "0"

                    End If

                End Using

            End Using

        End Using

    End Sub

    Protected Sub gvAssignments_RowDataBound(ByVal sender As Object,
                                             ByVal e As GridViewRowEventArgs) Handles gvAssignments.RowDataBound

        If e.Row.RowType <> DataControlRowType.DataRow Then
            Return
        End If

        Dim dataRow As DataRowView =
            TryCast(e.Row.DataItem, DataRowView)

        If dataRow Is Nothing Then
            Return
        End If

        Dim assignedBus As String =
            SafeString(dataRow("AssignedBus"))

        If assignedBus = "" Then
            e.Row.CssClass = "row-unassigned"
        Else
            e.Row.CssClass = "row-assigned"
        End If

    End Sub

    Protected Sub gvAssignments_RowCommand(ByVal sender As Object,
                                           ByVal e As GridViewCommandEventArgs) Handles gvAssignments.RowCommand

        If e.CommandName <> "AssignBus" AndAlso
           e.CommandName <> "ClearBus" Then

            Return
        End If

        Dim rowIndex As Integer

        If Not Integer.TryParse(
            Convert.ToString(e.CommandArgument),
            rowIndex) Then

            ShowError("The selected row could not be identified.")
            Return
        End If

        If rowIndex < 0 OrElse
           rowIndex >= gvAssignments.Rows.Count Then

            ShowError("The selected row could not be identified.")
            Return
        End If

        Dim row As GridViewRow =
            gvAssignments.Rows(rowIndex)

        Dim driverName As String =
            Convert.ToString(
                gvAssignments.DataKeys(rowIndex).Value).Trim()

        If e.CommandName = "ClearBus" Then

            ClearDriverAssignment(driverName)
            LoadAssignments()

            ShowSuccess(
                "The bus assignment for " &
                driverName &
                " was cleared.")

            Return
        End If

        Dim busTextBox As TextBox =
            TryCast(
                row.FindControl("txtBusLast3"), 
                TextBox)

        If busTextBox Is Nothing Then
            ShowError("The bus last-three-digits field was not found.")
            Return
        End If

        Dim lastThree As String =
            NormalizeLastThree(busTextBox.Text)

        If lastThree = "" Then
            ShowError(
                "Enter the last three digits of the bus number.")
            Return
        End If

        TryPrepareAssignment(
            driverName,
            lastThree)

    End Sub

    Private Sub TryPrepareAssignment(ByVal driverName As String,
                                     ByVal lastThree As String)

        ClearMessage()

        Dim matches As DataTable =
            FindBusByLastThree(lastThree)

        If matches.Rows.Count = 0 Then
            ShowError(
                "No bus was found with last three digits " &
                lastThree &
                ".")
            Return
        End If

        If matches.Rows.Count > 1 Then

            Dim buses As New List(Of String)()

            For Each row As DataRow In matches.Rows
                buses.Add(SafeString(row("BusNumber")))
            Next

            ShowError(
                "More than one bus matched " &
                lastThree &
                ": " &
                String.Join(", ", buses.ToArray()) &
                ". Please correct the Buss values in the bus table.")

            Return
        End If

        Dim busNumber As String =
            SafeString(matches.Rows(0)("BusNumber"))

        Dim currentAssignee As String =
            SafeString(matches.Rows(0)("CurrentAssignee"))

        If currentAssignee <> "" AndAlso
           Not currentAssignee.Equals(
               driverName,
               StringComparison.OrdinalIgnoreCase) Then

            hfPendingDriver.Value = driverName
            hfPendingBusLast3.Value = lastThree

            lblMoveDetails.Text =
                "Bus " &
                Server.HtmlEncode(busNumber) &
                " is currently assigned to " &
                Server.HtmlEncode(currentAssignee) &
                ". It will be moved to " &
                Server.HtmlEncode(driverName) &
                "."

            pnlMoveConfirmation.Visible = True
            updMain.Update()
            Return
        End If

        AssignBusToDriver(
            driverName,
            lastThree,
            True)

        LoadAssignments()

        ShowSuccess(
            "Bus " &
            busNumber &
            " was linked to " &
            driverName &
            ".")

    End Sub

    Protected Sub btnConfirmMove_Click(ByVal sender As Object,
                                       ByVal e As EventArgs) Handles btnConfirmMove.Click

        Dim driverName As String =
            hfPendingDriver.Value.Trim()

        Dim lastThree As String =
            hfPendingBusLast3.Value.Trim()

        pnlMoveConfirmation.Visible = False
        hfPendingDriver.Value = ""
        hfPendingBusLast3.Value = ""

        If driverName = "" OrElse lastThree = "" Then
            ShowError("The pending assignment is no longer available.")
            Return
        End If

        Try

            AssignBusToDriver(
                driverName,
                lastThree,
                True)

            LoadAssignments()

            ShowSuccess(
                "The bus was moved and linked to " &
                driverName &
                ".")

        Catch ex As Exception

            ShowError(
                "Unable to move the bus assignment: " &
                ex.Message)

        End Try

    End Sub

    Protected Sub btnCancelMove_Click(ByVal sender As Object,
                                      ByVal e As EventArgs) Handles btnCancelMove.Click

        pnlMoveConfirmation.Visible = False
        hfPendingDriver.Value = ""
        hfPendingBusLast3.Value = ""
        ClearMessage()
        updMain.Update()

    End Sub

    Private Function FindBusByLastThree(ByVal lastThree As String) As DataTable

        Dim dt As New DataTable()

        Using con As New SqlConnection(ConnectionString)

            Dim sql As String =
                "SELECT TOP 2 " &
                "    [tdid], " &
                "    LTRIM(RTRIM(CONVERT(NVARCHAR(100), [Bus]))) AS BusNumber, " &
                "    LTRIM(RTRIM(CONVERT(NVARCHAR(20), [Buss]))) AS BusLast3, " &
                "    LTRIM(RTRIM(ISNULL(CONVERT(NVARCHAR(200), [drname]), N''))) AS CurrentAssignee " &
                "FROM [bus] " &
                "WHERE " &
                "    LTRIM(RTRIM(CONVERT(NVARCHAR(20), [Buss]))) = @LastThree " &
                "    OR RIGHT(N'000' + LTRIM(RTRIM(CONVERT(NVARCHAR(20), [Buss]))), 3) = @PaddedLastThree " &
                "ORDER BY [tdid]"

            Using cmd As New SqlCommand(sql, con)

                cmd.Parameters.Add(
                    "@LastThree",
                    SqlDbType.NVarChar,
                    20).Value = lastThree

                cmd.Parameters.Add(
                    "@PaddedLastThree",
                    SqlDbType.NVarChar,
                    3).Value = lastThree.PadLeft(3, "0"c)

                Using da As New SqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using

            End Using

        End Using

        Return dt

    End Function

    Private Sub AssignBusToDriver(ByVal driverName As String,
                                  ByVal lastThree As String,
                                  ByVal clearExistingDriverBus As Boolean)

        Using con As New SqlConnection(ConnectionString)

            con.Open()

            Dim transaction As SqlTransaction =
                con.BeginTransaction()

            Try

                Dim targetBusID As Integer =
                    GetUniqueBusID(
                        lastThree,
                        con,
                        transaction)

                If clearExistingDriverBus Then

                    Using clearDriverCmd As New SqlCommand(
                        "UPDATE [bus] " &
                        "SET [drname] = NULL " &
                        "WHERE LTRIM(RTRIM(ISNULL(CONVERT(NVARCHAR(200), [drname]), N''))) = @DriverName " &
                        "AND [tdid] <> @TargetBusID",
                        con,
                        transaction)

                        clearDriverCmd.Parameters.Add(
                            "@DriverName",
                            SqlDbType.NVarChar,
                            200).Value = driverName

                        clearDriverCmd.Parameters.Add(
                            "@TargetBusID",
                            SqlDbType.Int).Value = targetBusID

                        clearDriverCmd.ExecuteNonQuery()

                    End Using

                End If

                Using assignCmd As New SqlCommand(
                    "UPDATE [bus] " &
                    "SET [drname] = @DriverName " &
                    "WHERE [tdid] = @TargetBusID",
                    con,
                    transaction)

                    assignCmd.Parameters.Add(
                        "@DriverName",
                        SqlDbType.NVarChar,
                        200).Value = driverName

                    assignCmd.Parameters.Add(
                        "@TargetBusID",
                        SqlDbType.Int).Value = targetBusID

                    If assignCmd.ExecuteNonQuery() <> 1 Then
                        Throw New ApplicationException(
                            "The selected bus could not be updated.")
                    End If

                End Using

                transaction.Commit()

            Catch

                Try
                    transaction.Rollback()
                Catch
                End Try

                Throw

            End Try

        End Using

    End Sub

    Private Function GetUniqueBusID(ByVal lastThree As String,
                                    ByVal con As SqlConnection,
                                    ByVal transaction As SqlTransaction) As Integer

        Dim dt As New DataTable()

        Dim sql As String =
            "SELECT TOP 2 [tdid] " &
            "FROM [bus] " &
            "WHERE " &
            "    LTRIM(RTRIM(CONVERT(NVARCHAR(20), [Buss]))) = @LastThree " &
            "    OR RIGHT(N'000' + LTRIM(RTRIM(CONVERT(NVARCHAR(20), [Buss]))), 3) = @PaddedLastThree " &
            "ORDER BY [tdid]"

        Using cmd As New SqlCommand(
            sql,
            con,
            transaction)

            cmd.Parameters.Add(
                "@LastThree",
                SqlDbType.NVarChar,
                20).Value = lastThree

            cmd.Parameters.Add(
                "@PaddedLastThree",
                SqlDbType.NVarChar,
                3).Value = lastThree.PadLeft(3, "0"c)

            Using da As New SqlDataAdapter(cmd)
                da.Fill(dt)
            End Using

        End Using

        If dt.Rows.Count = 0 Then
            Throw New ApplicationException(
                "No matching bus was found.")
        End If

        If dt.Rows.Count > 1 Then
            Throw New ApplicationException(
                "More than one bus has the same last three digits.")
        End If

        Return Convert.ToInt32(dt.Rows(0)("tdid"))

    End Function

    Private Sub ClearDriverAssignment(ByVal driverName As String)

        Using con As New SqlConnection(ConnectionString)

            Using cmd As New SqlCommand(
                "UPDATE [bus] " &
                "SET [drname] = NULL " &
                "WHERE LTRIM(RTRIM(ISNULL(CONVERT(NVARCHAR(200), [drname]), N''))) = @DriverName",
                con)

                cmd.Parameters.Add(
                    "@DriverName",
                    SqlDbType.NVarChar,
                    200).Value = driverName

                con.Open()
                cmd.ExecuteNonQuery()

            End Using

        End Using

    End Sub

    Private Function NormalizeLastThree(ByVal value As String) As String

        Dim source As String =
            If(value, "").Trim()

        If source = "" Then
            Return ""
        End If

        Dim digits As New StringBuilder()

        For Each character As Char In source

            If Char.IsDigit(character) Then
                digits.Append(character)
            End If

        Next

        Dim result As String =
            digits.ToString()

        If result.Length = 0 OrElse
           result.Length > 3 Then

            Return ""
        End If

        Return result

    End Function

    Private Function SafeString(ByVal value As Object) As String

        If value Is Nothing OrElse
           value Is DBNull.Value Then

            Return ""
        End If

        Return Convert.ToString(value).Trim()

    End Function

    Private Function SafeInteger(ByVal value As Object) As Integer

        If value Is Nothing OrElse
           value Is DBNull.Value Then

            Return 0
        End If

        Dim result As Integer

        If Integer.TryParse(
            Convert.ToString(value),
            result) Then

            Return result
        End If

        Return 0

    End Function

    Private Sub ShowSuccess(ByVal message As String)

        lblMessage.Text = Server.HtmlEncode(message)
        lblMessage.CssClass = "message success"
        lblMessage.Visible = True
        updMain.Update()

    End Sub

    Private Sub ShowError(ByVal message As String)

        lblMessage.Text = Server.HtmlEncode(message)
        lblMessage.CssClass = "message error"
        lblMessage.Visible = True
        updMain.Update()

    End Sub

    Private Sub ClearMessage()

        lblMessage.Text = ""
        lblMessage.Visible = False

    End Sub

End Class
