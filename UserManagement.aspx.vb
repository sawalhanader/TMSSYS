Imports System
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Configuration
Imports System.Globalization
Imports System.Web
Imports System.Web.UI
Imports System.Web.UI.WebControls

Partial Public Class UserManagement
    Inherits System.Web.UI.Page

    Private ReadOnly Property ConnectionString As String
        Get
            Dim setting As ConnectionStringSettings = ConfigurationManager.ConnectionStrings("constr")
            If setting Is Nothing Then Throw New ApplicationException("Connection string 'constr' was not found.")
            Return setting.ConnectionString
        End Get
    End Property

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        Response.ContentEncoding = System.Text.Encoding.UTF8
        Response.Charset = "utf-8"
        EnsureAdminAccess()
        RequireAdminForAction()
        If Not IsPostBack Then
            ClearEditor()
            LoadUsers()
        End If
    End Sub

    Private Sub EnsureAdminAccess()
        Dim permissionValue As Integer = 0
        If Session("per") Is Nothing Then
            Response.Redirect("login.aspx", False)
            Context.ApplicationInstance.CompleteRequest()
            Throw New UnauthorizedAccessException("Login required.")
        End If
        If Not Integer.TryParse(Convert.ToString(Session("per")), permissionValue) OrElse permissionValue <> 3 Then
            Response.StatusCode = 403
            Response.TrySkipIisCustomErrors = True
            Throw New UnauthorizedAccessException("TMS administrator permission is required.")
        End If
    End Sub

    Private Sub RequireAdminForAction()
        Dim p As Integer = 0
        If Session("per") Is Nothing OrElse Not Integer.TryParse(Convert.ToString(Session("per")), p) OrElse p <> 3 Then
            Throw New UnauthorizedAccessException("Administrator permission is required.")
        End If
        Dim uid As Integer
        If Not Integer.TryParse(Convert.ToString(Session("UserID")), uid) OrElse uid <= 0 Then Throw New UnauthorizedAccessException("Valid administrator login required.")
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand("SELECT COUNT(*) FROM dbo.userr WHERE ID=@ID AND per=3", con)
                cmd.Parameters.Add("@ID", SqlDbType.Int).Value = uid
                con.Open()
                If Convert.ToInt32(cmd.ExecuteScalar()) <> 1 Then Throw New UnauthorizedAccessException("Administrator permission is required.")
            End Using
        End Using
    End Sub

    Private Sub LoadUsers()
        RequireAdminForAction()
        Dim term As String = Convert.ToString(txtSearch.Text).Trim()
        Dim sql As String =
            "SELECT ID,LTRIM(RTRIM(ISNULL([Name],N''))) AS [Name],ISNULL(per,0) AS per," &
            "ISNULL(Office,0) AS Office,LTRIM(RTRIM(ISNULL(ttime,N''))) AS ttime," &
            "ISNULL(RosterApproveAccess,0) AS RosterApproveAccess," &
            "ISNULL(SmartCrewPlannerAccess,0) AS SmartCrewPlannerAccess," &
            "ISNULL(CrewModificationAccess,0) AS CrewModificationAccess," &
            "CASE WHEN ISNULL(per,0)=3 THEN 'Always' WHEN ISNULL(RosterApproveAccess,0)=1 THEN 'Granted' ELSE '-' END AS RosterApproveAccessText," &
            "CASE WHEN ISNULL(per,0)=3 THEN 'Always' WHEN ISNULL(SmartCrewPlannerAccess,0)=1 THEN 'Granted' ELSE '-' END AS SmartCrewPlannerAccessText," &
            "CASE WHEN ISNULL(per,0)=3 THEN 'Always' WHEN ISNULL(CrewModificationAccess,0)=1 THEN 'Granted' ELSE '-' END AS CrewModificationAccessText," &
            "CASE WHEN ISNULL(per,0)=3 THEN 'Always' WHEN ISNULL(SpeedAlarmAccess,0)=1 THEN 'Granted' ELSE '-' END AS SpeedAlarmAccessText," &
            "CASE WHEN ISNULL(per,0)=3 THEN 'Always' WHEN ISNULL(SpeedAlarmSettingsAccess,0)=1 THEN 'Granted' ELSE '-' END AS SpeedAlarmSettingsAccessText," &
            "CASE WHEN ISNULL(per,0)=3 THEN 'Always' WHEN ISNULL(BusDriverManagementAccess,0)=1 THEN 'Granted' ELSE '-' END AS BusDriverManagementAccessText," &
            "CASE ISNULL(per,0) WHEN 2 THEN 'Control Room Officer' WHEN 5 THEN 'Super Control Room' WHEN 3 THEN 'Admin' WHEN 4 THEN 'Transportation Officer' WHEN 6 THEN 'Mobile Driver' ELSE 'Unknown' END AS PermissionName " &
            "FROM dbo.userr "
        Dim roleFilter As Integer = 0
        Dim hasRoleFilter As Boolean = Integer.TryParse(ddlUserTypeFilter.SelectedValue, roleFilter)
        If hasRoleFilter AndAlso roleFilter <> 2 AndAlso roleFilter <> 3 AndAlso roleFilter <> 4 AndAlso roleFilter <> 5 AndAlso roleFilter <> 6 Then
            hasRoleFilter = False
        End If
        Dim filters As New System.Collections.Generic.List(Of String)()
        If term <> "" Then
            filters.Add("(LTRIM(RTRIM(ISNULL([Name],N''))) LIKE @Search OR CONVERT(NVARCHAR(30),ID) LIKE @Search)")
        End If
        If hasRoleFilter Then filters.Add("per=@RoleFilter")
        If filters.Count > 0 Then sql &= "WHERE " & String.Join(" AND ", filters.ToArray()) & " "
        sql &= "ORDER BY [Name],ID"
        Dim dt As New DataTable()
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand(sql, con)
                If term <> "" Then cmd.Parameters.Add("@Search", SqlDbType.NVarChar, 120).Value = "%" & term & "%"
                If hasRoleFilter Then cmd.Parameters.Add("@RoleFilter", SqlDbType.Int).Value = roleFilter
                Using da As New SqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using
        gvUsers.DataSource = dt
        gvUsers.DataBind()
        lblUserCount.Text = dt.Rows.Count.ToString(CultureInfo.InvariantCulture)
    End Sub

    Private Class UserGrants
        Public SQLDataTool As Boolean
        Public BusLocator As Boolean
        Public CrewCard As Boolean
        Public PermanentDelete As Boolean
        Public RosterView As Boolean
        Public RosterAmend As Boolean
        Public RosterApprove As Boolean
        Public RosterLog As Boolean
        Public SmartPlanner As Boolean
        Public CrewModification As Boolean
        Public SpeedAlarmAccess As Boolean
        Public SpeedAlarmCallAccess As Boolean
        Public SpeedAlarmLogAccess As Boolean
        Public SpeedAlarmCloseAccess As Boolean
        Public SpeedAlarmSettingsAccess As Boolean
        Public CrewGPSHoverAccess As Boolean
        Public CrewGPSNavigationAccess As Boolean
        Public BusDriverManagementAccess As Boolean
        Public CityTerminalRegistrationAccess As Boolean
        Public CityTerminalShuttleAccess As Boolean
    End Class

    Private Function ReadGrants(ByVal permissionValue As Integer) As UserGrants
        Dim g As New UserGrants()
        If permissionValue = 6 Then Return g
        g.SQLDataTool = (permissionValue = 5 AndAlso chkSQLDataToolAccess.Checked)
        g.BusLocator = chkBusLocatorAccess.Checked
        g.CrewCard = (permissionValue <> 3 AndAlso chkCrewCardAccess.Checked)
        g.PermanentDelete = ((permissionValue = 2 OrElse permissionValue = 5) AndAlso chkPermanentDeleteAccess.Checked)
        g.RosterView = chkRosterViewAccess.Checked
        g.RosterAmend = chkRosterAmendAccess.Checked
        g.RosterApprove = chkRosterApproveAccess.Checked
        g.RosterLog = chkRosterLogAccess.Checked
        g.SmartPlanner = (permissionValue <> 3 AndAlso chkSmartCrewPlannerAccess.Checked)
        g.CrewModification = (permissionValue <> 3 AndAlso chkCrewModificationAccess.Checked)
        g.SpeedAlarmAccess = (permissionValue <> 3 AndAlso chkSpeedAlarmAccess.Checked)
        g.SpeedAlarmCallAccess = (permissionValue <> 3 AndAlso chkSpeedAlarmCallAccess.Checked)
        g.SpeedAlarmLogAccess = (permissionValue <> 3 AndAlso chkSpeedAlarmLogAccess.Checked)
        g.SpeedAlarmCloseAccess = (permissionValue <> 3 AndAlso chkSpeedAlarmCloseAccess.Checked)
        g.SpeedAlarmSettingsAccess = (permissionValue <> 3 AndAlso chkSpeedAlarmSettingsAccess.Checked)
        g.CrewGPSHoverAccess = (permissionValue <> 3 AndAlso chkCrewGPSHoverAccess.Checked)
        g.CrewGPSNavigationAccess = (permissionValue <> 3 AndAlso chkCrewGPSNavigationAccess.Checked)
        g.BusDriverManagementAccess = (permissionValue <> 3 AndAlso chkBusDriverManagementAccess.Checked)
        g.CityTerminalRegistrationAccess = (permissionValue <> 3 AndAlso chkCityTerminalRegistrationAccess.Checked)
        g.CityTerminalShuttleAccess = (permissionValue <> 3 AndAlso chkCityTerminalShuttleAccess.Checked)
        If g.SpeedAlarmCloseAccess Then
            g.SpeedAlarmLogAccess = True
            g.SpeedAlarmCallAccess = True
        End If
        If g.SpeedAlarmCallAccess Then g.SpeedAlarmAccess = True
        If g.RosterAmend OrElse g.RosterApprove OrElse g.RosterLog Then g.RosterView = True
        Return g
    End Function

    Private Sub AddGrantsParameters(ByVal cmd As SqlCommand, ByVal g As UserGrants)
        cmd.Parameters.Add("@SQLDataToolAccess", SqlDbType.Bit).Value = g.SQLDataTool
        cmd.Parameters.Add("@BusLocatorAccess", SqlDbType.Bit).Value = g.BusLocator
        cmd.Parameters.Add("@CrewCardAccess", SqlDbType.Bit).Value = g.CrewCard
        cmd.Parameters.Add("@PermanentDeleteAccess", SqlDbType.Bit).Value = g.PermanentDelete
        cmd.Parameters.Add("@RosterViewAccess", SqlDbType.Bit).Value = g.RosterView
        cmd.Parameters.Add("@RosterAmendAccess", SqlDbType.Bit).Value = g.RosterAmend
        cmd.Parameters.Add("@RosterApproveAccess", SqlDbType.Bit).Value = g.RosterApprove
        cmd.Parameters.Add("@RosterLogAccess", SqlDbType.Bit).Value = g.RosterLog
        cmd.Parameters.Add("@SmartCrewPlannerAccess", SqlDbType.Bit).Value = g.SmartPlanner
        cmd.Parameters.Add("@CrewModificationAccess", SqlDbType.Bit).Value = g.CrewModification
        cmd.Parameters.Add("@SpeedAlarmAccess", SqlDbType.Bit).Value = g.SpeedAlarmAccess
        cmd.Parameters.Add("@SpeedAlarmCallAccess", SqlDbType.Bit).Value = g.SpeedAlarmCallAccess
        cmd.Parameters.Add("@SpeedAlarmLogAccess", SqlDbType.Bit).Value = g.SpeedAlarmLogAccess
        cmd.Parameters.Add("@SpeedAlarmCloseAccess", SqlDbType.Bit).Value = g.SpeedAlarmCloseAccess
        cmd.Parameters.Add("@SpeedAlarmSettingsAccess", SqlDbType.Bit).Value = g.SpeedAlarmSettingsAccess
        cmd.Parameters.Add("@CrewGPSHoverAccess", SqlDbType.Bit).Value = g.CrewGPSHoverAccess
        cmd.Parameters.Add("@CrewGPSNavigationAccess", SqlDbType.Bit).Value = g.CrewGPSNavigationAccess
        cmd.Parameters.Add("@BusDriverManagementAccess", SqlDbType.Bit).Value = g.BusDriverManagementAccess
        cmd.Parameters.Add("@CityTerminalRegistrationAccess", SqlDbType.Bit).Value = g.CityTerminalRegistrationAccess
        cmd.Parameters.Add("@CityTerminalShuttleAccess", SqlDbType.Bit).Value = g.CityTerminalShuttleAccess
    End Sub

    Private Sub AddCoreParameters(ByVal cmd As SqlCommand, ByVal userName As String, ByVal permissionValue As Integer,
                                  ByVal officeValue As Integer, ByVal ttime As String, ByVal grants As UserGrants)
        cmd.Parameters.Add("@Name", SqlDbType.NVarChar, 100).Value = userName
        cmd.Parameters.Add("@TTime", SqlDbType.NVarChar, 20).Value = ttime
        cmd.Parameters.Add("@Per", SqlDbType.Int).Value = permissionValue
        cmd.Parameters.Add("@Office", SqlDbType.Int).Value = officeValue
        AddGrantsParameters(cmd, grants)
    End Sub

    Protected Sub btnSave_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnSave.Click
        Try
            RequireAdminForAction()
            Dim userID As Integer = 0, enteredID As Integer = 0, perm As Integer = 0, office As Integer = 0
            Integer.TryParse(hfUserID.Value, userID)
            If userID = 0 Then
                If Not Integer.TryParse(Convert.ToString(txtUserID.Text).Trim(), enteredID) OrElse enteredID <= 0 Then
                    ShowError("A valid User ID is required for a new user.") : Return
                End If
            Else
                enteredID = userID
            End If
            Dim userName As String = Convert.ToString(txtName.Text).Trim()
            Dim password As String = Convert.ToString(txtPassword.Text)
            Dim ttime As String = Convert.ToString(txtTTime.Text).Trim()
            Integer.TryParse(ddlPermission.SelectedValue, perm)
            Integer.TryParse(ddlOffice.SelectedValue, office)
            If userName = "" OrElse userName.Length > 100 Then ShowError("User Name is required and must not exceed 100 characters.") : Return
            If password.Length > 50 Then ShowError("Password cannot exceed 50 characters.") : Return
            If ttime.Length > 20 Then ShowError("TTime cannot exceed 20 characters.") : Return
            If perm <> 2 AndAlso perm <> 3 AndAlso perm <> 4 AndAlso perm <> 5 AndAlso perm <> 6 Then ShowError("Invalid permission.") : Return
            If office < 1 OrElse office > 3 Then ShowError("Invalid office.") : Return
            If userID = 0 AndAlso password = "" Then ShowError("Password is required for a new user.") : Return
            If userID = 0 AndAlso UserIDExists(enteredID) Then ShowError("User ID already exists.") : Return
            If UserNameExists(userName, userID) Then ShowError("A user with the same name already exists.") : Return
            Dim uploadedPhoto As Byte() = ReadStaffPhotoUpload()
            Dim grants As UserGrants = ReadGrants(perm)
            If userID > 0 Then
                EnsureNotRemovingLastAdmin(userID, perm)
                UpdateUser(userID, userName, password, perm, office, ttime, grants, uploadedPhoto)
                ShowSuccess("User '" & userName & "' was updated.")
            Else
                AddUser(enteredID, userName, password, perm, office, ttime, grants, uploadedPhoto)
                ShowSuccess("User '" & userName & "' was added.")
            End If
            ClearEditor()
            LoadUsers()
        Catch ex As Exception
            ShowError("Unable to save user: " & ex.Message)
        End Try
    End Sub

    Private Sub AddUser(ByVal id As Integer, ByVal userName As String, ByVal password As String, ByVal perm As Integer,
                        ByVal office As Integer, ByVal ttime As String, ByVal grants As UserGrants, ByVal photo As Byte())
        Using con As New SqlConnection(ConnectionString)
            con.Open()
            Using tran As SqlTransaction = con.BeginTransaction()
                Dim identityEnabled As Boolean = False
                Try
                    If IsUserIDIdentity(con, tran) Then
                        Using cmd As New SqlCommand("SET IDENTITY_INSERT dbo.userr ON", con, tran)
                            cmd.ExecuteNonQuery()
                        End Using
                        identityEnabled = True
                    End If
                    Dim sql As String = "INSERT INTO dbo.userr " &
                        "(ID,[Name],ttime,per,[Password],Office,SQLDataToolAccess,BusLocatorAccess,CrewCardAccess,PermanentDeleteAccess," &
                        "RosterViewAccess,RosterAmendAccess,RosterApproveAccess,RosterLogAccess,SmartCrewPlannerAccess,CrewModificationAccess,SpeedAlarmAccess,SpeedAlarmCallAccess,SpeedAlarmLogAccess,SpeedAlarmCloseAccess,SpeedAlarmSettingsAccess,CrewGPSHoverAccess,CrewGPSNavigationAccess,BusDriverManagementAccess,CityTerminalRegistrationAccess,CityTerminalShuttleAccess) " &
                        "VALUES (@ID,@Name,@TTime,@Per,@Password,@Office,@SQLDataToolAccess,@BusLocatorAccess,@CrewCardAccess,@PermanentDeleteAccess," &
                        "@RosterViewAccess,@RosterAmendAccess,@RosterApproveAccess,@RosterLogAccess,@SmartCrewPlannerAccess,@CrewModificationAccess,@SpeedAlarmAccess,@SpeedAlarmCallAccess,@SpeedAlarmLogAccess,@SpeedAlarmCloseAccess,@SpeedAlarmSettingsAccess,@CrewGPSHoverAccess,@CrewGPSNavigationAccess,@BusDriverManagementAccess,@CityTerminalRegistrationAccess,@CityTerminalShuttleAccess)"
                    Using cmd As New SqlCommand(sql, con, tran)
                        AddCoreParameters(cmd, userName, perm, office, ttime, grants)
                        cmd.Parameters.Add("@ID", SqlDbType.Int).Value = id
                        cmd.Parameters.Add("@Password", SqlDbType.NVarChar, 50).Value = password
                        If cmd.ExecuteNonQuery() <> 1 Then Throw New ApplicationException("Insert failed.")
                    End Using
                    If photo IsNot Nothing Then
                        Using photoCmd As New SqlCommand("UPDATE dbo.userr SET UserPhoto=@Photo WHERE ID=@ID", con, tran)
                            photoCmd.Parameters.Add("@Photo", SqlDbType.VarBinary, -1).Value = photo
                            photoCmd.Parameters.Add("@ID", SqlDbType.Int).Value = id
                            If photoCmd.ExecuteNonQuery() <> 1 Then Throw New ApplicationException("Staff photo insert failed.")
                        End Using
                    End If
                    If identityEnabled Then
                        Using cmd As New SqlCommand("SET IDENTITY_INSERT dbo.userr OFF", con, tran)
                            cmd.ExecuteNonQuery()
                        End Using
                        identityEnabled = False
                    End If
                    tran.Commit()
                Catch
                    If identityEnabled Then
                        Try
                            Using cmd As New SqlCommand("SET IDENTITY_INSERT dbo.userr OFF", con, tran)
                                cmd.ExecuteNonQuery()
                            End Using
                        Catch
                        End Try
                    End If
                    Try
                        tran.Rollback()
                    Catch
                    End Try
                    Throw
                End Try
            End Using
        End Using
    End Sub

    Private Sub UpdateUser(ByVal id As Integer, ByVal userName As String, ByVal password As String, ByVal perm As Integer,
                           ByVal office As Integer, ByVal ttime As String, ByVal grants As UserGrants, ByVal photo As Byte())
        Dim sql As String = "UPDATE dbo.userr SET [Name]=@Name,ttime=@TTime,per=@Per,Office=@Office," &
            "SQLDataToolAccess=@SQLDataToolAccess,BusLocatorAccess=@BusLocatorAccess,CrewCardAccess=@CrewCardAccess," &
            "PermanentDeleteAccess=@PermanentDeleteAccess,RosterViewAccess=@RosterViewAccess," &
            "RosterAmendAccess=@RosterAmendAccess,RosterApproveAccess=@RosterApproveAccess," &
            "RosterLogAccess=@RosterLogAccess,SmartCrewPlannerAccess=@SmartCrewPlannerAccess," &
            "CrewModificationAccess=@CrewModificationAccess,SpeedAlarmAccess=@SpeedAlarmAccess,SpeedAlarmCallAccess=@SpeedAlarmCallAccess,SpeedAlarmLogAccess=@SpeedAlarmLogAccess,SpeedAlarmCloseAccess=@SpeedAlarmCloseAccess,SpeedAlarmSettingsAccess=@SpeedAlarmSettingsAccess,CrewGPSHoverAccess=@CrewGPSHoverAccess,CrewGPSNavigationAccess=@CrewGPSNavigationAccess,BusDriverManagementAccess=@BusDriverManagementAccess,CityTerminalRegistrationAccess=@CityTerminalRegistrationAccess,CityTerminalShuttleAccess=@CityTerminalShuttleAccess "
        If password <> "" Then sql &= ",[Password]=@Password "
        If photo IsNot Nothing Then sql &= ",UserPhoto=@Photo "
        sql &= "WHERE ID=@ID"
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand(sql, con)
                AddCoreParameters(cmd, userName, perm, office, ttime, grants)
                If password <> "" Then cmd.Parameters.Add("@Password", SqlDbType.NVarChar, 50).Value = password
                If photo IsNot Nothing Then cmd.Parameters.Add("@Photo", SqlDbType.VarBinary, -1).Value = photo
                cmd.Parameters.Add("@ID", SqlDbType.Int).Value = id
                con.Open()
                If cmd.ExecuteNonQuery() <> 1 Then Throw New ApplicationException("The selected user no longer exists.")
            End Using
        End Using
    End Sub

    Private Function IsUserIDIdentity(ByVal con As SqlConnection, ByVal tran As SqlTransaction) As Boolean
        Using cmd As New SqlCommand("SELECT COLUMNPROPERTY(OBJECT_ID(N'dbo.userr'),N'ID','IsIdentity')", con, tran)
            Dim value As Object = cmd.ExecuteScalar()
            Return value IsNot Nothing AndAlso value IsNot DBNull.Value AndAlso Convert.ToInt32(value) = 1
        End Using
    End Function
    Private Function UserIDExists(ByVal id As Integer) As Boolean
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand("SELECT COUNT(*) FROM dbo.userr WHERE ID=@ID", con)
                cmd.Parameters.Add("@ID", SqlDbType.Int).Value = id
                con.Open()
                Return Convert.ToInt32(cmd.ExecuteScalar()) > 0
            End Using
        End Using
    End Function
    Private Function UserNameExists(ByVal userName As String, ByVal excludedID As Integer) As Boolean
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand("SELECT COUNT(*) FROM dbo.userr WHERE UPPER(LTRIM(RTRIM(ISNULL([Name],N''))))=UPPER(LTRIM(RTRIM(@Name))) AND ID<>@ID", con)
                cmd.Parameters.Add("@Name", SqlDbType.NVarChar, 100).Value = userName
                cmd.Parameters.Add("@ID", SqlDbType.Int).Value = excludedID
                con.Open()
                Return Convert.ToInt32(cmd.ExecuteScalar()) > 0
            End Using
        End Using
    End Function
    Private Sub EnsureNotRemovingLastAdmin(ByVal id As Integer, ByVal newPermission As Integer)
        If newPermission = 3 Then Return
        Using con As New SqlConnection(ConnectionString)
            con.Open()
            Using cmd As New SqlCommand("SELECT ISNULL(per,0) FROM dbo.userr WHERE ID=@ID", con)
                cmd.Parameters.Add("@ID", SqlDbType.Int).Value = id
                If Convert.ToInt32(cmd.ExecuteScalar()) <> 3 Then Return
            End Using
            Using cmd As New SqlCommand("SELECT COUNT(*) FROM dbo.userr WHERE per=3", con)
                If Convert.ToInt32(cmd.ExecuteScalar()) <= 1 Then Throw New ApplicationException("The last administrator cannot be changed to another permission.")
            End Using
        End Using
    End Sub

    Protected Sub gvUsers_RowCommand(ByVal sender As Object, ByVal e As GridViewCommandEventArgs) Handles gvUsers.RowCommand
        Try
            RequireAdminForAction()
            Dim id As Integer = 0
            If Not Integer.TryParse(Convert.ToString(e.CommandArgument), id) Then Return
            If e.CommandName = "EditUser" Then
                LoadUserForEdit(id)
            ElseIf e.CommandName = "DeleteUser" Then
                DeleteUser(id)
                ClearEditor()
                LoadUsers()
            End If
        Catch ex As Exception
            ShowError("Unable to process user action: " & ex.Message)
        End Try
    End Sub

    Private Sub LoadUserForEdit(ByVal id As Integer)
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand(
                "SELECT TOP 1 ID,[Name],ttime,per,Office," &
                "ISNULL(SQLDataToolAccess,0) AS SQLDataToolAccess,ISNULL(BusLocatorAccess,0) AS BusLocatorAccess," &
                "ISNULL(CrewCardAccess,0) AS CrewCardAccess,ISNULL(PermanentDeleteAccess,0) AS PermanentDeleteAccess," &
                "ISNULL(RosterViewAccess,0) AS RosterViewAccess,ISNULL(RosterAmendAccess,0) AS RosterAmendAccess," &
                "ISNULL(RosterApproveAccess,0) AS RosterApproveAccess,ISNULL(RosterLogAccess,0) AS RosterLogAccess," &
                "ISNULL(SmartCrewPlannerAccess,0) AS SmartCrewPlannerAccess," &
                "ISNULL(CrewModificationAccess,0) AS CrewModificationAccess," &
                "ISNULL(SpeedAlarmAccess,0) AS SpeedAlarmAccess,ISNULL(SpeedAlarmCallAccess,0) AS SpeedAlarmCallAccess,ISNULL(SpeedAlarmLogAccess,0) AS SpeedAlarmLogAccess,ISNULL(SpeedAlarmCloseAccess,0) AS SpeedAlarmCloseAccess,ISNULL(SpeedAlarmSettingsAccess,0) AS SpeedAlarmSettingsAccess,ISNULL(CrewGPSHoverAccess,0) AS CrewGPSHoverAccess,ISNULL(CrewGPSNavigationAccess,0) AS CrewGPSNavigationAccess,ISNULL(BusDriverManagementAccess,0) AS BusDriverManagementAccess,ISNULL(CityTerminalRegistrationAccess,0) AS CityTerminalRegistrationAccess,ISNULL(CityTerminalShuttleAccess,0) AS CityTerminalShuttleAccess," &
                "ISNULL([Password],N'') AS ExistingPassword FROM dbo.userr WHERE ID=@ID", con)
                cmd.Parameters.Add("@ID", SqlDbType.Int).Value = id
                con.Open()
                Using r As SqlDataReader = cmd.ExecuteReader()
                    If Not r.Read() Then Throw New ApplicationException("The selected user was not found.")
                    hfUserID.Value = Convert.ToString(r("ID"))
                    txtUserID.Text = hfUserID.Value
                    txtUserID.ReadOnly = True
                    txtName.Text = Convert.ToString(r("Name")).Trim()
                    txtTTime.Text = Convert.ToString(r("ttime")).Trim()
                    ddlPermission.SelectedValue = Convert.ToString(r("per"))
                    ddlOffice.SelectedValue = Convert.ToString(r("Office"))
                    chkSQLDataToolAccess.Checked = Convert.ToBoolean(r("SQLDataToolAccess"))
                    chkBusLocatorAccess.Checked = Convert.ToBoolean(r("BusLocatorAccess"))
                    chkCrewCardAccess.Checked = Convert.ToBoolean(r("CrewCardAccess"))
                    chkPermanentDeleteAccess.Checked = Convert.ToBoolean(r("PermanentDeleteAccess"))
                    chkRosterViewAccess.Checked = Convert.ToBoolean(r("RosterViewAccess"))
                    chkRosterAmendAccess.Checked = Convert.ToBoolean(r("RosterAmendAccess"))
                    chkRosterApproveAccess.Checked = Convert.ToBoolean(r("RosterApproveAccess"))
                    chkRosterLogAccess.Checked = Convert.ToBoolean(r("RosterLogAccess"))
                    chkSmartCrewPlannerAccess.Checked = Convert.ToBoolean(r("SmartCrewPlannerAccess"))
                    chkCrewModificationAccess.Checked = Convert.ToBoolean(r("CrewModificationAccess"))
                    chkSpeedAlarmAccess.Checked = Convert.ToBoolean(r("SpeedAlarmAccess"))
                    chkSpeedAlarmCallAccess.Checked = Convert.ToBoolean(r("SpeedAlarmCallAccess"))
                    chkSpeedAlarmLogAccess.Checked = Convert.ToBoolean(r("SpeedAlarmLogAccess"))
                    chkSpeedAlarmCloseAccess.Checked = Convert.ToBoolean(r("SpeedAlarmCloseAccess"))
                    chkSpeedAlarmSettingsAccess.Checked = Convert.ToBoolean(r("SpeedAlarmSettingsAccess"))
                    chkCrewGPSHoverAccess.Checked = Convert.ToBoolean(r("CrewGPSHoverAccess"))
                    chkCrewGPSNavigationAccess.Checked = Convert.ToBoolean(r("CrewGPSNavigationAccess"))
                    chkBusDriverManagementAccess.Checked = Convert.ToBoolean(r("BusDriverManagementAccess"))
                    chkCityTerminalRegistrationAccess.Checked = Convert.ToBoolean(r("CityTerminalRegistrationAccess"))
                    chkCityTerminalShuttleAccess.Checked = Convert.ToBoolean(r("CityTerminalShuttleAccess"))
                    txtPassword.Text = ""
                    txtExistingPassword.Text = Convert.ToString(r("ExistingPassword"))
                    pnlExistingPassword.Visible = True
                    pnlMobileLoginToken.Visible = (Convert.ToInt32(r("per")) = 6)
                    lblMobileTokenCode.Text = "------"
                    lblEditorTitle.Text = "Edit User"
                    btnSave.Text = "Update User"
                    lblSelectedUser.Text = " | Editing: " & Server.HtmlEncode(txtName.Text)
                End Using
            End Using
        End Using
        LoadStaffPhotoPreview(id)
        ClientScript.RegisterStartupScript(Me.GetType(), "grantState", "updateGrantStates();", True)
    End Sub

    Private Sub DeleteUser(ByVal id As Integer)
        Using con As New SqlConnection(ConnectionString)
            con.Open()
            Using tran As SqlTransaction = con.BeginTransaction(IsolationLevel.Serializable)
                Try
                    Dim p As Integer, userName As String
                    Using cmd As New SqlCommand("SELECT TOP 1 [Name],ISNULL(per,0) AS per FROM dbo.userr WITH(UPDLOCK,HOLDLOCK) WHERE ID=@ID", con, tran)
                        cmd.Parameters.Add("@ID", SqlDbType.Int).Value = id
                        Using r As SqlDataReader = cmd.ExecuteReader()
                            If Not r.Read() Then Throw New ApplicationException("The selected user was not found.")
                            userName = Convert.ToString(r("Name")).Trim()
                            p = Convert.ToInt32(r("per"))
                        End Using
                    End Using
                    If p = 3 Then
                        Using cmd As New SqlCommand("SELECT COUNT(*) FROM dbo.userr WITH(UPDLOCK,HOLDLOCK) WHERE per=3", con, tran)
                            If Convert.ToInt32(cmd.ExecuteScalar()) <= 1 Then Throw New ApplicationException("The last administrator cannot be deleted.")
                        End Using
                    End If
                    Using cmd As New SqlCommand("DELETE FROM dbo.userr WHERE ID=@ID", con, tran)
                        cmd.Parameters.Add("@ID", SqlDbType.Int).Value = id
                        If cmd.ExecuteNonQuery() <> 1 Then Throw New ApplicationException("The selected user was not deleted.")
                    End Using
                    tran.Commit()
                    ShowSuccess("User '" & userName & "' was deleted.")
                Catch
                    tran.Rollback()
                    Throw
                End Try
            End Using
        End Using
    End Sub

    Protected Sub btnClear_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnClear.Click
        ClearEditor() : ClearMessage()
    End Sub
    Protected Sub ddlUserTypeFilter_SelectedIndexChanged(ByVal sender As Object, ByVal e As EventArgs) Handles ddlUserTypeFilter.SelectedIndexChanged
        LoadUsers()
    End Sub

    Protected Sub btnSearch_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnSearch.Click
        LoadUsers()
    End Sub
    Protected Sub btnShowAll_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnShowAll.Click
        txtSearch.Text = ""
        ddlUserTypeFilter.SelectedValue = ""
        LoadUsers()
    End Sub
    Protected Sub btnIssueMobileToken_Click(ByVal sender As Object, ByVal e As EventArgs)
        ClearMessage()
        Try
            RequireAdminForAction()

            Dim userId As Integer = 0
            If Not Integer.TryParse(hfUserID.Value.Trim(), userId) OrElse userId <= 0 Then
                ShowError("Select and save a Mobile Driver user before issuing a login token.")
                Return
            End If

            Dim issuedCode As Integer = 0
            Using con As New SqlConnection(ConnectionString)
                con.Open()
                Using tran As SqlTransaction = con.BeginTransaction(IsolationLevel.Serializable)
                    Using userCheck As New SqlCommand("SELECT COUNT(*) FROM dbo.userr WHERE ID=@UserID AND per=6", con, tran)
                        userCheck.Parameters.Add("@UserID", SqlDbType.Int).Value = userId
                        If Convert.ToInt32(userCheck.ExecuteScalar()) = 0 Then
                            tran.Rollback()
                            ShowError("Login tokens can only be issued for Mobile Driver (6) accounts.")
                            Return
                        End If
                    End Using

                    Using retireCmd As New SqlCommand(
                        "UPDATE dbo.LoginAuth SET used=1 WHERE used=0 AND ([user]=@UserID OR [datetime] < DATEADD(MINUTE,-1,GETDATE()))", con, tran)
                        retireCmd.Parameters.Add("@UserID", SqlDbType.Int).Value = userId
                        retireCmd.ExecuteNonQuery()
                    End Using

                    Dim rngBytes(3) As Byte
                    Using rng As System.Security.Cryptography.RandomNumberGenerator = System.Security.Cryptography.RandomNumberGenerator.Create()
                        Do
                            rng.GetBytes(rngBytes)
                            Dim value As Integer = Math.Abs(BitConverter.ToInt32(rngBytes, 0)) Mod 900000
                            issuedCode = 100000 + value
                            Using codeCheck As New SqlCommand(
                                "SELECT COUNT(*) FROM dbo.LoginAuth WITH (UPDLOCK,HOLDLOCK) WHERE code=@Code AND used=0 AND [datetime] >= DATEADD(MINUTE,-1,GETDATE())", con, tran)
                                codeCheck.Parameters.Add("@Code", SqlDbType.Int).Value = issuedCode
                                If Convert.ToInt32(codeCheck.ExecuteScalar()) = 0 Then Exit Do
                            End Using
                        Loop
                    End Using

                    Using insertCmd As New SqlCommand(
                        "INSERT INTO dbo.LoginAuth (code,[datetime],[user],used) VALUES (@Code,GETDATE(),@UserID,0)", con, tran)
                        insertCmd.Parameters.Add("@Code", SqlDbType.Int).Value = issuedCode
                        insertCmd.Parameters.Add("@UserID", SqlDbType.Int).Value = userId
                        insertCmd.ExecuteNonQuery()
                    End Using

                    tran.Commit()
                End Using
            End Using

            pnlMobileLoginToken.Visible = True
            lblMobileTokenCode.Text = issuedCode.ToString("000000")
            ShowSuccess("Mobile login token issued for user #" & userId.ToString() & ". Valid for 1 minute.")
            ClientScript.RegisterStartupScript(Me.GetType(), "mobileTokenCountdown", "window.addEventListener('load',function(){showEditor('account');startMobileTokenCountdown(60);});", True)
        Catch ex As Exception
            ShowError("Unable to issue mobile login token: " & ex.Message)
        End Try
    End Sub

    Private Sub ClearEditor()
        imgUserPhoto.Visible = False : imgUserPhoto.ImageUrl = ""
        lblUserNoPhoto.Visible = True : btnRemoveUserPhoto.Visible = False
        hfUserID.Value = "" : txtUserID.Text = "" : txtUserID.ReadOnly = False
        txtName.Text = "" : txtPassword.Text = "" : txtExistingPassword.Text = ""
        pnlExistingPassword.Visible = False : pnlMobileLoginToken.Visible = False : lblMobileTokenCode.Text = "------" : txtTTime.Text = ""
        chkSQLDataToolAccess.Checked = False : chkBusLocatorAccess.Checked = False
        chkCrewCardAccess.Checked = False : chkPermanentDeleteAccess.Checked = False
        chkRosterViewAccess.Checked = False : chkRosterAmendAccess.Checked = False
        chkRosterApproveAccess.Checked = False : chkRosterLogAccess.Checked = False
        chkSmartCrewPlannerAccess.Checked = False : chkCrewModificationAccess.Checked = False
        chkSpeedAlarmAccess.Checked = False
        chkSpeedAlarmCallAccess.Checked = False
        chkSpeedAlarmLogAccess.Checked = False
        chkSpeedAlarmCloseAccess.Checked = False
        chkSpeedAlarmSettingsAccess.Checked = False
        chkCrewGPSHoverAccess.Checked = False
        chkCrewGPSNavigationAccess.Checked = False
        chkBusDriverManagementAccess.Checked = False
        chkCityTerminalRegistrationAccess.Checked = False
        chkCityTerminalShuttleAccess.Checked = False
        ddlPermission.SelectedValue = "2" : ddlOffice.SelectedValue = "1"
        lblEditorTitle.Text = "Add New User" : btnSave.Text = "Add User" : lblSelectedUser.Text = ""
    End Sub
    Private Sub ShowSuccess(ByVal message As String)
        lblMessage.Text = Server.HtmlEncode(message) : lblMessage.CssClass = "message success"
    End Sub
    Private Sub ShowError(ByVal message As String)
        lblMessage.Text = Server.HtmlEncode(message) : lblMessage.CssClass = "message error"
    End Sub
    Private Sub ClearMessage()
        lblMessage.Text = "" : lblMessage.CssClass = "message"
    End Sub
    Public Function JavaScriptEncode(ByVal value As String) As String
        Return HttpUtility.JavaScriptStringEncode(Convert.ToString(value))
    End Function
    ' Staff photos are stored only in dbo.userr.UserPhoto, never in crew tables.
    Private Function ReadStaffPhotoUpload() As Byte()
        If fuUserPhoto Is Nothing OrElse Not fuUserPhoto.HasFile Then Return Nothing
        Const maxBytes As Integer = 3 * 1024 * 1024
        Dim upload As HttpPostedFile = fuUserPhoto.PostedFile
        If upload.ContentLength <= 0 OrElse upload.ContentLength > maxBytes Then
            Throw New ApplicationException("Staff photo must be between 1 byte and 3 MB.")
        End If
        Dim ext As String = System.IO.Path.GetExtension(fuUserPhoto.FileName).ToLowerInvariant()
        If ext <> ".jpg" AndAlso ext <> ".jpeg" AndAlso ext <> ".png" Then
            Throw New ApplicationException("Select a JPG or PNG staff photo.")
        End If
        Dim bytes(upload.ContentLength - 1) As Byte
        Using reader As New System.IO.BinaryReader(upload.InputStream)
            bytes = reader.ReadBytes(upload.ContentLength)
        End Using
        Dim png As Boolean = bytes.Length >= 8 AndAlso bytes(0) = &H89 AndAlso bytes(1) = &H50 AndAlso bytes(2) = &H4E AndAlso bytes(3) = &H47 AndAlso bytes(4) = &HD AndAlso bytes(5) = &HA AndAlso bytes(6) = &H1A AndAlso bytes(7) = &HA
        Dim jpg As Boolean = bytes.Length >= 3 AndAlso bytes(0) = &HFF AndAlso bytes(1) = &HD8 AndAlso bytes(2) = &HFF
        If Not ((ext = ".png" AndAlso png) OrElse (ext <> ".png" AndAlso jpg)) Then
            Throw New ApplicationException("The selected file is not a valid JPG or PNG photo.")
        End If
        Return bytes
    End Function
    Private Sub LoadStaffPhotoPreview(ByVal id As Integer)
        imgUserPhoto.Visible = False
        imgUserPhoto.ImageUrl = ""
        lblUserNoPhoto.Visible = True
        btnRemoveUserPhoto.Visible = False
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand("SELECT UserPhoto FROM dbo.userr WHERE ID=@ID", con)
                cmd.Parameters.Add("@ID", SqlDbType.Int).Value = id
                con.Open()
                Dim result As Object = cmd.ExecuteScalar()
                If result Is Nothing OrElse result Is DBNull.Value Then Return
                Dim bytes As Byte() = DirectCast(result, Byte())
                If bytes.Length < 3 Then Return
                Dim png As Boolean = bytes.Length >= 8 AndAlso bytes(0) = &H89 AndAlso bytes(1) = &H50 AndAlso bytes(2) = &H4E AndAlso bytes(3) = &H47
                Dim jpg As Boolean = bytes(0) = &HFF AndAlso bytes(1) = &HD8 AndAlso bytes(2) = &HFF
                If Not png AndAlso Not jpg Then Return
                imgUserPhoto.ImageUrl = "data:image/" & If(png, "png", "jpeg") & ";base64," & Convert.ToBase64String(bytes)
                imgUserPhoto.Visible = True
                lblUserNoPhoto.Visible = False
                btnRemoveUserPhoto.Visible = True
            End Using
        End Using
    End Sub
    Protected Sub btnRemoveUserPhoto_Click(ByVal sender As Object, ByVal e As EventArgs)
        Try
            RequireAdminForAction()
            Dim id As Integer
            If Not Integer.TryParse(hfUserID.Value, id) OrElse id <= 0 Then
                Throw New ApplicationException("Choose an existing staff user before removing a photo.")
            End If
            Using con As New SqlConnection(ConnectionString)
                Using cmd As New SqlCommand("UPDATE dbo.userr SET UserPhoto=NULL WHERE ID=@ID", con)
                    cmd.Parameters.Add("@ID", SqlDbType.Int).Value = id
                    con.Open()
                    If cmd.ExecuteNonQuery() <> 1 Then Throw New ApplicationException("User not found.")
                End Using
            End Using
            LoadStaffPhotoPreview(id)
            ShowSuccess("Staff profile photo removed.")
        Catch ex As Exception
            ShowError("Unable to remove staff photo: " & ex.Message)
        End Try
    End Sub
End Class
