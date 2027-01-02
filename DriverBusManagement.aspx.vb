Imports System
Imports System.Configuration
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Globalization
Imports System.Web
Imports System.Web.UI
Imports System.Web.UI.WebControls

Partial Public Class DriverBusManagement
    Inherits Page

    Private Const FleetLocatorKey As String = "9999"

    Private ReadOnly Property ConnectionString As String
        Get
            Dim setting As ConnectionStringSettings = ConfigurationManager.ConnectionStrings("constr")
            If setting Is Nothing Then setting = ConfigurationManager.ConnectionStrings("conStr")
            If setting Is Nothing Then Throw New ApplicationException("TMS connection string constr is missing from Web.config.")
            Return setting.ConnectionString
        End Get
    End Property

    Private ReadOnly Property IsAdmin As Boolean
        Get
            Return Convert.ToString(Session("per")) = "3"
        End Get
    End Property

    Private ReadOnly Property HasSession As Boolean
        Get
            Dim permissionValue As Integer
            Return Session("per") IsNot Nothing AndAlso Integer.TryParse(Convert.ToString(Session("per")), permissionValue)
        End Get
    End Property

    Private Property CurrentSection As String
        Get
            Dim section As String = TryCast(ViewState("CurrentSection"), String)
            If section = "DRIVER" Then Return section
            Return "BUS"
        End Get
        Set(ByVal value As String)
            ViewState("CurrentSection") = value
        End Set
    End Property

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        Response.ContentEncoding = System.Text.Encoding.UTF8
        Response.Charset = "utf-8"
        If Not HasManagementGrant() Then
            Response.StatusCode = 403
            Response.TrySkipIisCustomErrors = True
            Response.Clear()
            Response.Write("<!doctype html><html><head><meta charset='utf-8'></head><body style='font:14px Tahoma,Arial;background:#f3f6fa;padding:35px'><div style='max-width:520px;margin:auto;background:white;padding:25px;border:1px solid #d2dce6;border-radius:10px'><h2>Access Denied</h2><p>Bus &amp; Driver Management permission is required. Contact your TMS administrator.</p></div></body></html>")
            Response.End()
            Return
        End If
        If Not IsPostBack Then
            CurrentSection = "BUS"
            txtAssignmentDate.Text = DateTime.Today.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
            DisplaySection()
            If IsAdmin Then BindMobileAccountOptions(ddlMobileAccountAdd, 0, Nothing)
            If IsAdmin Then LoadGlobalLocator()
            BindRecords()
        Else
            DisplaySection()
        End If
    End Sub

    Private Function HasManagementGrant() As Boolean
        Dim uid As Integer, role As Integer
        If Not HasSession OrElse Not Integer.TryParse(Convert.ToString(Session("UserID")), uid) OrElse uid <= 0 OrElse Not Integer.TryParse(Convert.ToString(Session("per")), role) Then Return False
        Try
            Using con As New SqlConnection(ConnectionString)
                Using cmd As New SqlCommand("SELECT COUNT(*) FROM dbo.userr WHERE ID=@id AND per=@role AND (per=3 OR (per IN (2,4,5) AND BusDriverManagementAccess=1))", con)
                    cmd.Parameters.Add("@id", SqlDbType.Int).Value = uid
                    cmd.Parameters.Add("@role", SqlDbType.Int).Value = role
                    con.Open()
                    Return Convert.ToInt32(cmd.ExecuteScalar()) = 1
                End Using
            End Using
        Catch
            Return False
        End Try
    End Function
    Private Sub RequireSignedIn()
        If Not HasManagementGrant() Then Throw New UnauthorizedAccessException("Bus & Driver Management permission required.")
    End Sub

    Private Sub RequireAdmin()
        RequireSignedIn()
        If Not IsAdmin Then Throw New UnauthorizedAccessException("Only TMS administrators may perform this action.")
    End Sub

    Private Sub DisplaySection()
        Dim mode As String = CurrentSection
        pnlGPS.Visible = IsAdmin AndAlso mode = "BUS"
        pnlBusAdd.Visible = (mode = "BUS")
        pnlDriverAdd.Visible = (mode = "DRIVER")
        pnlBusLocatorAdd.Visible = IsAdmin AndAlso mode = "BUS"
        pnlMobileAccountAdd.Visible = IsAdmin AndAlso mode = "BUS"
        pnlEditBus.Visible = (mode = "BUS")
        pnlEditDriver.Visible = (mode = "DRIVER")
        pnlEditLocator.Visible = IsAdmin AndAlso mode = "BUS"
        pnlMobileAccountEdit.Visible = IsAdmin AndAlso mode = "BUS"
        lblAddTitle.Text = If(mode = "DRIVER", "Add New Driver", "Add New Bus")
        lblListTitle.Text = If(mode = "DRIVER", "Driver Records", "Bus Records")
        btnAdd.Text = If(mode = "DRIVER", "Add Driver", "Add Bus")
        btnShowAdd.Text = If(mode = "DRIVER", "+ Add New Driver", "+ Add New Bus")
        gvRecords.Columns(0).Visible = (mode = "BUS")
        gvRecords.Columns(1).Visible = (mode = "BUS")
        gvRecords.Columns(2).Visible = (mode = "DRIVER")
        gvRecords.Columns(3).Visible = IsAdmin AndAlso mode = "BUS"
        gvRecords.Columns(4).Visible = (mode = "DRIVER")
        gvRecords.Columns(5).Visible = (mode = "BUS")
        lblEditEntity.Text = If(mode = "DRIVER", "Driver", "Bus")
        lnkBuses.CssClass = "tab" & If(mode = "BUS", " active", "")
        lnkDrivers.CssClass = "tab" & If(mode = "DRIVER", " active", "")
    End Sub

    Private Sub BindMobileAccountOptions(ByVal list As DropDownList,
                                         ByVal busId As Integer,
                                         ByVal selectedUserId As Integer?)
        list.Items.Clear()
        list.Items.Add(New ListItem("No mobile account linked", ""))

        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand(
                "SELECT u.ID,LTRIM(RTRIM(u.[Name])) AS [Name] " &
                "FROM dbo.userr AS u " &
                "WHERE u.per=6 AND NULLIF(LTRIM(RTRIM(ISNULL(u.[Name],N''))),N'') IS NOT NULL " &
                "AND NOT EXISTS (SELECT 1 FROM dbo.MobileBusDriverAccounts AS assigned " &
                "WHERE assigned.UserID=u.ID AND assigned.BusID<>@BusID) " &
                "ORDER BY u.[Name],u.ID", con)
                cmd.Parameters.Add("@BusID", SqlDbType.Int).Value = busId
                con.Open()
                Using reader As SqlDataReader = cmd.ExecuteReader()
                    While reader.Read()
                        Dim name As String = Convert.ToString(reader("Name")).Trim()
                        Dim id As String = Convert.ToString(reader("ID"), CultureInfo.InvariantCulture)
                        list.Items.Add(New ListItem(name, id))
                    End While
                End Using
            End Using
        End Using

        If selectedUserId.HasValue AndAlso list.Items.FindByValue(
            selectedUserId.Value.ToString(CultureInfo.InvariantCulture)) IsNot Nothing Then
            list.SelectedValue = selectedUserId.Value.ToString(CultureInfo.InvariantCulture)
        End If
    End Sub

    Private Function ReadMobileAccountId(ByVal busId As Integer) As Integer?
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand(
                "SELECT TOP 1 UserID FROM dbo.MobileBusDriverAccounts WHERE BusID=@BusID", con)
                cmd.Parameters.Add("@BusID", SqlDbType.Int).Value = busId
                con.Open()
                Dim value As Object = cmd.ExecuteScalar()
                If value Is Nothing OrElse value Is DBNull.Value Then Return Nothing
                Return Convert.ToInt32(value, CultureInfo.InvariantCulture)
            End Using
        End Using
    End Function

    Private Sub SaveMobileAccount(ByVal con As SqlConnection,
                                  ByVal tran As SqlTransaction,
                                  ByVal busId As Integer,
                                  ByVal selectedValue As String,
                                  ByVal actorId As Integer)
        If String.IsNullOrWhiteSpace(selectedValue) Then
            Using delete As New SqlCommand(
                "DELETE FROM dbo.MobileBusDriverAccounts WHERE BusID=@BusID", con, tran)
                delete.Parameters.Add("@BusID", SqlDbType.Int).Value = busId
                delete.ExecuteNonQuery()
            End Using
            Return
        End If
        Dim userId As Integer
        If Not Integer.TryParse(selectedValue, userId) OrElse userId <= 0 Then
            Throw New ApplicationException("Select a valid mobile account.")
        End If
        Using cmd As New SqlCommand(
            "SELECT COUNT(*) FROM dbo.userr AS u " &
            "WHERE u.ID=@UserID AND u.per=6 " &
            "AND NULLIF(LTRIM(RTRIM(ISNULL(u.[Name],N''))),N'') IS NOT NULL " &
            "AND NOT EXISTS (SELECT 1 FROM dbo.MobileBusDriverAccounts AS assigned " &
            "WHERE assigned.UserID=u.ID AND assigned.BusID<>@BusID)", con, tran)
            cmd.Parameters.Add("@UserID", SqlDbType.Int).Value = userId
            cmd.Parameters.Add("@BusID", SqlDbType.Int).Value = busId
            If Convert.ToInt32(cmd.ExecuteScalar(), CultureInfo.InvariantCulture) <> 1 Then
                Throw New ApplicationException("That account is not an available Mobile Driver account.")
            End If
        End Using
        Using cmd As New SqlCommand(
            "UPDATE dbo.MobileBusDriverAccounts " &
            "SET UserID=@UserID,LinkedAt=SYSDATETIME(),LinkedBy=@ActorID WHERE BusID=@BusID; " &
            "IF @@ROWCOUNT=0 INSERT INTO dbo.MobileBusDriverAccounts(BusID,UserID,LinkedBy) " &
            "VALUES(@BusID,@UserID,@ActorID);", con, tran)
            cmd.Parameters.Add("@UserID", SqlDbType.Int).Value = userId
            cmd.Parameters.Add("@BusID", SqlDbType.Int).Value = busId
            cmd.Parameters.Add("@ActorID", SqlDbType.Int).Value = actorId
            cmd.ExecuteNonQuery()
        End Using
    End Sub

    Private Sub ChangeSection(ByVal value As String)
        RequireSignedIn()
        If value <> "BUS" AndAlso value <> "DRIVER" Then Throw New ApplicationException("Invalid management section.")
        CurrentSection = value
        pnlEdit.Visible = False
        pnlAdd.Visible = False
        txtSearch.Text = ""
        HideMessage()
        DisplaySection()
        If value = "BUS" AndAlso IsAdmin Then LoadGlobalLocator()
        BindRecords()
    End Sub

    Protected Sub lnkBuses_Click(ByVal sender As Object, ByVal e As EventArgs)
        ChangeSection("BUS")
    End Sub
    Protected Sub lnkDrivers_Click(ByVal sender As Object, ByVal e As EventArgs)
        ChangeSection("DRIVER")
    End Sub

    ' The office shown in the grid is calculated in memory from FullRoster for the
    ' selected date. No database write is performed by this calculation.
    Private Function SelectedRosterDate() As DateTime
        Dim result As DateTime
        Dim raw As String = txtAssignmentDate.Text.Trim()
        If Not DateTime.TryParseExact(raw, "dd/MM/yyyy", CultureInfo.InvariantCulture,
                                      DateTimeStyles.None, result) Then
            Throw New ApplicationException("Enter the assignment date in dd/MM/yyyy format, for example 17/11/2026.")
        End If
        Return result.Date
    End Function

    Private Function NormalizeKey(ByVal raw As Object) As String
        Dim value As String = SafeValue(raw).ToUpperInvariant()
        ' Ignore spaces, but preserve the dash in full bus plates.
        Return System.Text.RegularExpressions.Regex.Replace(value, "\s+", "")
    End Function

    Private Function BusRosterMatch(ByVal rosterBus As String, ByVal plate As String,
                                    ByVal busNumber As Integer?) As Boolean
        If rosterBus = "" Then Return False
        If plate <> "" AndAlso String.Equals(rosterBus, plate, StringComparison.OrdinalIgnoreCase) Then Return True
        ' Bus column may contain the last three digits instead of the plate.
        ' Never use suffix matching on a full plate: it could match another bus.
        If busNumber.HasValue AndAlso System.Text.RegularExpressions.Regex.IsMatch(rosterBus, "^\d{1,3}$") Then
            Dim numericBus As Integer
            Return Integer.TryParse(rosterBus, numericBus) AndAlso numericBus = busNumber.Value
        End If
        Return False
    End Function

    ' SQL Server 2008-compatible roster retrieval. FullRoster.FDate is NVARCHAR.
    ' Filter by text date patterns, then validate the date in VB.NET.
    ' This avoids TRY_CONVERT, which older SQL Server versions do not support.
    Private Function GetRosterCounts(ByVal assignmentDate As DateTime) As DataTable
        Dim result As New DataTable()
        result.Columns.Add("RosterBus", GetType(String))
        result.Columns.Add("RosterDriver", GetType(String))
        result.Columns.Add("Area", GetType(Integer))
        result.Columns.Add("CrewCount", GetType(Long))

        Dim datePrefixes As New System.Collections.Generic.List(Of String)()
        Dim patterns As String() = {"dd/MM/yyyy", "d/M/yyyy", "dd/M/yyyy", "d/MM/yyyy", _
                                    "dd-MM-yyyy", "d-M-yyyy", "dd-M-yyyy", "d-MM-yyyy", _
                                    "yyyy-MM-dd", "yyyy/MM/dd"}
        For Each fmt As String In patterns
            Dim prefix As String = assignmentDate.ToString(fmt, CultureInfo.InvariantCulture)
            If Not datePrefixes.Contains(prefix) Then datePrefixes.Add(prefix)
        Next

        Dim filters As New System.Text.StringBuilder()
        Dim sql As String
        For i As Integer = 0 To datePrefixes.Count - 1
            If i > 0 Then filters.Append(" OR ")
            filters.Append("LTRIM(RTRIM([FDate])) LIKE @DatePrefix" & i.ToString(CultureInfo.InvariantCulture) & " + N'%'")
        Next
        sql = "SELECT [FDate], LTRIM(RTRIM(ISNULL([Bus],N''))) AS RosterBus, " & _
              "LTRIM(RTRIM(ISNULL([Driver],N''))) AS RosterDriver, " & _
              "[Area], COUNT_BIG(*) AS CrewCount " & _
              "FROM dbo.FullRoster WHERE [Area] IN (1,2) AND (" & filters.ToString() & ") " & _
              "GROUP BY [FDate], LTRIM(RTRIM(ISNULL([Bus],N''))), " & _
              "LTRIM(RTRIM(ISNULL([Driver],N''))), [Area]"

        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand(sql, con)
                For i As Integer = 0 To datePrefixes.Count - 1
                    cmd.Parameters.Add("@DatePrefix" & i.ToString(CultureInfo.InvariantCulture), _
                                       SqlDbType.NVarChar, 20).Value = datePrefixes(i)
                Next
                cmd.CommandTimeout = 60
                Using da As New SqlDataAdapter(cmd)
                    Dim raw As New DataTable()
                    da.Fill(raw)
                    For Each r As DataRow In raw.Rows
                        Dim parsed As DateTime
                        If TryParseRosterDate(SafeValue(r("FDate")), parsed) AndAlso _
                           parsed.Date = assignmentDate.Date Then
                            result.Rows.Add(SafeValue(r("RosterBus")), SafeValue(r("RosterDriver")), _
                                            Convert.ToInt32(r("Area")), Convert.ToInt64(r("CrewCount")))
                        End If
                    Next
                End Using
            End Using
        End Using
        Return result
    End Function

    Private Function TryParseRosterDate(ByVal raw As String, ByRef parsed As DateTime) As Boolean
        If String.IsNullOrWhiteSpace(raw) Then Return False
        Dim formats As String() = {"dd/MM/yyyy", "d/M/yyyy", "dd/M/yyyy", "d/MM/yyyy", _
                                   "dd-MM-yyyy", "d-M-yyyy", "dd-M-yyyy", "d-MM-yyyy", _
                                   "yyyy-MM-dd", "yyyy/MM/dd", _
                                   "yyyy-MM-dd HH:mm:ss", "yyyy-MM-ddTHH:mm:ss", _
                                   "dd/MM/yyyy HH:mm:ss", "d/M/yyyy HH:mm:ss", _
                                   "dd-MM-yyyy HH:mm:ss", "d-M-yyyy HH:mm:ss", _
                                   "yyyy-MM-dd HH:mm", "yyyy-MM-ddTHH:mm", _
                                   "dd/MM/yyyy HH:mm", "d/M/yyyy HH:mm"}
        Return DateTime.TryParseExact(raw.Trim(), formats, CultureInfo.InvariantCulture, _
                                      DateTimeStyles.AllowWhiteSpaces, parsed)
    End Function

    Private Function ExistingOffice(ByVal area As Object) As String
        Dim code As Integer
        If Not Integer.TryParse(SafeValue(area), code) Then Return "Not Assigned"
        ' dbo.Bus.areaa uses legacy office codes, which are the reverse
        ' of FullRoster.Area. Do not write calculated values to this column.
        Select Case code
            Case 1 : Return "City Terminal Office"
            Case 2 : Return "Airport Office"
            Case 3 : Return "Other / Legacy Area"
            Case Else : Return "Not Assigned"
        End Select
    End Function

    Private Sub ApplyCalculatedOffice(ByVal records As DataTable, ByVal roster As DataTable)
        For Each busRow As DataRow In records.Rows
            Dim airportCount As Long = 0
            Dim cityCount As Long = 0
            Dim plate As String = NormalizeKey(busRow("Bus"))
            Dim busNum As Integer? = Nothing
            If busRow("Buss") IsNot DBNull.Value Then busNum = Convert.ToInt32(busRow("Buss"))
            Dim driverName As String = SafeValue(busRow("Driver")).Trim()
            For Each r As DataRow In roster.Rows
                Dim matches As Boolean
                If CurrentSection = "BUS" Then
                    matches = BusRosterMatch(NormalizeKey(r("RosterBus")), plate, busNum)
                Else
                    matches = (driverName <> "" AndAlso String.Equals(
                        SafeValue(r("RosterDriver")).Trim(), driverName,
                        StringComparison.OrdinalIgnoreCase))
                End If
                If matches Then
                    Dim count As Long = Convert.ToInt64(r("CrewCount"))
                    If Convert.ToInt32(r("Area")) = 1 Then
                        airportCount += count
                    ElseIf Convert.ToInt32(r("Area")) = 2 Then
                        cityCount += count
                    End If
                End If
            Next
            Dim office As String = ExistingOffice(busRow("areaa"))
            Dim source As String = "Existing assignment: no roster matches"
            If airportCount > cityCount Then
                office = "Airport Office"
                source = "Calculated from FullRoster"
            ElseIf cityCount > airportCount Then
                office = "City Terminal Office"
                source = "Calculated from FullRoster"
            ElseIf airportCount > 0 Then
                source = "Equal roster counts; existing office used"
            End If
            busRow("AreaDisplay") = office
            busRow("OfficeDetails") = source & "; Airport " & airportCount.ToString() &
                " / City Terminal " & cityCount.ToString()
        Next
    End Sub

    Private Sub BindRecords()
        RequireSignedIn()
        Dim rosterDate As DateTime = SelectedRosterDate()
        Dim mobileAccountField As String = "CAST(N'' AS NVARCHAR(100)) AS MobileDriverAccount, "
        Dim mobileAccountJoin As String = ""
        If IsAdmin Then
            mobileAccountField = "LTRIM(RTRIM(ISNULL(mobileUser.[Name],N''))) AS MobileDriverAccount, "
            mobileAccountJoin = "LEFT JOIN dbo.MobileBusDriverAccounts AS mobileAssignment ON mobileAssignment.BusID=b.tdid " &
                "LEFT JOIN dbo.userr AS mobileUser ON mobileUser.ID=mobileAssignment.UserID "
        End If
        Dim sql As String = "SELECT b.tdid,b.Bus,b.Buss,b.drname,b.Driver,b.areaa, " &
            mobileAccountField &
            "CASE WHEN b.Buss IS NULL THEN '' ELSE RIGHT('000'+CONVERT(VARCHAR(20),b.Buss),3) END AS BusNoDisplay, " &
            "CAST(N'' AS NVARCHAR(80)) AS AreaDisplay, " &
            "CAST(N'' AS NVARCHAR(180)) AS OfficeDetails, " & _
             "ISNULL((SELECT TOP 1 bm.MobileNumber FROM dbo.BusMobileNumbers AS bm WHERE bm.BusNumber = LTRIM(RTRIM(b.Bus))), '') AS MobileNumber " &
            "FROM dbo.Bus AS b " & mobileAccountJoin & "WHERE " &
            If(CurrentSection = "DRIVER", "NULLIF(LTRIM(RTRIM(ISNULL(b.Driver,N''))),N'') IS NOT NULL", "NULLIF(LTRIM(RTRIM(ISNULL(b.Bus,N''))),N'') IS NOT NULL")
        Dim searchText As String = txtSearch.Text.Trim()
        If searchText <> "" Then
            sql &= If(CurrentSection = "DRIVER", " AND ISNULL(b.Driver,N'') LIKE @Search", " AND (ISNULL(b.Bus,N'') LIKE @Search OR CONVERT(NVARCHAR(30),b.Buss) LIKE @Search)")
        End If
        sql &= " ORDER BY CASE WHEN b.Bus IS NULL THEN 1 ELSE 0 END, b.Bus, b.tdid"
        Dim table As New DataTable()
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand(sql, con)
                If searchText <> "" Then cmd.Parameters.Add("@Search", SqlDbType.NVarChar, 250).Value = "%" & searchText & "%"
                Using da As New SqlDataAdapter(cmd)
                    da.Fill(table)
                End Using
            End Using
        End Using
        Dim roster As DataTable = GetRosterCounts(rosterDate)
        ApplyCalculatedOffice(table, roster)
        gvRecords.DataSource = table
        gvRecords.DataBind()
        lblCount.Text = table.Rows.Count.ToString(CultureInfo.InvariantCulture)
    End Sub

    Protected Sub txtAssignmentDate_TextChanged(ByVal sender As Object, ByVal e As EventArgs)
        Try
            pnlEdit.Visible = False
            pnlAdd.Visible = False
            BindRecords()
            HideMessage()
        Catch ex As Exception
            ShowError(ex.Message)
        End Try
    End Sub

    Protected Sub btnShowAdd_Click(ByVal sender As Object, ByVal e As EventArgs)
        RequireSignedIn()
        pnlEdit.Visible = False
        pnlAdd.Visible = True
        lblAddError.Visible = False
        txtBus.Text = "" : txtBuss.Text = "" : txtDriver.Text = "" : ddlArea.SelectedValue = "" : txtBusLocator.Text = "" : txtBusMobile.Text = ""
        If IsAdmin Then BindMobileAccountOptions(ddlMobileAccountAdd, 0, Nothing)
        HideMessage()
    End Sub

    Protected Sub btnCancelAdd_Click(ByVal sender As Object, ByVal e As EventArgs)
        pnlAdd.Visible = False
        lblAddError.Visible = False
    End Sub

    Protected Sub btnSearch_Click(ByVal sender As Object, ByVal e As EventArgs)
        Try
            pnlEdit.Visible = False
            pnlAdd.Visible = False
            BindRecords()
        Catch ex As Exception
            ShowError(ex.Message)
        End Try
    End Sub
    Protected Sub btnClearSearch_Click(ByVal sender As Object, ByVal e As EventArgs)
        txtSearch.Text = ""
        pnlEdit.Visible = False
        pnlAdd.Visible = False
        BindRecords()
    End Sub

    Private Function ValidateMobile(ByVal value As String) As String
        Dim mobile As String = If(value, "").Trim()
        If mobile = "" Then Return ""
        If System.Text.RegularExpressions.Regex.IsMatch(mobile, "^7[0-9]{8}$") Then
            Return "0" & mobile
        End If
        If Not System.Text.RegularExpressions.Regex.IsMatch(mobile, "^07[0-9]{8}$") Then
            Throw New ApplicationException("Enter 9 digits beginning with 7 or 10 digits beginning with 07, or leave blank.")
        End If
        Return mobile
    End Function

    ' Maintain the separate phone record inside the same transaction as the bus.
    Private Sub SaveBusMobile(ByVal con As SqlConnection, ByVal tran As SqlTransaction,
                              ByVal oldPlate As String, ByVal newPlate As String, ByVal mobile As String)
        If String.IsNullOrWhiteSpace(newPlate) Then Throw New ApplicationException("Bus plate is required.")
        Dim normalizedOld As String = If(oldPlate, "").Trim()
        Dim normalizedNew As String = newPlate.Trim()
        Dim actor As String = Convert.ToString(HttpContext.Current.Session("per"))
        ' Preserve the existing mobile row if the bus plate changes.
        If normalizedOld <> "" AndAlso Not String.Equals(normalizedOld, normalizedNew, StringComparison.OrdinalIgnoreCase) Then
            Using move As New SqlCommand("UPDATE dbo.BusMobileNumbers SET BusNumber=@New,MobileNumber=@Mobile,UpdatedAt=SYSDATETIME(),UpdatedBy=@Actor WHERE BusNumber=@Old", con, tran)
                move.Parameters.Add("@New", SqlDbType.NVarChar, 30).Value = normalizedNew
                move.Parameters.Add("@Old", SqlDbType.NVarChar, 30).Value = normalizedOld
                move.Parameters.Add("@Mobile", SqlDbType.VarChar, 20).Value = If(mobile = "", DirectCast(DBNull.Value, Object), mobile)
                move.Parameters.Add("@Actor", SqlDbType.NVarChar, 128).Value = actor
                If move.ExecuteNonQuery() > 0 Then Return
            End Using
        End If
        Using cmd As New SqlCommand("UPDATE dbo.BusMobileNumbers WITH(UPDLOCK,SERIALIZABLE) SET MobileNumber=@Mobile,UpdatedAt=SYSDATETIME(),UpdatedBy=@Actor WHERE BusNumber=@Plate; IF @@ROWCOUNT=0 INSERT INTO dbo.BusMobileNumbers(BusNumber,MobileNumber,UpdatedBy) VALUES(@Plate,@Mobile,@Actor);", con, tran)
            cmd.Parameters.Add("@Plate", SqlDbType.NVarChar, 30).Value = normalizedNew
            cmd.Parameters.Add("@Mobile", SqlDbType.VarChar, 20).Value = If(mobile = "", DirectCast(DBNull.Value, Object), mobile)
            cmd.Parameters.Add("@Actor", SqlDbType.NVarChar, 128).Value = actor
            cmd.ExecuteNonQuery()
        End Using
    End Sub

    Private Sub DeleteBusMobile(ByVal con As SqlConnection, ByVal tran As SqlTransaction, ByVal plate As String)
        If String.IsNullOrWhiteSpace(plate) Then Return
        Using cmd As New SqlCommand("DELETE FROM dbo.BusMobileNumbers WHERE BusNumber=@Plate", con, tran)
            cmd.Parameters.Add("@Plate", SqlDbType.NVarChar, 30).Value = plate.Trim()
            cmd.ExecuteNonQuery()
        End Using
    End Sub

    Private Function ReadBusMobile(ByVal plate As String) As String
        If String.IsNullOrWhiteSpace(plate) Then Return ""
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand("SELECT TOP 1 MobileNumber FROM dbo.BusMobileNumbers WHERE BusNumber=@Plate", con)
                cmd.Parameters.Add("@Plate", SqlDbType.NVarChar, 30).Value = plate.Trim()
                con.Open()
                Return SafeValue(cmd.ExecuteScalar())
            End Using
        End Using
    End Function

    ' Used by the TMS roster action popup. No credentials or mobile data are embedded in JavaScript.
    <System.Web.Services.WebMethod(EnableSession:=True)> _
    Public Shared Function GetBusMobileNumber(ByVal busNumber As String) As String
        Dim context = HttpContext.Current
        If context Is Nothing OrElse context.Session Is Nothing OrElse context.Session("per") Is Nothing Then
            Throw New UnauthorizedAccessException("Please sign in to TMS.")
        End If
        Dim permission As Integer
        If Not Integer.TryParse(Convert.ToString(context.Session("per")), permission) Then
            Throw New UnauthorizedAccessException("Invalid TMS session.")
        End If
        Dim plate As String = If(busNumber, "").Trim()
        If plate.Length = 0 OrElse plate.Length > 30 Then Return ""
        Dim setting = ConfigurationManager.ConnectionStrings("constr")
        If setting Is Nothing Then setting = ConfigurationManager.ConnectionStrings("conStr")
        If setting Is Nothing Then Throw New ApplicationException("TMS connection string is unavailable.")
        Dim uid As Integer
        If Not Integer.TryParse(Convert.ToString(context.Session("UserID")), uid) OrElse uid <= 0 Then Throw New UnauthorizedAccessException("Valid TMS login required.")
        Using authCon As New SqlConnection(setting.ConnectionString)
            Using authCmd As New SqlCommand("SELECT COUNT(*) FROM dbo.userr WHERE ID=@ID AND per=@Role AND (per IN (2,3,5) OR (per=4 AND SpeedAlarmCallAccess=1))", authCon)
                authCmd.Parameters.Add("@ID", SqlDbType.Int).Value = uid
                authCmd.Parameters.Add("@Role", SqlDbType.Int).Value = permission
                authCon.Open()
                If Convert.ToInt32(authCmd.ExecuteScalar()) <> 1 Then Throw New UnauthorizedAccessException("Bus calling permission required.")
            End Using
        End Using
        Dim isShort As Boolean = System.Text.RegularExpressions.Regex.IsMatch(plate, "^[0-9]{1,3}$")
        Dim sql As String = "SELECT TOP 1 bm.MobileNumber FROM dbo.BusMobileNumbers AS bm WHERE bm.BusNumber=@Plate"
        If isShort Then
            sql = "SELECT TOP 1 bm.MobileNumber FROM dbo.Bus AS b INNER JOIN dbo.BusMobileNumbers AS bm ON bm.BusNumber=LTRIM(RTRIM(b.Bus)) WHERE b.Buss=@BusNumber AND NULLIF(LTRIM(RTRIM(ISNULL(b.Bus,N''))),N'') IS NOT NULL"
        End If
        Using con As New SqlConnection(setting.ConnectionString)
            Using cmd As New SqlCommand(sql, con)
                If isShort Then
                    cmd.Parameters.Add("@BusNumber", SqlDbType.Int).Value = Integer.Parse(plate, CultureInfo.InvariantCulture)
                Else
                    cmd.Parameters.Add("@Plate", SqlDbType.NVarChar, 30).Value = plate
                End If
                con.Open()
                Dim result = cmd.ExecuteScalar()
                Return If(result Is Nothing OrElse result Is DBNull.Value, "", Convert.ToString(result).Trim())
            End Using
        End Using
    End Function

    Private Function DbText(ByVal value As String) As Object
        Return If(String.IsNullOrWhiteSpace(value), DirectCast(DBNull.Value, Object), value.Trim())
    End Function
    Private Function SafeValue(ByVal value As Object) As String
        Return If(value Is Nothing OrElse value Is DBNull.Value, "", Convert.ToString(value).Trim())
    End Function
    Private Function ParseBusNo(ByVal value As String) As Integer
        Dim result As Integer
        If value Is Nothing OrElse value.Length <> 3 OrElse Not System.Text.RegularExpressions.Regex.IsMatch(value, "^\d{3}$") OrElse Not Integer.TryParse(value, result) Then
            Throw New ApplicationException("Bus number must contain exactly three digits, for example 088.")
        End If
        Return result
    End Function
    Private Function ParseArea(ByVal value As String) As Object
        Dim valueText As String = If(value, "").Trim()
        If valueText = "" Then Return DBNull.Value
        Dim area As Integer
        If Not Integer.TryParse(valueText, area) OrElse area < 1 OrElse area > 3 Then
            Throw New ApplicationException("Area must be 1, 2, or 3, or left blank.")
        End If
        Return area
    End Function
    Private Function ValidURL(ByVal value As String) As Boolean
        Dim parsed As Uri = Nothing
        Return Uri.TryCreate(value, UriKind.Absolute, parsed) AndAlso (parsed.Scheme = Uri.UriSchemeHttps OrElse parsed.Scheme = Uri.UriSchemeHttp)
    End Function
    Private Function BusExists(ByVal con As SqlConnection, ByVal tran As SqlTransaction, ByVal plate As String, ByVal busNo As Integer, ByVal excludedID As Integer) As Boolean
        Using cmd As New SqlCommand("SELECT COUNT(*) FROM dbo.Bus WITH(UPDLOCK,HOLDLOCK) WHERE tdid<>@RowID AND ((UPPER(LTRIM(RTRIM(ISNULL(Bus,N''))))=UPPER(@Plate)) OR Buss=@No)", con, tran)
            cmd.Parameters.Add("@RowID", SqlDbType.Int).Value = excludedID
            cmd.Parameters.Add("@Plate", SqlDbType.NVarChar, 20).Value = plate
            cmd.Parameters.Add("@No", SqlDbType.Int).Value = busNo
            Return Convert.ToInt32(cmd.ExecuteScalar()) > 0
        End Using
    End Function
    Private Function DriverExists(ByVal con As SqlConnection, ByVal tran As SqlTransaction, ByVal driverName As String, ByVal excludedID As Integer) As Boolean
        Using cmd As New SqlCommand("SELECT COUNT(*) FROM dbo.Bus WITH(UPDLOCK,HOLDLOCK) WHERE tdid<>@RowID AND LTRIM(RTRIM(ISNULL(Driver,N'')))=LTRIM(RTRIM(@Driver))", con, tran)
            cmd.Parameters.Add("@RowID", SqlDbType.Int).Value = excludedID
            cmd.Parameters.Add("@Driver", SqlDbType.NVarChar, 100).Value = driverName
            Return Convert.ToInt32(cmd.ExecuteScalar()) > 0
        End Using
    End Function

    Protected Sub btnAdd_Click(ByVal sender As Object, ByVal e As EventArgs)
        Try
            RequireSignedIn()
            Dim mode As String = CurrentSection
            Dim plate As String = txtBus.Text.Trim()
            Dim driverName As String = txtDriver.Text.Trim()
            Dim busNo As Integer = 0
            Dim locatorUrl As String = ""
            Dim busMobile As String = ""
            If mode = "DRIVER" Then
                If driverName = "" OrElse driverName.Length > 100 Then Throw New ApplicationException("Enter a driver name (up to 100 characters).")
            Else
                If plate = "" OrElse plate.Length > 20 Then Throw New ApplicationException("Enter a bus plate (up to 20 characters).")
                busNo = ParseBusNo(txtBuss.Text.Trim())
                busMobile = ValidateMobile(txtBusMobile.Text)
                If IsAdmin Then locatorUrl = txtBusLocator.Text.Trim()
                If locatorUrl <> "" AndAlso Not ValidURL(locatorUrl) Then Throw New ApplicationException("Locator must be a valid HTTP/HTTPS URL.")
            End If
            Using con As New SqlConnection(ConnectionString)
                con.Open()
                Using tran As SqlTransaction = con.BeginTransaction(IsolationLevel.Serializable)
                    Try
                        If mode = "DRIVER" Then
                            If DriverExists(con, tran, driverName, 0) Then Throw New ApplicationException("Driver already exists. Search and edit the existing record.")
                            Using cmd As New SqlCommand("INSERT INTO dbo.Bus (Driver,areaa) VALUES (@Driver,@Area)", con, tran)
                                cmd.Parameters.Add("@Driver", SqlDbType.NVarChar, 100).Value = driverName
                                cmd.Parameters.Add("@Area", SqlDbType.Int).Value = ParseArea(ddlArea.SelectedValue)
                                cmd.ExecuteNonQuery()
                            End Using
                        Else
                            If BusExists(con, tran, plate, busNo, 0) Then Throw New ApplicationException("Bus plate or bus number already exists. Search for the existing record.")
                            Dim newBusID As Integer
                            Using cmd As New SqlCommand(
                                "INSERT INTO dbo.Bus (Bus,Buss) OUTPUT INSERTED.tdid VALUES (@Plate,@No)", con, tran)
                                cmd.Parameters.Add("@Plate", SqlDbType.NVarChar, 20).Value = plate
                                cmd.Parameters.Add("@No", SqlDbType.Int).Value = busNo
                                newBusID = Convert.ToInt32(cmd.ExecuteScalar(), CultureInfo.InvariantCulture)
                            End Using
                            If IsAdmin Then
                                SaveMobileAccount(
                                    con,
                                    tran,
                                    newBusID,
                                    ddlMobileAccountAdd.SelectedValue,
                                    Convert.ToInt32(Session("UserID"), CultureInfo.InvariantCulture))
                            End If
                            SaveBusMobile(con, tran, "", plate, busMobile)
                            If IsAdmin AndAlso locatorUrl <> "" Then SaveLocator(con, tran, plate, locatorUrl)
                        End If
                        tran.Commit()
                    Catch
                        tran.Rollback()
                        Throw
                    End Try
                End Using
            End Using
            txtBus.Text = "" : txtBuss.Text = "" : txtDriver.Text = "" : ddlArea.SelectedValue = "" : txtBusLocator.Text = "" : txtBusMobile.Text = ""
            If IsAdmin Then BindMobileAccountOptions(ddlMobileAccountAdd, 0, Nothing)
            pnlAdd.Visible = False
            lblAddError.Visible = False
            ShowSuccess("Record added successfully.")
            BindRecords()
        Catch ex As Exception
            ShowError("Unable to add record: " & ex.Message)
        End Try
    End Sub

    Protected Sub gvRecords_RowDataBound(ByVal sender As Object, ByVal e As GridViewRowEventArgs)
        If e.Row.RowType = DataControlRowType.DataRow Then
            Dim link As LinkButton = TryCast(e.Row.FindControl("lnkDelete"), LinkButton)
            If link IsNot Nothing Then link.Visible = IsAdmin
        End If
    End Sub
    Protected Sub gvRecords_RowCommand(ByVal sender As Object, ByVal e As GridViewCommandEventArgs)
        If e.CommandName <> "EditRecord" AndAlso e.CommandName <> "DeleteRecord" Then Return
        Try
            RequireSignedIn()
            Dim rowID As Integer
            If Not Integer.TryParse(Convert.ToString(e.CommandArgument), rowID) Then Throw New ApplicationException("Invalid record ID.")
            If e.CommandName = "DeleteRecord" Then
                RequireAdmin()
                DeleteRecord(rowID)
                pnlEdit.Visible = False
                pnlAdd.Visible = False
                ShowSuccess("Selected record deleted.")
                BindRecords()
            Else
                LoadRecordForEdit(rowID)
            End If
        Catch ex As Exception
            ShowError(ex.Message)
        End Try
    End Sub

    Private Function ReadRecord(ByVal rowID As Integer) As DataRow
        Dim dt As New DataTable()
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand("SELECT TOP 1 tdid,Bus,Buss,drname,Driver,areaa FROM dbo.Bus WHERE tdid=@ID", con)
                cmd.Parameters.Add("@ID", SqlDbType.Int).Value = rowID
                Using da As New SqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using
        Return If(dt.Rows.Count = 0, Nothing, dt.Rows(0))
    End Function
    Private Sub LoadRecordForEdit(ByVal rowID As Integer)
        Dim row As DataRow = ReadRecord(rowID)
        If row Is Nothing Then Throw New ApplicationException("Record no longer exists.")
        hfEditID.Value = rowID.ToString(CultureInfo.InvariantCulture)
        lblEditRow.Text = hfEditID.Value
        txtEditBus.Text = SafeValue(row("Bus"))
        txtEditBuss.Text = If(row("Buss") Is DBNull.Value, "", Convert.ToInt32(row("Buss")).ToString("000", CultureInfo.InvariantCulture))
        txtEditDriver.Text = SafeValue(row("Driver"))
        If IsAdmin AndAlso CurrentSection = "BUS" Then
            BindMobileAccountOptions(ddlMobileAccountEdit, rowID, ReadMobileAccountId(rowID))
        End If
        Dim existingArea As String = SafeValue(row("areaa"))
        ddlEditArea.SelectedValue = If(ddlEditArea.Items.FindByValue(existingArea) IsNot Nothing, existingArea, "")
        txtEditBusMobile.Text = If(CurrentSection = "BUS", ReadBusMobile(SafeValue(row("Bus"))), "")
        txtEditLocator.Text = ""
        If IsAdmin AndAlso CurrentSection <> "DRIVER" Then
            Using con As New SqlConnection(ConnectionString)
                Using cmd As New SqlCommand("SELECT TOP 1 Locator FROM dbo.locator WHERE LTRIM(RTRIM(busnum))=@Plate", con)
                    cmd.Parameters.Add("@Plate", SqlDbType.NVarChar, 100).Value = SafeValue(row("Bus"))
                    con.Open()
                    txtEditLocator.Text = SafeValue(cmd.ExecuteScalar())
                End Using
            End Using
        End If
        pnlAdd.Visible = False
        pnlEdit.Visible = True
        lblEditError.Visible = False
        DisplaySection()
    End Sub

    Protected Sub btnSaveEdit_Click(ByVal sender As Object, ByVal e As EventArgs)
        Try
            RequireSignedIn()
            Dim rowID As Integer
            If Not Integer.TryParse(hfEditID.Value, rowID) Then Throw New ApplicationException("Select a record first.")
            Dim mode As String = CurrentSection
            Dim plate As String = txtEditBus.Text.Trim()
            Dim driverName As String = txtEditDriver.Text.Trim()
            Dim busNo As Integer = 0
            Dim locatorURL As String = ""
            Dim busMobile As String = ""
            If mode = "DRIVER" Then
                If driverName.Length = 0 OrElse driverName.Length > 100 Then Throw New ApplicationException("Enter a valid driver name.")
            Else
                If plate.Length = 0 OrElse plate.Length > 20 Then Throw New ApplicationException("Enter a valid bus plate.")
                busNo = ParseBusNo(txtEditBuss.Text.Trim())
                busMobile = ValidateMobile(txtEditBusMobile.Text)
                If IsAdmin Then locatorURL = txtEditLocator.Text.Trim()
                If locatorURL <> "" AndAlso Not ValidURL(locatorURL) Then Throw New ApplicationException("Locator URL must start with http:// or https://.")
            End If
            Using con As New SqlConnection(ConnectionString)
                con.Open()
                Using tran As SqlTransaction = con.BeginTransaction(IsolationLevel.Serializable)
                    Try
                        Dim oldPlate As String = ""
                        Dim oldBusNo As Integer = -1
                        Dim oldDriverName As String = ""
                        Using cmd As New SqlCommand("SELECT Bus,Buss,Driver FROM dbo.Bus WITH(UPDLOCK,HOLDLOCK) WHERE tdid=@ID", con, tran)
                            cmd.Parameters.Add("@ID", SqlDbType.Int).Value = rowID
                            Using reader As SqlDataReader = cmd.ExecuteReader()
                                If Not reader.Read() Then Throw New ApplicationException("Record not found; search again.")
                                oldPlate = SafeValue(reader("Bus"))
                                oldDriverName = SafeValue(reader("Driver"))
                                If reader("Buss") IsNot DBNull.Value Then oldBusNo = Convert.ToInt32(reader("Buss"))
                            End Using
                        End Using
                        If mode = "DRIVER" Then
                            If Not String.Equals(oldDriverName, driverName, StringComparison.OrdinalIgnoreCase) AndAlso DriverExists(con, tran, driverName, rowID) Then Throw New ApplicationException("This driver name already exists on another record.")
                            Using cmd As New SqlCommand("UPDATE dbo.Bus SET Driver=@Driver,areaa=@Area WHERE tdid=@ID", con, tran)
                                cmd.Parameters.Add("@Driver", SqlDbType.NVarChar, 100).Value = driverName
                                cmd.Parameters.Add("@Area", SqlDbType.Int).Value = ParseArea(ddlEditArea.SelectedValue)
                                cmd.Parameters.Add("@ID", SqlDbType.Int).Value = rowID
                                If cmd.ExecuteNonQuery() <> 1 Then Throw New ApplicationException("Driver update failed.")
                            End Using
                        Else
                            If (Not String.Equals(oldPlate, plate, StringComparison.OrdinalIgnoreCase) OrElse oldBusNo <> busNo) AndAlso BusExists(con, tran, plate, busNo, rowID) Then Throw New ApplicationException("Bus plate or bus number already exists on another record.")
                            Using cmd As New SqlCommand("UPDATE dbo.Bus SET Bus=@Plate,Buss=@No WHERE tdid=@ID", con, tran)
                                cmd.Parameters.Add("@Plate", SqlDbType.NVarChar, 20).Value = plate
                                cmd.Parameters.Add("@No", SqlDbType.Int).Value = busNo
                                cmd.Parameters.Add("@ID", SqlDbType.Int).Value = rowID
                                If cmd.ExecuteNonQuery() <> 1 Then Throw New ApplicationException("Bus update failed.")
                            End Using
                            If IsAdmin Then
                                SaveMobileAccount(
                                    con,
                                    tran,
                                    rowID,
                                    ddlMobileAccountEdit.SelectedValue,
                                    Convert.ToInt32(Session("UserID"), CultureInfo.InvariantCulture))
                            End If
                            SaveBusMobile(con, tran, oldPlate, plate, busMobile)
                            If IsAdmin Then
                                If Not String.Equals(oldPlate, plate, StringComparison.OrdinalIgnoreCase) AndAlso Not IsPlateUsed(con, tran, oldPlate) Then DeleteLocator(con, tran, oldPlate)
                                SaveLocator(con, tran, plate, locatorURL)
                            End If
                        End If
                        tran.Commit()
                    Catch
                        tran.Rollback()
                        Throw
                    End Try
                End Using
            End Using
            pnlEdit.Visible = False
            lblEditError.Visible = False
            ShowSuccess("Selected record updated.")
            BindRecords()
        Catch ex As Exception
            ShowError("Unable to save: " & ex.Message)
        End Try
    End Sub
    Protected Sub btnCancelEdit_Click(ByVal sender As Object, ByVal e As EventArgs)
        pnlEdit.Visible = False
        hfEditID.Value = ""
    End Sub

    Private Function IsPlateUsed(ByVal con As SqlConnection, ByVal tran As SqlTransaction, ByVal plate As String) As Boolean
        If plate = "" Then Return False
        Using cmd As New SqlCommand("SELECT COUNT(*) FROM dbo.Bus WHERE UPPER(LTRIM(RTRIM(ISNULL(Bus,N''))))=UPPER(@Plate)", con, tran)
            cmd.Parameters.Add("@Plate", SqlDbType.NVarChar, 20).Value = plate
            Return Convert.ToInt32(cmd.ExecuteScalar()) > 0
        End Using
    End Function
    Private Sub DeleteRecord(ByVal rowID As Integer)
        RequireAdmin()
        Dim mode As String = CurrentSection
        Using con As New SqlConnection(ConnectionString)
            con.Open()
            Using tran As SqlTransaction = con.BeginTransaction(IsolationLevel.Serializable)
                Try
                    Dim oldPlate As String = ""
                    Dim oldDriver As String = ""
                    Dim oldDrname As String = ""
                    Using cmd As New SqlCommand("SELECT Bus,Driver,drname FROM dbo.Bus WITH(UPDLOCK,HOLDLOCK) WHERE tdid=@ID", con, tran)
                        cmd.Parameters.Add("@ID", SqlDbType.Int).Value = rowID
                        Using reader As SqlDataReader = cmd.ExecuteReader()
                            If Not reader.Read() Then Throw New ApplicationException("Record no longer exists.")
                            oldPlate = SafeValue(reader("Bus"))
                            oldDriver = SafeValue(reader("Driver"))
                            oldDrname = SafeValue(reader("drname"))
                        End Using
                    End Using
                    Dim sql As String
                    If mode = "DRIVER" Then
                        If oldDriver = "" Then Throw New ApplicationException("The selected record has no driver.")
                        If oldPlate <> "" OrElse oldDrname <> "" Then
                            sql = "UPDATE dbo.Bus SET Driver=NULL,areaa=NULL WHERE tdid=@ID"
                        Else
                            sql = "DELETE FROM dbo.Bus WHERE tdid=@ID"
                        End If
                    Else
                        If oldPlate = "" Then Throw New ApplicationException("The selected record has no bus.")
                        If oldDriver <> "" OrElse oldDrname <> "" Then
                            sql = "UPDATE dbo.Bus SET Bus=NULL,Buss=NULL WHERE tdid=@ID"
                        Else
                            sql = "DELETE FROM dbo.Bus WHERE tdid=@ID"
                        End If
                    End If
                    Using cmd As New SqlCommand(sql, con, tran)
                        cmd.Parameters.Add("@ID", SqlDbType.Int).Value = rowID
                        If cmd.ExecuteNonQuery() <> 1 Then Throw New ApplicationException("Could not delete the selected record.")
                    End Using
                    If mode <> "DRIVER" Then
                        Using cmd As New SqlCommand(
                            "DELETE FROM dbo.MobileBusDriverAccounts WHERE BusID=@ID", con, tran)
                            cmd.Parameters.Add("@ID", SqlDbType.Int).Value = rowID
                            cmd.ExecuteNonQuery()
                        End Using
                    End If
                    If mode <> "DRIVER" AndAlso oldPlate <> "" AndAlso Not IsPlateUsed(con, tran, oldPlate) Then
                        DeleteLocator(con, tran, oldPlate)
                        DeleteBusMobile(con, tran, oldPlate)
                    End If
                    tran.Commit()
                Catch
                    tran.Rollback()
                    Throw
                End Try
            End Using
        End Using
    End Sub

    Private Sub SaveLocator(ByVal con As SqlConnection, ByVal tran As SqlTransaction, ByVal plate As String, ByVal url As String)
        If plate = "" OrElse plate = FleetLocatorKey Then Return
        If url = "" Then
            DeleteLocator(con, tran, plate)
            Return
        End If
        If url.Length > 2000 OrElse Not ValidURL(url) Then Throw New ApplicationException("Invalid GPS locator URL.")
        Using cmd As New SqlCommand("UPDATE dbo.locator SET Locator=@URL WHERE LTRIM(RTRIM(busnum))=@Plate", con, tran)
            cmd.Parameters.Add("@URL", SqlDbType.NVarChar, 2000).Value = url
            cmd.Parameters.Add("@Plate", SqlDbType.NVarChar, 100).Value = plate
            If cmd.ExecuteNonQuery() = 0 Then
                Using insertCmd As New SqlCommand("INSERT INTO dbo.locator (ID,busnum,Locator) SELECT ISNULL(MAX(ID),0)+1,@Plate,@URL FROM dbo.locator WITH(UPDLOCK,HOLDLOCK)", con, tran)
                    insertCmd.Parameters.Add("@URL", SqlDbType.NVarChar, 2000).Value = url
                    insertCmd.Parameters.Add("@Plate", SqlDbType.NVarChar, 100).Value = plate
                    insertCmd.ExecuteNonQuery()
                End Using
            End If
        End Using
    End Sub
    Private Sub DeleteLocator(ByVal con As SqlConnection, ByVal tran As SqlTransaction, ByVal plate As String)
        If plate = "" OrElse plate = FleetLocatorKey Then Return
        Using cmd As New SqlCommand("DELETE FROM dbo.locator WHERE LTRIM(RTRIM(busnum))=@Plate", con, tran)
            cmd.Parameters.Add("@Plate", SqlDbType.NVarChar, 100).Value = plate
            cmd.ExecuteNonQuery()
        End Using
    End Sub
    Private Sub LoadGlobalLocator()
        RequireAdmin()
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand("SELECT TOP 1 Locator FROM dbo.locator WHERE LTRIM(RTRIM(busnum))=@Key", con)
                cmd.Parameters.Add("@Key", SqlDbType.NVarChar, 100).Value = FleetLocatorKey
                con.Open()
                txtGlobalLocator.Text = SafeValue(cmd.ExecuteScalar())
            End Using
        End Using
        lnkGlobalLocator.Visible = ValidURL(txtGlobalLocator.Text)
        If lnkGlobalLocator.Visible Then lnkGlobalLocator.NavigateUrl = txtGlobalLocator.Text
    End Sub
    Protected Sub btnSaveGlobalLocator_Click(ByVal sender As Object, ByVal e As EventArgs)
        Try
            RequireAdmin()
            Dim url As String = txtGlobalLocator.Text.Trim()
            If Not ValidURL(url) Then Throw New ApplicationException("Enter a valid HTTP/HTTPS locator URL.")
            Using con As New SqlConnection(ConnectionString)
                con.Open()
                Using tran As SqlTransaction = con.BeginTransaction(IsolationLevel.Serializable)
                    Try
                        ' Fleet key 9999 is reserved and intentionally managed separately.
                        Using cmd As New SqlCommand("UPDATE dbo.locator SET Locator=@URL WHERE LTRIM(RTRIM(busnum))=@Key", con, tran)
                            cmd.Parameters.Add("@URL", SqlDbType.NVarChar, 2000).Value = url
                            cmd.Parameters.Add("@Key", SqlDbType.NVarChar, 100).Value = FleetLocatorKey
                            If cmd.ExecuteNonQuery() = 0 Then
                                Using insertCmd As New SqlCommand("INSERT INTO dbo.locator (ID,busnum,Locator) SELECT ISNULL(MAX(ID),0)+1,@Key,@URL FROM dbo.locator WITH(UPDLOCK,HOLDLOCK)", con, tran)
                                    insertCmd.Parameters.Add("@URL", SqlDbType.NVarChar, 2000).Value = url
                                    insertCmd.Parameters.Add("@Key", SqlDbType.NVarChar, 100).Value = FleetLocatorKey
                                    insertCmd.ExecuteNonQuery()
                                End Using
                            End If
                        End Using
                        tran.Commit()
                    Catch
                        tran.Rollback()
                        Throw
                    End Try
                End Using
            End Using
            LoadGlobalLocator()
            ShowSuccess("Fleet-wide GPS locator saved.")
        Catch ex As Exception
            ShowError(ex.Message)
        End Try
    End Sub
    Private Sub HideMessage()
        lblMsg.Visible = False
        lblMsg.Text = ""
    End Sub
    Private Sub ShowError(ByVal message As String)
        lblAddError.Visible = pnlAdd.Visible
        lblAddError.Text = Server.HtmlEncode(message)
        lblEditError.Visible = pnlEdit.Visible
        lblEditError.Text = Server.HtmlEncode(message)
        lblMsg.CssClass = "message error"
        lblMsg.Text = Server.HtmlEncode(message)
        lblMsg.Visible = True
    End Sub
    Private Sub ShowSuccess(ByVal message As String)
        lblMsg.CssClass = "message success"
        lblMsg.Text = Server.HtmlEncode(message)
        lblMsg.Visible = True
    End Sub
End Class
