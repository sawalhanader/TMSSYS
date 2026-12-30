Imports System
Imports System.Configuration
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Globalization
Imports System.IO
Imports System.Text
Imports System.Web
Imports System.Web.UI
Imports System.Web.UI.WebControls

Partial Public Class CrewModification
    Inherits Page

    Private Const MaxCrewImageBytes As Integer = 5 * 1024 * 1024

    Private ReadOnly Property ConnectionString As String
        Get
            Dim setting As ConnectionStringSettings = ConfigurationManager.ConnectionStrings("constr")
            If setting Is Nothing Then Throw New ApplicationException("Connection string 'constr' was not found in Web.config.")
            Return setting.ConnectionString
        End Get
    End Property

    ' Verify administrator privileges against the authenticated database user.
    Private ReadOnly Property IsAdministrator As Boolean
        Get
            Dim p As Integer = 0
            If Not Integer.TryParse(Convert.ToString(Session("per")), p) OrElse p <> 3 Then Return False
            Dim userID As Integer = LoggedInUserID()
            If userID <= 0 Then Return False
            Using con As New SqlConnection(ConnectionString)
                Using cmd As New SqlCommand("SELECT COUNT(*) FROM dbo.userr WHERE ID=@UserID AND per=3", con)
                    cmd.Parameters.Add("@UserID", SqlDbType.Int).Value = userID
                    con.Open()
                    Return Convert.ToInt32(cmd.ExecuteScalar()) = 1
                End Using
            End Using
        End Get
    End Property

    ' TMS uses UserID as its authenticated user identity.
    Private Function LoggedInUserID() As Integer
        Dim id As Integer = 0
        Integer.TryParse(Convert.ToString(Session("UserID")), id)
        Return If(id > 0, id, 0)
    End Function

    Private Function CanUseCrewModification() As Boolean
        Return HasSectionGrant("CrewModificationAccess")
    End Function

    Private Function CanUseBusDriverManagement() As Boolean
        Return HasSectionGrant("BusDriverManagementAccess")
    End Function

    Private Function HasSectionGrant(ByVal column As String) As Boolean
        If IsAdministrator Then Return True
        If column <> "CrewModificationAccess" AndAlso column <> "BusDriverManagementAccess" Then Return False
        Dim p As Integer = 0
        If Not Integer.TryParse(Convert.ToString(Session("per")), p) Then Return False
        If p <> 2 AndAlso p <> 4 AndAlso p <> 5 Then Return False
        Dim id As Integer = LoggedInUserID()
        If id <= 0 Then Return False
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand("SELECT COUNT(*) FROM dbo.userr WHERE ID=@ID AND per=@Per AND ISNULL([" & column & "],0)=1", con)
                cmd.Parameters.Add("@ID", SqlDbType.Int).Value = id
                cmd.Parameters.Add("@Per", SqlDbType.Int).Value = p
                con.Open()
                Return Convert.ToInt32(cmd.ExecuteScalar()) = 1
            End Using
        End Using
    End Function

    Private Sub RequireCrewModificationAccess()
        If Not CanUseCrewModification() Then Throw New UnauthorizedAccessException("Crew Modification permission is required. Contact a TMS administrator.")
    End Sub

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        Response.ContentEncoding = Encoding.UTF8
        Response.Charset = "utf-8"
        Dim allowCrew As Boolean = CanUseCrewModification()
        Dim allowDriver As Boolean = CanUseBusDriverManagement()
        crewMenuGroup.Visible = allowCrew
        driverMenuGroup.Visible = allowDriver
        driverView.Visible = allowDriver
        pnlAccessDenied.Visible = Not (allowCrew OrElse allowDriver)
        updCrew.Visible = allowCrew
        If Not (allowCrew OrElse allowDriver) Then Return
        If Not IsPostBack Then
            hfMenuCollapsed.Value = "0"
            hfActiveView.Value = If(allowCrew, "crewSearchView", "driverView")
            If allowCrew Then
                ddlEditArea.SelectedValue = "1"
                ddlNewArea.SelectedValue = "1"
                ClearEditCrewImagePreview()
                gvCrewResults.Visible = False
            End If
        End If
        If Not allowCrew Then
            hfActiveView.Value = "driverView"
            Return
        End If
        If Not allowDriver AndAlso hfActiveView.Value = "driverView" Then hfActiveView.Value = "crewSearchView"
        btnDelete.Visible = IsAdministrator
        btnRemovePicture.Visible = IsAdministrator
    End Sub

    Private Sub RequireRowIdentity()
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand("SELECT CASE WHEN COL_LENGTH('dbo.mobile','MobileRowID') IS NULL THEN 0 ELSE 1 END", con)
                con.Open()
                If Convert.ToInt32(cmd.ExecuteScalar()) <> 1 Then
                    Throw New ApplicationException("dbo.mobile.MobileRowID is missing. Install your existing MobileRowID upgrade before using this page.")
                End If
            End Using
        End Using
    End Sub

    Protected Sub btnSearch_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnSearch.Click
        hfActiveView.Value = "crewSearchView"
        ClearEditMessage()
        ClearEditFields()
        Dim term As String = txtSearch.Text.Trim()
        If term.Length = 0 Then
            pnlSearchResults.Visible = False
            ShowEditError("Enter a Crew ID, mobile number, or crew name.")
            Return
        End If
        Try
            RequireCrewModificationAccess()
            RequireRowIdentity()
            BindCrewSearch(term)
        Catch ex As Exception
            gvCrewResults.Visible = False
            pnlSearchResults.Visible = False
            ShowEditError("Unable to search for crew: " & ex.Message)
        End Try
    End Sub

    Private Function SearchCrew(ByVal searchText As String) As DataTable
        Dim dt As New DataTable()
        Dim sql As String =
            "WITH MatchingIDs AS (SELECT DISTINCT ID FROM dbo.mobile WHERE ID IS NOT NULL " &
            "AND (CONVERT(NVARCHAR(50),ID)=@ExactSearch " &
            "OR LTRIM(RTRIM(ISNULL(Phone,N''))) LIKE @LikeSearch " &
            "OR LTRIM(RTRIM(ISNULL(Name,N''))) LIKE @LikeSearch)) " &
            "SELECT m.MobileRowID,m.ID,m.Name,m.Phone,m.HomeAddress,m.areaa,m.xloc,m.yloc,m.note " &
            "FROM dbo.mobile AS m INNER JOIN MatchingIDs AS x ON x.ID=m.ID " &
            "ORDER BY CASE WHEN CONVERT(NVARCHAR(50),m.ID)=@ExactSearch THEN 0 " &
            "WHEN LTRIM(RTRIM(ISNULL(m.Phone,N'')))=@ExactSearch THEN 1 " &
            "WHEN LTRIM(RTRIM(ISNULL(m.Name,N'')))=@ExactSearch THEN 2 ELSE 3 END,m.ID,m.MobileRowID"
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand(sql, con)
                cmd.Parameters.Add("@ExactSearch", SqlDbType.NVarChar, 150).Value = searchText
                cmd.Parameters.Add("@LikeSearch", SqlDbType.NVarChar, 160).Value = "%" & searchText & "%"
                Using da As New SqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using
        Return dt
    End Function

    Private Sub BindCrewSearch(ByVal term As String)
        Dim dt As DataTable = SearchCrew(term)
        gvCrewResults.DataSource = dt
        gvCrewResults.DataBind()
        gvCrewResults.SelectedIndex = -1
        Dim rowID As Long = 0
        If Long.TryParse(hfSelectedMobileRowID.Value, rowID) Then
            For i As Integer = 0 To gvCrewResults.DataKeys.Count - 1
                If Convert.ToInt64(gvCrewResults.DataKeys(i).Value) = rowID Then
                    gvCrewResults.SelectedIndex = i
                    Exit For
                End If
            Next
        End If
        gvCrewResults.Visible = (dt.Rows.Count > 1)
        pnlSearchResults.Visible = (dt.Rows.Count > 1)
        lblResultsCount.Text = dt.Rows.Count.ToString() & " matching record(s). Select a row to modify it."
        If dt.Rows.Count = 0 Then
            ClearEditFields()
            ShowEditError("No matching crew record was found.")
            Return
        End If
        Dim counts As New System.Collections.Generic.Dictionary(Of Integer, Integer)()
        Dim duplicateFound As Boolean = False
        For Each r As DataRow In dt.Rows
            If r("ID") IsNot DBNull.Value Then
                Dim cid As Integer = Convert.ToInt32(r("ID"))
                If Not counts.ContainsKey(cid) Then counts(cid) = 0
                counts(cid) += 1
                If counts(cid) > 1 Then duplicateFound = True
            End If
        Next
        If dt.Rows.Count = 1 Then
            LoadCrewIntoEditFields(dt.Rows(0))
            ShowEditSuccess("Crew record loaded.")
        ElseIf rowID > 0 AndAlso gvCrewResults.SelectedIndex >= 0 Then
            Dim selected As DataRow = ReadCrewByRowID(rowID)
            If selected IsNot Nothing Then LoadCrewIntoEditFields(selected)
            If duplicateFound Then ShowEditError("Duplicate Crew IDs detected. Select the exact record for editing or administrator deletion.")
        ElseIf duplicateFound Then
            ShowEditError("Duplicate Crew IDs detected. Select the exact record for editing or administrator deletion.")
        End If
    End Sub

    Protected Sub gvCrewResults_SelectedIndexChanged(ByVal sender As Object, ByVal e As EventArgs) Handles gvCrewResults.SelectedIndexChanged
        hfActiveView.Value = "crewSearchView"
        ClearEditMessage()
        Try
            RequireCrewModificationAccess()
            Dim i As Integer = gvCrewResults.SelectedIndex
            If i < 0 OrElse i >= gvCrewResults.DataKeys.Count Then Return
            Dim rowID As Long = Convert.ToInt64(gvCrewResults.DataKeys(i).Value)
            Dim r As DataRow = ReadCrewByRowID(rowID)
            If r Is Nothing Then
                ClearEditFields()
                ShowEditError("Selected crew record no longer exists. Search again.")
                Return
            End If
            LoadCrewIntoEditFields(r)
            Dim count As Integer = CountCrewID(Convert.ToInt32(r("ID")))
            If count > 1 Then
                ShowEditError("Crew ID has " & count & " separate records. You selected record #" & rowID & ". Shared picture/geofence may affect every duplicate.")
            Else
                ShowEditSuccess("Record #" & rowID & " selected for editing.")
            End If
        Catch ex As Exception
            ShowEditError("Unable to select crew: " & ex.Message)
        End Try
    End Sub

    Private Function ReadCrewByRowID(ByVal rowID As Long) As DataRow
        Dim dt As New DataTable()
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand("SELECT MobileRowID,ID,Name,Phone,HomeAddress,areaa,xloc,yloc,note FROM dbo.mobile WHERE MobileRowID=@RowID", con)
                cmd.Parameters.Add("@RowID", SqlDbType.BigInt).Value = rowID
                Using da As New SqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using
        Return If(dt.Rows.Count = 0, Nothing, dt.Rows(0))
    End Function

    Private Function CountCrewID(ByVal crewID As Integer) As Integer
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand("SELECT COUNT(*) FROM dbo.mobile WHERE ID=@ID", con)
                cmd.Parameters.Add("@ID", SqlDbType.Int).Value = crewID
                con.Open()
                Return Convert.ToInt32(cmd.ExecuteScalar())
            End Using
        End Using
    End Function

    Private Sub LoadCrewIntoEditFields(ByVal r As DataRow)
        Dim crewID As Integer = Convert.ToInt32(r("ID")), area As Integer = 1
        Integer.TryParse(SafeString(r("areaa")), area)
        hfSelectedCrewID.Value = crewID.ToString(CultureInfo.InvariantCulture)
        hfSelectedMobileRowID.Value = Convert.ToString(r("MobileRowID"), CultureInfo.InvariantCulture)
        txtEditID.Text = hfSelectedCrewID.Value
        lblSelectedRecord.Text = "Selected database record #" & hfSelectedMobileRowID.Value
        txtEditName.Text = SafeString(r("Name"))
        txtEditPhone.Text = SafeString(r("Phone"))
        txtEditAddress.Text = SafeString(r("HomeAddress"))
        txtEditLongitude.Text = FormatCoordinate(r("xloc"))
        txtEditLatitude.Text = FormatCoordinate(r("yloc"))
        chkEditAlone.Checked = (area = 3)
        ddlEditArea.SelectedValue = If(area = 2, "2", "1")
        LoadExistingEmployeeType(SafeString(r("note")))
        LoadEditCrewImage(crewID)
    End Sub

    Protected Sub btnSave_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnSave.Click
        hfActiveView.Value = "crewSearchView"
        ClearEditMessage()
        Dim crewID As Integer = 0, rowID As Long = 0
        If Not Integer.TryParse(hfSelectedCrewID.Value, crewID) OrElse Not Long.TryParse(hfSelectedMobileRowID.Value, rowID) Then
            ShowEditError("Select the exact crew record first.")
            Return
        End If
        Try
            RequireCrewModificationAccess()
            Dim crewName As String = txtEditName.Text.Trim(), phone As String = txtEditPhone.Text.Trim()
            Dim address As String = txtEditAddress.Text.Trim()
            Dim area As Integer = GetSelectedArea(ddlEditArea.SelectedValue, chkEditAlone.Checked)
            Dim employeeType As String = ValidateEmployeeType(ddlEditEmployeeType.SelectedValue, True)
            Dim lon As Decimal? = Nothing, lat As Decimal? = Nothing
            ValidateCrewValues(crewID, crewName, address, txtEditLongitude.Text, txtEditLatitude.Text, lon, lat)
            Dim picture As Byte() = Nothing
            If fuEditCrewImage.HasFile Then picture = ReadAndValidateCrewImage(fuEditCrewImage)
            Dim count As Integer = UpdateSelectedCrew(rowID, crewID, crewName, phone, address, area, lon, lat, picture, employeeType)
            Dim current As DataRow = ReadCrewByRowID(rowID)
            If current IsNot Nothing Then LoadCrewIntoEditFields(current)
            If txtSearch.Text.Trim() <> "" Then BindCrewSearch(txtSearch.Text.Trim())
            If count > 1 Then
                ShowEditSuccess("Only selected record #" & rowID & " updated. Shared geofence/picture unchanged while duplicate IDs exist.")
            Else
                ShowEditSuccess("Selected crew record and geofence updated. Picture updated if uploaded.")
            End If
        Catch ex As Exception
            ShowEditError("Unable to save crew record: " & ex.Message)
        End Try
    End Sub

    Private Function UpdateSelectedCrew(ByVal rowID As Long, ByVal crewID As Integer, ByVal crewName As String,
                                         ByVal phone As String, ByVal address As String, ByVal area As Integer,
                                         ByVal longitude As Decimal?, ByVal latitude As Decimal?,
                                         ByVal picture As Byte(), ByVal employeeType As String) As Integer
        Using con As New SqlConnection(ConnectionString)
            con.Open()
            Using tran As SqlTransaction = con.BeginTransaction(IsolationLevel.Serializable)
                Try
                    Dim count As Integer = CountCrewWithinTransaction(con, tran, crewID)
                    If count > 1 AndAlso picture IsNot Nothing Then Throw New ApplicationException("Remove duplicate Crew IDs before replacing their shared crew picture.")
                    Using cmd As New SqlCommand(
                        "UPDATE dbo.mobile SET Name=@Name,Phone=@Phone,HomeAddress=@Address,areaa=@Area,xloc=@Longitude,yloc=@Latitude," &
                        "note=CASE WHEN @KeepEmployeeType=1 THEN note WHEN LOWER(LTRIM(RTRIM(ISNULL(note,N''))))=@EmployeeType THEN note ELSE @EmployeeType END " &
                        "WHERE MobileRowID=@RowID AND ID=@ID", con, tran)
                        AddCrewUpdateParameters(cmd, crewID, crewName, phone, address, area, longitude, latitude)
                        cmd.Parameters.Add("@KeepEmployeeType", SqlDbType.Bit).Value = (employeeType = "__KEEP__")
                        cmd.Parameters.Add("@EmployeeType", SqlDbType.NVarChar, 30).Value = If(employeeType = "__KEEP__", DirectCast(DBNull.Value, Object), employeeType)
                        cmd.Parameters.Add("@RowID", SqlDbType.BigInt).Value = rowID
                        If cmd.ExecuteNonQuery() <> 1 Then Throw New ApplicationException("Selected record was not found. Search again.")
                    End Using
                    If count = 1 Then
                        UpsertGeofencePoint(crewID, crewName, address, longitude, latitude, con, tran)
                        If picture IsNot Nothing Then UpsertCrewImage(crewID, picture, con, tran)
                    End If
                    tran.Commit()
                    Return count
                Catch
                    tran.Rollback()
                    Throw
                End Try
            End Using
        End Using
    End Function

    Protected Sub btnAddNew_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnAddNew.Click
        hfActiveView.Value = "crewAddView"
        ClearNewMessage()
        Dim crewID As Integer = 0
        If Not Integer.TryParse(txtNewID.Text.Trim(), crewID) Then ShowNewError("Please enter a valid Crew ID.") : Return
        Try
            RequireCrewModificationAccess()
            Dim crewName As String = txtNewName.Text.Trim(), phone As String = txtNewPhone.Text.Trim()
            Dim address As String = txtNewAddress.Text.Trim()
            Dim area As Integer = GetSelectedArea(ddlNewArea.SelectedValue, chkNewAlone.Checked)
            Dim employeeType As String = ValidateEmployeeType(ddlNewEmployeeType.SelectedValue, False)
            Dim lon As Decimal? = Nothing, lat As Decimal? = Nothing
            ValidateCrewValues(crewID, crewName, address, txtNewLongitude.Text, txtNewLatitude.Text, lon, lat)
            Dim picture As Byte() = Nothing
            If fuNewCrewImage.HasFile Then picture = ReadAndValidateCrewImage(fuNewCrewImage)
            InsertCrewAndGeofence(crewID, crewName, phone, address, area, lon, lat, picture, employeeType)
            ClearNewFields()
            ShowNewSuccess("New crew record added successfully. Duplicate Crew IDs are not allowed.")
        Catch ex As Exception
            ShowNewError("Unable to add crew: " & ex.Message)
        End Try
    End Sub

    Private Sub InsertCrewAndGeofence(ByVal crewID As Integer, ByVal crewName As String, ByVal phone As String,
                                      ByVal address As String, ByVal area As Integer, ByVal longitude As Decimal?,
                                      ByVal latitude As Decimal?, ByVal crewImage As Byte(), ByVal employeeType As String)
        Using con As New SqlConnection(ConnectionString)
            con.Open()
            Using tran As SqlTransaction = con.BeginTransaction(IsolationLevel.Serializable)
                Try
                    If CountCrewWithinTransaction(con, tran, crewID) > 0 Then
                        Throw New ApplicationException("Crew ID " & crewID & " already exists. Search for the existing record instead.")
                    End If
                    Using cmd As New SqlCommand(
                        "INSERT INTO dbo.mobile(ID,Name,Phone,HomeAddress,areaa,xloc,yloc,note) " &
                        "VALUES(@ID,@Name,@Phone,@Address,@Area,@Longitude,@Latitude,@EmployeeType)", con, tran)
                        AddCrewUpdateParameters(cmd, crewID, crewName, phone, address, area, longitude, latitude)
                        cmd.Parameters.Add("@EmployeeType", SqlDbType.NVarChar, 30).Value = employeeType
                        If cmd.ExecuteNonQuery() <> 1 Then Throw New ApplicationException("Insert failed.")
                    End Using
                    UpsertGeofencePoint(crewID, crewName, address, longitude, latitude, con, tran)
                    If crewImage IsNot Nothing Then UpsertCrewImage(crewID, crewImage, con, tran)
                    tran.Commit()
                Catch
                    tran.Rollback()
                    Throw
                End Try
            End Using
        End Using
    End Sub

    Private Sub AddCrewUpdateParameters(ByVal cmd As SqlCommand, ByVal crewID As Integer,
                                        ByVal crewName As String, ByVal phone As String, ByVal address As String,
                                        ByVal area As Integer, ByVal longitude As Decimal?, ByVal latitude As Decimal?)
        If crewName.Length > 50 Then Throw New ApplicationException("Crew name must not exceed 50 characters.")
        If phone.Length > 20 Then Throw New ApplicationException("Mobile must not exceed 20 characters.")
        cmd.Parameters.Add("@ID", SqlDbType.Int).Value = crewID
        cmd.Parameters.Add("@Name", SqlDbType.NVarChar, 50).Value = crewName
        cmd.Parameters.Add("@Phone", SqlDbType.NVarChar, 20).Value = DbValue(phone)
        cmd.Parameters.Add("@Address", SqlDbType.NVarChar, -1).Value = address
        cmd.Parameters.Add("@Area", SqlDbType.Int).Value = area
        AddMobileCoordinateParameter(cmd, "@Longitude", longitude)
        AddMobileCoordinateParameter(cmd, "@Latitude", latitude)
    End Sub

    Protected Sub gvCrewResults_RowDataBound(ByVal sender As Object, ByVal e As GridViewRowEventArgs) Handles gvCrewResults.RowDataBound
        If e.Row.RowType = DataControlRowType.DataRow Then
            Dim link As LinkButton = TryCast(e.Row.FindControl("btnDeleteRow"), LinkButton)
            If link IsNot Nothing Then link.Visible = IsAdministrator
        End If
    End Sub

    Protected Sub gvCrewResults_RowCommand(ByVal sender As Object, ByVal e As GridViewCommandEventArgs) Handles gvCrewResults.RowCommand
        If Not String.Equals(e.CommandName, "DeleteCrewRow", StringComparison.Ordinal) Then Return
        hfActiveView.Value = "crewSearchView"
        ClearEditMessage()
        If Not IsAdministrator Then ShowEditError("Only a TMS administrator can delete crew records.") : Return
        Dim rowID As Long = 0
        If Not Long.TryParse(Convert.ToString(e.CommandArgument), rowID) Then ShowEditError("Invalid selected record.") : Return
        Try
            DeleteExactCrewRow(rowID, Nothing)
            ClearEditFields()
            If txtSearch.Text.Trim() <> "" Then BindCrewSearch(txtSearch.Text.Trim())
            ShowEditSuccess("Selected database record #" & rowID & " deleted. Shared photo and geofence data were retained.")
        Catch ex As Exception
            ShowEditError("Unable to delete selected record: " & ex.Message)
        End Try
    End Sub

    Protected Sub btnDelete_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnDelete.Click
        hfActiveView.Value = "crewSearchView"
        ClearEditMessage()
        If Not IsAdministrator Then ShowEditError("Only a TMS administrator can delete crew records.") : Return
        Dim crewID As Integer = 0, rowID As Long = 0
        If Not Integer.TryParse(hfSelectedCrewID.Value, crewID) OrElse Not Long.TryParse(hfSelectedMobileRowID.Value, rowID) Then
            ShowEditError("Select the exact crew record first.")
            Return
        End If
        Try
            DeleteExactCrewRow(rowID, crewID)
            ClearEditFields()
            If txtSearch.Text.Trim() <> "" Then BindCrewSearch(txtSearch.Text.Trim())
            ShowEditSuccess("Selected record #" & rowID & " deleted. Shared photo and geofence data were retained.")
        Catch ex As Exception
            ShowEditError("Unable to delete selected record: " & ex.Message)
        End Try
    End Sub

    Private Sub DeleteExactCrewRow(ByVal rowID As Long, ByVal expectedCrewID As Integer?)
        If Not IsAdministrator Then Throw New UnauthorizedAccessException("Only an administrator can delete crew records.")
        Using con As New SqlConnection(ConnectionString)
            con.Open()
            Using tran As SqlTransaction = con.BeginTransaction(IsolationLevel.Serializable)
                Try
                    Dim crewID As Integer
                    Using cmd As New SqlCommand("SELECT ID FROM dbo.mobile WITH(UPDLOCK,HOLDLOCK) WHERE MobileRowID=@RowID", con, tran)
                        cmd.Parameters.Add("@RowID", SqlDbType.BigInt).Value = rowID
                        Dim value As Object = cmd.ExecuteScalar()
                        If value Is Nothing OrElse value Is DBNull.Value Then Throw New ApplicationException("Record not found. Search again.")
                        crewID = Convert.ToInt32(value)
                    End Using
                    If expectedCrewID.HasValue AndAlso expectedCrewID.Value <> crewID Then Throw New ApplicationException("Selected crew record changed. Search again.")
                    Using cmd As New SqlCommand("DELETE FROM dbo.mobile WHERE MobileRowID=@RowID AND ID=@ID", con, tran)
                        cmd.Parameters.Add("@RowID", SqlDbType.BigInt).Value = rowID
                        cmd.Parameters.Add("@ID", SqlDbType.Int).Value = crewID
                        If cmd.ExecuteNonQuery() <> 1 Then Throw New ApplicationException("Delete did not affect exactly one record.")
                    End Using
                    ' Keep shared pictures and geofences. They use CrewID, not MobileRowID.
                    ' Removing a picture remains a separate administrator-only action.
                    tran.Commit()
                Catch ex As SqlException
                    Try
                        tran.Rollback()
                    Catch
                    End Try
                    Throw New ApplicationException("Crew record deletion blocked by SQL Server (error " & ex.Number & "): " & ex.Message & ". Check foreign-key dependencies on dbo.mobile.", ex)
                Catch
                    Try
                        tran.Rollback()
                    Catch
                    End Try
                    Throw
                End Try
            End Using
        End Using
    End Sub

    Private Function CountCrewWithinTransaction(ByVal con As SqlConnection, ByVal tran As SqlTransaction, ByVal crewID As Integer) As Integer
        ' No INDEX(IX_mobile_ID) hint. Works even when that optional index is absent.
        Using cmd As New SqlCommand("SELECT COUNT(*) FROM dbo.mobile WITH(UPDLOCK,HOLDLOCK) WHERE ID=@ID", con, tran)
            cmd.Parameters.Add("@ID", SqlDbType.Int).Value = crewID
            Return Convert.ToInt32(cmd.ExecuteScalar())
        End Using
    End Function

    Private Function BuildGeofenceName(ByVal crewID As Integer, ByVal crewName As String, ByVal address As String) As String
        Dim s As String = crewID.ToString(CultureInfo.InvariantCulture) & "/" & crewName.Trim() & "/" & address.Trim()
        If s.Length > 255 Then Throw New ApplicationException("Geofence label is longer than 255 characters.")
        Return s
    End Function
    Private Sub UpsertGeofencePoint(ByVal crewID As Integer, ByVal crewName As String, ByVal address As String,
                                    ByVal longitude As Decimal?, ByVal latitude As Decimal?, ByVal con As SqlConnection, ByVal tran As SqlTransaction)
        Using cmd As New SqlCommand(
            "IF EXISTS(SELECT 1 FROM dbo.GeofencePoints WITH(UPDLOCK,HOLDLOCK) WHERE ID=@ID) " &
            "UPDATE dbo.GeofencePoints SET GeofenceName=@Name,Longitude=@Lon,Latitude=@Lat WHERE ID=@ID " &
            "ELSE INSERT INTO dbo.GeofencePoints(ID,GeofenceName,Longitude,Latitude) VALUES(@ID,@Name,@Lon,@Lat)", con, tran)
            cmd.Parameters.Add("@ID", SqlDbType.Int).Value = crewID
            cmd.Parameters.Add("@Name", SqlDbType.NVarChar, 255).Value = BuildGeofenceName(crewID, crewName, address)
            AddGeofenceCoordinateParameter(cmd, "@Lon", longitude)
            AddGeofenceCoordinateParameter(cmd, "@Lat", latitude)
            cmd.ExecuteNonQuery()
        End Using
    End Sub
    Private Sub AddMobileCoordinateParameter(ByVal cmd As SqlCommand, ByVal name As String, ByVal coordinate As Decimal?)
        cmd.Parameters.Add(name, SqlDbType.NChar, 20).Value = If(coordinate.HasValue,
            DirectCast(coordinate.GetValueOrDefault().ToString("0.########", CultureInfo.InvariantCulture), Object), DBNull.Value)
    End Sub
    Private Sub AddGeofenceCoordinateParameter(ByVal cmd As SqlCommand, ByVal name As String, ByVal coordinate As Decimal?)
        Dim p As SqlParameter = cmd.Parameters.Add(name, SqlDbType.Decimal)
        p.Precision = 12
        p.Scale = 8
        p.Value = If(coordinate.HasValue, DirectCast(Math.Round(coordinate.GetValueOrDefault(), 8), Object), DBNull.Value)
    End Sub

    Private Function ReadAndValidateCrewImage(ByVal upload As FileUpload) As Byte()
        If upload Is Nothing OrElse Not upload.HasFile Then Return Nothing
        If upload.PostedFile.ContentLength <= 0 Then Throw New ApplicationException("Selected crew picture is empty.")
        If upload.PostedFile.ContentLength > MaxCrewImageBytes Then Throw New ApplicationException("Crew picture must not exceed 5 MB.")
        Dim extension As String = Path.GetExtension(upload.FileName).ToLowerInvariant()
        If extension <> ".jpg" AndAlso extension <> ".jpeg" AndAlso extension <> ".png" Then Throw New ApplicationException("Only JPG and PNG are allowed.")
        Dim bytes As Byte()
        Using reader As New BinaryReader(upload.PostedFile.InputStream)
            bytes = reader.ReadBytes(upload.PostedFile.ContentLength)
        End Using
        If Not IsValidCrewImage(bytes, extension) Then Throw New ApplicationException("Invalid JPG/PNG image signature.")
        Return bytes
    End Function
    Private Function IsValidCrewImage(ByVal bytes As Byte(), ByVal extension As String) As Boolean
        If bytes Is Nothing Then Return False
        If extension = ".png" Then
            Return bytes.Length >= 8 AndAlso bytes(0) = &H89 AndAlso bytes(1) = &H50 AndAlso bytes(2) = &H4E AndAlso bytes(3) = &H47 AndAlso bytes(4) = &HD AndAlso bytes(5) = &HA AndAlso bytes(6) = &H1A AndAlso bytes(7) = &HA
        End If
        Return bytes.Length >= 3 AndAlso bytes(0) = &HFF AndAlso bytes(1) = &HD8 AndAlso bytes(2) = &HFF
    End Function
    Private Sub UpsertCrewImage(ByVal crewID As Integer, ByVal bytes As Byte(), ByVal con As SqlConnection, ByVal tran As SqlTransaction)
        Using cmd As New SqlCommand(
            "IF EXISTS(SELECT 1 FROM dbo.CrewImages WITH(UPDLOCK,HOLDLOCK) WHERE CrewID=@ID) " &
            "UPDATE dbo.CrewImages SET CrewImage=@Img WHERE CrewID=@ID " &
            "ELSE INSERT INTO dbo.CrewImages(CrewID,CrewImage) VALUES(@ID,@Img)", con, tran)
            cmd.Parameters.Add("@ID", SqlDbType.Int).Value = crewID
            cmd.Parameters.Add("@Img", SqlDbType.VarBinary, -1).Value = bytes
            cmd.ExecuteNonQuery()
        End Using
    End Sub
    Private Sub LoadEditCrewImage(ByVal crewID As Integer)
        ClearEditCrewImagePreview()
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand("SELECT CrewImage FROM dbo.CrewImages WHERE CrewID=@ID", con)
                cmd.Parameters.Add("@ID", SqlDbType.Int).Value = crewID
                con.Open()
                Dim value As Object = cmd.ExecuteScalar()
                If value Is Nothing OrElse value Is DBNull.Value Then Return
                Dim bytes As Byte() = DirectCast(value, Byte())
                If bytes.Length = 0 Then Return
                imgEditCrew.ImageUrl = "data:" & DetectCrewImageContentType(bytes) & ";base64," & Convert.ToBase64String(bytes)
                imgEditCrew.Visible = True
                pnlEditNoPhoto.Visible = False
            End Using
        End Using
    End Sub
    Private Function DetectCrewImageContentType(ByVal bytes As Byte()) As String
        If bytes IsNot Nothing AndAlso bytes.Length >= 8 AndAlso bytes(0) = &H89 AndAlso bytes(1) = &H50 AndAlso bytes(2) = &H4E AndAlso bytes(3) = &H47 Then Return "image/png"
        Return "image/jpeg"
    End Function
    Private Sub ClearEditCrewImagePreview()
        imgEditCrew.ImageUrl = ""
        imgEditCrew.Visible = False
        pnlEditNoPhoto.Visible = True
    End Sub

    Protected Sub btnRemovePicture_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRemovePicture.Click
        hfActiveView.Value = "crewSearchView"
        ClearEditMessage()
        If Not IsAdministrator Then ShowEditError("Only a TMS administrator can remove crew pictures.") : Return
        Dim crewID As Integer = 0, rowID As Long = 0
        If Not Integer.TryParse(hfSelectedCrewID.Value, crewID) OrElse Not Long.TryParse(hfSelectedMobileRowID.Value, rowID) Then
            ShowEditError("Select a specific crew record first.") : Return
        End If
        Try
            Using con As New SqlConnection(ConnectionString)
                con.Open()
                Using tran As SqlTransaction = con.BeginTransaction(IsolationLevel.Serializable)
                    Try
                        Dim actualCrewID As Integer
                        Using cmd As New SqlCommand("SELECT ID FROM dbo.mobile WITH(UPDLOCK,HOLDLOCK) WHERE MobileRowID=@RowID", con, tran)
                            cmd.Parameters.Add("@RowID", SqlDbType.BigInt).Value = rowID
                            Dim value As Object = cmd.ExecuteScalar()
                            If value Is Nothing OrElse value Is DBNull.Value Then Throw New ApplicationException("Selected record no longer exists.")
                            actualCrewID = Convert.ToInt32(value)
                        End Using
                        If actualCrewID <> crewID Then Throw New ApplicationException("Selected crew record changed. Search again.")
                        Using cmd As New SqlCommand("DELETE FROM dbo.CrewImages WHERE CrewID=@ID", con, tran)
                            cmd.Parameters.Add("@ID", SqlDbType.Int).Value = crewID
                            cmd.ExecuteNonQuery()
                        End Using
                        tran.Commit()
                    Catch
                        tran.Rollback()
                        Throw
                    End Try
                End Using
            End Using
            ClearEditCrewImagePreview()
            ShowEditSuccess("Crew picture removed. Crew details and geofence were retained. All duplicate records sharing Crew ID " & crewID & " now have no picture.")
        Catch ex As Exception
            ShowEditError("Unable to remove picture: " & ex.Message)
        End Try
    End Sub

    Protected Sub btnShareCrewCard_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnShareCrewCard.Click
        hfActiveView.Value = "crewSearchView"
        ClearEditMessage()
        Dim rowID As Long = 0, crewID As Integer = 0
        If Not Long.TryParse(hfSelectedMobileRowID.Value, rowID) OrElse Not Integer.TryParse(hfSelectedCrewID.Value, crewID) Then
            ShowEditError("Select a crew record first.") : Return
        End If
        Try
            RequireCrewModificationAccess()
            Dim r As DataRow = ReadCrewByRowID(rowID)
            If r Is Nothing OrElse Convert.ToInt32(r("ID")) <> crewID Then Throw New ApplicationException("Crew record changed. Search again.")
            Dim lon As Decimal, lat As Decimal
            Dim hasLocation As Boolean = TryGetDecimalValue(r("xloc"), lon) AndAlso TryGetDecimalValue(r("yloc"), lat)
            Dim locationUrl As String = If(hasLocation, BuildGoogleMapsUrl(lat, lon), "")
            Dim photo As Byte() = Nothing
            Using con As New SqlConnection(ConnectionString)
                Using cmd As New SqlCommand("SELECT CrewImage FROM dbo.CrewImages WHERE CrewID=@ID", con)
                    cmd.Parameters.Add("@ID", SqlDbType.Int).Value = crewID
                    con.Open()
                    Dim value As Object = cmd.ExecuteScalar()
                    If value IsNot Nothing AndAlso value IsNot DBNull.Value Then photo = DirectCast(value, Byte())
                End Using
            End Using
            DownloadCrewCardEmailDraft(crewID, SafeString(r("Name")), SafeString(r("Phone")),
                GetCrewAreaText(r("areaa")), SafeString(r("HomeAddress")), locationUrl, photo)
        Catch ex As Exception
            ShowEditError("Unable to prepare crew card email: " & ex.Message)
        End Try
    End Sub
    Private Function GetCrewAreaText(ByVal value As Object) As String
        Dim area As Integer = 1
        Integer.TryParse(SafeString(value), area)
        Return If(area = 3, "Alone", If(area = 2, "Western Area", "Eastern Area"))
    End Function
    Private Function TryGetDecimalValue(ByVal value As Object, ByRef result As Decimal) As Boolean
        result = 0D
        If value Is Nothing OrElse value Is DBNull.Value Then Return False
        Return Decimal.TryParse(Convert.ToString(value).Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, result)
    End Function
    Private Function BuildGoogleMapsUrl(ByVal latitude As Decimal, ByVal longitude As Decimal) As String
        Return "https://www.google.com/maps?q=" & latitude.ToString("0.########", CultureInfo.InvariantCulture) & "," & longitude.ToString("0.########", CultureInfo.InvariantCulture)
    End Function
    Private Function EncodeMimeHeader(ByVal value As String) As String
        Return "=?utf-8?B?" & Convert.ToBase64String(Encoding.UTF8.GetBytes(value)) & "?="
    End Function
    Private Sub DownloadCrewCardEmailDraft(ByVal crewID As Integer, ByVal crewName As String,
                                            ByVal phone As String, ByVal areaText As String, ByVal address As String,
                                            ByVal locationUrl As String, ByVal crewImage As Byte())
        Dim boundary As String = "----=_CrewCard_" & Guid.NewGuid().ToString("N")
        Dim hasImage As Boolean = crewImage IsNot Nothing AndAlso crewImage.Length > 0
        Dim html As String = BuildCrewCardEmailHtml(crewID, crewName, phone, areaText, address, locationUrl, hasImage)
        Dim eml As New StringBuilder()
        eml.Append("X-Unsent: 1" & vbCrLf)
        eml.Append("MIME-Version: 1.0" & vbCrLf)
        eml.Append("Subject: " & EncodeMimeHeader("Crew Transportation Information - " & crewID.ToString() & " - " & crewName) & vbCrLf)
        eml.Append("Content-Type: multipart/related; boundary=""" & boundary & """" & vbCrLf & vbCrLf)
        eml.Append("--" & boundary & vbCrLf & "Content-Type: text/html; charset=utf-8" & vbCrLf)
        eml.Append("Content-Transfer-Encoding: base64" & vbCrLf & vbCrLf)
        eml.Append(Convert.ToBase64String(Encoding.UTF8.GetBytes(html), Base64FormattingOptions.InsertLineBreaks) & vbCrLf)
        If hasImage Then
            eml.Append("--" & boundary & vbCrLf)
            eml.Append("Content-Type: " & DetectCrewImageContentType(crewImage) & vbCrLf)
            eml.Append("Content-Transfer-Encoding: base64" & vbCrLf)
            eml.Append("Content-ID: <crewphoto>" & vbCrLf)
            eml.Append("Content-Disposition: inline; filename=""CrewPhoto""" & vbCrLf & vbCrLf)
            eml.Append(Convert.ToBase64String(crewImage, Base64FormattingOptions.InsertLineBreaks) & vbCrLf)
        End If
        eml.Append("--" & boundary & "--" & vbCrLf)
        Dim bytes As Byte() = Encoding.UTF8.GetBytes(eml.ToString())
        Response.Clear()
        Response.Buffer = True
        Response.ContentType = "message/rfc822"
        Response.AddHeader("Content-Disposition", "attachment; filename=""CrewCard_" & crewID.ToString() & ".eml""")
        Response.OutputStream.Write(bytes, 0, bytes.Length)
        Response.Flush()
        HttpContext.Current.ApplicationInstance.CompleteRequest()
    End Sub
    Private Function BuildCrewCardEmailHtml(ByVal crewID As Integer, ByVal crewName As String,
                                             ByVal phone As String, ByVal areaText As String, ByVal address As String,
                                             ByVal locationUrl As String, ByVal hasImage As Boolean) As String
        Dim photo As String = If(hasImage,
            "<img src=""cid:crewphoto"" width=""100"" height=""120"" style=""object-fit:cover;border:1px solid #b9c7d1;"" alt=""Crew Picture"" />",
            "<div style=""width:100px;height:120px;border:1px dashed #aebbc5;text-align:center;line-height:120px;"">No Picture</div>")
        Dim locationLink As String = If(locationUrl <> "", "<p><a href=""" & Server.HtmlEncode(locationUrl) & """>View Crew Location</a></p>", "")
        Return "<!DOCTYPE html><html><body style=""font-family:Tahoma,Arial;background:#f3f6f8;padding:20px;color:#263746;"">" &
            "<table width=""560"" style=""background:white;border:1px solid #c9d5de;"" cellspacing=""0"" cellpadding=""16"">" &
            "<tr style=""background:#1f4667;color:white;""><td><b>CREW INFORMATION CARD</b></td><td align=""right"">" & crewID.ToString() & "</td></tr>" &
            "<tr><td><h2>" & Server.HtmlEncode(crewName) & "</h2><p><b>Mobile:</b> " & Server.HtmlEncode(phone) & "</p>" &
            "<p><b>Area:</b> " & Server.HtmlEncode(areaText) & "</p><p><b>Address:</b> " & Server.HtmlEncode(address) & "</p>" & locationLink &
            "</td><td valign=""top"">" & photo & "</td></tr>" &
            "<tr><td colspan=""2"" style=""background:#f7f9fa;"">Transportation Management System</td></tr></table></body></html>"
    End Function

    Private Sub LoadExistingEmployeeType(ByVal noteValue As String)
        Dim trimmed As String = If(noteValue, "").Trim()
        Select Case trimmed.ToLowerInvariant()
            Case "cockpit crew", "cabin crew", "other"
                ddlEditEmployeeType.SelectedValue = trimmed.ToLowerInvariant()
                lblExistingEmployeeTypeNote.Text = ""
                lblExistingEmployeeTypeNote.Visible = False
            Case Else
                ddlEditEmployeeType.SelectedValue = "__KEEP__"
                If trimmed = "" Then
                    lblExistingEmployeeTypeNote.Text = "No employee type recorded. Choose a type or retain blank note."
                Else
                    Dim displayNote As String = If(trimmed.Length > 300, trimmed.Substring(0, 300) & "...", trimmed)
                    lblExistingEmployeeTypeNote.Text = "Existing note (retained unless changed): " & Server.HtmlEncode(displayNote)
                End If
                lblExistingEmployeeTypeNote.Visible = True
        End Select
    End Sub
    Private Function ValidateEmployeeType(ByVal selected As String, ByVal allowKeep As Boolean) As String
        Dim value As String = If(selected, "").Trim().ToLowerInvariant()
        Select Case value
            Case "cockpit crew", "cabin crew", "other"
                Return value
            Case "__keep__"
                If allowKeep Then Return "__KEEP__"
        End Select
        Throw New ApplicationException("Select an Employee Type: Cockpit Crew, Cabin Crew, or Other.")
    End Function
    Private Function GetSelectedArea(ByVal selectedValue As String, ByVal aloneChecked As Boolean) As Integer
        Return If(aloneChecked, 3, If(selectedValue = "2", 2, 1))
    End Function
    Private Sub ValidateCrewValues(ByVal crewID As Integer, ByVal crewName As String, ByVal address As String,
                                   ByVal longitudeText As String, ByVal latitudeText As String,
                                   ByRef longitude As Decimal?, ByRef latitude As Decimal?)
        If crewID <= 0 Then Throw New ApplicationException("Crew ID must be greater than zero.")
        If crewName.Length = 0 Then Throw New ApplicationException("Crew name is required.")
        If address.Length = 0 Then Throw New ApplicationException("Address is required.")
        Dim lo As String = If(longitudeText, "").Trim(), la As String = If(latitudeText, "").Trim()
        If lo = "" AndAlso la = "" Then longitude = Nothing : latitude = Nothing : Return
        If lo = "" OrElse la = "" Then Throw New ApplicationException("Enter both longitude and latitude, or leave both blank.")
        Dim parsedLo As Decimal, parsedLa As Decimal
        If Not TryParseCoordinate(lo, parsedLo) OrElse parsedLo < -180D OrElse parsedLo > 180D Then Throw New ApplicationException("Longitude must be between -180 and 180.")
        If Not TryParseCoordinate(la, parsedLa) OrElse parsedLa < -90D OrElse parsedLa > 90D Then Throw New ApplicationException("Latitude must be between -90 and 90.")
        longitude = parsedLo : latitude = parsedLa
    End Sub
    Private Function TryParseCoordinate(ByVal value As String, ByRef result As Decimal) As Boolean
        Return Decimal.TryParse(If(value, "").Trim().Replace(",", "."), NumberStyles.AllowDecimalPoint Or NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, result)
    End Function
    Private Function SafeString(ByVal value As Object) As String
        Return If(value Is Nothing OrElse value Is DBNull.Value, "", Convert.ToString(value).Trim())
    End Function
    Private Function DbValue(ByVal value As String) As Object
        Return If(String.IsNullOrWhiteSpace(value), DirectCast(DBNull.Value, Object), value.Trim())
    End Function
    Private Function FormatCoordinate(ByVal value As Object) As String
        If value Is Nothing OrElse value Is DBNull.Value Then Return ""
        Dim parsed As Decimal
        If TryGetDecimalValue(value, parsed) Then Return parsed.ToString("0.########", CultureInfo.InvariantCulture)
        Return Convert.ToString(value).Trim()
    End Function
    Private Sub ClearEditFields()
        hfSelectedCrewID.Value = "" : hfSelectedMobileRowID.Value = ""
        lblSelectedRecord.Text = "No record selected"
        txtEditID.Text = "" : txtEditName.Text = "" : txtEditPhone.Text = ""
        txtEditAddress.Text = "" : txtEditLongitude.Text = "" : txtEditLatitude.Text = ""
        ddlEditArea.SelectedValue = "1" : chkEditAlone.Checked = False
        ddlEditEmployeeType.SelectedValue = "__KEEP__"
        lblExistingEmployeeTypeNote.Text = "" : lblExistingEmployeeTypeNote.Visible = False
        gvCrewResults.SelectedIndex = -1
        ClearEditCrewImagePreview()
    End Sub
    Private Sub ClearNewFields()
        txtNewID.Text = "" : txtNewName.Text = "" : txtNewPhone.Text = ""
        txtNewAddress.Text = "" : txtNewLongitude.Text = "" : txtNewLatitude.Text = ""
        ddlNewArea.SelectedValue = "1" : chkNewAlone.Checked = False
        ddlNewEmployeeType.SelectedValue = ""
    End Sub
    Private Sub ShowEditSuccess(ByVal message As String)
        lblEditMessage.Text = Server.HtmlEncode(message) : lblEditMessage.CssClass = "message success" : lblEditMessage.Visible = True
    End Sub
    Private Sub ShowEditError(ByVal message As String)
        lblEditMessage.Text = Server.HtmlEncode(message) : lblEditMessage.CssClass = "message error" : lblEditMessage.Visible = True
    End Sub
    Private Sub ClearEditMessage()
        lblEditMessage.Text = "" : lblEditMessage.Visible = False
    End Sub
    Private Sub ShowNewSuccess(ByVal message As String)
        lblNewMessage.Text = Server.HtmlEncode(message) : lblNewMessage.CssClass = "message success" : lblNewMessage.Visible = True
    End Sub
    Private Sub ShowNewError(ByVal message As String)
        lblNewMessage.Text = Server.HtmlEncode(message) : lblNewMessage.CssClass = "message error" : lblNewMessage.Visible = True
    End Sub
    Private Sub ClearNewMessage()
        lblNewMessage.Text = "" : lblNewMessage.Visible = False
    End Sub
End Class
