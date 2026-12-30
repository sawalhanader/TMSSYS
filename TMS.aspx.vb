Imports System
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.IO
Imports System.Configuration
Imports System.Collections.Generic
Imports System.Linq
Imports System.Globalization
Imports System.Web
Imports System.Web.Services
Imports System.Web.Script.Services
Imports System.Web.UI
Imports System.Web.UI.WebControls
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports System.Drawing
Imports System.Drawing.Drawing2D
Imports System.Drawing.Imaging

Partial Public Class TMS
    Inherits System.Web.UI.Page


    ' These controls were added within updRoster.ContentTemplate.  Resolving them
    ' through the control tree avoids BC30451 when the Visual Studio Web Site
    ' compiler has not refreshed its generated ASPX field declarations.
    Private Function FindDualRosterControl(ByVal parent As System.Web.UI.Control, ByVal controlID As String) As System.Web.UI.Control
        If parent Is Nothing Then Return Nothing
        If String.Equals(parent.ID, controlID, StringComparison.Ordinal) Then Return parent
        For Each child As System.Web.UI.Control In parent.Controls
            Dim found As System.Web.UI.Control = FindDualRosterControl(child, controlID)
            If found IsNot Nothing Then Return found
        Next
        Return Nothing
    End Function

    Protected ReadOnly Property SecondRosterGridControl As GridView
        Get
            Dim result As GridView = TryCast(FindDualRosterControl(Me, "gvRosterSecond"), GridView)
            If result Is Nothing Then Throw New InvalidOperationException("The installed TMS.aspx is missing gvRosterSecond. Replace TMS.aspx and TMS.aspx.vb together.")
            Return result
        End Get
    End Property

    Protected ReadOnly Property SecondRosterDateControl As TextBox
        Get
            Dim result As TextBox = TryCast(FindDualRosterControl(Me, "txtSecondRosterDate"), TextBox)
            If result Is Nothing Then Throw New InvalidOperationException("The installed TMS.aspx is missing txtSecondRosterDate. Replace TMS.aspx and TMS.aspx.vb together.")
            Return result
        End Get
    End Property

    Protected ReadOnly Property DualDateSplitControl As HiddenField
        Get
            Dim result As HiddenField = TryCast(FindDualRosterControl(Me, "hfDualDateSplit"), HiddenField)
            If result Is Nothing Then Throw New InvalidOperationException("The installed TMS.aspx is missing hfDualDateSplit. Replace TMS.aspx and TMS.aspx.vb together.")
            Return result
        End Get
    End Property

    Protected ReadOnly Property SecondRosterLoadButton As Button
        Get
            Dim result As Button = TryCast(FindDualRosterControl(Me, "btnLoadSecondRoster"), Button)
            If result Is Nothing Then Throw New InvalidOperationException("The installed TMS.aspx is missing btnLoadSecondRoster. Replace TMS.aspx and TMS.aspx.vb together.")
            Return result
        End Get
    End Property

    ' Mandatory announcement gate: before roster controls or postback events run.
    Protected Overrides Sub OnPreInit(ByVal e As EventArgs)
        If TmsAnnouncementStore.UserID() = 0 Then Response.Redirect("login.aspx", True)
        ViewStateUserKey = Session.SessionID & ":" & TmsAnnouncementStore.UserID().ToString(CultureInfo.InvariantCulture)
        If Not TmsAnnouncementStore.ViewingAs() Then
            Dim requiresRead As Boolean = True
            Try
                requiresRead = TmsAnnouncementStore.Pending().Rows.Count > 0
            Catch ex As Exception
                ' Fail closed. The acknowledgment page provides a retry message.
            End Try
            If requiresRead Then Response.Redirect("TmsAnnouncementRequired.aspx", True)
        End If
        MyBase.OnPreInit(e)
    End Sub

    <WebMethod(EnableSession:=True)>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Shared Function GetPendingAnnouncementCount() As Integer
        Return TmsAnnouncementStore.Pending().Rows.Count
    End Function

    Private Const PER_CONTROL_ROOM As Integer = 2
    Private Const PER_ADMIN As Integer = 3
    Private Const PER_TRANSPORTATION As Integer = 4
    Private Const PER_SUPER_CONTROL_ROOM As Integer = 5

    Private Function CurrentPermission() As Integer
        Dim p As Integer = 0
        If Session("per") IsNot Nothing Then
            Integer.TryParse(Convert.ToString(Session("per")), p)
        End If
        Return p
    End Function

    Private Function IsAdminUser() As Boolean
        Return CurrentPermission() = PER_ADMIN
    End Function

    ' Returns True when the current user may permanently delete FullRoster rows.
    ' Admin is always allowed. Control Room and Super Control Room require
    ' PermanentDeleteAccess=1 in [userr]. Transportation/Office is never allowed.
    Protected ReadOnly Property CanPermanentDeleteRosterRows As Boolean
        Get
            Dim permissionValue As Integer = CurrentPermission()

            If permissionValue = PER_ADMIN Then
                Return True
            End If

            If permissionValue <> PER_CONTROL_ROOM AndAlso
               permissionValue <> PER_SUPER_CONTROL_ROOM Then
                Return False
            End If

            Dim userID As Integer = 0
            If Session("UserID") Is Nothing OrElse
               Not Integer.TryParse(Convert.ToString(Session("UserID")), userID) OrElse
               userID <= 0 Then
                Return False
            End If

            Try
                Using con As New SqlConnection(ConnectionString)
                    con.Open()

                    Using columnCmd As New SqlCommand(
                        "SELECT CASE WHEN COL_LENGTH('userr','PermanentDeleteAccess') IS NULL " &
                        "THEN 0 ELSE 1 END", con)

                        If Convert.ToInt32(columnCmd.ExecuteScalar()) <> 1 Then
                            Return False
                        End If
                    End Using

                    Using cmd As New SqlCommand(
                        "SELECT TOP 1 ISNULL(PermanentDeleteAccess,0) " &
                        "FROM [userr] WHERE ID=@ID AND per IN (2,5)", con)

                        cmd.Parameters.Add("@ID", SqlDbType.Int).Value = userID

                        Dim value As Object = cmd.ExecuteScalar()
                        If value Is Nothing OrElse value Is DBNull.Value Then
                            Return False
                        End If

                        Return Convert.ToBoolean(value)
                    End Using
                End Using
            Catch
                Return False
            End Try
        End Get
    End Property

    ' Controls visibility of City Terminal Registration in TMS.
    ' Admins (per=3) always have access. Other users require an explicit
    ' CityTerminalRegistrationAccess=1 grant in dbo.userr.
    ' Fail closed if the column, user, or database is unavailable.
    Protected ReadOnly Property CanViewCityTerminalRegistration As Boolean
        Get
            If CurrentPermission() = PER_ADMIN Then
                Return True
            End If

            Dim userID As Integer = 0
            If Session("UserID") Is Nothing OrElse
               Not Integer.TryParse(Convert.ToString(Session("UserID")), userID) OrElse
               userID <= 0 Then
                Return False
            End If

            Try
                Using con As New SqlConnection(ConnectionString)
                    con.Open()
                    Using columnCmd As New SqlCommand(
                        "SELECT CASE WHEN COL_LENGTH('dbo.userr','CityTerminalRegistrationAccess') " &
                        "IS NULL THEN 0 ELSE 1 END", con)

                        If Convert.ToInt32(columnCmd.ExecuteScalar()) <> 1 Then
                            Return False
                        End If
                    End Using

                    Using cmd As New SqlCommand(
                        "SELECT TOP 1 ISNULL(CityTerminalRegistrationAccess,0) " &
                        "FROM dbo.userr WHERE ID=@ID", con)

                        cmd.Parameters.Add("@ID", SqlDbType.Int).Value = userID
                        Dim granted As Object = cmd.ExecuteScalar()
                        Return granted IsNot Nothing AndAlso
                               granted IsNot DBNull.Value AndAlso
                               Convert.ToBoolean(granted)
                    End Using
                End Using
            Catch
                Return False
            End Try
        End Get
    End Property

    ' Returns True when the current user may open the All Bus Locator page.
    ' Administrators always have access. Any other user can be granted access
    ' individually from User Management.
    Protected ReadOnly Property CanViewAllBusLocator As Boolean
        Get
            If IsAdminUser() Then
                Return True
            End If

            Dim userID As Integer = 0

            If Session("UserID") Is Nothing OrElse
               Not Integer.TryParse(Convert.ToString(Session("UserID")), userID) Then
                Return False
            End If

            Try
                Using con As New SqlConnection(ConnectionString)
                    con.Open()

                    Using columnCmd As New SqlCommand(
                        "SELECT CASE WHEN COL_LENGTH('userr','BusLocatorAccess') IS NULL " &
                        "THEN 0 ELSE 1 END", con)

                        If Convert.ToInt32(columnCmd.ExecuteScalar()) <> 1 Then
                            Return False
                        End If
                    End Using

                    Using cmd As New SqlCommand(
                        "SELECT TOP 1 ISNULL(BusLocatorAccess,0) " &
                        "FROM [userr] WHERE ID=@ID", con)

                        cmd.Parameters.Add("@ID", SqlDbType.Int).Value = userID

                        Dim value As Object = cmd.ExecuteScalar()

                        If value Is Nothing OrElse value Is DBNull.Value Then
                            Return False
                        End If

                        Return Convert.ToBoolean(value)
                    End Using
                End Using
            Catch
                Return False
            End Try
        End Get
    End Property


    ' Returns True when the current user may see the SQL Data Tool.
    ' Administrators always have access. Super Control Room users
    ' require the explicit SQLDataToolAccess grant from User Management.

    ' Returns True when the current user may see Crew Card hover details.
    ' Admin and both Control Room roles always have access. Other users require CrewCardAccess=1.
    Protected ReadOnly Property CanViewCrewCard As Boolean
        Get
            If SharedCurrentUserID() <= 0 Then Return False
            If CurrentPermission() = PER_ADMIN OrElse CurrentPermission() = PER_CONTROL_ROOM OrElse CurrentPermission() = PER_SUPER_CONTROL_ROOM Then
                Return True
            End If

            Dim userID As Integer = 0

            If Session("UserID") Is Nothing OrElse
               Not Integer.TryParse(Convert.ToString(Session("UserID")), userID) OrElse
               userID <= 0 Then
                Return False
            End If

            Try
                Using con As New SqlConnection(ConnectionString)
                    con.Open()

                    Using columnCmd As New SqlCommand(
                        "SELECT CASE WHEN COL_LENGTH('userr','CrewCardAccess') IS NULL " &
                        "THEN 0 ELSE 1 END", con)

                        If Convert.ToInt32(columnCmd.ExecuteScalar()) <> 1 Then
                            Return False
                        End If
                    End Using

                    Using cmd As New SqlCommand(
                        "SELECT TOP 1 ISNULL(CrewCardAccess,0) " &
                        "FROM [userr] WHERE ID=@ID", con)

                        cmd.Parameters.Add("@ID", SqlDbType.Int).Value = userID

                        Dim value As Object = cmd.ExecuteScalar()

                        If value Is Nothing OrElse value Is DBNull.Value Then
                            Return False
                        End If

                        Return Convert.ToBoolean(value)
                    End Using
                End Using
            Catch
                Return False
            End Try
        End Get
    End Property


    Protected ReadOnly Property CanViewSqlDataTool As Boolean
        Get
            Dim permissionValue As Integer =
                CurrentPermission()

            If permissionValue = PER_ADMIN Then
                Return True
            End If

            If permissionValue <> PER_SUPER_CONTROL_ROOM Then
                Return False
            End If

            Dim userID As Integer = 0

            If Session("UserID") Is Nothing OrElse
               Not Integer.TryParse(
                   Convert.ToString(Session("UserID")),
                   userID
               ) Then

                Return False
            End If

            Try
                Using con As New SqlConnection(ConnectionString)

                    con.Open()

                    Using columnCmd As New SqlCommand(
                        "SELECT CASE WHEN COL_LENGTH('userr','SQLDataToolAccess') IS NULL " &
                        "THEN 0 ELSE 1 END",
                        con
                    )

                        If Convert.ToInt32(
                            columnCmd.ExecuteScalar()
                        ) <> 1 Then

                            Return False
                        End If
                    End Using

                    Using cmd As New SqlCommand(
                        "SELECT TOP 1 ISNULL(SQLDataToolAccess,0) " &
                        "FROM [userr] WHERE ID=@ID AND per=@Per",
                        con
                    )

                        cmd.Parameters.Add(
                            "@ID",
                            SqlDbType.Int
                        ).Value = userID

                        cmd.Parameters.Add(
                            "@Per",
                            SqlDbType.Int
                        ).Value = PER_SUPER_CONTROL_ROOM

                        Dim value As Object =
                            cmd.ExecuteScalar()

                        If value Is Nothing OrElse
                           value Is DBNull.Value Then

                            Return False
                        End If

                        Return Convert.ToBoolean(value)
                    End Using

                End Using

            Catch
                Return False
            End Try
        End Get
    End Property

    Private Function CanFullyModifyRoster() As Boolean
        Dim p As Integer = CurrentPermission()
        Return p = PER_CONTROL_ROOM OrElse
               p = PER_SUPER_CONTROL_ROOM OrElse
               p = PER_ADMIN
    End Function

    Private Function IsTransportationUser() As Boolean
        Return CurrentPermission() = PER_TRANSPORTATION
    End Function

    Private Sub ApplyUserPermissions()
        Dim p As Integer = CurrentPermission()

        If p <> PER_CONTROL_ROOM AndAlso
           p <> PER_ADMIN AndAlso
           p <> PER_TRANSPORTATION AndAlso
           p <> PER_SUPER_CONTROL_ROOM Then
            Response.Redirect("login.aspx", False)
            Context.ApplicationInstance.CompleteRequest()
            Return
        End If

        Select Case p
            Case PER_ADMIN
                lblPermissionRole.Text = "Admin"
            Case PER_CONTROL_ROOM
                lblPermissionRole.Text = "Control Room"
            Case PER_SUPER_CONTROL_ROOM
                lblPermissionRole.Text = "Super Control Room"
            Case PER_TRANSPORTATION
                lblPermissionRole.Text = "Transportation"
        End Select

        uploadRosterGroup.Visible =
            (p = PER_CONTROL_ROOM OrElse
             p = PER_SUPER_CONTROL_ROOM OrElse
             p = PER_ADMIN)

        crewSearchGroup.Visible =
            (p = PER_CONTROL_ROOM OrElse
             p = PER_SUPER_CONTROL_ROOM OrElse
             p = PER_ADMIN)

        For Each rosterGrid As GridView In New GridView() {gvRoster, SecondRosterGridControl}
            If rosterGrid Is Nothing OrElse rosterGrid.Columns.Count = 0 Then Continue For
            Dim i As Integer
            For i = 0 To rosterGrid.Columns.Count - 1
                rosterGrid.Columns(i).Visible = True
            Next
            If p = PER_CONTROL_ROOM OrElse p = PER_SUPER_CONTROL_ROOM OrElse p = PER_TRANSPORTATION Then
                For i = 17 To rosterGrid.Columns.Count - 1
                    rosterGrid.Columns(i).Visible = False
                Next
            End If
            If p = PER_TRANSPORTATION AndAlso rosterGrid.Columns.Count > 5 Then
                rosterGrid.Columns(5).Visible = False
            End If
        Next
    End Sub

    Private Shared Function SharedPermission() As Integer
        Dim p As Integer = 0
        If HttpContext.Current IsNot Nothing AndAlso
           HttpContext.Current.Session IsNot Nothing AndAlso
           HttpContext.Current.Session("per") IsNot Nothing Then
            Integer.TryParse(Convert.ToString(HttpContext.Current.Session("per")), p)
        End If
        Return p
    End Function

    ' Returns the logged-in user ID for shared WebMethods.
    Private Shared Function SharedCurrentUserID() As Integer
        Dim userID As Integer = 0

        If HttpContext.Current IsNot Nothing AndAlso
           HttpContext.Current.Session IsNot Nothing AndAlso
           HttpContext.Current.Session("UserID") IsNot Nothing Then

            Integer.TryParse(
                Convert.ToString(HttpContext.Current.Session("UserID")),
                userID
            )
        End If

        Return userID
    End Function

    ' Returns the current Control Room/Super Control Room officer ID for GPSOfficer stamping.
    Private Shared Function SharedGpsOfficerID() As Integer
        Dim p As Integer = SharedPermission()

        If p = PER_CONTROL_ROOM OrElse
           p = PER_SUPER_CONTROL_ROOM Then
            Return SharedCurrentUserID()
        End If

        Return 0
    End Function

    ' Returns the current Transportation/Office officer ID for TransOfficer stamping.
    Private Shared Function SharedOfficeOfficerID() As Integer
        If SharedPermission() = PER_TRANSPORTATION Then
            Return SharedCurrentUserID()
        End If

        Return 0
    End Function


    ' Returns True when the current session may request Crew Card hover data.
    ' Admin and both Control Room roles always have access. Other users require CrewCardAccess=1.
    Private Shared Function SharedCanViewCrewCard() As Boolean
        If SharedCurrentUserID() <= 0 Then Return False
        If SharedPermission() = PER_ADMIN OrElse SharedPermission() = PER_CONTROL_ROOM OrElse SharedPermission() = PER_SUPER_CONTROL_ROOM Then
            Return True
        End If

        Dim userID As Integer = SharedCurrentUserID()

        If userID <= 0 Then
            Return False
        End If

        Dim setting As ConnectionStringSettings =
            ConfigurationManager.ConnectionStrings("constr")

        If setting Is Nothing Then
            Return False
        End If

        Try
            Using con As New SqlConnection(setting.ConnectionString)
                con.Open()

                Using columnCmd As New SqlCommand(
                    "SELECT CASE WHEN COL_LENGTH('userr','CrewCardAccess') IS NULL " &
                    "THEN 0 ELSE 1 END", con)

                    columnCmd.CommandTimeout = 3

                    If Convert.ToInt32(columnCmd.ExecuteScalar()) <> 1 Then
                        Return False
                    End If
                End Using

                Using cmd As New SqlCommand(
                    "SELECT TOP 1 ISNULL(CrewCardAccess,0) FROM [userr] WHERE ID=@ID",
                    con)

                    cmd.CommandTimeout = 3
                    cmd.Parameters.Add("@ID", SqlDbType.Int).Value = userID

                    Dim value As Object = cmd.ExecuteScalar()

                    If value Is Nothing OrElse value Is DBNull.Value Then
                        Return False
                    End If

                    Return Convert.ToBoolean(value)
                End Using
            End Using
        Catch
            Return False
        End Try
    End Function

    Private Shared Sub RequireSharedFullRosterPermission()
        Dim p As Integer = SharedPermission()
        If p <> PER_CONTROL_ROOM AndAlso
           p <> PER_SUPER_CONTROL_ROOM AndAlso
           p <> PER_ADMIN Then
            Throw New UnauthorizedAccessException("This action is not permitted for the current user.")
        End If
    End Sub

    Private Shared Sub RequireSharedBusPermission()
        Dim p As Integer = SharedPermission()
        If p <> PER_CONTROL_ROOM AndAlso
           p <> PER_SUPER_CONTROL_ROOM AndAlso
           p <> PER_ADMIN AndAlso
           p <> PER_TRANSPORTATION Then
            Throw New UnauthorizedAccessException("Bus assignment is not permitted for the current user.")
        End If
    End Sub

    Public Class CrewUpdateResult
        Public Property CID As String
        Public Property CEnNameHtml As String
        Public Property CMobileHtml As String
        Public Property CArNameHtml As String
        Public Property CAddHtml As String
        Public Property CrewDisplayName As String
        Public Property Area As Integer
    End Class

    Public Class ArrivalUpdateResult
        Public Property ArrivalTime As String
        Public Property LateValue As String
        Public Property IsLate As Boolean
    End Class

    Public Class BusUpdateResult
        Public Property Bus As String
        Public Property DriverHtml As String
    End Class

    Private PreviousFlightGroupKey As String = ""
    Private PreviousFlightRowColorKey As String = ""
    Private FlightColorCounter As Integer = 0

    ' Returns the application database connection string from Web.config.
    Private ReadOnly Property ConnectionString As String
        Get
            Dim setting As ConnectionStringSettings = ConfigurationManager.ConnectionStrings("constr")

            If setting Is Nothing Then
                Throw New ApplicationException("Connection string 'constr' was not found in Web.config.")
            End If

            Return setting.ConnectionString
        End Get
    End Property

    ' Stores the temporary crew list used by the Insert Crew popup.
    Private Property InsertCrewTable As DataTable
        Get
            Dim dt As DataTable = TryCast(ViewState("InsertCrewTable"), DataTable)

            If dt Is Nothing Then
                dt = CreateCrewSelectionTable()
                ViewState("InsertCrewTable") = dt
            End If

            Return dt
        End Get
        Set(ByVal value As DataTable)
            ViewState("InsertCrewTable") = value
        End Set
    End Property

    ' Keeps the current staged roster batch available while the user reviews it.
    Private Property CurrentRosterUploadBatchID As String
        Get
            Return Convert.ToString(ViewState("CurrentRosterUploadBatchID"))
        End Get
        Set(ByVal value As String)
            ViewState("CurrentRosterUploadBatchID") = value
        End Set
    End Property

    ' Stores the temporary crew list used by the Add Flight popup.
    Private Property AddFlightCrewTable As DataTable
        Get
            Dim dt As DataTable = TryCast(ViewState("AddFlightCrewTable"), DataTable)

            If dt Is Nothing Then
                dt = CreateCrewSelectionTable()
                ViewState("AddFlightCrewTable") = dt
            End If

            Return dt
        End Get
        Set(ByVal value As DataTable)
            ViewState("AddFlightCrewTable") = value
        End Set
    End Property

    ' Loads the roster when the page opens.
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load

        If Session("UserID") Is Nothing OrElse Session("per") Is Nothing Then
            Response.Redirect("login.aspx", False)
            Context.ApplicationInstance.CompleteRequest()
            Return
        End If

        ApplyUserPermissions()

        ScriptManager1.RegisterAsyncPostBackControl(btnContextCommand)

        If Not IsPostBack Then
            txtRosterDate.Text = Date.Today.ToString("dd/MM/yyyy")
            SecondRosterDateControl.Text = Date.Today.AddDays(1).ToString("dd/MM/yyyy")
            DualDateSplitControl.Value = "0"
            LoadRoster()
            LoadTodayEvents()
        End If
    End Sub


    ' Loads event messages for the selected roster date.
    ' When no event exists for that date, the latest saved event date is shown instead,
    ' so the bar does not remain empty while older event records exist.
    Private Sub LoadTodayEvents()

        Dim requestedDate As DateTime = Date.Today
        Dim parsedRosterDate As DateTime

        If DateTime.TryParseExact(
            txtRosterDate.Text.Trim(),
            "dd/MM/yyyy",
            CultureInfo.InvariantCulture,
            DateTimeStyles.None,
            parsedRosterDate
        ) Then
            requestedDate = parsedRosterDate.Date
        End If

        Dim displayedDate As DateTime = requestedDate
        Dim eventMessages As New List(Of String)()
        Dim usedLatestFallback As Boolean = False

        Try
            Using con As New SqlConnection(ConnectionString)
                con.Open()

                LoadEventMessagesForDate(
                    con,
                    requestedDate.Year,
                    requestedDate.Month,
                    requestedDate.Day,
                    eventMessages
                )

                If eventMessages.Count = 0 Then
                    Dim latestDate As Nullable(Of DateTime) = GetLatestEventDate(con)

                    If latestDate.HasValue Then
                        displayedDate = latestDate.Value.Date
                        usedLatestFallback = displayedDate <> requestedDate.Date

                        LoadEventMessagesForDate(
                            con,
                            displayedDate.Year,
                            displayedDate.Month,
                            displayedDate.Day,
                            eventMessages
                        )
                    End If
                End If
            End Using

            If eventMessages.Count = 0 Then
                lblTodayEvents.Text = "No events or notes are stored in the event table."
            Else
                Dim prefix As String

                If usedLatestFallback Then
                    prefix =
                        "No event for " & requestedDate.ToString("dd/MM/yyyy") &
                        ". Latest saved events (" & displayedDate.ToString("dd/MM/yyyy") & "): "
                Else
                    prefix = displayedDate.ToString("dd/MM/yyyy") & "     ?     "
                End If

                lblTodayEvents.Text =
                    Server.HtmlEncode(
                        prefix & String.Join("     ?     ", eventMessages.ToArray())
                    )
            End If

        Catch ex As Exception
            lblTodayEvents.Text =
                "Unable to load events: " & Server.HtmlEncode(ex.Message)
        Finally
            Try
                updEvents.Update()
            Catch
            End Try
        End Try

    End Sub

    ' Reads all events matching a numeric year/month/day.
    ' ISNUMERIC protects older SQL Server versions from conversion errors.
    Private Sub LoadEventMessagesForDate(
        ByVal con As SqlConnection,
        ByVal eventYear As Integer,
        ByVal eventMonth As Integer,
        ByVal eventDay As Integer,
        ByVal eventMessages As List(Of String)
    )

        Dim sql As String =
            "SELECT [id], [MyEvent], [Important] " &
            "FROM [event] " &
            "WHERE ISNUMERIC(LTRIM(RTRIM(CONVERT(NVARCHAR(20), [y])))) = 1 " &
            "AND ISNUMERIC(LTRIM(RTRIM(CONVERT(NVARCHAR(20), [m])))) = 1 " &
            "AND ISNUMERIC(LTRIM(RTRIM(CONVERT(NVARCHAR(20), [d])))) = 1 " &
            "AND CONVERT(INT, LTRIM(RTRIM(CONVERT(NVARCHAR(20), [y])))) = @Year " &
            "AND CONVERT(INT, LTRIM(RTRIM(CONVERT(NVARCHAR(20), [m])))) = @Month " &
            "AND CONVERT(INT, LTRIM(RTRIM(CONVERT(NVARCHAR(20), [d])))) = @Day " &
            "ORDER BY [id]"

        Using cmd As New SqlCommand(sql, con)
            cmd.Parameters.Add("@Year", SqlDbType.Int).Value = eventYear
            cmd.Parameters.Add("@Month", SqlDbType.Int).Value = eventMonth
            cmd.Parameters.Add("@Day", SqlDbType.Int).Value = eventDay

            Using reader As SqlDataReader = cmd.ExecuteReader()
                While reader.Read()
                    Dim eventText As String = SafeDatabaseString(reader("MyEvent"))

                    If eventText <> "" Then
                        Dim isImportant As Boolean = False

                        If Not reader.IsDBNull(reader.GetOrdinal("Important")) Then
                            Dim importantValue As Object = reader("Important")

                            If TypeOf importantValue Is Boolean Then
                                isImportant = Convert.ToBoolean(importantValue)
                            Else
                                Dim importantText As String = Convert.ToString(importantValue).Trim()
                                isImportant =
                                    importantText = "1" OrElse
                                    importantText.Equals("TRUE", StringComparison.OrdinalIgnoreCase) OrElse
                                    importantText.Equals("YES", StringComparison.OrdinalIgnoreCase)
                            End If
                        End If

                        If isImportant Then
                            eventText = "IMPORTANT: " & eventText
                        End If

                        eventMessages.Add(eventText)
                    End If
                End While
            End Using
        End Using

    End Sub

    ' Returns the most recent valid date available in the event table.
    Private Function GetLatestEventDate(ByVal con As SqlConnection) As Nullable(Of DateTime)

        Dim sql As String =
            "SELECT TOP 1 " &
            "CONVERT(INT, LTRIM(RTRIM(CONVERT(NVARCHAR(20), [y])))) AS EventYear, " &
            "CONVERT(INT, LTRIM(RTRIM(CONVERT(NVARCHAR(20), [m])))) AS EventMonth, " &
            "CONVERT(INT, LTRIM(RTRIM(CONVERT(NVARCHAR(20), [d])))) AS EventDay " &
            "FROM [event] " &
            "WHERE ISNUMERIC(LTRIM(RTRIM(CONVERT(NVARCHAR(20), [y])))) = 1 " &
            "AND ISNUMERIC(LTRIM(RTRIM(CONVERT(NVARCHAR(20), [m])))) = 1 " &
            "AND ISNUMERIC(LTRIM(RTRIM(CONVERT(NVARCHAR(20), [d])))) = 1 " &
            "ORDER BY " &
            "CONVERT(INT, LTRIM(RTRIM(CONVERT(NVARCHAR(20), [y])))) DESC, " &
            "CONVERT(INT, LTRIM(RTRIM(CONVERT(NVARCHAR(20), [m])))) DESC, " &
            "CONVERT(INT, LTRIM(RTRIM(CONVERT(NVARCHAR(20), [d])))) DESC, [id] DESC"

        Using cmd As New SqlCommand(sql, con)
            Using reader As SqlDataReader = cmd.ExecuteReader()
                If reader.Read() Then
                    Dim eventYear As Integer = Convert.ToInt32(reader("EventYear"))
                    Dim eventMonth As Integer = Convert.ToInt32(reader("EventMonth"))
                    Dim eventDay As Integer = Convert.ToInt32(reader("EventDay"))

                    Try
                        Return New DateTime(eventYear, eventMonth, eventDay)
                    Catch
                        Return Nothing
                    End Try
                End If
            End Using
        End Using

        Return Nothing

    End Function
    ' Locates the owning GridView, so edits made on the second date use its own RID keys.
    Private Function FindRosterGridFromRow(ByVal row As GridViewRow) As GridView
        If row Is Nothing Then Return Nothing
        Dim parentControl As System.Web.UI.Control = row
        While parentControl IsNot Nothing
            Dim grid As GridView = TryCast(parentControl, GridView)
            If grid IsNot Nothing Then Return grid
            parentControl = parentControl.Parent
        End While
        Return Nothing
    End Function

    Private Function ParseSecondRosterDate() As DateTime
        Dim selected As DateTime
        If Not DateTime.TryParseExact(SecondRosterDateControl.Text.Trim(), "dd/MM/yyyy",
            CultureInfo.InvariantCulture, DateTimeStyles.None, selected) Then
            Throw New ApplicationException("Enter the second roster date as dd/MM/yyyy.")
        End If
        selected = selected.Date
        If Not IsAdminUser() Then
            Dim earliest As DateTime = DateTime.Today.AddDays(-1)
            Dim latest As DateTime = DateTime.Today.AddDays(1)
            If selected < earliest OrElse selected > latest Then
                Throw New ApplicationException("The second roster date must be between " &
                   earliest.ToString("dd/MM/yyyy") & " and " & latest.ToString("dd/MM/yyyy") & ".")
            End If
        End If
        Return selected
    End Function

    ' Second GridView is independent and fully editable; no client-side copying of rows.
    Private Sub LoadSecondRoster()
        Try
            Dim selected As DateTime = ParseSecondRosterDate()
            Dim dt As New DataTable()
            Using con As New SqlConnection(ConnectionString)
                Dim sql As String =
                    "SELECT FDate, PickupTime, Flight, CID, CEnName, CMobile, CArName, CAdd, " &
                    "GPSCallTime, Bus, Driver, GPSNote, Area, BrfTime, ArrTime, DMnote, late, " &
                    "CF, RNum, isinsert, RID, GPSOfficer, DM, TransOfficer, DAtee " &
                    "FROM FullRoster " &
                    "WHERE DAtee >= @RosterDate AND DAtee < DATEADD(DAY, 1, @RosterDate) " &
                    "ORDER BY DAtee, " &
                    "CASE WHEN PickupTime IS NULL OR LTRIM(RTRIM(PickupTime)) = '' THEN 1 ELSE 0 END, " &
                    "PickupTime, CASE WHEN Flight IS NULL OR LTRIM(RTRIM(Flight)) = '' THEN 1 ELSE 0 END, " &
                    "Flight, RID"
                Using cmd As New SqlCommand(sql, con)
                    cmd.Parameters.Add("@RosterDate", SqlDbType.DateTime).Value = selected
                    Using da As New SqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using
                End Using
            End Using
            ResetGroupingVariables()
            SecondRosterGridControl.DataSource = dt
            SecondRosterGridControl.DataBind()
        Catch ex As Exception
            SecondRosterGridControl.DataSource = Nothing
            SecondRosterGridControl.DataBind()
            ShowError("Unable to load second roster: " & ex.Message)
        End Try
    End Sub

    Protected Sub btnLoadSecondRoster_Click(ByVal sender As Object, ByVal e As EventArgs) 
        DualDateSplitControl.Value = "1"
        LoadSecondRoster()
        updRoster.Update()
    End Sub

    ' Loads roster records for the selected date.
    Private Sub LoadRoster()
        ResetGroupingVariables()

        Dim selectedDate As DateTime

        If Not DateTime.TryParseExact(
            txtRosterDate.Text.Trim(),
            "dd/MM/yyyy",
            CultureInfo.InvariantCulture,
            DateTimeStyles.None,
            selectedDate
        ) Then
            selectedDate = DateTime.Today
            txtRosterDate.Text = selectedDate.ToString("dd/MM/yyyy")
        End If

        selectedDate = selectedDate.Date

        ' Date access:
        ' Admin (3) = unrestricted.
        ' Control Room (2), Super Control Room (5), and Transportation/Office Officer (4)
        ' = today, yesterday, or tomorrow only.
        If Not IsAdminUser() Then
            Dim minimumAllowedDate As DateTime = DateTime.Today.AddDays(-1)
            Dim maximumAllowedDate As DateTime = DateTime.Today.AddDays(1)

            If selectedDate < minimumAllowedDate OrElse
               selectedDate > maximumAllowedDate Then

                selectedDate = DateTime.Today
                txtRosterDate.Text = selectedDate.ToString("dd/MM/yyyy")

                ShowError(
                    "You can load roster dates only from " &
                    minimumAllowedDate.ToString("dd/MM/yyyy") &
                    " to " &
                    maximumAllowedDate.ToString("dd/MM/yyyy") &
                    "."
                )
            End If
        End If

        Dim dt As New DataTable()

        Try
            Using con As New SqlConnection(ConnectionString)
                Dim sql As String =
                    "SELECT FDate, PickupTime, Flight, CID, CEnName, CMobile, CArName, CAdd, " &
                    "GPSCallTime, Bus, Driver, GPSNote, Area, BrfTime, ArrTime, DMnote, late, " &
                    "CF, RNum, isinsert, RID, GPSOfficer, DM, TransOfficer, DAtee " &
                    "FROM FullRoster " &
                    "WHERE DAtee >= @RosterDate AND DAtee < DATEADD(DAY, 1, @RosterDate) " &
                    "ORDER BY DAtee, " &
                    "CASE WHEN PickupTime IS NULL OR LTRIM(RTRIM(PickupTime)) = '' THEN 1 ELSE 0 END, " &
                    "PickupTime, CASE WHEN Flight IS NULL OR LTRIM(RTRIM(Flight)) = '' THEN 1 ELSE 0 END, " &
                    "Flight, RID"

                Using cmd As New SqlCommand(sql, con)
                    cmd.Parameters.Add("@RosterDate", SqlDbType.DateTime).Value = selectedDate.Date

                    Using da As New SqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using
                End Using
            End Using

            gvRoster.DataSource = dt
            gvRoster.DataBind()
            If DualDateSplitControl.Value = "1" Then LoadSecondRoster()

            lblLastRefresh.Text =
                "Loaded date: " & selectedDate.ToString("dd/MM/yyyy") &
                " | Last refresh: " & DateTime.Now.ToString("HH:mm:ss")

            HideMessage()

        Catch ex As Exception
            gvRoster.DataSource = Nothing
            gvRoster.DataBind()
            ShowError("Unable to load roster: " & ex.Message)
        End Try
    End Sub

    ' Applies grouping, row attributes, flight editing, searching, and status colors.
    Protected Sub gvRoster_RowDataBound(ByVal sender As Object, ByVal e As GridViewRowEventArgs) Handles gvRoster.RowDataBound
        If e.Row.RowType <> DataControlRowType.DataRow Then
            Return
        End If

        Dim dataItem As DataRowView = TryCast(e.Row.DataItem, DataRowView)

        If dataItem Is Nothing Then
            Return
        End If

        Dim lblGridFDate As Label = TryCast(e.Row.FindControl("lblGridFDate"), Label)
        Dim lblGridPickupTime As Label = TryCast(e.Row.FindControl("lblGridPickupTime"), Label)
        Dim lblGridFlight As Label = TryCast(e.Row.FindControl("lblGridFlight"), Label)
        Dim lblMobile As Label = TryCast(e.Row.FindControl("lblMobile"), Label)
        Dim lblGPSCallTime As Label = TryCast(e.Row.FindControl("lblGPSCallTime"), Label)

        Dim txtRosterCID As TextBox = TryCast(e.Row.FindControl("txtRosterCID"), TextBox)
        Dim txtRosterBus As TextBox = TryCast(e.Row.FindControl("txtRosterBus"), TextBox)
        Dim txtRosterGPSNote As TextBox = TryCast(e.Row.FindControl("txtRosterGPSNote"), TextBox)
        Dim txtRosterDMNote As TextBox = TryCast(e.Row.FindControl("txtRosterDMNote"), TextBox)
        Dim txtRosterArrTime As TextBox = TryCast(e.Row.FindControl("txtRosterArrTime"), TextBox)

        Dim transportationOnly As Boolean = IsTransportationUser()

        Dim rid As Integer = Convert.ToInt32(dataItem("RID"))
        Dim flightDate As String = SafeString(dataItem("FDate"))
        Dim pickupTime As String = SafeString(dataItem("PickupTime"))
        Dim flight As String = SafeString(dataItem("Flight"))
        Dim mobile As String = SafeString(dataItem("CMobile"))
        Dim gpsCallTime As String = SafeString(dataItem("GPSCallTime"))
        Dim currentGroupKey As String = flightDate & "|" & pickupTime & "|" & flight

        Dim crewID As String =
            SafeString(dataItem("CID")).Trim()

        Dim englishName As String =
            SafeString(dataItem("CEnName")).Trim()

        Dim arabicName As String =
            SafeString(dataItem("CArName")).Trim()

        e.Row.Attributes("data-rid") =
            rid.ToString(CultureInfo.InvariantCulture)

        e.Row.Attributes("data-crew-id") =
            HttpUtility.HtmlAttributeEncode(crewID)

        e.Row.Attributes("data-crew-name") =
            HttpUtility.HtmlAttributeEncode(
                If(englishName <> "", englishName, arabicName)
            )

        e.Row.Attributes("data-crew-ar-name") =
            HttpUtility.HtmlAttributeEncode(arabicName.Trim())

        e.Row.Attributes("data-crew-address") =
            HttpUtility.HtmlAttributeEncode(
                SafeString(dataItem("CAdd")).Trim()
            )

        ' Client-side live alert metadata.
        e.Row.Attributes("data-flight-date") =
            HttpUtility.HtmlAttributeEncode(flightDate.Trim())

        e.Row.Attributes("data-pickup-time") =
            HttpUtility.HtmlAttributeEncode(pickupTime.Trim())

        e.Row.Attributes("data-flight") =
            HttpUtility.HtmlAttributeEncode(flight.Trim())

        e.Row.Attributes("data-gps-note") =
            HttpUtility.HtmlAttributeEncode(
                SafeString(dataItem("GPSNote")).Trim()
            )

        e.Row.Attributes("data-dm-note") =
            HttpUtility.HtmlAttributeEncode(
                SafeString(dataItem("DMnote")).Trim()
            )

        Dim englishNameEmailMarked As Boolean =
            englishName.IndexOf(ChrW(&H2709)) >= 0 OrElse
            englishName.EndsWith(" (?)", StringComparison.Ordinal)

        ' Display legacy markers as the envelope until historical rows are repaired.
        If englishName.EndsWith(" (?)", StringComparison.Ordinal) AndAlso
           e.Row.Cells.Count > 4 Then
            Dim fixedName As String =
                englishName.Substring(0, englishName.Length - 4).TrimEnd() &
                " " & ChrW(&H2709)
            e.Row.Cells(4).Text = HttpUtility.HtmlEncode(fixedName)
        End If

        e.Row.Attributes("data-email-sent") =
            If(englishNameEmailMarked, "1", "0")

        e.Row.Attributes("data-gps-call") =
            HttpUtility.HtmlAttributeEncode(gpsCallTime.Trim())

        ' Mobile must not be exposed in the page DOM to Transportation Officers.
        If Not transportationOnly Then
            e.Row.Attributes("data-mobile") =
                HttpUtility.HtmlAttributeEncode(mobile.Trim())
        End If

        e.Row.Attributes("data-area") =
            HttpUtility.HtmlAttributeEncode(
                SafeString(dataItem("Area")).Trim()
            )

        e.Row.Attributes("data-driver") =
            HttpUtility.HtmlAttributeEncode(
                SafeString(dataItem("Driver")).Trim()
            )

        Dim briefingTimeText As String =
            SafeString(dataItem("BrfTime")).Trim()

        Dim arrivalTimeText As String =
            SafeString(dataItem("ArrTime")).Trim()

        Dim arrivalIsLate As Boolean =
            IsArrivalAfterBriefing(arrivalTimeText, briefingTimeText)

        e.Row.Attributes("data-arrival-time") =
            HttpUtility.HtmlAttributeEncode(arrivalTimeText)

        e.Row.Attributes("data-is-late") =
            If(arrivalIsLate, "1", "0")

        If CanFullyModifyRoster() Then
            e.Row.Attributes("oncontextmenu") =
                "return showRosterContextMenu(event,this," &
                rid.ToString(CultureInfo.InvariantCulture) & ");"
        Else
            e.Row.Attributes("oncontextmenu") = "return false;"
        End If

        e.Row.Attributes("onclick") = "selectRosterRow(this);"
        e.Row.Attributes("tabindex") = "0"

        If transportationOnly Then
            If txtRosterCID IsNot Nothing Then
                txtRosterCID.ReadOnly = True
                txtRosterCID.CssClass = (txtRosterCID.CssClass & " roster-readonly").Trim()
                txtRosterCID.Attributes.Remove("onblur")
                txtRosterCID.Attributes.Remove("onkeydown")
            End If

            If txtRosterGPSNote IsNot Nothing Then
                txtRosterGPSNote.ReadOnly = True
                txtRosterGPSNote.CssClass = (txtRosterGPSNote.CssClass & " roster-readonly").Trim()
                txtRosterGPSNote.Attributes.Remove("oninput")
                txtRosterGPSNote.Attributes.Remove("onkeyup")
                txtRosterGPSNote.Attributes.Remove("onpropertychange")
                txtRosterGPSNote.Attributes.Remove("onchange")
                txtRosterGPSNote.Attributes.Remove("onkeydown")
            End If

            If txtRosterDMNote IsNot Nothing Then
                txtRosterDMNote.ReadOnly = True
                txtRosterDMNote.CssClass = (txtRosterDMNote.CssClass & " roster-readonly").Trim()
                txtRosterDMNote.Attributes.Remove("onchange")
                txtRosterDMNote.Attributes.Remove("onkeydown")
            End If

            If txtRosterBus IsNot Nothing Then
                txtRosterBus.ReadOnly = False
            End If

            If txtRosterArrTime IsNot Nothing Then
                txtRosterArrTime.ReadOnly = True
                txtRosterArrTime.CssClass = (txtRosterArrTime.CssClass & " roster-readonly").Trim()
                txtRosterArrTime.Attributes.Remove("onchange")
                txtRosterArrTime.Attributes.Remove("onkeydown")
            End If
        End If

        ' English Name column index = 4.
        ' Arabic Name column index = 6.
        ' Double-clicking either crew name opens the pickup notification email.
        If Not transportationOnly AndAlso e.Row.Cells.Count > 4 Then
            e.Row.Cells(4).CssClass =
                (e.Row.Cells(4).CssClass & " crew-email-cell").Trim()

            e.Row.Cells(4).Attributes("ondblclick") =
                "event.cancelBubble=true;" &
                "if(event.preventDefault){event.preventDefault();}" &
                "return sendPickupEmailFromRow(this.parentNode);"

            e.Row.Cells(4).Attributes("onclick") =
                "event.cancelBubble=true;selectRosterRow(this.parentNode);"

            e.Row.Cells(4).Attributes("title") =
                "Double-click to open pickup notification email"
        End If

        If Not transportationOnly AndAlso e.Row.Cells.Count > 6 Then
            e.Row.Cells(6).CssClass =
                (e.Row.Cells(6).CssClass & " crew-email-cell").Trim()

            e.Row.Cells(6).Attributes("ondblclick") =
                "event.cancelBubble=true;" &
                "if(event.preventDefault){event.preventDefault();}" &
                "return sendPickupEmailFromRow(this.parentNode);"

            e.Row.Cells(6).Attributes("onclick") =
                "event.cancelBubble=true;selectRosterRow(this.parentNode);"

            e.Row.Cells(6).Attributes("title") =
                "Double-click to open pickup notification email"
        End If

        ' Ctrl+F roster search is intentionally limited to Flight, Crew ID, and Arabic Name.
        ' This minimizes unrelated results from mobile, address, bus, notes, and hidden columns.
        Dim searchableText As String =
            SafeString(dataItem("Flight")) & " " &
            SafeString(dataItem("CID")) & " " &
            SafeString(dataItem("CArName"))

        e.Row.Attributes("data-search-text") =
            HttpUtility.HtmlAttributeEncode(searchableText.ToLowerInvariant())

        If currentGroupKey <> PreviousFlightGroupKey Then
            If lblGridFDate IsNot Nothing Then
                lblGridFDate.Text = Server.HtmlEncode(flightDate)
            End If

            If lblGridPickupTime IsNot Nothing Then
                lblGridPickupTime.Text = Server.HtmlEncode(pickupTime)
            End If

            If lblGridFlight IsNot Nothing Then
                lblGridFlight.Text = Server.HtmlEncode(flight)

                If CanFullyModifyRoster() Then
                    lblGridFlight.Attributes("ondblclick") =
                        "event.cancelBubble=true;return openEditFlightPopup(" &
                        rid.ToString(CultureInfo.InvariantCulture) & ");"
                    lblGridFlight.Attributes("onclick") = "event.cancelBubble=true;"
                    lblGridFlight.Attributes("title") = "Double-click to edit this flight"
                End If
            End If

            AddCssClass(e.Row, "first-flight-row")
            PreviousFlightGroupKey = currentGroupKey
        Else
            If lblGridFDate IsNot Nothing Then lblGridFDate.Text = ""
            If lblGridPickupTime IsNot Nothing Then lblGridPickupTime.Text = ""
            If lblGridFlight IsNot Nothing Then lblGridFlight.Text = ""
        End If

        If currentGroupKey <> PreviousFlightRowColorKey Then
            FlightColorCounter += 1
            PreviousFlightRowColorKey = currentGroupKey
        End If

        If FlightColorCounter Mod 2 = 0 Then
            AddCssClass(e.Row, "flight-group-even")
        Else
            AddCssClass(e.Row, "flight-group-odd")
        End If

        ApplyRosterStatusColor(e.Row, dataItem)

        If lblGPSCallTime IsNot Nothing Then
            lblGPSCallTime.Text = Server.HtmlEncode(gpsCallTime)
        End If

        If lblMobile IsNot Nothing Then
            lblMobile.Text = Server.HtmlEncode(mobile)

            If mobile <> "" AndAlso Not transportationOnly Then
                Dim gpsCallTimeClientID As String = ""

                If lblGPSCallTime IsNot Nothing Then
                    gpsCallTimeClientID = lblGPSCallTime.ClientID
                End If

                lblMobile.Attributes("ondblclick") =
                    "event.cancelBubble=true;return dialMobileAndSaveCallTime(" &
                    rid.ToString(CultureInfo.InvariantCulture) & ",'" &
                    EscapeJavaScriptValue(mobile) & "','" &
                    EscapeJavaScriptValue(gpsCallTimeClientID) & "');"

                lblMobile.Attributes("onclick") = "event.cancelBubble=true;"
                lblMobile.Attributes("title") = "Double-click to call"
                lblMobile.Style("cursor") = "pointer"
            End If
        End If
    End Sub

    ' Refreshes the roster every minute unless the user is editing or using a popup/menu.
    Protected Sub tmrRosterRefresh_Tick(ByVal sender As Object, ByVal e As EventArgs) Handles tmrRosterRefresh.Tick
        If String.Equals(hfRosterEditing.Value, "1", StringComparison.Ordinal) Then
            Return
        End If

        LoadRoster()
        LoadTodayEvents()
        updRoster.Update()
    End Sub

    ' Refreshes the roster from the hidden refresh control.
    Protected Sub btnRefreshRoster_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRefreshRoster.Click
        LoadRoster()
        LoadTodayEvents()
        updRoster.Update()
    End Sub

    ' Refreshes the roster immediately from the toolbar Refresh button.
    Protected Sub btnManualRefresh_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnManualRefresh.Click
        hfRosterEditing.Value = "0"
        LoadRoster()
        LoadTodayEvents()
        updRoster.Update()

        ScriptManager.RegisterStartupScript(
            Me,
            Me.GetType(),
            "RestartRosterTimerAfterManualRefresh_" & DateTime.Now.Ticks.ToString(),
            "rosterContextActionInProgress=false;" &
            "restartRosterTimerWhenSafe(500);",
            True
        )
    End Sub

    ' Loads a newly selected roster date.
    Protected Sub btnLoadDate_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnLoadDate.Click
        LoadRoster()
        LoadTodayEvents()
        updRoster.Update()

        ScriptManager.RegisterStartupScript(
            Me,
            Me.GetType(),
            "FocusNearestUncalledAfterRosterLoad_" &
            DateTime.Now.Ticks.ToString(),
            "rosterNeedsNearestUncalledFocus=true;" &
            "scheduleNearestUncalledPickupFocus();",
            True
        )
    End Sub

    ' Updates all crew details when the Crew ID changes.
    Protected Sub txtRosterCID_TextChanged(ByVal sender As Object, ByVal e As EventArgs)
        Dim textBox As TextBox = TryCast(sender, TextBox)

        If textBox Is Nothing Then
            Return
        End If

        hfRosterEditing.Value = "1"

        Try
            Dim rosterRID As Integer = GetRosterRIDFromTextBox(textBox)
            Dim crewID As Integer

            If Not Integer.TryParse(textBox.Text.Trim(), crewID) Then
                Throw New ApplicationException("Please enter a valid Crew ID.")
            End If

            Dim crew As DataRow = GetCrewFromMobileTable(crewID)

            If crew Is Nothing Then
                Throw New ApplicationException("Crew ID was not found in the mobile table.")
            End If

            UpdateRosterCrewDetails(rosterRID, crewID, crew)

            hfContextRID.Value = rosterRID.ToString(CultureInfo.InvariantCulture)
            LoadRoster()
            updRoster.Update()

            RegisterRestoreRowAndField(rosterRID, textBox.ClientID)
            ShowSuccess("Crew details updated.")

        Catch ex As Exception
            ShowError(ex.Message)
        Finally
            ResumeRosterRefreshOnClient()
        End Try
    End Sub

    ' Updates all crew columns from the mobile lookup record.
    Private Sub UpdateRosterCrewDetails(ByVal rosterRID As Integer, ByVal crewID As Integer, ByVal crew As DataRow)
        Dim crewName As String = SafeDatabaseString(crew(1))
        Dim crewArea As Integer = 0
        Dim crewMobile As String = SafeDatabaseString(crew(3))
        Dim crewAddress As String = SafeDatabaseString(crew(4))

        Integer.TryParse(SafeDatabaseString(crew(2)), crewArea)

        Using con As New SqlConnection(ConnectionString)
            Dim sql As String =
                "UPDATE FullRoster SET " &
                "CID=@CID, CEnName=@CEnName, CMobile=@CMobile, " &
                "CArName=@CArName, CAdd=@CAdd, Area=@Area, " &
                "GPSOfficer=CASE WHEN @GPSOfficer>0 THEN @GPSOfficer ELSE GPSOfficer END " &
                "WHERE RID=@RID"

            Using cmd As New SqlCommand(sql, con)
                cmd.Parameters.Add("@CID", SqlDbType.Int).Value = crewID
                cmd.Parameters.Add("@CEnName", SqlDbType.NVarChar, 100).Value = "****"
                cmd.Parameters.Add("@CMobile", SqlDbType.NVarChar, 100).Value = crewMobile
                cmd.Parameters.Add("@CArName", SqlDbType.NVarChar, 100).Value = crewName
                cmd.Parameters.Add("@CAdd", SqlDbType.NVarChar, 200).Value = crewAddress
                cmd.Parameters.Add("@Area", SqlDbType.Int).Value = crewArea
                cmd.Parameters.Add("@GPSOfficer", SqlDbType.Int).Value = GetGpsOfficerID()
                cmd.Parameters.Add("@RID", SqlDbType.Int).Value = rosterRID

                con.Open()

                If cmd.ExecuteNonQuery() = 0 Then
                    Throw New ApplicationException("The selected roster record was not found.")
                End If
            End Using
        End Using
    End Sub

    ' Updates the GPS Note without rebinding the complete GridView.
    Protected Sub txtRosterGPSNote_TextChanged(ByVal sender As Object, ByVal e As EventArgs)
        SaveRosterTextBoxValue(sender, "GPSNote")
    End Sub

    ' Updates the DM Note without rebinding the complete GridView.
    Protected Sub txtRosterDMNote_TextChanged(ByVal sender As Object, ByVal e As EventArgs)
        SaveRosterTextBoxValue(sender, "DMnote")
    End Sub

    ' Saves an approved editable roster text column.
    Private Sub SaveRosterTextBoxValue(ByVal sender As Object, ByVal columnName As String)
        Dim textBox As TextBox = TryCast(sender, TextBox)

        If textBox Is Nothing Then
            Return
        End If

        hfRosterEditing.Value = "1"

        Try
            If columnName <> "GPSNote" AndAlso columnName <> "DMnote" Then
                Throw New ApplicationException("Unsupported roster column.")
            End If

            Dim rosterRID As Integer = GetRosterRIDFromTextBox(textBox)
            Dim value As String = textBox.Text.Trim()
            Dim sql As String =
                "UPDATE FullRoster SET " & columnName & "=@Value, " &
                "GPSOfficer=CASE WHEN @GPSOfficer>0 THEN @GPSOfficer ELSE GPSOfficer END " &
                "WHERE RID=@RID"

            Using con As New SqlConnection(ConnectionString)
                Using cmd As New SqlCommand(sql, con)
                    ' Save an empty string when the note is cleared.
                    ' Do not convert an empty GPSNote or DMnote to database NULL.
                    cmd.Parameters.Add("@Value", SqlDbType.NVarChar, -1).Value = value

                    cmd.Parameters.Add("@GPSOfficer", SqlDbType.Int).Value = GetGpsOfficerID()
                    cmd.Parameters.Add("@RID", SqlDbType.Int).Value = rosterRID
                    con.Open()

                    If cmd.ExecuteNonQuery() = 0 Then
                        Throw New ApplicationException("The selected roster record was not found.")
                    End If
                End Using
            End Using

            textBox.Text = value
            RegisterRestoreRowAndField(rosterRID, textBox.ClientID)

        Catch ex As Exception
            ShowError(ex.Message)
        Finally
            ResumeRosterRefreshOnClient()
        End Try
    End Sub

    ' Updates the Bus and Driver immediately from the bus lookup table.
    Protected Sub txtRosterBus_TextChanged(ByVal sender As Object, ByVal e As EventArgs)
        Dim txtBus As TextBox = TryCast(sender, TextBox)

        If txtBus Is Nothing Then
            Return
        End If

        hfRosterEditing.Value = "1"
        lblMessage.Visible = False

        Try
            Dim row As GridViewRow = TryCast(txtBus.NamingContainer, GridViewRow)

            Dim rosterGrid As GridView = FindRosterGridFromRow(row)
            If rosterGrid Is Nothing OrElse row.RowIndex < 0 OrElse row.RowIndex >= rosterGrid.DataKeys.Count Then
                Throw New ApplicationException("Unable to identify the roster row.")
            End If
            Dim rosterRID As Integer = Convert.ToInt32(rosterGrid.DataKeys(row.RowIndex).Value)
            Dim enteredBus As String = txtBus.Text.Trim()
            Dim lblRosterDriver As Label = TryCast(row.FindControl("lblRosterDriver"), Label)

            If enteredBus = "" Then
                ClearRosterBusAndDriver(rosterRID)
                txtBus.Text = ""

                If lblRosterDriver IsNot Nothing Then
                    lblRosterDriver.Text = ""
                End If

                RegisterRestoreRowAndField(rosterRID, txtBus.ClientID)
                ShowSuccess("Bus and driver cleared.")
                Return
            End If

            Dim fullBusNumber As String = ""
            Dim assignedDriver As String = ""

            GetBusAndDriver(enteredBus, fullBusNumber, assignedDriver)
            UpdateRosterBusAndDriver(rosterRID, fullBusNumber, assignedDriver)

            txtBus.Text = fullBusNumber

            If lblRosterDriver IsNot Nothing Then
                lblRosterDriver.Text = Server.HtmlEncode(assignedDriver)
            End If

            RegisterRestoreRowAndField(rosterRID, txtBus.ClientID)
            ShowSuccess("Bus updated to " & fullBusNumber & ".")

        Catch ex As Exception
            ShowError(ex.Message)
        Finally
            ResumeRosterRefreshOnClient()
        End Try
    End Sub

    ' Looks up the full bus number and assigned driver.
    Private Sub GetBusAndDriver(ByVal enteredBus As String, ByRef fullBusNumber As String, ByRef assignedDriver As String)
        fullBusNumber = ""
        assignedDriver = ""
        enteredBus = If(enteredBus, "").Trim()

        If enteredBus = "" Then
            Throw New ApplicationException("Please enter a Bus number.")
        End If

        Using con As New SqlConnection(ConnectionString)
            Dim sql As String

            If enteredBus.Contains("-") Then
                sql = "SELECT TOP 1 Bus, drname FROM bus WHERE LTRIM(RTRIM(Bus))=@BusValue"
            Else
                sql = "SELECT TOP 1 Bus, drname FROM bus WHERE LTRIM(RTRIM(Buss))=@BusValue"
            End If

            Using cmd As New SqlCommand(sql, con)
                cmd.Parameters.Add("@BusValue", SqlDbType.NVarChar, 50).Value = enteredBus
                con.Open()

                Using reader As SqlDataReader = cmd.ExecuteReader()
                    If Not reader.Read() Then
                        Throw New ApplicationException("Bus '" & enteredBus & "' was not found.")
                    End If

                    fullBusNumber = SafeDatabaseString(reader("Bus"))
                    assignedDriver = SafeDatabaseString(reader("drname"))
                End Using
            End Using
        End Using

        If fullBusNumber = "" Then
            Throw New ApplicationException("The Bus record does not contain a valid Bus number.")
        End If
    End Sub

    ' Updates the Bus and Driver of one roster row.
    Private Sub UpdateRosterBusAndDriver(ByVal rosterRID As Integer, ByVal fullBusNumber As String, ByVal assignedDriver As String)
        Using con As New SqlConnection(ConnectionString)
            Dim sql As String =
                "UPDATE FullRoster SET Bus=@Bus, Driver=@Driver, " &
                "TransOfficer=CASE WHEN @TransOfficer>0 THEN @TransOfficer ELSE TransOfficer END " &
                "WHERE RID=@RID"

            Using cmd As New SqlCommand(sql, con)
                cmd.Parameters.Add("@Bus", SqlDbType.NVarChar, 100).Value = fullBusNumber

                If assignedDriver = "" Then
                    cmd.Parameters.Add("@Driver", SqlDbType.NVarChar, 100).Value = DBNull.Value
                Else
                    cmd.Parameters.Add("@Driver", SqlDbType.NVarChar, 100).Value = assignedDriver
                End If

                cmd.Parameters.Add("@GPSOfficer", SqlDbType.Int).Value = SharedGpsOfficerID()
                cmd.Parameters.Add("@TransOfficer", SqlDbType.Int).Value = GetOfficeOfficerID()
                cmd.Parameters.Add("@RID", SqlDbType.Int).Value = rosterRID
                con.Open()

                If cmd.ExecuteNonQuery() = 0 Then
                    Throw New ApplicationException("The selected roster record was not updated.")
                End If
            End Using
        End Using
    End Sub

    ' Clears the Bus and Driver of one roster row.
    Private Sub ClearRosterBusAndDriver(ByVal rosterRID As Integer)
        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand("UPDATE FullRoster SET Bus=NULL, Driver=NULL WHERE RID=@RID", con)
                cmd.Parameters.Add("@RID", SqlDbType.Int).Value = rosterRID
                con.Open()

                If cmd.ExecuteNonQuery() = 0 Then
                    Throw New ApplicationException("The selected roster record was not found.")
                End If
            End Using
        End Using
    End Sub

    ' Opens the Insert Crew popup and loads source-flight details.
    Protected Sub btnOpenInsertCrew_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnOpenInsertCrew.Click

        If Not CanFullyModifyRoster() Then
            ShowError("This action is not permitted for the current user.")
            Return
        End If

        Dim sourceRID As Integer

        If Not Integer.TryParse(hfInsertSourceRID.Value, sourceRID) Then
            ShowInsertCrewError("The selected roster row is invalid.")
            Return
        End If

        InsertCrewTable = CreateCrewSelectionTable()
        BindInsertCrewPreview()
        txtInsertCrewID.Text = ""
        lblInsertMessage.Text = ""
        pnlInsertSwitchHistory.Visible = False
        litInsertSwitchHistory.Text = ""
        pnlInsertCrewPreview.Visible = True
        pnlInsertNormalActions.Visible = True

        Try
            Using con As New SqlConnection(ConnectionString)
                Using cmd As New SqlCommand("SELECT Flight, PickupTime FROM FullRoster WHERE RID=@RID", con)
                    cmd.Parameters.Add("@RID", SqlDbType.Int).Value = sourceRID
                    con.Open()

                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        If Not reader.Read() Then
                            ShowInsertCrewError("The selected roster row was not found.")
                            Return
                        End If

                        lblInsertFlight.Text = Server.HtmlEncode(SafeDatabaseString(reader("Flight")))
                        lblInsertPickupTime.Text = Server.HtmlEncode(FormatDatabaseTime(reader("PickupTime")))
                    End Using
                End Using
            End Using

            ShowInsertCrewPopupOnClient()

        Catch ex As Exception
            ShowInsertCrewError("Unable to load the selected flight: " & ex.Message)
        End Try
    End Sub

    ' Adds one or multiple comma-separated crew IDs to the Insert Crew preview.
    Protected Sub btnSearchInsertCrew_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnSearchInsertCrew.Click

        If Not CanFullyModifyRoster() Then
            ShowError("This action is not permitted for the current user.")
            Return
        End If

        ShowInsertCrewPopupOnClient()
        SavePreviewExtraCrewValues()

        Dim crewIDs As List(Of Integer)

        Try
            crewIDs = ParseCrewIDList(txtInsertCrewID.Text)
        Catch ex As Exception
            ShowInsertCrewError(ex.Message)
            Return
        End Try

        Dim addedCount As Integer = 0
        Dim skippedIDs As New List(Of String)()

        Try
            For Each crewID As Integer In crewIDs
                Dim crew As DataRow = GetCrewFromMobileTable(crewID)

                If crew Is Nothing Then
                    skippedIDs.Add(crewID.ToString() & " (not found)")
                    Continue For
                End If

                If InsertCrewTable.Rows.Find(crewID) IsNot Nothing Then
                    skippedIDs.Add(crewID.ToString() & " (already added)")
                    Continue For
                End If

                AddCrewToSelectionTable(InsertCrewTable, crewID, crew, False)

                Dim addedRow As DataRow = InsertCrewTable.Rows.Find(crewID)
                Dim lastOldRID As Integer = GetLastActiveOldDutyRID(sourceRID:=GetInsertSourceRID(), crewID:=crewID)

                If addedRow IsNot Nothing AndAlso lastOldRID > 0 Then
                    addedRow("SwitchRequired") = True
                    addedRow("SwitchConfirmed") = False
                    addedRow("SwitchOldRID") = lastOldRID
                End If

                addedCount += 1
            Next

            txtInsertCrewID.Text = ""
            BindInsertCrewPreview()
            ShowNextPendingInsertSwitch()

            Dim resultMessage As String =
                addedCount.ToString() & " crew member(s) added."

            If skippedIDs.Count > 0 Then
                resultMessage &= " Skipped: " & String.Join(", ", skippedIDs.ToArray())
                lblInsertMessage.ForeColor = System.Drawing.Color.DarkOrange
            Else
                lblInsertMessage.ForeColor = System.Drawing.Color.Green
            End If

            lblInsertMessage.Text = Server.HtmlEncode(resultMessage)
            ShowInsertCrewPopupOnClient()

        Catch ex As Exception
            ShowInsertCrewError("Unable to add the crew member(s): " & ex.Message)
        End Try
    End Sub

    ' Inserts all selected crew members into the same existing flight.
    Protected Sub btnInsertCrew_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnInsertCrew.Click

        If Not CanFullyModifyRoster() Then
            ShowError("This action is not permitted for the current user.")
            Return
        End If

        ShowInsertCrewPopupOnClient()
        SavePreviewExtraCrewValues()

        Dim sourceRID As Integer

        If Not Integer.TryParse(hfInsertSourceRID.Value, sourceRID) Then
            ShowInsertCrewError("The selected roster row is invalid.")
            Return
        End If

        Dim crewList As DataTable = InsertCrewTable

        If crewList.Rows.Count = 0 Then
            ShowInsertCrewError("Please add at least one crew member.")
            Return
        End If

        ' Every crew member who has an existing active duty must be confirmed
        ' inside this popup before Insert All is allowed.
        If HasPendingInsertSwitches() Then
            ShowNextPendingInsertSwitch()
            ShowInsertCrewError("Please confirm or cancel the pending crew switch before inserting.")
            Return
        End If

        Try
            InsertMultipleCrewIntoSelectedFlight(sourceRID, crewList)

            InsertCrewTable = CreateCrewSelectionTable()
            BindInsertCrewPreview()
            txtInsertCrewID.Text = ""

            LoadRoster()
            updRoster.Update()

            hfRosterEditing.Value = "0"

            ScriptManager.RegisterStartupScript(
                Me,
                Me.GetType(),
                "CloseInsertCrewPopup_" & DateTime.Now.Ticks.ToString(),
                "rosterInsertPopupOpen=false;closeInsertCrewPopup();" &
                "rosterSelectedRID='" & sourceRID.ToString(CultureInfo.InvariantCulture) & "';" &
                "restoreRosterSelectedRow();",
                True
            )

        Catch ex As Exception
            ShowInsertCrewError("Unable to insert the crew members: " & ex.Message)
        End Try
    End Sub

    ' Inserts multiple crew members into an existing flight using one transaction.
    ' Returns details of crew who are already assigned to another active flight on
    ' the same roster date. This is shown before the user confirms the switch.
    ' Returns the source flight RID currently selected in the Insert Crew popup.
    Private Function GetInsertSourceRID() As Integer
        Dim sourceRID As Integer
        If Not Integer.TryParse(hfInsertSourceRID.Value, sourceRID) Then
            Throw New ApplicationException("The selected roster row is invalid.")
        End If
        Return sourceRID
    End Function

    ' Finds ONLY the latest active old duty for the crew on the target roster date.
    ' Older Switched/Deleted rows remain history and are never switched again.
    Private Function GetLastActiveOldDutyRID(ByVal sourceRID As Integer, ByVal crewID As Integer) As Integer
        Using con As New SqlConnection(ConnectionString)
            con.Open()

            Dim targetDate As DateTime
            Dim targetFDate As String = ""
            Dim targetPickup As String = ""
            Dim targetFlight As String = ""

            Using targetCmd As New SqlCommand(
                "SELECT TOP 1 DAtee,ISNULL(FDate,N''),ISNULL(PickupTime,N''),ISNULL(Flight,N'') " &
                "FROM FullRoster WHERE RID=@RID", con)
                targetCmd.Parameters.Add("@RID", SqlDbType.Int).Value = sourceRID
                Using reader As SqlDataReader = targetCmd.ExecuteReader()
                    If Not reader.Read() Then Throw New ApplicationException("The selected source flight was not found.")
                    targetDate = Convert.ToDateTime(reader(0)).Date
                    targetFDate = Convert.ToString(reader(1)).Trim()
                    targetPickup = Convert.ToString(reader(2)).Trim()
                    targetFlight = Convert.ToString(reader(3)).Trim()
                End Using
            End Using

            Using cmd As New SqlCommand(
                "SELECT TOP 1 RID FROM FullRoster " &
                "WHERE CID=@CID AND DAtee>=@RosterDate AND DAtee<DATEADD(DAY,1,@RosterDate) " &
                "AND NOT (ISNULL(FDate,N'')=ISNULL(@TargetFDate,N'') " &
                "AND ISNULL(PickupTime,N'')=ISNULL(@TargetPickup,N'') " &
                "AND ISNULL(Flight,N'')=ISNULL(@TargetFlight,N'')) " &
                "AND UPPER(LTRIM(RTRIM(ISNULL(GPSNote,N'')))) NOT IN (N'SWITCHED',N'DELETED') " &
                "ORDER BY RID DESC", con)
                cmd.Parameters.Add("@CID", SqlDbType.Int).Value = crewID
                cmd.Parameters.Add("@RosterDate", SqlDbType.DateTime).Value = targetDate
                cmd.Parameters.Add("@TargetFDate", SqlDbType.NVarChar, 50).Value = targetFDate
                cmd.Parameters.Add("@TargetPickup", SqlDbType.NVarChar, 50).Value = targetPickup
                cmd.Parameters.Add("@TargetFlight", SqlDbType.NVarChar, 200).Value = targetFlight
                Dim result As Object = cmd.ExecuteScalar()
                If result Is Nothing OrElse result Is DBNull.Value Then Return 0
                Return Convert.ToInt32(result)
            End Using
        End Using
    End Function

    ' Builds the complete same-day duty history for one crew member.
    ' All old records are displayed, but only SwitchOldRID is presented for confirmation.
    Private Function BuildInsertSwitchHistoryHtml(ByVal sourceRID As Integer, ByVal crewID As Integer, ByVal switchOldRID As Integer) As String
        Dim html As New System.Text.StringBuilder()

        Using con As New SqlConnection(ConnectionString)
            con.Open()

            Dim targetDate As DateTime
            Dim targetFDate As String = ""
            Dim targetPickup As String = ""
            Dim targetFlight As String = ""

            Using targetCmd As New SqlCommand(
                "SELECT TOP 1 DAtee, ISNULL(FDate,N'') AS FDate, ISNULL(PickupTime,N'') AS PickupTime, " &
                "ISNULL(Flight,N'') AS Flight FROM FullRoster WHERE RID=@RID", con)
                targetCmd.Parameters.Add("@RID", SqlDbType.Int).Value = sourceRID
                Using targetReader As SqlDataReader = targetCmd.ExecuteReader()
                    If Not targetReader.Read() Then Throw New ApplicationException("The selected source flight was not found.")
                    targetDate = Convert.ToDateTime(targetReader("DAtee")).Date
                    targetFDate = Convert.ToString(targetReader("FDate")).Trim()
                    targetPickup = Convert.ToString(targetReader("PickupTime")).Trim()
                    targetFlight = Convert.ToString(targetReader("Flight")).Trim()
                End Using
            End Using

            html.Append("<div class='insert-switch-history'>")
            html.Append("<table class='insert-switch-table'>")
            html.Append("<tr><th>#</th><th>Date</th><th>Flight</th><th>Pickup</th><th>Bus</th><th>Driver</th><th>GPS Call</th><th>GPS Note</th><th>DM Note</th><th>Status</th></tr>")

            Using cmd As New SqlCommand(
                "SELECT RID, ISNULL(FDate,N'') AS FDate, ISNULL(PickupTime,N'') AS PickupTime, " &
                "ISNULL(Flight,N'') AS Flight, ISNULL(Bus,N'') AS Bus, ISNULL(Driver,N'') AS Driver, " &
                "ISNULL(GPSCallTime,N'') AS GPSCallTime, ISNULL(GPSNote,N'') AS GPSNote, " &
                "ISNULL(DMnote,N'') AS DMnote " &
                "FROM FullRoster WHERE CID=@CID " &
                "AND DAtee>=@RosterDate AND DAtee<DATEADD(DAY,1,@RosterDate) " &
                "AND RID<>@SourceRID ORDER BY RID", con)

                cmd.Parameters.Add("@CID", SqlDbType.Int).Value = crewID
                cmd.Parameters.Add("@RosterDate", SqlDbType.DateTime).Value = targetDate
                cmd.Parameters.Add("@SourceRID", SqlDbType.Int).Value = sourceRID

                Using reader As SqlDataReader = cmd.ExecuteReader()
                    Dim n As Integer = 0
                    While reader.Read()
                        n += 1
                        Dim rid As Integer = Convert.ToInt32(reader("RID"))
                        Dim gpsNote As String = Convert.ToString(reader("GPSNote")).Trim()
                        Dim statusText As String = "Previous"
                        Dim rowClass As String = ""

                        If rid = switchOldRID Then
                            statusText = "CURRENT - WILL BE SWITCHED"
                            rowClass = " class='insert-switch-active-row'"
                        ElseIf gpsNote.Equals("Switched", StringComparison.OrdinalIgnoreCase) Then
                            statusText = "Switched"
                        ElseIf gpsNote.Equals("Deleted", StringComparison.OrdinalIgnoreCase) Then
                            statusText = "Deleted"
                        End If

                        html.Append("<tr" & rowClass & ">")
                        html.Append("<td>" & n.ToString() & "</td>")
                        html.Append("<td>" & Server.HtmlEncode(Convert.ToString(reader("FDate")).Trim()) & "</td>")
                        html.Append("<td>" & Server.HtmlEncode(Convert.ToString(reader("Flight")).Trim()) & "</td>")
                        html.Append("<td>" & Server.HtmlEncode(NormalizeTimeText(Convert.ToString(reader("PickupTime")))) & "</td>")
                        html.Append("<td>" & Server.HtmlEncode(Convert.ToString(reader("Bus")).Trim()) & "</td>")
                        html.Append("<td>" & Server.HtmlEncode(Convert.ToString(reader("Driver")).Trim()) & "</td>")
                        html.Append("<td>" & Server.HtmlEncode(NormalizeTimeText(Convert.ToString(reader("GPSCallTime")))) & "</td>")
                        html.Append("<td>" & Server.HtmlEncode(gpsNote) & "</td>")
                        html.Append("<td>" & Server.HtmlEncode(Convert.ToString(reader("DMnote")).Trim()) & "</td>")
                        html.Append("<td>" & Server.HtmlEncode(statusText) & "</td>")
                        html.Append("</tr>")
                    End While
                End Using
            End Using

            html.Append("</table>")
            html.Append("<div class='insert-switch-new-duty'>")
            html.Append("<b>New duty:</b> ")
            html.Append(Server.HtmlEncode(targetFlight))
            html.Append(" &nbsp; | &nbsp; <b>Date:</b> " & Server.HtmlEncode(targetFDate))
            html.Append(" &nbsp; | &nbsp; <b>Pickup:</b> " & Server.HtmlEncode(NormalizeTimeText(targetPickup)))
            html.Append("</div>")
            html.Append("<div class='insert-switch-confirm-text'>Confirm switching the highlighted CURRENT duty to this new duty?</div>")
            html.Append("</div>")
        End Using

        Return html.ToString()
    End Function

    Private Function HasPendingInsertSwitches() As Boolean
        For Each row As DataRow In InsertCrewTable.Rows
            If Convert.ToBoolean(row("SwitchRequired")) AndAlso Not Convert.ToBoolean(row("SwitchConfirmed")) Then Return True
        Next
        Return False
    End Function

    ' Shows one pending crew at a time inside the existing Insert Crew popup.
    ' After confirmation, the next pending crew is shown automatically.
    Private Sub ShowNextPendingInsertSwitch()
        pnlInsertSwitchHistory.Visible = False
        litInsertSwitchHistory.Text = ""
        pnlInsertCrewPreview.Visible = True
        pnlInsertNormalActions.Visible = True

        For Each row As DataRow In InsertCrewTable.Rows
            If Convert.ToBoolean(row("SwitchRequired")) AndAlso Not Convert.ToBoolean(row("SwitchConfirmed")) Then
                Dim crewID As Integer = Convert.ToInt32(row("CrewID"))
                Dim oldRID As Integer = Convert.ToInt32(row("SwitchOldRID"))

                ' While an old duty is waiting for confirmation, the switch box is the
                ' only action area shown. Hide the normal Insert All / Cancel footer.
                pnlInsertSwitchHistory.Visible = True
                pnlInsertCrewPreview.Visible = False
                pnlInsertNormalActions.Visible = False
                litInsertSwitchHistory.Text =
                    "<div><b>Crew ID:</b> " & Server.HtmlEncode(crewID.ToString()) &
                    " &nbsp; <b>Name:</b> " & Server.HtmlEncode(Convert.ToString(row("CrewName"))) & "</div>" &
                    BuildInsertSwitchHistoryHtml(GetInsertSourceRID(), crewID, oldRID)
                Return
            End If
        Next
    End Sub

    ' Confirms the CURRENT/LAST old duty and immediately completes the switch.
    ' The user does NOT need to press Insert All for a crew member who required a switch.
    Protected Sub btnConfirmInsertSwitch_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnConfirmInsertSwitch.Click
        If Not CanFullyModifyRoster() Then
            ShowError("This action is not permitted for the current user.")
            Return
        End If

        ShowInsertCrewPopupOnClient()
        SavePreviewExtraCrewValues()

        Dim sourceRID As Integer
        If Not Integer.TryParse(hfInsertSourceRID.Value, sourceRID) Then
            ShowInsertCrewError("The selected roster row is invalid.")
            Return
        End If

        Dim pendingRow As DataRow = Nothing

        For Each row As DataRow In InsertCrewTable.Rows
            If Convert.ToBoolean(row("SwitchRequired")) AndAlso Not Convert.ToBoolean(row("SwitchConfirmed")) Then
                pendingRow = row
                Exit For
            End If
        Next

        If pendingRow Is Nothing Then
            ShowNextPendingInsertSwitch()
            ShowInsertCrewError("There is no pending crew switch to confirm.")
            Return
        End If

        Dim crewID As Integer = Convert.ToInt32(pendingRow("CrewID"))

        Try
            ' Build a one-row table so this confirmation inserts ONLY this crew member.
            ' InsertMultipleCrewIntoSelectedFlight will copy the agreed old transport/call
            ' values to the NEW duty and mark only SwitchOldRID as Switched in one transaction.
            pendingRow("SwitchConfirmed") = True

            Dim confirmedCrew As DataTable = InsertCrewTable.Clone()
            confirmedCrew.ImportRow(pendingRow)

            InsertMultipleCrewIntoSelectedFlight(sourceRID, confirmedCrew)

            ' The switch is now fully completed, so remove this crew from the pending preview.
            ' This prevents Insert All from inserting the same crew a second time.
            RemoveCrewFromSelectionTable(InsertCrewTable, crewID.ToString())

            LoadRoster()
            updRoster.Update()

            BindInsertCrewPreview()
            ShowNextPendingInsertSwitch()

            ' If another crew member in the same Add request also has an old duty,
            ' keep the popup open and show that crew's complete history next.
            If HasPendingInsertSwitches() Then
                lblInsertMessage.ForeColor = System.Drawing.Color.Green
                lblInsertMessage.Text = "Crew " & crewID.ToString() & " was switched and inserted successfully. Please confirm the next crew switch."
                ShowInsertCrewPopupOnClient()
                Return
            End If

            ' Non-switch crew, if any, still use the normal Insert All workflow.
            If InsertCrewTable.Rows.Count > 0 Then
                lblInsertMessage.ForeColor = System.Drawing.Color.Green
                lblInsertMessage.Text = "Crew " & crewID.ToString() & " was switched and inserted successfully. Remaining crew can be inserted with Insert All."
                ShowInsertCrewPopupOnClient()
                Return
            End If

            ' Nothing remains: the confirmed switch was the final insertion action.
            txtInsertCrewID.Text = ""
            pnlInsertSwitchHistory.Visible = False
            litInsertSwitchHistory.Text = ""
            pnlInsertNormalActions.Visible = True
            hfRosterEditing.Value = "0"

            ScriptManager.RegisterStartupScript(
                Me,
                Me.GetType(),
                "CloseInsertCrewPopupAfterSwitch_" & DateTime.Now.Ticks.ToString(),
                "rosterInsertPopupOpen=false;closeInsertCrewPopup();" &
                "rosterSelectedRID='" & sourceRID.ToString(CultureInfo.InvariantCulture) & "';" &
                "restoreRosterSelectedRow();",
                True
            )

        Catch ex As Exception
            ' If the transaction failed, keep the crew pending so the user can retry.
            pendingRow("SwitchConfirmed") = False
            BindInsertCrewPreview()
            ShowNextPendingInsertSwitch()
            ShowInsertCrewError("Unable to complete the crew switch: " & ex.Message)
        End Try
    End Sub

    ' Cancels the whole Insert Crew operation while a switch confirmation is pending.
    ' No roster record is inserted or changed.
    Protected Sub btnCancelInsertSwitch_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCancelInsertSwitch.Click
        InsertCrewTable = CreateCrewSelectionTable()
        BindInsertCrewPreview()
        txtInsertCrewID.Text = ""
        lblInsertMessage.Text = ""
        pnlInsertSwitchHistory.Visible = False
        litInsertSwitchHistory.Text = ""
        pnlInsertCrewPreview.Visible = True
        pnlInsertNormalActions.Visible = True
        hfRosterEditing.Value = "0"

        ScriptManager.RegisterStartupScript(
            Me,
            Me.GetType(),
            "CloseInsertCrewPopupCancelSwitch_" & DateTime.Now.Ticks.ToString(),
            "rosterInsertPopupOpen=false;closeInsertCrewPopup();restoreRosterSelectedRow();",
            True
        )
    End Sub

    ' Inserts multiple crew members into an existing flight using one transaction.
    ' If a crew member already has another active assignment on the same date,
    ' GPSCallTime, GPSNote, DMnote, Bus and Driver are carried to the NEW record.
    ' The OLD record is then marked exactly like the manual Switched action.
    Private Sub InsertMultipleCrewIntoSelectedFlight(ByVal sourceRID As Integer, ByVal crewList As DataTable)
        Using con As New SqlConnection(ConnectionString)
            con.Open()

            Dim transaction As SqlTransaction = con.BeginTransaction()

            Try
                Dim targetDate As DateTime
                Dim targetFDate As String = ""
                Dim targetPickup As String = ""
                Dim targetFlight As String = ""

                Using targetCmd As New SqlCommand(
                    "SELECT TOP 1 DAtee, ISNULL(FDate,N''), ISNULL(PickupTime,N''), ISNULL(Flight,N'') " &
                    "FROM FullRoster WHERE RID=@RID", con, transaction)

                    targetCmd.Parameters.Add("@RID", SqlDbType.Int).Value = sourceRID

                    Using reader As SqlDataReader = targetCmd.ExecuteReader()
                        If Not reader.Read() Then
                            Throw New ApplicationException("The selected source flight was not found.")
                        End If

                        targetDate = Convert.ToDateTime(reader(0)).Date
                        targetFDate = Convert.ToString(reader(1)).Trim()
                        targetPickup = Convert.ToString(reader(2)).Trim()
                        targetFlight = Convert.ToString(reader(3)).Trim()
                    End Using
                End Using

                Dim insertSql As String =
                    "INSERT INTO FullRoster " &
                    "(FDate, PickupTime, Flight, CID, CEnName, CMobile, CArName, CAdd, GPSCallTime, " &
                    "Bus, Driver, GPSNote, Area, BrfTime, ArrTime, DMnote, late, CF, RNum, isinsert, " &
                    "GPSOfficer, DM, TransOfficer, DAtee) " &
                    "SELECT FDate, PickupTime, Flight, @CrewID, @EnglishName, @CrewMobile, @ArabicName, " &
                    "@CrewAddress, @GPSCallTime, @Bus, @Driver, @GPSNote, @CrewArea, BrfTime, N'', @DMnote, N'00:00:00', " &
                    "0, RNum, 1, 0, 0, 0, DAtee FROM FullRoster WHERE RID=@SourceRID"

                For Each crewRow As DataRow In crewList.Rows
                    Dim crewID As Integer = Convert.ToInt32(crewRow("CrewID"))
                    Dim oldRID As Integer = 0
                    Dim oldGPSCallTime As String = ""
                    Dim oldGPSNote As String = ""
                    Dim oldDMNote As String = ""
                    Dim oldBus As String = ""
                    Dim oldDriver As String = ""

                    ' Use ONLY the exact last old duty that was displayed and confirmed
                    ' in the Insert Crew popup. Historical switched rows are untouched.
                    If crewRow.Table.Columns.Contains("SwitchRequired") AndAlso
                       Convert.ToBoolean(crewRow("SwitchRequired")) AndAlso
                       Convert.ToBoolean(crewRow("SwitchConfirmed")) Then
                        oldRID = Convert.ToInt32(crewRow("SwitchOldRID"))
                    End If

                    If oldRID > 0 Then
                        Using oldCmd As New SqlCommand(
                            "SELECT ISNULL(GPSCallTime,N''),ISNULL(GPSNote,N''),ISNULL(DMnote,N'')," &
                            "ISNULL(Bus,N''),ISNULL(Driver,N'') FROM FullRoster " &
                            "WHERE RID=@OldRID AND CID=@CID", con, transaction)
                            oldCmd.Parameters.Add("@OldRID", SqlDbType.Int).Value = oldRID
                            oldCmd.Parameters.Add("@CID", SqlDbType.Int).Value = crewID
                            Using reader As SqlDataReader = oldCmd.ExecuteReader()
                                If Not reader.Read() Then
                                    Throw New ApplicationException("The confirmed old duty for crew " & crewID.ToString() & " was not found.")
                                End If
                                oldGPSCallTime = Convert.ToString(reader(0)).Trim()
                                oldGPSNote = Convert.ToString(reader(1)).Trim()
                                oldDMNote = Convert.ToString(reader(2)).Trim()
                                oldBus = Convert.ToString(reader(3)).Trim()
                                oldDriver = Convert.ToString(reader(4)).Trim()
                            End Using
                        End Using
                    End If

                    ' Build the NEW duty GPS status using the agreed switch rules:
                    ' 1) Old GPSNote empty + GPSCallTime empty -> regular insert / New Inserted.
                    ' 2) Old GPSNote has value + GPSCallTime empty -> copy GPSNote only.
                    ' 3) Old GPSNote has value + GPSCallTime has value -> copy both.
                    ' 4) Old GPSNote empty + GPSCallTime has value -> copy GPSCallTime only;
                    '    leave GPSNote empty so the existing call-time coloring method applies.
                    Dim newGPSNote As String = "New Inserted"

                    If oldRID > 0 Then
                        If String.IsNullOrWhiteSpace(oldGPSNote) AndAlso
                           String.IsNullOrWhiteSpace(oldGPSCallTime) Then
                            newGPSNote = "New Inserted"
                        Else
                            newGPSNote = oldGPSNote
                        End If
                    End If

                    Using cmd As New SqlCommand(insertSql, con, transaction)
                        cmd.Parameters.Add("@SourceRID", SqlDbType.Int).Value = sourceRID
                        cmd.Parameters.Add("@CrewID", SqlDbType.Int).Value = crewID
                        cmd.Parameters.Add("@EnglishName", SqlDbType.NVarChar, 100).Value = "****"
                        cmd.Parameters.Add("@CrewMobile", SqlDbType.NVarChar, 100).Value = Convert.ToString(crewRow("CrewMobile"))
                        cmd.Parameters.Add("@ArabicName", SqlDbType.NVarChar, 100).Value = Convert.ToString(crewRow("CrewName"))
                        cmd.Parameters.Add("@CrewAddress", SqlDbType.NVarChar, 200).Value = Convert.ToString(crewRow("CrewAddress"))
                        cmd.Parameters.Add("@CrewArea", SqlDbType.Int).Value = Convert.ToInt32(crewRow("CrewArea"))
                        cmd.Parameters.Add("@GPSCallTime", SqlDbType.NVarChar, 50).Value = oldGPSCallTime
                        cmd.Parameters.Add("@Bus", SqlDbType.NVarChar, 100).Value = oldBus
                        cmd.Parameters.Add("@Driver", SqlDbType.NVarChar, 100).Value = oldDriver
                        cmd.Parameters.Add("@GPSNote", SqlDbType.NVarChar, -1).Value = newGPSNote
                        cmd.Parameters.Add("@DMnote", SqlDbType.NVarChar, -1).Value = oldDMNote

                        If cmd.ExecuteNonQuery() = 0 Then
                            Throw New ApplicationException("The selected source flight was not found.")
                        End If
                    End Using

                    ' Only after the old operational values are safely copied to the new
                    ' record do we mark the old row as Switched. This matches the manual action.
                    If oldRID > 0 Then
                        ApplyRosterActionNotes(
                            con,
                            transaction,
                            oldRID,
                            "Switched",
                            "Switched"
                        )
                    End If
                Next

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

    ' Removes a crew member from the Insert Crew preview.
    Protected Sub gvInsertCrewPreview_RowCommand(ByVal sender As Object, ByVal e As GridViewCommandEventArgs) Handles gvInsertCrewPreview.RowCommand
        If e.CommandName <> "RemoveCrew" Then
            Return
        End If

        SavePreviewExtraCrewValues()
        RemoveCrewFromSelectionTable(InsertCrewTable, Convert.ToString(e.CommandArgument))
        BindInsertCrewPreview()
        ShowNextPendingInsertSwitch()
        ShowInsertCrewPopupOnClient()
    End Sub

    ' Opens the Add Flight popup.
    Protected Sub btnOpenAddFlight_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnOpenAddFlight.Click

        If Not CanFullyModifyRoster() Then
            ShowError("This action is not permitted for the current user.")
            Return
        End If

        AddFlightCrewTable = CreateCrewSelectionTable()
        BindAddFlightCrew()

        Dim addFlightDateValue As DateTime

        If DateTime.TryParseExact(
            txtRosterDate.Text.Trim(),
            "dd/MM/yyyy",
            CultureInfo.InvariantCulture,
            DateTimeStyles.None,
            addFlightDateValue
        ) Then
            txtAddFlightDate.Text =
                addFlightDateValue.ToString("dd/MM/yyyy")
        Else
            txtAddFlightDate.Text =
                Date.Today.ToString("dd/MM/yyyy")
        End If
        txtAddFlightPickupTime.Text = ""
        txtAddFlightName.Text = ""
        txtAddFlightCrewID.Text = ""
        lblAddFlightMessage.Text = ""

        ShowAddFlightPopupOnClient()
    End Sub

    ' Adds one or multiple comma-separated crew IDs to the Add Flight preview.
    Protected Sub btnAddFlightCrew_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnAddFlightCrew.Click

        If Not CanFullyModifyRoster() Then
            ShowError("This action is not permitted for the current user.")
            Return
        End If

        Dim crewIDs As List(Of Integer)

        Try
            crewIDs = ParseCrewIDList(txtAddFlightCrewID.Text)
        Catch ex As Exception
            ShowAddFlightError(ex.Message)
            Return
        End Try

        Dim addedCount As Integer = 0
        Dim skippedIDs As New List(Of String)()

        Try
            For Each crewID As Integer In crewIDs
                Dim crew As DataRow = GetCrewFromMobileTable(crewID)

                If crew Is Nothing Then
                    skippedIDs.Add(crewID.ToString() & " (not found)")
                    Continue For
                End If

                If AddFlightCrewTable.Rows.Find(crewID) IsNot Nothing Then
                    skippedIDs.Add(crewID.ToString() & " (already added)")
                    Continue For
                End If

                AddCrewToSelectionTable(AddFlightCrewTable, crewID, crew, False)
                addedCount += 1
            Next

            txtAddFlightCrewID.Text = ""
            BindAddFlightCrew()

            Dim resultMessage As String =
                addedCount.ToString() & " crew member(s) added."

            If skippedIDs.Count > 0 Then
                resultMessage &= " Skipped: " & String.Join(", ", skippedIDs.ToArray())
                lblAddFlightMessage.ForeColor = System.Drawing.Color.DarkOrange
            Else
                lblAddFlightMessage.ForeColor = System.Drawing.Color.Green
            End If

            lblAddFlightMessage.Text = Server.HtmlEncode(resultMessage)
            ShowAddFlightPopupOnClient()

        Catch ex As Exception
            ShowAddFlightError("Unable to add the crew member(s): " & ex.Message)
        End Try
    End Sub

    ' Removes a crew member from the Add Flight preview.
    Protected Sub gvAddFlightCrew_RowCommand(ByVal sender As Object, ByVal e As GridViewCommandEventArgs) Handles gvAddFlightCrew.RowCommand
        If e.CommandName <> "RemoveCrew" Then
            Return
        End If

        RemoveCrewFromSelectionTable(AddFlightCrewTable, Convert.ToString(e.CommandArgument))
        BindAddFlightCrew()
        ShowAddFlightPopupOnClient()
    End Sub

    ' Saves a completely new flight and all selected crew members.
    Protected Sub btnSaveAddFlight_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnSaveAddFlight.Click

        If Not CanFullyModifyRoster() Then
            ShowError("This action is not permitted for the current user.")
            Return
        End If

        Dim flightDate As DateTime
        Dim pickupTime As TimeSpan
        Dim flightName As String = txtAddFlightName.Text.Trim()
        Dim crewList As DataTable = AddFlightCrewTable

        If Not DateTime.TryParseExact(
            txtAddFlightDate.Text.Trim(),
            "dd/MM/yyyy",
            CultureInfo.InvariantCulture,
            DateTimeStyles.None,
            flightDate
        ) Then
            ShowAddFlightError("Please enter a valid flight date as dd/MM/yyyy.")
            Return
        End If

        If Not TryParseRosterTime(txtAddFlightPickupTime.Text.Trim(), pickupTime) Then
            ShowAddFlightError("Please enter a valid pickup time.")
            Return
        End If

        If flightName = "" Then
            ShowAddFlightError("Please enter the flight number.")
            Return
        End If

        If crewList.Rows.Count = 0 Then
            ShowAddFlightError("Please add at least one crew member.")
            Return
        End If

        Try
            InsertNewFlight(flightDate.Date, pickupTime, flightName, crewList)

            txtRosterDate.Text = flightDate.ToString("dd/MM/yyyy")
            AddFlightCrewTable = CreateCrewSelectionTable()
            BindAddFlightCrew()

            LoadRoster()
            updRoster.Update()

            hfRosterEditing.Value = "0"

            ScriptManager.RegisterStartupScript(
                Me,
                Me.GetType(),
                "CloseAddFlight_" & DateTime.Now.Ticks.ToString(),
                "addFlightPopupOpen=false;closeAddFlightPopup();",
                True
            )

            ShowSuccess("New flight inserted successfully.")

        Catch ex As Exception
            ShowAddFlightError("Unable to add the flight: " & ex.Message)
        End Try
    End Sub

    ' Inserts a new flight using the original Windows application rules.
    Private Sub InsertNewFlight(ByVal flightDate As DateTime, ByVal pickupTime As TimeSpan, ByVal flightName As String, ByVal crewList As DataTable)
        Dim briefingTime As TimeSpan = CalculateBriefingTime(pickupTime, flightName)

        Using con As New SqlConnection(ConnectionString)
            con.Open()

            Dim transaction As SqlTransaction = con.BeginTransaction()

            Try
                Dim sql As String =
                    "INSERT INTO FullRoster " &
                    "(FDate, PickupTime, Flight, CID, CEnName, CMobile, CArName, CAdd, GPSCallTime, " &
                    "Bus, Driver, GPSNote, Area, BrfTime, ArrTime, DMnote, late, CF, RNum, isinsert, " &
                    "GPSOfficer, DM, TransOfficer, DAtee) " &
                    "VALUES (@FDate, @PickupTime, @Flight, @CID, @CEnName, @CMobile, @CArName, @CAdd, " &
                    "@GPSCallTime, @Bus, @Driver, @GPSNote, @Area, @BrfTime, @ArrTime, @DMnote, @late, " &
                    "@CF, @RNum, @isinsert, @GPSOfficer, @DM, @TransOfficer, @DAtee)"

                Dim index As Integer = 0

                For Each crewRow As DataRow In crewList.Rows
                    Using cmd As New SqlCommand(sql, con, transaction)
                        cmd.Parameters.Add("@FDate", SqlDbType.NVarChar, 50).Value = flightDate.ToString("dd/MM/yyyy")
                        cmd.Parameters.Add("@PickupTime", SqlDbType.NVarChar, 50).Value = pickupTime.ToString("hh\:mm")
                        cmd.Parameters.Add("@Flight", SqlDbType.NVarChar, 200).Value = flightName
                        cmd.Parameters.Add("@CID", SqlDbType.Int).Value = Convert.ToInt32(crewRow("CrewID"))
                        cmd.Parameters.Add("@CEnName", SqlDbType.NVarChar, 100).Value = "****"
                        cmd.Parameters.Add("@CMobile", SqlDbType.NVarChar, 100).Value = Convert.ToString(crewRow("CrewMobile"))
                        cmd.Parameters.Add("@CArName", SqlDbType.NVarChar, 100).Value = Convert.ToString(crewRow("CrewName"))
                        cmd.Parameters.Add("@CAdd", SqlDbType.NVarChar, 200).Value = Convert.ToString(crewRow("CrewAddress"))
                        cmd.Parameters.Add("@GPSCallTime", SqlDbType.NVarChar, 50).Value = ""
                        cmd.Parameters.Add("@Bus", SqlDbType.NVarChar, 100).Value = ""
                        cmd.Parameters.Add("@Driver", SqlDbType.NVarChar, 100).Value = ""
                        cmd.Parameters.Add("@GPSNote", SqlDbType.NVarChar, -1).Value = ""
                        cmd.Parameters.Add("@Area", SqlDbType.Int).Value = Convert.ToInt32(crewRow("CrewArea"))
                        cmd.Parameters.Add("@BrfTime", SqlDbType.NVarChar, 50).Value = briefingTime.ToString("hh\:mm")
                        cmd.Parameters.Add("@ArrTime", SqlDbType.NVarChar, 50).Value = ""
                        cmd.Parameters.Add("@DMnote", SqlDbType.NVarChar, -1).Value = ""
                        cmd.Parameters.Add("@late", SqlDbType.NVarChar, 50).Value = "00:00:00"
                        cmd.Parameters.Add("@CF", SqlDbType.Int).Value = If(index = 0, 1, 0)
                        cmd.Parameters.Add("@RNum", SqlDbType.Int).Value = index
                        cmd.Parameters.Add("@isinsert", SqlDbType.Int).Value = 0
                        cmd.Parameters.Add("@GPSOfficer", SqlDbType.Int).Value = 0
                        cmd.Parameters.Add("@DM", SqlDbType.Int).Value = 0
                        cmd.Parameters.Add("@TransOfficer", SqlDbType.Int).Value = 0
                        cmd.Parameters.Add("@DAtee", SqlDbType.DateTime).Value = flightDate.Date

                        cmd.ExecuteNonQuery()
                    End Using

                    index += 1
                Next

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

    ' Opens Edit Flight and loads every crew row in the selected flight group.
    Protected Sub btnOpenEditFlight_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnOpenEditFlight.Click

        If Not CanFullyModifyRoster() Then
            ShowError("This action is not permitted for the current user.")
            Return
        End If

        Dim rosterRID As Integer

        If Not Integer.TryParse(hfEditFlightRID.Value, rosterRID) Then
            ShowEditFlightError("The selected flight is invalid.")
            Return
        End If

        Try
            Dim groupData As DataTable = GetFlightGroupByRID(rosterRID)

            If groupData.Rows.Count = 0 Then
                ShowEditFlightError("The selected flight was not found.")
                Return
            End If

            Dim firstRow As DataRow = groupData.Rows(0)

            hfEditOriginalFDate.Value = SafeDatabaseString(firstRow("FDate"))
            hfEditOriginalPickupTime.Value = SafeDatabaseString(firstRow("PickupTime"))
            hfEditOriginalFlight.Value = SafeDatabaseString(firstRow("Flight"))
            hfEditOriginalDAtee.Value = Convert.ToDateTime(firstRow("DAtee")).ToString("dd/MM/yyyy")

            txtEditFlightDate.Text = Convert.ToDateTime(firstRow("DAtee")).ToString("dd/MM/yyyy")
            txtEditFlightPickupTime.Text = FormatDatabaseTime(firstRow("PickupTime"))
            txtEditFlightName.Text = GetEditableFlightName(SafeDatabaseString(firstRow("Flight")))
            txtEditDepartureTime.Text = ExtractDepartureTime(SafeDatabaseString(firstRow("Flight")))

            gvEditFlightCrew.DataSource = groupData
            gvEditFlightCrew.DataBind()

            lblEditFlightMessage.Text = ""
            ShowEditFlightPopupOnClient()

        Catch ex As Exception
            ShowEditFlightError("Unable to load the flight: " & ex.Message)
        End Try
    End Sub

    ' Saves changes to all rows belonging to the selected original flight group.
    Protected Sub btnSaveEditFlight_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnSaveEditFlight.Click

        If Not CanFullyModifyRoster() Then
            ShowError("This action is not permitted for the current user.")
            Return
        End If

        Dim newDate As DateTime
        Dim newPickupTime As TimeSpan
        Dim departureTime As TimeSpan
        Dim hasDeparture As Boolean = False
        Dim newFlightName As String = txtEditFlightName.Text.Trim()

        If Not DateTime.TryParseExact(
            txtEditFlightDate.Text.Trim(),
            "dd/MM/yyyy",
            CultureInfo.InvariantCulture,
            DateTimeStyles.None,
            newDate
        ) Then
            ShowEditFlightError("Please enter a valid date as dd/MM/yyyy.")
            Return
        End If

        If Not TryParseRosterTime(txtEditFlightPickupTime.Text.Trim(), newPickupTime) Then
            ShowEditFlightError("Please enter a valid pickup time.")
            Return
        End If

        If txtEditDepartureTime.Text.Trim() <> "" Then
            If Not TryParseRosterTime(txtEditDepartureTime.Text.Trim(), departureTime) Then
                ShowEditFlightError("Please enter a valid departure time.")
                Return
            End If

            hasDeparture = True
        End If

        If newFlightName = "" Then
            ShowEditFlightError("Please enter the flight number.")
            Return
        End If

        Try
            Dim originalDate As DateTime

            If Not DateTime.TryParseExact(hfEditOriginalDAtee.Value, "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, originalDate) Then
                Throw New ApplicationException("The original flight date is invalid.")
            End If

            Dim originalPickup As String = hfEditOriginalPickupTime.Value
            Dim originalFlight As String = hfEditOriginalFlight.Value
            Dim originalFDate As String = hfEditOriginalFDate.Value

            Dim dateChanged As Boolean =
                Not String.Equals(newDate.ToString("dd/MM/yyyy"), originalDate.ToString("dd/MM/yyyy"), StringComparison.Ordinal)

            Dim pickupChanged As Boolean =
                Not String.Equals(newPickupTime.ToString("hh\:mm"), NormalizeTimeText(originalPickup), StringComparison.Ordinal)

            ' Keep the destination / station code after the departure time.
            ' Example:
            '   Editable value : RJ830 (BSR)
            '   Stored value   : RJ830 dep 02:30 (BSR)
            Dim flightNameOnly As String = newFlightName
            Dim flightSuffix As String = ExtractTrailingFlightSuffix(newFlightName)

            If flightSuffix <> "" Then
                flightNameOnly = RemoveTrailingFlightSuffix(newFlightName, flightSuffix)
            Else
                ' If the user changes only the flight number, preserve the
                ' original destination / station suffix automatically.
                flightSuffix = ExtractFlightSuffixAfterDeparture(originalFlight)
            End If

            Dim finalFlight As String = flightNameOnly.Trim()

            If hasDeparture Then
                finalFlight &= " dep " & departureTime.ToString("hh\:mm")
            End If

            If flightSuffix <> "" Then
                finalFlight &= " " & flightSuffix
            End If

            ' Preserve the Delay marker at the end of the flight text.
            ' Example: RJ830 dep 02:30 (BSR) (Delay)
            If originalFlight.IndexOf("(Delay)", StringComparison.OrdinalIgnoreCase) >= 0 Then
                finalFlight &= " (Delay)"
            End If

            ' Match the Windows application:
            ' changing the Pickup Time marks the flight as delayed.
            ' A date-only edit does not add the Delay marker.
            If pickupChanged AndAlso
               finalFlight.IndexOf("(Delay)", StringComparison.OrdinalIgnoreCase) < 0 Then

                finalFlight &= " (Delay)"

            End If

            ' Use the same Windows-application briefing rule everywhere.
            ' If finalFlight contains "dep HH:mm", departure - 90 minutes takes priority.
            ' Otherwise 04:30-21:30 = pickup + 120 minutes; outside = pickup + 90 minutes.
            Dim briefingTime As TimeSpan = CalculateBriefingTime(newPickupTime, finalFlight)

            UpdateFlightGroup(
                originalDate.Date,
                originalFDate,
                originalPickup,
                originalFlight,
                newDate.Date,
                newPickupTime,
                finalFlight,
                briefingTime
            )

            txtRosterDate.Text = newDate.ToString("dd/MM/yyyy")
            LoadRoster()
            updRoster.Update()

            hfRosterEditing.Value = "0"

            ScriptManager.RegisterStartupScript(
                Me,
                Me.GetType(),
                "CloseEditFlight_" & DateTime.Now.Ticks.ToString(),
                "editFlightPopupOpen=false;closeEditFlightPopup();" &
                "rosterSelectedRID='" & hfEditFlightRID.Value & "';" &
                "restoreRosterSelectedRow();",
                True
            )

            ShowSuccess("Flight updated successfully.")

        Catch ex As Exception
            ShowEditFlightError("Unable to update the flight: " & ex.Message)
        End Try
    End Sub

    ' Returns every row belonging to the same flight group as the supplied RID.
    Private Function GetFlightGroupByRID(ByVal rosterRID As Integer) As DataTable
        Dim result As New DataTable()

        Using con As New SqlConnection(ConnectionString)
            Dim sql As String =
                "DECLARE @FDate NVARCHAR(50), @PickupTime NVARCHAR(50), @Flight NVARCHAR(200), @DAtee DATETIME; " &
                "SELECT @FDate=FDate, @PickupTime=PickupTime, @Flight=Flight, @DAtee=DAtee " &
                "FROM FullRoster WHERE RID=@RID; " &
                "SELECT RID, CID, CMobile, CArName, CAdd, FDate, PickupTime, Flight, DAtee " &
                "FROM FullRoster WHERE ISNULL(FDate,'')=ISNULL(@FDate,'') " &
                "AND ISNULL(PickupTime,'')=ISNULL(@PickupTime,'') " &
                "AND ISNULL(Flight,'')=ISNULL(@Flight,'') " &
                "AND CONVERT(DATE,DAtee)=CONVERT(DATE,@DAtee) ORDER BY RID"

            Using cmd As New SqlCommand(sql, con)
                cmd.Parameters.Add("@RID", SqlDbType.Int).Value = rosterRID

                Using da As New SqlDataAdapter(cmd)
                    da.Fill(result)
                End Using
            End Using
        End Using

        Return result
    End Function

    ' Updates all rows in an original flight group.
    Private Sub UpdateFlightGroup(
        ByVal originalDate As DateTime,
        ByVal originalFDate As String,
        ByVal originalPickup As String,
        ByVal originalFlight As String,
        ByVal newDate As DateTime,
        ByVal newPickup As TimeSpan,
        ByVal newFlight As String,
        ByVal newBriefing As TimeSpan
    )
        Using con As New SqlConnection(ConnectionString)
            Dim sql As String =
                "UPDATE FullRoster SET " &
                "FDate=@NewFDate, DAtee=@NewDAtee, PickupTime=@NewPickupTime, " &
                "Flight=@NewFlight, BrfTime=@NewBrfTime, " &
                "GPSOfficer=CASE WHEN @GPSOfficer>0 THEN @GPSOfficer ELSE GPSOfficer END " &
                "WHERE ISNULL(FDate,'')=ISNULL(@OriginalFDate,'') " &
                "AND ISNULL(PickupTime,'')=ISNULL(@OriginalPickupTime,'') " &
                "AND ISNULL(Flight,'')=ISNULL(@OriginalFlight,'') " &
                "AND CONVERT(DATE,DAtee)=@OriginalDAtee"

            Using cmd As New SqlCommand(sql, con)
                cmd.Parameters.Add("@NewFDate", SqlDbType.NVarChar, 50).Value = newDate.ToString("dd/MM/yyyy")
                cmd.Parameters.Add("@NewDAtee", SqlDbType.DateTime).Value = newDate.Date
                cmd.Parameters.Add("@NewPickupTime", SqlDbType.NVarChar, 50).Value = newPickup.ToString("hh\:mm")
                cmd.Parameters.Add("@NewFlight", SqlDbType.NVarChar, 200).Value = newFlight
                cmd.Parameters.Add("@NewBrfTime", SqlDbType.NVarChar, 50).Value = newBriefing.ToString("hh\:mm")
                cmd.Parameters.Add("@GPSOfficer", SqlDbType.Int).Value = GetGpsOfficerID()
                cmd.Parameters.Add("@OriginalFDate", SqlDbType.NVarChar, 50).Value = originalFDate
                cmd.Parameters.Add("@OriginalPickupTime", SqlDbType.NVarChar, 50).Value = originalPickup
                cmd.Parameters.Add("@OriginalFlight", SqlDbType.NVarChar, 200).Value = originalFlight
                cmd.Parameters.Add("@OriginalDAtee", SqlDbType.DateTime).Value = originalDate.Date

                con.Open()

                If cmd.ExecuteNonQuery() = 0 Then
                    Throw New ApplicationException("No flight records were updated.")
                End If
            End Using
        End Using
    End Sub

    ' Executes a selected right-click row command without rebinding the complete roster.
    Protected Sub btnContextCommand_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnContextCommand.Click

        If Not CanFullyModifyRoster() Then
            ShowError("This action is not permitted for the current user.")
            Return
        End If

        Dim rosterRID As Integer

        If Not Integer.TryParse(hfContextRID.Value, rosterRID) Then
            ShowError("The selected roster record is invalid.")
            Return
        End If

        Dim commandName As String = hfContextCommand.Value.Trim().ToUpperInvariant()
        Dim noteText As String = ""

        Try
            Select Case commandName
                Case "ALONE"
                    noteText = "ALONE"

                Case "ALONE_SMS_BOTH"
                    noteText = "ALONE BY SMS - Pickup_Drop-off"

                Case "ALONE_SMS_DROPOFF"
                    noteText = "ALONE BY SMS - Drop-off"

                Case "ALONE_SMS_PICKUP"
                    noteText = "ALONE BY SMS - Pickup"

                Case "ALONE_CALL_BOTH"
                    noteText = "ALONE BY CALL - Pickup_Drop-off"

                Case "ALONE_CALL_DROPOFF"
                    noteText = "ALONE BY CALL - Drop-off"

                Case "ALONE_CALL_PICKUP"
                    noteText = "ALONE BY CALL - Pickup"

                Case "ALONE_EMAIL_BOTH"
                    noteText = "ALONE BY EMAIL - Pickup_Drop-off"

                Case "ALONE_EMAIL_DROPOFF"
                    noteText = "ALONE BY EMAIL - Drop-off"

                Case "ALONE_EMAIL_PICKUP"
                    noteText = "ALONE BY EMAIL - Pickup"

                Case "DELETE"

                    ' Normal Delete remains the existing soft-delete action
                    ' for Control Room and Admin users.
                    noteText = "Deleted"

                Case "DELETE_PERMANENT"

                    If Not CanPermanentDeleteRosterRows Then
                        Throw New UnauthorizedAccessException(
                            "You do not have permission to permanently delete roster rows."
                        )
                    End If

                    DeleteRosterRowPermanently(
                        rosterRID
                    )

                    hfRosterEditing.Value = "0"

                    ScriptManager.RegisterStartupScript(
                        Me,
                        Me.GetType(),
                        "ConfirmPermanentRosterDelete_" &
                        DateTime.Now.Ticks.ToString(),
                        "confirmRosterRowPermanentlyDeleted(" &
                        rosterRID.ToString(
                            CultureInfo.InvariantCulture
                        ) &
                        ");",
                        True
                    )

                    Return

                Case "SWITCHED"
                    noteText = "Switched"

                Case "NO_SHOW"
                    noteText = "NO SHOW"

                Case "CANCEL_ON_CALL"
                    noteText = "CANCEL ON CALL"

                Case Else
                    ShowError("Unknown roster command.")
                    Return
            End Select

            Dim gpsNoteText As String = noteText

            If commandName = "ALONE" OrElse commandName.StartsWith(
                "ALONE_",
                StringComparison.OrdinalIgnoreCase
            ) Then
                gpsNoteText = "Alone"
            End If

            Dim savedDMNote As String =
                UpdateRosterActionNotes(
                    rosterRID,
                    gpsNoteText,
                    noteText
                )

            hfRosterEditing.Value = "0"

            ScriptManager.RegisterStartupScript(
                Me,
                Me.GetType(),
                "ConfirmRosterAction_" & DateTime.Now.Ticks.ToString(),
                "confirmRosterActionSaved(" &
                rosterRID.ToString(CultureInfo.InvariantCulture) & ",'" &
                EscapeJavaScriptValue(gpsNoteText) & "','" &
                EscapeJavaScriptValue(savedDMNote) & "','" &
                EscapeJavaScriptValue(commandName) & "');",
                True
            )

        Catch ex As Exception
            ScriptManager.RegisterStartupScript(
                Me,
                Me.GetType(),
                "RosterActionFailed_" & DateTime.Now.Ticks.ToString(),
                "rosterContextActionInProgress=false;" &
                "restartRosterTimerWhenSafe(500);" &
                "alert('" & EscapeJavaScriptValue("Unable to update roster: " & ex.Message) & "');",
                True
            )
        End Try
    End Sub

    ' Permanently deletes one FullRoster row.
    ' Admin is always allowed; Control Room/Super Control Room require the explicit grant.
    Private Sub DeleteRosterRowPermanently(
        ByVal rosterRID As Integer
    )

        If Not CanPermanentDeleteRosterRows Then
            Throw New UnauthorizedAccessException(
                "You do not have permission to permanently delete roster rows."
            )
        End If

        If rosterRID <= 0 Then
            Throw New ArgumentException(
                "Invalid roster RID."
            )
        End If

        Using con As New SqlConnection(ConnectionString)

            Using cmd As New SqlCommand(
                "DELETE FROM FullRoster WHERE RID=@RID",
                con
            )

                cmd.Parameters.Add(
                    "@RID",
                    SqlDbType.Int
                ).Value = rosterRID

                con.Open()

                If cmd.ExecuteNonQuery() <> 1 Then
                    Throw New ApplicationException(
                        "The selected roster row was not found or was already deleted."
                    )
                End If

            End Using

        End Using

    End Sub


    ' Saves GPSNote and DMnote separately.
    '
    ' Example for an Alone action:
    '   GPSNote = "Alone"
    '   DMnote  = "ALONE BY CALL - Pickup - dd/MM/yyyy HH:mm"
    Private Function UpdateRosterActionNotes(
        ByVal rosterRID As Integer,
        ByVal gpsNoteText As String,
        ByVal dutyManagerActionText As String
    ) As String

        Using con As New SqlConnection(ConnectionString)
            con.Open()
            Return ApplyRosterActionNotes(con, Nothing, rosterRID, gpsNoteText, dutyManagerActionText)
        End Using
    End Function

    ' Shared implementation used by both manual context actions and automatic crew switching.
    ' This guarantees that Switched produces the same GPSNote and timestamped DMnote in both paths.
    Private Function ApplyRosterActionNotes(
        ByVal con As SqlConnection,
        ByVal transaction As SqlTransaction,
        ByVal rosterRID As Integer,
        ByVal gpsNoteText As String,
        ByVal dutyManagerActionText As String
    ) As String

        gpsNoteText = Convert.ToString(gpsNoteText).Trim()
        dutyManagerActionText = Convert.ToString(dutyManagerActionText).Trim()

        Dim dutyManagerNote As String =
            dutyManagerActionText & " - " & DateTime.Now.ToString("dd/MM/yyyy HH:mm")

        Dim sql As String =
            "UPDATE FullRoster SET GPSNote=@GPSNote, DMnote=@DMnote WHERE RID=@RID"

        Using cmd As New SqlCommand(sql, con)
            If transaction IsNot Nothing Then
                cmd.Transaction = transaction
            End If

            cmd.Parameters.Add("@GPSNote", SqlDbType.NVarChar, -1).Value = gpsNoteText
            cmd.Parameters.Add("@DMnote", SqlDbType.NVarChar, -1).Value = dutyManagerNote
            cmd.Parameters.Add("@RID", SqlDbType.Int).Value = rosterRID

            If cmd.ExecuteNonQuery() = 0 Then
                Throw New ApplicationException("Roster record was not found.")
            End If
        End Using

        Return dutyManagerNote
    End Function

    ' Marks one roster row as NO SHOW.
    Private Sub MarkRosterNoShow(ByVal rosterRID As Integer)
        Dim ignored As String = UpdateRosterActionNotes(rosterRID, "NO SHOW", "NO SHOW")
    End Sub

    ' Marks one roster row as Deleted without physically deleting it.
    Private Sub DeleteRosterRecord(ByVal rosterRID As Integer)
        Dim ignored As String = UpdateRosterActionNotes(rosterRID, "Deleted", "Deleted")
    End Sub

    ' Parses a comma-separated Crew ID list and returns unique numeric IDs in the entered order.
    Private Function ParseCrewIDList(ByVal rawText As String) As List(Of Integer)
        Dim result As New List(Of Integer)()
        Dim seen As New HashSet(Of Integer)()

        Dim normalizedText As String = If(rawText, "").Trim()

        If normalizedText = "" Then
            Throw New ApplicationException("Please enter at least one Crew ID.")
        End If

        normalizedText = normalizedText.Replace("?", ",").Replace("?", ",").Replace(";", ",")

        Dim parts() As String = normalizedText.Split(","c)
        Dim invalidValues As New List(Of String)()

        For Each part As String In parts
            Dim cleanValue As String = part.Trim()

            If cleanValue = "" Then
                Continue For
            End If

            Dim crewID As Integer

            If Not Integer.TryParse(cleanValue, crewID) OrElse crewID <= 0 Then
                invalidValues.Add(cleanValue)
                Continue For
            End If

            If Not seen.Contains(crewID) Then
                seen.Add(crewID)
                result.Add(crewID)
            End If
        Next

        If invalidValues.Count > 0 Then
            Throw New ApplicationException(
                "Invalid Crew ID value(s): " &
                String.Join(", ", invalidValues.ToArray())
            )
        End If

        If result.Count = 0 Then
            Throw New ApplicationException("Please enter at least one valid Crew ID.")
        End If

        Return result
    End Function

    ' Gets one crew lookup row from the mobile table.
    Private Function GetCrewFromMobileTable(ByVal crewID As Integer) As DataRow
        Dim dt As New DataTable()

        Using con As New SqlConnection(ConnectionString)
            Using cmd As New SqlCommand("SELECT * FROM mobile WHERE ID=@CrewID", con)
                cmd.Parameters.Add("@CrewID", SqlDbType.Int).Value = crewID

                Using da As New SqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using

        If dt.Rows.Count = 0 Then
            Return Nothing
        End If

        Return dt.Rows(0)
    End Function

    ' Adds a crew lookup record to a temporary selection table.
    Private Sub AddCrewToSelectionTable(ByVal dt As DataTable, ByVal crewID As Integer, ByVal crew As DataRow, ByVal isExtraCrew As Boolean)
        If dt.Rows.Find(crewID) IsNot Nothing Then
            Throw New ApplicationException("This crew member is already in the list.")
        End If

        Dim crewName As String = SafeDatabaseString(crew(1))
        Dim crewArea As Integer = 0
        Dim crewMobile As String = SafeDatabaseString(crew(3))
        Dim crewAddress As String = SafeDatabaseString(crew(4))

        Integer.TryParse(SafeDatabaseString(crew(2)), crewArea)

        dt.Rows.Add(crewID, crewName, crewAddress, crewMobile, crewArea, isExtraCrew, False, False, 0)
    End Sub

    ' Removes one crew member from a temporary selection table.
    Private Sub RemoveCrewFromSelectionTable(ByVal dt As DataTable, ByVal crewIDText As String)
        Dim crewID As Integer

        If Not Integer.TryParse(crewIDText, crewID) Then
            Return
        End If

        Dim row As DataRow = dt.Rows.Find(crewID)

        If row IsNot Nothing Then
            dt.Rows.Remove(row)
        End If
    End Sub

    ' Creates the common temporary crew-selection table.
    Private Function CreateCrewSelectionTable() As DataTable
        Dim dt As New DataTable()

        dt.Columns.Add("CrewID", GetType(Integer))
        dt.Columns.Add("CrewName", GetType(String))
        dt.Columns.Add("CrewAddress", GetType(String))
        dt.Columns.Add("CrewMobile", GetType(String))
        dt.Columns.Add("CrewArea", GetType(Integer))
        dt.Columns.Add("IsExtraCrew", GetType(Boolean))
        dt.Columns.Add("SwitchRequired", GetType(Boolean))
        dt.Columns.Add("SwitchConfirmed", GetType(Boolean))
        dt.Columns.Add("SwitchOldRID", GetType(Integer))
        dt.PrimaryKey = New DataColumn() {dt.Columns("CrewID")}

        Return dt
    End Function

    ' Binds the Insert Crew preview.
    Private Sub BindInsertCrewPreview()
        gvInsertCrewPreview.DataSource = InsertCrewTable
        gvInsertCrewPreview.DataBind()
    End Sub

    ' Binds the Add Flight crew preview.
    Private Sub BindAddFlightCrew()
        gvAddFlightCrew.DataSource = AddFlightCrewTable
        gvAddFlightCrew.DataBind()
    End Sub

    ' Saves Extra Crew checkboxes from the Insert Crew preview.
    Private Sub SavePreviewExtraCrewValues()
        Dim dt As DataTable = InsertCrewTable

        For Each gridRow As GridViewRow In gvInsertCrewPreview.Rows
            If gridRow.RowType <> DataControlRowType.DataRow Then
                Continue For
            End If

            Dim crewID As Integer = Convert.ToInt32(gvInsertCrewPreview.DataKeys(gridRow.RowIndex).Value)
            Dim chk As CheckBox = TryCast(gridRow.FindControl("chkPreviewExtraCrew"), CheckBox)
            Dim dataRow As DataRow = dt.Rows.Find(crewID)

            If dataRow IsNot Nothing AndAlso chk IsNot Nothing Then
                dataRow("IsExtraCrew") = chk.Checked
            End If
        Next

        InsertCrewTable = dt
    End Sub

    ' Displays the Insert Crew popup after a partial postback.
    Private Sub ShowInsertCrewPopupOnClient()
        pnlInsertCrew.Style("display") = "block"
        hfRosterEditing.Value = "1"

        ScriptManager.RegisterStartupScript(
            updInsertCrew,
            updInsertCrew.GetType(),
            "ShowInsertCrewPopup_" & DateTime.Now.Ticks.ToString(),
            "showInsertCrewPopup();",
            True
        )

        updInsertCrew.Update()
    End Sub

    ' Displays an Insert Crew error.
    Private Sub ShowInsertCrewError(ByVal message As String)
        lblInsertMessage.Text = Server.HtmlEncode(message)
        lblInsertMessage.ForeColor = System.Drawing.Color.Red
        ShowInsertCrewPopupOnClient()
    End Sub

    ' Displays the Add Flight popup after a partial postback.
    Private Sub ShowAddFlightPopupOnClient()
        pnlAddFlightOverlay.Style("display") = "block"
        pnlAddFlight.Style("display") = "block"
        hfRosterEditing.Value = "1"

        ScriptManager.RegisterStartupScript(
            updAddFlight,
            updAddFlight.GetType(),
            "ShowAddFlightPopup_" & DateTime.Now.Ticks.ToString(),
            "showAddFlightPopup();",
            True
        )

        updAddFlight.Update()
    End Sub

    ' Displays an Add Flight error.
    Private Sub ShowAddFlightError(ByVal message As String)
        lblAddFlightMessage.Text = Server.HtmlEncode(message)
        lblAddFlightMessage.ForeColor = System.Drawing.Color.Red
        ShowAddFlightPopupOnClient()
    End Sub

    ' Displays the Edit Flight popup after a partial postback.
    Private Sub ShowEditFlightPopupOnClient()
        pnlEditFlightOverlay.Style("display") = "block"
        pnlEditFlight.Style("display") = "block"
        hfRosterEditing.Value = "1"

        ScriptManager.RegisterStartupScript(
            updEditFlight,
            updEditFlight.GetType(),
            "ShowEditFlightPopup_" & DateTime.Now.Ticks.ToString(),
            "showEditFlightPopup();",
            True
        )

        updEditFlight.Update()
    End Sub

    ' Displays an Edit Flight error.
    Private Sub ShowEditFlightError(ByVal message As String)
        lblEditFlightMessage.Text = Server.HtmlEncode(message)
        lblEditFlightMessage.ForeColor = System.Drawing.Color.Red
        ShowEditFlightPopupOnClient()
    End Sub

    ' Calculates briefing time using the original Windows application rule.
    ' Priority 1: if Flight contains "dep HH:mm", BrfTime = departure - 90 minutes.
    ' Priority 2: otherwise pickup 04:30-21:30 = +120 minutes; outside = +90 minutes.
    Private Function CalculateBriefingTime(ByVal pickupTime As TimeSpan, ByVal flightText As String) As TimeSpan
        Dim normalizedFlight As String = If(flightText, "")
        Dim depIndex As Integer = normalizedFlight.IndexOf("dep ", StringComparison.OrdinalIgnoreCase)

        If depIndex >= 0 Then
            Dim departureText As String = normalizedFlight.Substring(depIndex + 4).Trim()

            If departureText.Length >= 5 Then
                departureText = departureText.Substring(0, 5)
            End If

            Dim departureTime As TimeSpan

            If TryParseRosterTime(departureText, departureTime) Then
                Return NormalizeDayTime(departureTime.Subtract(TimeSpan.FromMinutes(90)))
            End If
        End If

        If pickupTime >= New TimeSpan(4, 30, 0) AndAlso
           pickupTime <= New TimeSpan(21, 30, 0) Then
            Return NormalizeDayTime(pickupTime.Add(TimeSpan.FromMinutes(120)))
        End If

        Return NormalizeDayTime(pickupTime.Add(TimeSpan.FromMinutes(90)))
    End Function

    ' Kept as compatibility wrappers for any existing internal calls.
    Private Function CalculateAddFlightBriefingTime(ByVal pickupTime As TimeSpan) As TimeSpan
        Return CalculateBriefingTime(pickupTime, "")
    End Function

    Private Function CalculateEditFlightBriefingTime(ByVal pickupTime As TimeSpan) As TimeSpan
        Return CalculateBriefingTime(pickupTime, "")
    End Function

    ' Normalizes a time value into one 24-hour day.
    Private Function NormalizeDayTime(ByVal value As TimeSpan) As TimeSpan
        While value.TotalMinutes < 0
            value = value.Add(TimeSpan.FromDays(1))
        End While

        While value.TotalHours >= 24
            value = value.Subtract(TimeSpan.FromDays(1))
        End While

        Return value
    End Function

    ' Removes the "dep HH:mm" portion from a flight description.
    Private Function RemoveDeparturePart(ByVal flightText As String) As String
        Dim text As String = If(flightText, "").Trim()
        Dim depIndex As Integer = text.IndexOf(" dep ", StringComparison.OrdinalIgnoreCase)

        If depIndex >= 0 Then
            text = text.Substring(0, depIndex).Trim()
        End If

        text = text.Replace(" (Delay)", "").Trim()
        Return text
    End Function

    ' Returns the value shown in the Edit Flight name field.
    ' The departure time stays in its own textbox, while a trailing
    ' station code remains visible with the flight number.
    ' Example: RJ830 dep 02:30 (BSR) -> RJ830 (BSR)
    Private Function GetEditableFlightName(ByVal flightText As String) As String
        Dim flightName As String = RemoveDeparturePart(flightText)
        Dim suffix As String = ExtractFlightSuffixAfterDeparture(flightText)

        If suffix <> "" Then
            Return (flightName & " " & suffix).Trim()
        End If

        Return flightName
    End Function

    ' Extracts the text that follows "dep HH:mm", excluding the Delay marker.
    ' Example: RJ830 dep 02:30 (BSR) (Delay) -> (BSR)
    Private Function ExtractFlightSuffixAfterDeparture(ByVal flightText As String) As String
        Dim text As String = If(flightText, "").Trim()
        Dim depIndex As Integer = text.IndexOf(" dep ", StringComparison.OrdinalIgnoreCase)

        If depIndex < 0 Then
            Return ""
        End If

        Dim remainder As String = text.Substring(depIndex + 5).Trim()

        If remainder = "" Then
            Return ""
        End If

        Dim firstSpace As Integer = remainder.IndexOf(" "c)

        If firstSpace < 0 Then
            Return ""
        End If

        Dim suffix As String = remainder.Substring(firstSpace + 1).Trim()
        suffix = RemoveDelayMarker(suffix)

        Return suffix
    End Function

    ' Extracts one trailing parenthesized suffix from the editable flight name.
    ' Example: RJ830 (BSR) -> (BSR)
    Private Function ExtractTrailingFlightSuffix(ByVal flightName As String) As String
        Dim text As String = If(flightName, "").Trim()

        If text = "" OrElse Not text.EndsWith(")", StringComparison.Ordinal) Then
            Return ""
        End If

        Dim openIndex As Integer = text.LastIndexOf("("c)

        If openIndex <= 0 Then
            Return ""
        End If

        Dim suffix As String = text.Substring(openIndex).Trim()

        If suffix.Equals("(Delay)", StringComparison.OrdinalIgnoreCase) Then
            Return ""
        End If

        Return suffix
    End Function

    ' Removes a trailing suffix previously extracted from the editable name.
    Private Function RemoveTrailingFlightSuffix(ByVal flightName As String,
                                                ByVal suffix As String) As String
        Dim text As String = If(flightName, "").Trim()
        Dim cleanSuffix As String = If(suffix, "").Trim()

        If cleanSuffix = "" Then
            Return text
        End If

        If text.EndsWith(cleanSuffix, StringComparison.OrdinalIgnoreCase) Then
            Return text.Substring(0, text.Length - cleanSuffix.Length).Trim()
        End If

        Return text
    End Function

    ' Removes the display-only Delay marker without changing other suffixes.
    Private Function RemoveDelayMarker(ByVal value As String) As String
        Dim text As String = If(value, "").Trim()
        Dim delayIndex As Integer = text.IndexOf("(Delay)", StringComparison.OrdinalIgnoreCase)

        While delayIndex >= 0
            text = (text.Substring(0, delayIndex) &
                    text.Substring(delayIndex + 7)).Trim()
            delayIndex = text.IndexOf("(Delay)", StringComparison.OrdinalIgnoreCase)
        End While

        Return text
    End Function

    ' Extracts departure time from a flight description.
    Private Function ExtractDepartureTime(ByVal flightText As String) As String
        Dim text As String = If(flightText, "")
        Dim depIndex As Integer = text.IndexOf(" dep ", StringComparison.OrdinalIgnoreCase)

        If depIndex < 0 Then
            Return ""
        End If

        Dim remainder As String = text.Substring(depIndex + 5).Trim()
        Dim parts() As String = remainder.Split(" "c)

        If parts.Length = 0 Then
            Return ""
        End If

        Dim parsed As TimeSpan

        If TryParseRosterTime(parts(0), parsed) Then
            Return parsed.ToString("hh\:mm")
        End If

        Return ""
    End Function

    ' Normalizes a database time string to HH:mm.
    Private Function NormalizeTimeText(ByVal value As String) As String
        Dim parsed As TimeSpan

        If TryParseRosterTime(value, parsed) Then
            Return parsed.ToString("hh\:mm")
        End If

        Return If(value, "").Trim()
    End Function

    ' Restarts automatic refresh on the client.
    Private Sub ResumeRosterRefreshOnClient()
        hfRosterEditing.Value = "0"

        ScriptManager.RegisterStartupScript(
            Me,
            Me.GetType(),
            "ResumeRosterUpdate_" & DateTime.Now.Ticks.ToString(),
            "resumeRosterUpdate();",
            True
        )
    End Sub

    ' Restores the selected row and editable field after an async update.
    Private Sub RegisterRestoreRowAndField(ByVal rosterRID As Integer, ByVal clientID As String)
        ScriptManager.RegisterStartupScript(
            Me,
            Me.GetType(),
            "RestoreRosterField_" & DateTime.Now.Ticks.ToString(),
            "rosterSelectedRID='" & rosterRID.ToString(CultureInfo.InvariantCulture) & "';" &
            "savedRosterFieldID='" & EscapeJavaScriptValue(clientID) & "';" &
            "restoreRosterSelectedRow();" &
            "restoreRememberedRosterField();",
            True
        )
    End Sub

    ' Updates GPS call time and returns the saved time.
    <WebMethod(EnableSession:=True)>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Shared Function UpdateGPSCallTime(ByVal rosterRID As Integer) As String
        TmsAnnouncementStore.RequireAcknowledged()
        RequireSharedFullRosterPermission()

        If rosterRID <= 0 Then
            Throw New ArgumentException("Invalid roster RID.")
        End If

        Dim setting As ConnectionStringSettings = ConfigurationManager.ConnectionStrings("constr")

        If setting Is Nothing Then
            Throw New ApplicationException("Connection string 'constr' was not found.")
        End If

        Using con As New SqlConnection(setting.ConnectionString)
            Dim sql As String =
                "DECLARE @CurrentTime TIME(0); " &
                "SET @CurrentTime=CAST(GETDATE() AS TIME(0)); " &
                "UPDATE FullRoster SET GPSCallTime=@CurrentTime, " &
                "GPSOfficer=CASE WHEN @GPSOfficer>0 THEN @GPSOfficer ELSE GPSOfficer END " &
                "WHERE RID=@RID; " &
                "IF @@ROWCOUNT=0 RAISERROR('The roster record was not found.',16,1); " &
                "SELECT CONVERT(VARCHAR(5),@CurrentTime,108);"

            Using cmd As New SqlCommand(sql, con)
                cmd.Parameters.Add("@GPSOfficer", SqlDbType.Int).Value = SharedGpsOfficerID()
                cmd.Parameters.Add("@RID", SqlDbType.Int).Value = rosterRID
                con.Open()

                Dim result As Object = cmd.ExecuteScalar()

                If result Is Nothing OrElse result Is DBNull.Value Then
                    Return ""
                End If

                Return Convert.ToString(result).Trim()
            End Using
        End Using
    End Function

    ' Saves one editable roster note without rebinding the GridView.
    <WebMethod(EnableSession:=True)>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Shared Function UpdateRosterTextValue(ByVal rosterRID As Integer,
                                                 ByVal columnName As String,
                                                 ByVal value As String) As String
        TmsAnnouncementStore.RequireAcknowledged()

        RequireSharedFullRosterPermission()

        If rosterRID <= 0 Then
            Throw New ArgumentException("Invalid roster RID.")
        End If

        Dim normalizedColumn As String =
            Convert.ToString(columnName).Trim()

        If normalizedColumn <> "GPSNote" AndAlso
           normalizedColumn <> "DMnote" Then

            Throw New ArgumentException("Unsupported roster column.")

        End If

        Dim savedValue As String =
            Convert.ToString(value).TrimEnd()

        Dim setting As ConnectionStringSettings =
            ConfigurationManager.ConnectionStrings("constr")

        If setting Is Nothing Then
            Throw New ApplicationException(
                "Connection string 'constr' was not found."
            )
        End If

        Dim sql As String =
            "UPDATE FullRoster SET " &
            normalizedColumn &
            "=@Value, " &
            "GPSOfficer=CASE WHEN @GPSOfficer>0 THEN @GPSOfficer ELSE GPSOfficer END " &
            "WHERE RID=@RID"

        Using con As New SqlConnection(setting.ConnectionString)

            Using cmd As New SqlCommand(sql, con)

                cmd.Parameters.Add(
                    "@Value",
                    SqlDbType.NVarChar,
                    -1
                ).Value = savedValue

                cmd.Parameters.Add(
                    "@GPSOfficer",
                    SqlDbType.Int
                ).Value = SharedGpsOfficerID()

                cmd.Parameters.Add(
                    "@RID",
                    SqlDbType.Int
                ).Value = rosterRID

                con.Open()

                If cmd.ExecuteNonQuery() = 0 Then
                    Throw New ApplicationException(
                        "The roster record was not found."
                    )
                End If

            End Using

        End Using

        Return savedValue

    End Function

    ' Saves Arrival Time and recalculates the Late column without rebinding the roster.
    ' Late is stored as Briefing Time minus Arrival Time so a 20-minute late arrival
    ' is shown as -00:20:00, matching the roster format supplied by the user.
    <WebMethod(EnableSession:=True)>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Shared Function UpdateRosterArrivalTime(ByVal rosterRID As Integer,
                                                   ByVal arrivalTimeValue As String) As ArrivalUpdateResult
        TmsAnnouncementStore.RequireAcknowledged()

        RequireSharedFullRosterPermission()

        If rosterRID <= 0 Then
            Throw New ArgumentException("Invalid roster RID.")
        End If

        Dim arrivalText As String =
            Convert.ToString(arrivalTimeValue).Trim()

        Dim arrivalTime As TimeSpan = TimeSpan.Zero

        If arrivalText <> "" AndAlso
           Not TryParseSharedRosterTime(arrivalText, arrivalTime) Then
            Throw New ApplicationException(
                "Please enter Arrival Time in HH:mm format, for example 09:10.")
        End If

        Dim setting As ConnectionStringSettings =
            ConfigurationManager.ConnectionStrings("constr")

        If setting Is Nothing Then
            Throw New ApplicationException(
                "Connection string 'constr' was not found.")
        End If

        Dim briefingText As String = ""
        Dim savedArrival As String = ""
        Dim lateValue As String = "00:00:00"
        Dim isLate As Boolean = False

        If arrivalText <> "" Then
            savedArrival = arrivalTime.ToString("hh\:mm")
        End If

        Using con As New SqlConnection(setting.ConnectionString)
            con.Open()

            Using transaction As SqlTransaction = con.BeginTransaction()
                Try
                    Using readCmd As New SqlCommand(
                        "SELECT TOP 1 ISNULL(BrfTime,N'') FROM FullRoster WHERE RID=@RID",
                        con,
                        transaction)

                        readCmd.Parameters.Add("@RID", SqlDbType.Int).Value = rosterRID

                        Dim result As Object = readCmd.ExecuteScalar()

                        If result Is Nothing OrElse result Is DBNull.Value Then
                            Throw New ApplicationException(
                                "The roster record was not found.")
                        End If

                        briefingText = Convert.ToString(result).Trim()
                    End Using

                    If savedArrival <> "" Then
                        Dim briefingTime As TimeSpan = TimeSpan.Zero

                        If Not TryParseSharedRosterTime(briefingText, briefingTime) Then
                            Throw New ApplicationException(
                                "Briefing Time is not valid for this roster record.")
                        End If

                        Dim adjustedArrival As TimeSpan = arrivalTime

                        If briefingTime.Hours >= 18 AndAlso arrivalTime.Hours <= 6 Then
                            adjustedArrival = arrivalTime.Add(TimeSpan.FromDays(1))
                        End If

                        Dim difference As TimeSpan = briefingTime - adjustedArrival
                        lateValue = FormatSignedRosterDuration(difference)
                        isLate = adjustedArrival > briefingTime
                    End If

                    Using updateCmd As New SqlCommand(
                        "UPDATE FullRoster SET ArrTime=@ArrTime, late=@Late, " &
                        "GPSOfficer=CASE WHEN @GPSOfficer>0 THEN @GPSOfficer ELSE GPSOfficer END " &
                        "WHERE RID=@RID",
                        con,
                        transaction)

                        updateCmd.Parameters.Add("@ArrTime", SqlDbType.NVarChar, 50).Value = savedArrival
                        updateCmd.Parameters.Add("@Late", SqlDbType.NVarChar, 50).Value = lateValue
                        updateCmd.Parameters.Add("@GPSOfficer", SqlDbType.Int).Value = SharedGpsOfficerID()
                        updateCmd.Parameters.Add("@RID", SqlDbType.Int).Value = rosterRID

                        If updateCmd.ExecuteNonQuery() = 0 Then
                            Throw New ApplicationException(
                                "The roster record was not found.")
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
        End Using

        Return New ArrivalUpdateResult With {
            .ArrivalTime = savedArrival,
            .LateValue = lateValue,
            .IsLate = isLate
        }

    End Function

    ' Parses roster time values for Shared WebMethods.
    Private Shared Function TryParseSharedRosterTime(ByVal textValue As String,
                                                     ByRef parsedTime As TimeSpan) As Boolean
        parsedTime = TimeSpan.Zero

        Dim value As String = Convert.ToString(textValue).Trim()

        If value = "" Then
            Return False
        End If

        If TimeSpan.TryParse(value, parsedTime) Then
            Return True
        End If

        Dim parsedDate As DateTime

        If DateTime.TryParse(value, parsedDate) Then
            parsedTime = parsedDate.TimeOfDay
            Return True
        End If

        Return False
    End Function

    ' Formats a signed duration as [-]HH:mm:ss.
    Private Shared Function FormatSignedRosterDuration(ByVal value As TimeSpan) As String
        Dim negative As Boolean = value.Ticks < 0
        Dim absoluteValue As TimeSpan = If(negative, value.Negate(), value)
        Dim totalHours As Integer = CInt(Math.Floor(absoluteValue.TotalHours))

        Dim formatted As String =
            totalHours.ToString("00", CultureInfo.InvariantCulture) & ":" &
            absoluteValue.Minutes.ToString("00", CultureInfo.InvariantCulture) & ":" &
            absoluteValue.Seconds.ToString("00", CultureInfo.InvariantCulture)

        If negative Then
            formatted = "-" & formatted
        End If

        Return formatted
    End Function


    <WebMethod(EnableSession:=True)>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Shared Function UpdateRosterCrewID(ByVal rosterRID As Integer,
                                              ByVal crewIDValue As String) As CrewUpdateResult
        TmsAnnouncementStore.RequireAcknowledged()

        RequireSharedFullRosterPermission()

        If rosterRID <= 0 Then
            Throw New ArgumentException("Invalid roster RID.")
        End If

        Dim crewID As Integer

        If Not Integer.TryParse(
            Convert.ToString(crewIDValue).Trim(),
            crewID
        ) Then
            Throw New ApplicationException(
                "Please enter a valid Crew ID."
            )
        End If

        Dim setting As ConnectionStringSettings =
            ConfigurationManager.ConnectionStrings("constr")

        If setting Is Nothing Then
            Throw New ApplicationException(
                "Connection string 'constr' was not found."
            )
        End If

        Dim crewName As String = ""
        Dim crewMobile As String = ""
        Dim crewAddress As String = ""
        Dim crewArea As Integer = 0
        Dim existingEnglishName As String = ""

        Using con As New SqlConnection(setting.ConnectionString)

            con.Open()

            Using lookup As New SqlCommand(
                "SELECT TOP 1 * FROM mobile WHERE ID=@ID",
                con
            )

                lookup.Parameters.Add(
                    "@ID",
                    SqlDbType.Int
                ).Value = crewID

                Using reader As SqlDataReader =
                    lookup.ExecuteReader()

                    If Not reader.Read() Then
                        Throw New ApplicationException(
                            "Crew ID was not found in the mobile table."
                        )
                    End If

                    crewName =
                        If(reader.IsDBNull(1), "", Convert.ToString(reader(1))).Trim()

                    Integer.TryParse(
                        If(reader.IsDBNull(2), "", Convert.ToString(reader(2))).Trim(),
                        crewArea
                    )

                    crewMobile =
                        If(reader.IsDBNull(3), "", Convert.ToString(reader(3))).Trim()

                    crewAddress =
                        If(reader.IsDBNull(4), "", Convert.ToString(reader(4))).Trim()

                End Using

            End Using

            ' Keep the current English Name when the Crew ID is amended.
            ' Crew ID amendment is committed from the GridView only when Enter is pressed.
            Using currentCmd As New SqlCommand(
                "SELECT TOP 1 LTRIM(RTRIM(ISNULL(CEnName,N''))) " &
                "FROM FullRoster WHERE RID=@RID",
                con
            )

                currentCmd.Parameters.Add("@RID", SqlDbType.Int).Value = rosterRID

                Dim currentValue As Object = currentCmd.ExecuteScalar()

                If currentValue Is Nothing Then
                    Throw New ApplicationException(
                        "The selected roster record was not found."
                    )
                End If

                existingEnglishName = Convert.ToString(currentValue).Trim()
            End Using

            Using updateCmd As New SqlCommand(
                "UPDATE FullRoster SET " &
                "CID=@CID, CMobile=@CMobile, " &
                "CArName=@CArName, CAdd=@CAdd, Area=@Area, " &
                "GPSOfficer=CASE WHEN @GPSOfficer>0 THEN @GPSOfficer ELSE GPSOfficer END " &
                "WHERE RID=@RID",
                con
            )

                updateCmd.Parameters.Add("@CID", SqlDbType.Int).Value = crewID
                updateCmd.Parameters.Add("@CMobile", SqlDbType.NVarChar, 100).Value = crewMobile
                updateCmd.Parameters.Add("@CArName", SqlDbType.NVarChar, 100).Value = crewName
                updateCmd.Parameters.Add("@CAdd", SqlDbType.NVarChar, 200).Value = crewAddress
                updateCmd.Parameters.Add("@Area", SqlDbType.Int).Value = crewArea
                updateCmd.Parameters.Add("@GPSOfficer", SqlDbType.Int).Value = SharedGpsOfficerID()
                updateCmd.Parameters.Add("@RID", SqlDbType.Int).Value = rosterRID

                If updateCmd.ExecuteNonQuery() = 0 Then
                    Throw New ApplicationException(
                        "The selected roster record was not found."
                    )
                End If

            End Using

        End Using

        Return New CrewUpdateResult With {
            .CID = crewID.ToString(CultureInfo.InvariantCulture),
            .CEnNameHtml = HttpUtility.HtmlEncode(existingEnglishName),
            .CMobileHtml = HttpUtility.HtmlEncode(crewMobile),
            .CArNameHtml = HttpUtility.HtmlEncode(crewName),
            .CAddHtml = HttpUtility.HtmlEncode(crewAddress),
            .CrewDisplayName = crewName,
            .Area = crewArea
        }

    End Function


    <WebMethod(EnableSession:=True)>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Shared Function UpdateRosterBusValue(ByVal rosterRID As Integer,
                                                ByVal busValue As String) As BusUpdateResult
        TmsAnnouncementStore.RequireAcknowledged()

        RequireSharedBusPermission()

        If rosterRID <= 0 Then
            Throw New ArgumentException("Invalid roster RID.")
        End If

        Dim enteredBus As String =
            Convert.ToString(busValue).Trim()

        Dim setting As ConnectionStringSettings =
            ConfigurationManager.ConnectionStrings("constr")

        If setting Is Nothing Then
            Throw New ApplicationException(
                "Connection string 'constr' was not found."
            )
        End If

        Dim fullBusNumber As String = ""
        Dim assignedDriver As String = ""

        Using con As New SqlConnection(setting.ConnectionString)

            con.Open()

            If enteredBus = "" Then

                Using clearCmd As New SqlCommand(
                    "UPDATE FullRoster SET Bus=N'', Driver=N'' WHERE RID=@RID",
                    con
                )

                    clearCmd.Parameters.Add("@RID", SqlDbType.Int).Value = rosterRID

                    If clearCmd.ExecuteNonQuery() = 0 Then
                        Throw New ApplicationException(
                            "The selected roster record was not found."
                        )
                    End If

                End Using

            Else

                Dim lookupSql As String

                If enteredBus.Contains("-") Then

                    lookupSql =
                        "SELECT TOP 1 Bus, drname FROM bus " &
                        "WHERE LTRIM(RTRIM(Bus))=@BusValue"

                Else

                    ' Bus short-number lookup must preserve leading zeros.
                    ' Example: entering 012 must match Buss values 012 or 12.
                    ' Padding both values to 3 digits avoids converting the
                    ' user's input to Integer and losing the leading zero.
                    lookupSql =
                        "SELECT TOP 1 Bus, drname FROM bus " &
                        "WHERE RIGHT(" &
                        "N'000' + LTRIM(RTRIM(CONVERT(NVARCHAR(50), Buss))), 3" &
                        ") = RIGHT(N'000' + @BusValue, 3)"

                End If

                Using lookup As New SqlCommand(
                    lookupSql,
                    con
                )

                    lookup.Parameters.Add(
                        "@BusValue",
                        SqlDbType.NVarChar,
                        50
                    ).Value = enteredBus

                    Using reader As SqlDataReader =
                        lookup.ExecuteReader()

                        If Not reader.Read() Then
                            Throw New ApplicationException(
                                "Bus '" & enteredBus & "' was not found."
                            )
                        End If

                        fullBusNumber =
                            If(reader.IsDBNull(0), "", Convert.ToString(reader(0))).Trim()

                        assignedDriver =
                            If(reader.IsDBNull(1), "", Convert.ToString(reader(1))).Trim()

                    End Using

                End Using

                Using updateCmd As New SqlCommand(
                    "UPDATE FullRoster SET Bus=@Bus, Driver=@Driver, " &
                    "TransOfficer=CASE WHEN @TransOfficer>0 THEN @TransOfficer ELSE TransOfficer END " &
                    "WHERE RID=@RID",
                    con
                )

                    updateCmd.Parameters.Add(
                        "@Bus",
                        SqlDbType.NVarChar,
                        100
                    ).Value = fullBusNumber

                    updateCmd.Parameters.Add(
                        "@Driver",
                        SqlDbType.NVarChar,
                        100
                    ).Value = assignedDriver

                    updateCmd.Parameters.Add(
                        "@TransOfficer",
                        SqlDbType.Int
                    ).Value = SharedOfficeOfficerID()

                    updateCmd.Parameters.Add(
                        "@RID",
                        SqlDbType.Int
                    ).Value = rosterRID

                    If updateCmd.ExecuteNonQuery() = 0 Then
                        Throw New ApplicationException(
                            "The selected roster record was not found."
                        )
                    End If

                End Using

            End If

        End Using

        Return New BusUpdateResult With {
            .Bus = fullBusNumber,
            .DriverHtml = HttpUtility.HtmlEncode(assignedDriver)
        }

    End Function


    ' Gets the roster RID from an editable TextBox.
    Private Function GetRosterRIDFromTextBox(ByVal textBox As TextBox) As Integer
        Dim row As GridViewRow = TryCast(textBox.NamingContainer, GridViewRow)

        Dim rosterGrid As GridView = FindRosterGridFromRow(row)
        If rosterGrid Is Nothing OrElse row Is Nothing OrElse row.RowIndex < 0 OrElse
           row.RowIndex >= rosterGrid.DataKeys.Count Then
            Throw New ApplicationException("Roster RID was not found.")
        End If
        Return Convert.ToInt32(rosterGrid.DataKeys(row.RowIndex).Value)
    End Function

    ' Resets flight grouping variables.
    Private Sub ResetGroupingVariables()
        PreviousFlightGroupKey = ""
        PreviousFlightRowColorKey = ""
        FlightColorCounter = 0
    End Sub

    ' Safely converts a database value to a trimmed string.
    Private Function SafeDatabaseString(ByVal value As Object) As String
        If value Is Nothing OrElse value Is DBNull.Value Then
            Return ""
        End If

        Return Convert.ToString(value).Trim()
    End Function

    ' Safely converts any value to a trimmed string.
    Private Function SafeString(ByVal value As Object) As String
        Return SafeDatabaseString(value)
    End Function

    ' Formats a database time as HH:mm.
    Private Function FormatDatabaseTime(ByVal value As Object) As String
        If value Is Nothing OrElse value Is DBNull.Value Then
            Return ""
        End If

        If TypeOf value Is TimeSpan Then
            Return DirectCast(value, TimeSpan).ToString("hh\:mm")
        End If

        If TypeOf value Is DateTime Then
            Return DirectCast(value, DateTime).ToString("HH:mm")
        End If

        Dim parsed As TimeSpan

        If TryParseRosterTime(Convert.ToString(value), parsed) Then
            Return parsed.ToString("hh\:mm")
        End If

        Return Convert.ToString(value).Trim()
    End Function

    ' Converts a roster time string into a TimeSpan.
    Private Function TryParseRosterTime(ByVal textValue As String, ByRef parsedTime As TimeSpan) As Boolean
        parsedTime = TimeSpan.Zero

        If String.IsNullOrEmpty(textValue) Then
            Return False
        End If

        Dim cleanValue As String = textValue.Trim()
        Dim formats() As String = {"hh\:mm", "h\:mm", "hh\:mm\:ss", "h\:mm\:ss"}

        If TimeSpan.TryParseExact(cleanValue, formats, CultureInfo.InvariantCulture, parsedTime) Then
            Return True
        End If

        If TimeSpan.TryParse(cleanValue, CultureInfo.InvariantCulture, parsedTime) Then
            Return True
        End If

        Dim parsedDate As DateTime

        If DateTime.TryParse(cleanValue, parsedDate) Then
            parsedTime = parsedDate.TimeOfDay
            Return True
        End If

        Return False
    End Function

    ' Escapes a string for JavaScript.
    Private Function EscapeJavaScriptValue(ByVal value As String) As String
        If value Is Nothing Then
            Return ""
        End If

        Return value.Replace("\", "\\").Replace("'", "\'").Replace("""", "\""").Replace(vbCr, "\r").Replace(vbLf, "\n")
    End Function

    ' Adds a CSS class without removing existing classes.
    Private Sub AddCssClass(ByVal row As GridViewRow, ByVal cssClass As String)
        If row Is Nothing OrElse String.IsNullOrEmpty(cssClass) Then
            Return
        End If

        If String.IsNullOrEmpty(row.CssClass) Then
            row.CssClass = cssClass
        Else
            row.CssClass &= " " & cssClass
        End If
    End Sub

    ' Applies one authoritative color to the complete roster row.
    '
    ' IMPORTANT:
    ' This version is based on the last working TMS page where:
    '   - Tabs open correctly.
    '   - Roster search works on Enter.
    '   - Bus double-click locator works.
    '
    ' GPSCallTime has the highest priority as requested:
    ' whenever it contains a value, the complete row is light blue.
    ' Applies the roster background from one server-side function only.
    ' Old status classes are removed before every decision.
    Private Sub ApplyRosterStatusColor(ByVal row As GridViewRow,
                                       ByVal dataItem As DataRowView)

        If row Is Nothing OrElse dataItem Is Nothing Then
            Return
        End If

        RemoveRosterStatusClasses(row)

        Dim normalizedNote As String =
            GetDataValue(dataItem, "GPSNote").
                Replace(ChrW(160), " "c).
                Replace(vbTab, " ").
                Trim().
                ToUpperInvariant()

        normalizedNote =
            System.Text.RegularExpressions.Regex.Replace(
                normalizedNote,
                "\s+",
                " "
            )

        Dim areaValue As Integer = 0

        Integer.TryParse(
            GetDataValue(dataItem, "Area").Trim(),
            areaValue
        )

        Dim hasGpsCall As Boolean =
            HasRosterCallValue(
                dataItem,
                "GPSCallTime"
            )

        Dim rowColor As String = "#FFFFFF"

        ' GPS Note has priority over GPSCallTime.
        ' Any GPSNote containing "Alone" uses the Alone color.
        If normalizedNote.Contains("ALONE") Then

            rowColor = "#D2B48C"

        ElseIf normalizedNote = "DELETED" Then

            rowColor = "#FF8C00"

        ElseIf normalizedNote = "NO SHOW" Then

            rowColor = "#90EE90"

        ElseIf normalizedNote = "CANCEL ON CALL" Then

            rowColor = "#FFF2CC"

        ElseIf normalizedNote = "SWITCHED" Then

            rowColor = "#EE82EE"

        ElseIf normalizedNote = "NEW INSERTED" Then

            If areaValue = 3 Then
                rowColor = "#D2B48C"
            Else
                rowColor = "#FFC0CB"
            End If

        ElseIf IsArrivalAfterBriefing(
                    GetDataValue(dataItem, "ArrTime"),
                    GetDataValue(dataItem, "BrfTime")) Then

            ' A late arrival overrides the normal called color, matching the roster example.
            rowColor = "#FF6347"

        ElseIf hasGpsCall Then

            ' Call color is used only if GPSNote has no operational status or late arrival.
            rowColor = "#ADD8E6"

        Else

            rowColor = "#FFFFFF"

        End If

        ApplyRosterRowColor(
            row,
            rowColor
        )

    End Sub


    ' Returns True only when GPSCallTime contains a real non-zero call time.
    ' SQL TIME values such as 00:00:00 are treated as no call.
    Private Function HasRosterCallValue(ByVal dataItem As DataRowView,
                                        ByVal columnName As String) As Boolean

        If dataItem Is Nothing OrElse
           dataItem.DataView Is Nothing OrElse
           dataItem.DataView.Table Is Nothing OrElse
           Not dataItem.DataView.Table.Columns.Contains(columnName) Then

            Return False
        End If

        Dim rawValue As Object =
            dataItem(columnName)

        If rawValue Is Nothing OrElse
           rawValue Is DBNull.Value Then

            Return False
        End If

        If TypeOf rawValue Is TimeSpan Then

            Dim callTime As TimeSpan =
                DirectCast(rawValue, TimeSpan)

            Return callTime <> TimeSpan.Zero

        End If

        If TypeOf rawValue Is DateTime Then

            Dim callDateTime As DateTime =
                DirectCast(rawValue, DateTime)

            Return callDateTime.TimeOfDay <> TimeSpan.Zero

        End If

        Dim textValue As String =
            Convert.ToString(rawValue).Trim()

        If textValue = "" Then
            Return False
        End If

        Dim normalizedValue As String =
            textValue.ToUpperInvariant()

        Select Case normalizedValue
            Case "NULL",
                 "N/A",
                 "--",
                 "-",
                 "0",
                 "00:00",
                 "00:00:00",
                 "12:00 AM",
                 "12:00:00 AM"

                Return False
        End Select

        Dim parsedTime As TimeSpan

        If TimeSpan.TryParse(textValue, parsedTime) Then
            Return parsedTime <> TimeSpan.Zero
        End If

        Dim parsedDate As DateTime

        If DateTime.TryParse(textValue, parsedDate) Then
            Return parsedDate.TimeOfDay <> TimeSpan.Zero
        End If

        Return True

    End Function


    ' Removes all previous status classes.
    ' Grouping and selection classes are preserved.
    Private Sub RemoveRosterStatusClasses(ByVal row As GridViewRow)

        If row Is Nothing Then
            Return
        End If

        Dim classNames() As String = {
            "status-called",
            "status-deleted",
            "status-no-show",
            "status-cancel",
            "status-alone",
            "status-inserted",
            "status-switched",
            "status-late"
        }

        Dim css As String =
            Convert.ToString(row.CssClass)

        For Each className As String In classNames

            css =
                System.Text.RegularExpressions.Regex.Replace(
                    css,
                    "(^|\s)" &
                    System.Text.RegularExpressions.Regex.Escape(className) &
                    "(?=\s|$)",
                    " ",
                    System.Text.RegularExpressions.RegexOptions.IgnoreCase
                )

        Next

        row.CssClass =
            System.Text.RegularExpressions.Regex.Replace(
                css,
                "\s+",
                " "
            ).Trim()

    End Sub


    ' Applies an authoritative inline background to the row and every cell.
    ' The !important value prevents hover and duplicated legacy CSS rules
    ' from changing the color when the mouse enters or leaves the row.
    Private Sub ApplyRosterRowColor(ByVal row As GridViewRow,
                                    ByVal htmlColor As String)

        If row Is Nothing Then
            Return
        End If

        Dim safeColor As String =
            Convert.ToString(htmlColor).Trim()

        If safeColor = "" Then
            safeColor = "#FFFFFF"
        End If

        Dim styleText As String =
            "background:" & safeColor & " !important;" &
            "background-color:" & safeColor & " !important;"

        row.Attributes("style") = styleText

        For Each cell As TableCell In row.Cells
            cell.Attributes("style") = styleText
        Next

    End Sub


    ' Safely gets a named DataRowView value.
    Private Function GetDataValue(ByVal dataItem As DataRowView, ByVal columnName As String) As String
        If dataItem Is Nothing OrElse
           dataItem.DataView Is Nothing OrElse
           dataItem.DataView.Table Is Nothing OrElse
           Not dataItem.DataView.Table.Columns.Contains(columnName) Then

            Return ""
        End If

        Return SafeDatabaseString(dataItem(columnName))
    End Function

    ' Checks whether the entered Arrival Time is after Briefing Time.
    ' Flights crossing midnight are handled by treating an early-morning arrival
    ' after an evening briefing as the following day.
    Private Function IsArrivalAfterBriefing(ByVal arrivalTimeText As String,
                                            ByVal briefingTimeText As String) As Boolean
        Dim arrivalTime As TimeSpan
        Dim briefingTime As TimeSpan

        If Not TryParseRosterTime(arrivalTimeText, arrivalTime) OrElse
           Not TryParseRosterTime(briefingTimeText, briefingTime) Then
            Return False
        End If

        If briefingTime.Hours >= 18 AndAlso arrivalTime.Hours <= 6 Then
            arrivalTime = arrivalTime.Add(TimeSpan.FromDays(1))
        End If

        Return arrivalTime > briefingTime
    End Function

    ' Retained for compatibility with existing code paths.
    Private Function IsLateAfterBriefing(ByVal lateTimeText As String,
                                         ByVal briefingTimeText As String) As Boolean
        Return IsArrivalAfterBriefing(lateTimeText, briefingTimeText)
    End Function

    ' Displays a page error.
    Private Sub ShowError(ByVal message As String)
        lblMessage.Text = Server.HtmlEncode(message)
        lblMessage.CssClass = "error-message"
        lblMessage.Visible = True
    End Sub

    ' Displays a page success message.
    Private Sub ShowSuccess(ByVal message As String)
        lblMessage.Text = Server.HtmlEncode(message)
        lblMessage.CssClass = "success-message"
        lblMessage.Visible = True
    End Sub

    ' Clears the page message.
    Private Sub HideMessage()
        lblMessage.Text = ""
        lblMessage.Visible = False
    End Sub


    ' =========================================================
    ' SAFE ROSTER UPLOAD
    '
    ' Upload -> RosterUpload_Staging only.
    ' Nothing is written to FullRoster until the user explicitly
    ' chooses Replace Live Roster.
    ' =========================================================
    Protected Sub btnUploadRoster_Click(ByVal sender As Object,
                                        ByVal e As EventArgs) Handles btnUploadRoster.Click

        If Not CanFullyModifyRoster() Then
            ShowError("This action is not permitted for the current user.")
            Return
        End If


        If Not fuRosterExcel.HasFile Then
            ShowError("Please select an Excel roster file first.")
            Return
        End If

        Dim extension As String =
            Path.GetExtension(fuRosterExcel.FileName).ToLowerInvariant()

        If extension <> ".xlsx" Then
            ShowError("Only .xlsx roster files are supported.")
            Return
        End If

        Try
            Dim workbookBytes As Byte()
            Using buffer As New MemoryStream()
                Dim input As Stream = fuRosterExcel.PostedFile.InputStream
                If input.CanSeek Then input.Position = 0
                input.CopyTo(buffer)
                workbookBytes = buffer.ToArray()
            End Using
            If workbookBytes.Length = 0 OrElse workbookBytes.Length <> fuRosterExcel.PostedFile.ContentLength Then
                Throw New ApplicationException("The uploaded roster file could not be read completely.")
            End If

            Dim summary As StagedRosterSummary
            Using workbookStream As New MemoryStream(workbookBytes, False)
                summary = StageRosterWorkbook(
                    workbookStream,
                    fuRosterExcel.FileName
                )
            End Using

            CurrentRosterUploadBatchID =
                summary.BatchID.ToString()

            BindRosterStagingPreview(summary.BatchID)

            pnlRosterStaging.Visible = True
            btnReviewStaging.Visible = True

            ' The toolbar date TextBox uses dd/MM/yyyy because its existing
            ' jQuery datepicker and LoadRoster parsing depend on that format.
            ' User-facing staging dates are displayed as dd/MM/yyyy.
            txtRosterDate.Text =
                    summary.RosterDate.ToString("dd/MM/yyyy")

            ShowSuccess(
                "Roster staged safely for " &
                FormatRosterDisplayDate(summary.RosterDate) &
                ". FullRoster has NOT been changed."
            )

        Catch ex As Exception
            ShowError(
                "Unable to stage roster: " &
                ex.Message
            )

        Finally
            ResumeRosterRefreshOnClient()
        End Try

    End Sub


    ' Reads and validates the workbook, then inserts a new test batch into
    ' RosterUpload_Staging. It never writes to FullRoster.
    Private Function StageRosterWorkbook(ByVal workbookStream As Stream,
                                         ByVal originalFileName As String) As StagedRosterSummary

        EnsureRosterStagingTablesExist()

        Dim excelTable As DataTable =
            ReadRosterExcelSheet(workbookStream)

        If excelTable.Rows.Count = 0 Then
            Throw New ApplicationException(
                "The roster worksheet is empty."
            )
        End If

        RequireExcelColumn(excelTable, "DATE")
        RequireExcelColumn(excelTable, "Time")
        RequireExcelColumn(excelTable, "Flight")
        RequireExcelColumn(excelTable, "ID")
        RequireExcelColumn(excelTable, "NAME")

        Dim preparedRows As New List(Of ImportedRosterRow)()

        Dim lastDate As DateTime =
            DateTime.MinValue

        Dim lastPickupText As String = ""
        Dim lastFlight As String = ""

        For Each excelRow As DataRow In excelTable.Rows

            Dim idText As String =
                SafeDatabaseString(excelRow("ID"))

            Dim nameText As String =
                SafeDatabaseString(excelRow("NAME"))

            If idText = "" AndAlso nameText = "" Then
                Continue For
            End If

            Dim currentDate As DateTime

            Dim dateText As String =
                SafeDatabaseString(excelRow("DATE"))

            If dateText <> "" Then

                If Not TryConvertExcelDate(
                    excelRow("DATE"),
                    currentDate
                ) Then

                    Throw New ApplicationException(
                        "Invalid roster date: " &
                        dateText
                    )
                End If

                lastDate =
                    currentDate.Date

            ElseIf lastDate = DateTime.MinValue Then

                Throw New ApplicationException(
                    "The first roster row does not contain a valid DATE."
                )

            End If

            Dim pickupText As String =
                FormatExcelTime(excelRow("Time"))

            If pickupText <> "" Then
                lastPickupText = pickupText
            Else
                pickupText = lastPickupText
            End If

            Dim flightText As String =
                SafeDatabaseString(excelRow("Flight"))

            If flightText <> "" Then
                lastFlight = flightText
            Else
                flightText = lastFlight
            End If

            Dim crewID As Integer

            If Not Integer.TryParse(
                idText,
                crewID
            ) Then

                Throw New ApplicationException(
                    "Invalid Crew ID: " &
                    idText
                )
            End If

            If pickupText = "" Then
                Throw New ApplicationException(
                    "Pickup time is missing for Crew ID " &
                    crewID.ToString() &
                    "."
                )
            End If

            If flightText = "" Then
                Throw New ApplicationException(
                    "Flight is missing for Crew ID " &
                    crewID.ToString() &
                    "."
                )
            End If

            Dim item As New ImportedRosterRow()

            item.FlightDate = lastDate
            item.PickupTime = pickupText
            item.Flight = flightText
            item.CrewID = crewID
            item.EnglishName = nameText
            item.ValidationStatus = "Valid"
            item.ValidationMessage = ""

            preparedRows.Add(item)

        Next

        If preparedRows.Count = 0 Then
            Throw New ApplicationException(
                "No valid roster rows were found in the workbook."
            )
        End If

        Dim rosterDate As DateTime =
            preparedRows(0).FlightDate.Date

        For Each item As ImportedRosterRow In preparedRows

            If item.FlightDate.Date <> rosterDate Then
                Throw New ApplicationException(
                    "One upload must contain only one roster date."
                )
            End If

        Next

        Dim batchID As Guid =
            Guid.NewGuid()

        Dim uploadedBy As Integer =
            GetCurrentUserID()

        Dim validCount As Integer = 0
        Dim warningCount As Integer = 0
        Dim errorCount As Integer = 0
        Dim existingLiveCount As Integer = 0

        Using con As New SqlConnection(ConnectionString)

            con.Open()

            Using transaction As SqlTransaction =
                con.BeginTransaction()

                Try
                    Dim previousGroupKey As String = ""
                    Dim rowNumber As Integer = 0

                    For Each item As ImportedRosterRow In preparedRows

                        LoadCrewDirectoryDetails(
                            con,
                            transaction,
                            item
                        )

                        If item.Area = 3 Then
                            item.GPSNote = "Alone"
                        Else
                            item.GPSNote = ""
                        End If

                        item.BriefingTime =
                            CalculateImportedBriefingTime(
                                item.PickupTime,
                                item.Flight
                            )

                        If item.BriefingTime = "" Then
                            item.ValidationStatus = "Warning"
                            item.ValidationMessage =
                                AppendValidationMessage(
                                    item.ValidationMessage,
                                    "Briefing time could not be calculated."
                                )
                        End If

                        If item.Mobile = "No Data" OrElse
                           item.ArabicName = "No Data" Then

                            item.ValidationStatus = "Warning"

                            item.ValidationMessage =
                                AppendValidationMessage(
                                    item.ValidationMessage,
                                    "Crew ID was not found in the mobile table."
                                )

                        End If

                        Dim currentGroupKey As String =
                            item.FlightDate.ToString("yyyyMMdd") &
                            "|" &
                            item.PickupTime &
                            "|" &
                            item.Flight

                        Dim cfValue As Integer =
                            If(
                                currentGroupKey <> previousGroupKey,
                                1,
                                0
                            )

                        InsertStagedRosterRow(
                            con,
                            transaction,
                            batchID,
                            originalFileName,
                            uploadedBy,
                            item,
                            cfValue,
                            rowNumber
                        )

                        Select Case item.ValidationStatus.ToUpperInvariant()
                            Case "ERROR"
                                errorCount += 1

                            Case "WARNING"
                                warningCount += 1

                            Case Else
                                validCount += 1
                        End Select

                        previousGroupKey =
                            currentGroupKey

                        rowNumber += 1

                    Next

                    existingLiveCount =
                        CountLiveRosterRows(
                            con,
                            transaction,
                            rosterDate
                        )

                    transaction.Commit()

                Catch
                    Try
                        transaction.Rollback()
                    Catch
                    End Try

                    Throw
                End Try

            End Using

        End Using

        Dim result As New StagedRosterSummary()

        result.BatchID = batchID
        result.RosterDate = rosterDate
        result.TotalRows = preparedRows.Count
        result.ValidRows = validCount
        result.WarningRows = warningCount
        result.ErrorRows = errorCount
        result.ExistingLiveRows = existingLiveCount
        result.SourceFileName = originalFileName

        Return result

    End Function


    ' Saves one prepared roster row into the staging table only.
    Private Sub InsertStagedRosterRow(
        ByVal con As SqlConnection,
        ByVal transaction As SqlTransaction,
        ByVal batchID As Guid,
        ByVal sourceFileName As String,
        ByVal uploadedBy As Integer,
        ByVal item As ImportedRosterRow,
        ByVal cfValue As Integer,
        ByVal rowNumber As Integer
    )

        Dim sql As String =
            "INSERT INTO RosterUpload_Staging " &
            "(UploadBatchID, RosterDate, SourceFileName, " &
            "FDate, PickupTime, Flight, CID, CEnName, CMobile, CArName, CAdd, " &
            "GPSCallTime, Bus, Driver, GPSNote, Area, BrfTime, ArrTime, DMnote, " &
            "late, CF, RNum, isinsert, GPSOfficer, DM, TransOfficer, DAtee, " &
            "UploadedBy, UploadedDate, ValidationStatus, ValidationMessage, " &
            "IsPublished, PublishedDate) " &
            "VALUES " &
            "(@UploadBatchID, @RosterDate, @SourceFileName, " &
            "@FDate, @PickupTime, @Flight, @CID, @CEnName, @CMobile, @CArName, @CAdd, " &
            "@GPSCallTime, @Bus, @Driver, @GPSNote, @Area, @BrfTime, @ArrTime, @DMnote, " &
            "@late, @CF, @RNum, @isinsert, @GPSOfficer, @DM, @TransOfficer, @DAtee, " &
            "@UploadedBy, GETDATE(), @ValidationStatus, @ValidationMessage, 0, NULL)"

        Using cmd As New SqlCommand(
            sql,
            con,
            transaction
        )

            cmd.Parameters.Add(
                "@UploadBatchID",
                SqlDbType.UniqueIdentifier
            ).Value = batchID

            cmd.Parameters.Add(
                "@RosterDate",
                SqlDbType.Date
            ).Value = item.FlightDate.Date

            cmd.Parameters.Add(
                "@SourceFileName",
                SqlDbType.NVarChar,
                260
            ).Value = sourceFileName

            cmd.Parameters.Add(
                "@FDate",
                SqlDbType.NVarChar,
                50
            ).Value = item.FlightDate.ToString("dd/MM/yyyy")

            cmd.Parameters.Add(
                "@PickupTime",
                SqlDbType.NVarChar,
                50
            ).Value = item.PickupTime

            cmd.Parameters.Add(
                "@Flight",
                SqlDbType.NVarChar,
                -1
            ).Value = item.Flight

            cmd.Parameters.Add(
                "@CID",
                SqlDbType.Int
            ).Value = item.CrewID

            cmd.Parameters.Add(
                "@CEnName",
                SqlDbType.NVarChar,
                50
            ).Value = FitText(item.EnglishName, 50)

            cmd.Parameters.Add(
                "@CMobile",
                SqlDbType.NVarChar,
                50
            ).Value = FitText(item.Mobile, 50)

            cmd.Parameters.Add(
                "@CArName",
                SqlDbType.NVarChar,
                50
            ).Value = FitText(item.ArabicName, 50)

            cmd.Parameters.Add(
                "@CAdd",
                SqlDbType.NVarChar,
                50
            ).Value = FitText(item.Address, 50)

            cmd.Parameters.Add(
                "@GPSCallTime",
                SqlDbType.NVarChar,
                -1
            ).Value = ""

            cmd.Parameters.Add(
                "@Bus",
                SqlDbType.NVarChar,
                50
            ).Value = ""

            cmd.Parameters.Add(
                "@Driver",
                SqlDbType.NVarChar,
                50
            ).Value = ""

            cmd.Parameters.Add(
                "@GPSNote",
                SqlDbType.NVarChar,
                -1
            ).Value = item.GPSNote

            cmd.Parameters.Add(
                "@Area",
                SqlDbType.Int
            ).Value = item.Area

            cmd.Parameters.Add(
                "@BrfTime",
                SqlDbType.NVarChar,
                50
            ).Value = item.BriefingTime

            cmd.Parameters.Add(
                "@ArrTime",
                SqlDbType.NVarChar,
                50
            ).Value = ""

            cmd.Parameters.Add(
                "@DMnote",
                SqlDbType.NVarChar,
                -1
            ).Value = ""

            cmd.Parameters.Add(
                "@late",
                SqlDbType.NVarChar,
                50
            ).Value = "00:00:00"

            cmd.Parameters.Add(
                "@CF",
                SqlDbType.Int
            ).Value = cfValue

            cmd.Parameters.Add(
                "@RNum",
                SqlDbType.Int
            ).Value = rowNumber

            cmd.Parameters.Add(
                "@isinsert",
                SqlDbType.Int
            ).Value = 0

            cmd.Parameters.Add(
                "@GPSOfficer",
                SqlDbType.Int
            ).Value = 0

            cmd.Parameters.Add(
                "@DM",
                SqlDbType.Int
            ).Value = 0

            cmd.Parameters.Add(
                "@TransOfficer",
                SqlDbType.Int
            ).Value = 0

            cmd.Parameters.Add(
                "@DAtee",
                SqlDbType.DateTime
            ).Value = item.FlightDate.Date

            cmd.Parameters.Add(
                "@UploadedBy",
                SqlDbType.Int
            ).Value = uploadedBy

            cmd.Parameters.Add(
                "@ValidationStatus",
                SqlDbType.NVarChar,
                20
            ).Value = item.ValidationStatus

            cmd.Parameters.Add(
                "@ValidationMessage",
                SqlDbType.NVarChar,
                -1
            ).Value = item.ValidationMessage

            cmd.ExecuteNonQuery()

        End Using

    End Sub


    ' Opens the current staged upload again after the preview was closed.
    Protected Sub btnReviewStaging_Click(ByVal sender As Object,
                                         ByVal e As EventArgs) Handles btnReviewStaging.Click

        Dim batchID As Guid

        If Not Guid.TryParse(
            CurrentRosterUploadBatchID,
            batchID
        ) Then

            ShowError(
                "There is no staged roster batch to review."
            )

            Return
        End If

        BindRosterStagingPreview(batchID)
        pnlRosterStaging.Visible = True

    End Sub


    ' Closes the preview without deleting the staged test batch.
    Protected Sub btnCloseRosterStaging_Click(ByVal sender As Object,
                                               ByVal e As EventArgs) Handles btnCloseRosterStaging.Click

        pnlRosterStaging.Visible = False

    End Sub


    ' Deletes only the staged test copy. FullRoster is never touched.
    Protected Sub btnDiscardRosterBatch_Click(ByVal sender As Object,
                                               ByVal e As EventArgs) Handles btnDiscardRosterBatch.Click

        If Not CanFullyModifyRoster() Then
            ShowError("This action is not permitted for the current user.")
            Return
        End If


        Dim batchID As Guid

        If Not Guid.TryParse(
            CurrentRosterUploadBatchID,
            batchID
        ) Then

            ShowError(
                "No staged roster batch was selected."
            )

            Return
        End If

        Try
            Using con As New SqlConnection(ConnectionString)

                Using cmd As New SqlCommand(
                    "DELETE FROM RosterUpload_Staging " &
                    "WHERE UploadBatchID=@BatchID " &
                    "AND ISNULL(IsPublished,0)=0",
                    con
                )

                    cmd.Parameters.Add(
                        "@BatchID",
                        SqlDbType.UniqueIdentifier
                    ).Value = batchID

                    con.Open()
                    cmd.ExecuteNonQuery()

                End Using

            End Using

            CurrentRosterUploadBatchID = ""
            pnlRosterStaging.Visible = False
            btnReviewStaging.Visible = False

            ShowSuccess(
                "The staged test roster was deleted. FullRoster was not changed."
            )

        Catch ex As Exception

            ShowError(
                "Unable to delete staged roster: " &
                ex.Message
            )

        End Try

    End Sub


    ' Publishes the staged roster using one SQL transaction.
    '
    ' Existing live rows for the same roster date are:
    '   1. copied to FullRoster_Archive
    '   2. deleted from FullRoster
    '   3. replaced by the staged batch
    '
    ' Any failure rolls the transaction back, leaving the current live roster intact.
    Protected Sub btnPublishRosterBatch_Click(ByVal sender As Object,
                                              ByVal e As EventArgs) Handles btnPublishRosterBatch.Click

        If Not CanFullyModifyRoster() Then
            ShowError("This action is not permitted for the current user.")
            Return
        End If


        Dim batchID As Guid

        If Not Guid.TryParse(
            CurrentRosterUploadBatchID,
            batchID
        ) Then

            ShowError(
                "No staged roster batch was selected."
            )

            Return
        End If

        Try
            Dim rosterDate As DateTime
            Dim sourceFileName As String = ""
            Dim stagedRows As Integer = 0
            Dim archivedRows As Integer = 0

            Using con As New SqlConnection(ConnectionString)

                con.Open()

                Using transaction As SqlTransaction =
                    con.BeginTransaction()

                    Try
                        GetStagedBatchPublicationInfo(
                            con,
                            transaction,
                            batchID,
                            rosterDate,
                            sourceFileName,
                            stagedRows
                        )

                        If stagedRows = 0 Then
                            Throw New ApplicationException(
                                "The staged roster batch is empty or has already been deleted."
                            )
                        End If

                        Dim errorRows As Integer =
                            CountStagingRowsByStatus(
                                con,
                                transaction,
                                batchID,
                                "Error"
                            )

                        If errorRows > 0 Then
                            Throw New ApplicationException(
                                "The batch contains " &
                                errorRows.ToString() &
                                " validation error row(s). Correct the upload before publishing."
                            )
                        End If

                        archivedRows =
                            ArchiveExistingLiveRoster(
                                con,
                                transaction,
                                rosterDate,
                                batchID,
                                sourceFileName,
                                GetCurrentUserID()
                            )

                        DeleteLiveRosterForDate(
                            con,
                            transaction,
                            rosterDate
                        )

                        PublishStagedRowsToFullRoster(
                            con,
                            transaction,
                            batchID
                        )

                        MarkStagedBatchPublished(
                            con,
                            transaction,
                            batchID
                        )

                        ' Commit the operational roster replacement FIRST.
                        ' The optional loader log must never participate in this
                        ' transaction because a loader trigger/error must not be
                        ' able to complete or invalidate the live-roster transaction.
                        transaction.Commit()

                    Catch
                        Try
                            transaction.Rollback()
                        Catch
                        End Try

                        Throw
                    End Try

                End Using

            End Using

            ' The roster transaction has already committed successfully.
            ' Write the optional loader log using its own connection.
            ' A logging error cannot roll back the live roster.
            TryWriteLoaderLog(sourceFileName)

            CurrentRosterUploadBatchID = ""
            pnlRosterStaging.Visible = False
            btnReviewStaging.Visible = False

            ' Keep the toolbar/date-picker value in dd/MM/yyyy internally.
            ' The staging preview and messages show dd/MM/yyyy.
            txtRosterDate.Text =
                rosterDate.ToString("dd/MM/yyyy")

            LoadRoster()
            LoadTodayEvents()
            updRoster.Update()

            ShowSuccess(
                "Roster published successfully for " &
                FormatRosterDisplayDate(rosterDate) &
                ". " &
                stagedRows.ToString() &
                " row(s) are live. " &
                archivedRows.ToString() &
                " previous row(s) were archived."
            )

        Catch ex As Exception

            ShowError(
                "Unable to publish roster. The live roster was not changed: " &
                ex.Message
            )

            Try
                BindRosterStagingPreview(batchID)
                pnlRosterStaging.Visible = True
            Catch
            End Try

        Finally

            ResumeRosterRefreshOnClient()

        End Try

    End Sub


    ' Loads the staged batch into the review GridView and summary cards.
    Private Sub BindRosterStagingPreview(ByVal batchID As Guid)

        EnsureRosterStagingTablesExist()

        Dim dt As New DataTable()

        Dim sql As String =
            "SELECT StagingID, StagingID AS RID, RosterDate, " &
            "FDate, PickupTime, Flight, CID, CEnName, CMobile, CArName, CAdd, " &
            "GPSCallTime, Bus, Driver, GPSNote, Area, BrfTime, ArrTime, DMnote, late, " &
            "CF, RNum, isinsert, GPSOfficer, DM, TransOfficer, DAtee, " &
            "ValidationStatus, ValidationMessage " &
            "FROM RosterUpload_Staging " &
            "WHERE UploadBatchID=@BatchID " &
            "ORDER BY StagingID"

        Dim rosterDate As DateTime = Date.MinValue
        Dim sourceFileName As String = ""
        Dim totalRows As Integer = 0
        Dim validRows As Integer = 0
        Dim warningRows As Integer = 0
        Dim errorRows As Integer = 0
        Dim liveRows As Integer = 0

        Using con As New SqlConnection(ConnectionString)

            con.Open()

            Using cmd As New SqlCommand(sql, con)

                cmd.Parameters.Add(
                    "@BatchID",
                    SqlDbType.UniqueIdentifier
                ).Value = batchID

                Using adapter As New SqlDataAdapter(cmd)
                    adapter.Fill(dt)
                End Using

            End Using

            Using cmd As New SqlCommand(
                "SELECT TOP 1 RosterDate, SourceFileName " &
                "FROM RosterUpload_Staging " &
                "WHERE UploadBatchID=@BatchID " &
                "ORDER BY StagingID",
                con
            )

                cmd.Parameters.Add(
                    "@BatchID",
                    SqlDbType.UniqueIdentifier
                ).Value = batchID

                Using reader As SqlDataReader =
                    cmd.ExecuteReader()

                    If reader.Read() Then
                        rosterDate =
                            Convert.ToDateTime(
                                reader("RosterDate")
                            ).Date

                        sourceFileName =
                            SafeDatabaseString(
                                reader("SourceFileName")
                            )
                    End If

                End Using

            End Using

            Using cmd As New SqlCommand(
                "SELECT " &
                "COUNT(1) AS TotalRows, " &
                "SUM(CASE WHEN UPPER(ISNULL(ValidationStatus,''))='VALID' THEN 1 ELSE 0 END) AS ValidRows, " &
                "SUM(CASE WHEN UPPER(ISNULL(ValidationStatus,''))='WARNING' THEN 1 ELSE 0 END) AS WarningRows, " &
                "SUM(CASE WHEN UPPER(ISNULL(ValidationStatus,''))='ERROR' THEN 1 ELSE 0 END) AS ErrorRows " &
                "FROM RosterUpload_Staging " &
                "WHERE UploadBatchID=@BatchID",
                con
            )

                cmd.Parameters.Add(
                    "@BatchID",
                    SqlDbType.UniqueIdentifier
                ).Value = batchID

                Using reader As SqlDataReader =
                    cmd.ExecuteReader()

                    If reader.Read() Then
                        totalRows =
                            SafeInteger(reader("TotalRows"))

                        validRows =
                            SafeInteger(reader("ValidRows"))

                        warningRows =
                            SafeInteger(reader("WarningRows"))

                        errorRows =
                            SafeInteger(reader("ErrorRows"))
                    End If

                End Using

            End Using

            If rosterDate <> Date.MinValue Then

                Using cmd As New SqlCommand(
                    "SELECT COUNT(1) " &
                    "FROM FullRoster " &
                    "WHERE DAtee >= @RosterDate " &
                    "AND DAtee < DATEADD(DAY,1,@RosterDate)",
                    con
                )

                    cmd.Parameters.Add(
                        "@RosterDate",
                        SqlDbType.DateTime
                    ).Value = rosterDate

                    liveRows =
                        Convert.ToInt32(
                            cmd.ExecuteScalar()
                        )

                End Using

            End If

        End Using

        gvRoster.DataSource = dt
        gvRoster.DataBind()

        lblStageDate.Text =
            If(
                rosterDate = Date.MinValue,
                "-",
                FormatRosterDisplayDate(rosterDate)
            )

        lblStageFile.Text =
            sourceFileName

        lblStageTotal.Text =
            totalRows.ToString()

        lblStageValid.Text =
            validRows.ToString()

        lblStageWarning.Text =
            warningRows.ToString()

        lblStageError.Text =
            errorRows.ToString()

        lblStageLive.Text =
            liveRows.ToString()

        If liveRows > 0 Then

            lblStageReplaceNotice.Text =
                "A live roster already exists for this date. Publishing will archive and replace all " &
                liveRows.ToString() &
                " live row(s)."

            lblStageReplaceNotice.CssClass =
                "stage-replace-notice stage-replace-warning"

            btnPublishRosterBatch.Text =
                "Archive & Replace Live Roster"

        Else

            lblStageReplaceNotice.Text =
                "No live roster currently exists for this date. Publishing will create the live roster."

            lblStageReplaceNotice.CssClass =
                "stage-replace-notice stage-replace-safe"

            btnPublishRosterBatch.Text =
                "Publish Live Roster"

        End If

        btnPublishRosterBatch.Enabled =
            totalRows > 0 AndAlso errorRows = 0

    End Sub


    Private Sub GetStagedBatchPublicationInfo(
        ByVal con As SqlConnection,
        ByVal transaction As SqlTransaction,
        ByVal batchID As Guid,
        ByRef rosterDate As DateTime,
        ByRef sourceFileName As String,
        ByRef stagedRows As Integer
    )

        Dim sql As String =
            "SELECT MIN(RosterDate) AS RosterDate, " &
            "MAX(SourceFileName) AS SourceFileName, " &
            "COUNT(1) AS TotalCount " &
            "FROM RosterUpload_Staging " &
            "WHERE UploadBatchID=@BatchID " &
            "AND ISNULL(IsPublished,0)=0"

        Using cmd As New SqlCommand(
            sql,
            con,
            transaction
        )

            cmd.Parameters.Add(
                "@BatchID",
                SqlDbType.UniqueIdentifier
            ).Value = batchID

            Using reader As SqlDataReader =
                cmd.ExecuteReader()

                If Not reader.Read() OrElse
                   reader("RosterDate") Is DBNull.Value Then

                    Throw New ApplicationException(
                        "The staged batch could not be found."
                    )

                End If

                rosterDate =
                    Convert.ToDateTime(
                        reader("RosterDate")
                    ).Date

                sourceFileName =
                    SafeDatabaseString(
                        reader("SourceFileName")
                    )

                stagedRows =
                    SafeInteger(
                        reader("TotalCount")
                    )

            End Using

        End Using

    End Sub


    Private Function CountStagingRowsByStatus(
        ByVal con As SqlConnection,
        ByVal transaction As SqlTransaction,
        ByVal batchID As Guid,
        ByVal statusText As String
    ) As Integer

        Using cmd As New SqlCommand(
            "SELECT COUNT(1) " &
            "FROM RosterUpload_Staging " &
            "WHERE UploadBatchID=@BatchID " &
            "AND UPPER(ISNULL(ValidationStatus,''))=UPPER(@Status)",
            con,
            transaction
        )

            cmd.Parameters.Add(
                "@BatchID",
                SqlDbType.UniqueIdentifier
            ).Value = batchID

            cmd.Parameters.Add(
                "@Status",
                SqlDbType.NVarChar,
                20
            ).Value = statusText

            Return Convert.ToInt32(
                cmd.ExecuteScalar()
            )

        End Using

    End Function


    Private Function ArchiveExistingLiveRoster(
        ByVal con As SqlConnection,
        ByVal transaction As SqlTransaction,
        ByVal rosterDate As DateTime,
        ByVal batchID As Guid,
        ByVal sourceFileName As String,
        ByVal archivedBy As Integer
    ) As Integer

        Dim sql As String =
            "INSERT INTO FullRoster_Archive " &
            "(OriginalRID, FDate, PickupTime, Flight, CID, CEnName, CMobile, CArName, CAdd, " &
            "GPSCallTime, Bus, Driver, GPSNote, Area, BrfTime, ArrTime, DMnote, late, CF, RNum, " &
            "isinsert, GPSOfficer, DM, TransOfficer, DAtee, ArchivedDate, ArchivedBy, " &
            "ReplacedByBatchID, SourceFileName, ArchiveReason) " &
            "SELECT RID, FDate, PickupTime, Flight, CID, CEnName, CMobile, CArName, CAdd, " &
            "GPSCallTime, Bus, Driver, GPSNote, Area, BrfTime, ArrTime, DMnote, late, CF, RNum, " &
            "isinsert, GPSOfficer, DM, TransOfficer, DAtee, GETDATE(), @ArchivedBy, " &
            "@BatchID, @SourceFileName, N'Roster replacement' " &
            "FROM FullRoster " &
            "WHERE DAtee >= @RosterDate " &
            "AND DAtee < DATEADD(DAY,1,@RosterDate)"

        Using cmd As New SqlCommand(
            sql,
            con,
            transaction
        )

            cmd.Parameters.Add(
                "@ArchivedBy",
                SqlDbType.Int
            ).Value = archivedBy

            cmd.Parameters.Add(
                "@BatchID",
                SqlDbType.UniqueIdentifier
            ).Value = batchID

            cmd.Parameters.Add(
                "@SourceFileName",
                SqlDbType.NVarChar,
                260
            ).Value = sourceFileName

            cmd.Parameters.Add(
                "@RosterDate",
                SqlDbType.DateTime
            ).Value = rosterDate.Date

            Return cmd.ExecuteNonQuery()

        End Using

    End Function


    Private Sub DeleteLiveRosterForDate(
        ByVal con As SqlConnection,
        ByVal transaction As SqlTransaction,
        ByVal rosterDate As DateTime
    )

        Using cmd As New SqlCommand(
            "DELETE FROM FullRoster " &
            "WHERE DAtee >= @RosterDate " &
            "AND DAtee < DATEADD(DAY,1,@RosterDate)",
            con,
            transaction
        )

            cmd.Parameters.Add(
                "@RosterDate",
                SqlDbType.DateTime
            ).Value = rosterDate.Date

            cmd.ExecuteNonQuery()

        End Using

    End Sub


    Private Sub PublishStagedRowsToFullRoster(
        ByVal con As SqlConnection,
        ByVal transaction As SqlTransaction,
        ByVal batchID As Guid
    )

        Dim sql As String =
            "INSERT INTO FullRoster " &
            "(FDate, PickupTime, Flight, CID, CEnName, CMobile, CArName, CAdd, GPSCallTime, " &
            "Bus, Driver, GPSNote, Area, BrfTime, ArrTime, DMnote, late, CF, RNum, isinsert, " &
            "GPSOfficer, DM, TransOfficer, DAtee) " &
            "SELECT FDate, PickupTime, Flight, CID, CEnName, CMobile, CArName, CAdd, GPSCallTime, " &
            "Bus, Driver, GPSNote, Area, BrfTime, ArrTime, DMnote, late, CF, RNum, isinsert, " &
            "GPSOfficer, DM, TransOfficer, DAtee " &
            "FROM RosterUpload_Staging " &
            "WHERE UploadBatchID=@BatchID " &
            "AND ISNULL(IsPublished,0)=0"

        Using cmd As New SqlCommand(
            sql,
            con,
            transaction
        )

            cmd.Parameters.Add(
                "@BatchID",
                SqlDbType.UniqueIdentifier
            ).Value = batchID

            Dim insertedRows As Integer =
                cmd.ExecuteNonQuery()

            If insertedRows <= 0 Then
                Throw New ApplicationException(
                    "No rows were inserted into FullRoster."
                )
            End If

        End Using

    End Sub


    Private Sub MarkStagedBatchPublished(
        ByVal con As SqlConnection,
        ByVal transaction As SqlTransaction,
        ByVal batchID As Guid
    )

        Using cmd As New SqlCommand(
            "UPDATE RosterUpload_Staging " &
            "SET IsPublished=1, PublishedDate=GETDATE() " &
            "WHERE UploadBatchID=@BatchID",
            con,
            transaction
        )

            cmd.Parameters.Add(
                "@BatchID",
                SqlDbType.UniqueIdentifier
            ).Value = batchID

            cmd.ExecuteNonQuery()

        End Using

    End Sub


    Private Function CountLiveRosterRows(
        ByVal con As SqlConnection,
        ByVal transaction As SqlTransaction,
        ByVal rosterDate As DateTime
    ) As Integer

        Using cmd As New SqlCommand(
            "SELECT COUNT(1) " &
            "FROM FullRoster " &
            "WHERE DAtee >= @RosterDate " &
            "AND DAtee < DATEADD(DAY,1,@RosterDate)",
            con,
            transaction
        )

            cmd.Parameters.Add(
                "@RosterDate",
                SqlDbType.DateTime
            ).Value = rosterDate.Date

            Return Convert.ToInt32(
                cmd.ExecuteScalar()
            )

        End Using

    End Function


    ' Formats roster dates for user-facing text.
    ' Example: 16/08/2026
    Private Function FormatRosterDisplayDate(ByVal value As DateTime) As String
        Return value.ToString("dd/MM/yyyy")
    End Function


    Private Function GetCurrentUserID() As Integer

        Dim userID As Integer = 0

        If Session("UserID") IsNot Nothing Then
            Integer.TryParse(
                Convert.ToString(Session("UserID")),
                userID
            )
        End If

        Return userID

    End Function

    ' Returns current GPS officer ID for server-side roster changes.
    Private Function GetGpsOfficerID() As Integer
        Dim p As Integer = SharedPermission()

        If p = PER_CONTROL_ROOM OrElse
           p = PER_SUPER_CONTROL_ROOM Then
            Return GetCurrentUserID()
        End If

        Return 0
    End Function

    ' Returns current office/transportation officer ID for bus assignment.
    Private Function GetOfficeOfficerID() As Integer
        If SharedPermission() = PER_TRANSPORTATION Then
            Return GetCurrentUserID()
        End If

        Return 0
    End Function


    Private Function FitText(ByVal value As String,
                             ByVal maxLength As Integer) As String

        Dim result As String =
            Convert.ToString(value)

        If maxLength > 0 AndAlso
           result.Length > maxLength Then

            result =
                result.Substring(
                    0,
                    maxLength
                )
        End If

        Return result

    End Function


    Private Function AppendValidationMessage(ByVal existingText As String,
                                             ByVal newText As String) As String

        existingText =
            Convert.ToString(existingText).Trim()

        newText =
            Convert.ToString(newText).Trim()

        If existingText = "" Then
            Return newText
        End If

        If newText = "" Then
            Return existingText
        End If

        Return existingText & " | " & newText

    End Function


    Private Function SafeInteger(ByVal value As Object) As Integer

        If value Is Nothing OrElse
           value Is DBNull.Value Then
            Return 0
        End If

        Dim result As Integer = 0

        Integer.TryParse(
            Convert.ToString(value),
            result
        )

        Return result

    End Function


    Private Sub EnsureRosterStagingTablesExist()

        Using con As New SqlConnection(ConnectionString)

            Dim sql As String =
                "SELECT " &
                "CASE WHEN OBJECT_ID(N'dbo.RosterUpload_Staging',N'U') IS NULL THEN 0 ELSE 1 END AS HasStaging, " &
                "CASE WHEN OBJECT_ID(N'dbo.FullRoster_Archive',N'U') IS NULL THEN 0 ELSE 1 END AS HasArchive"

            Using cmd As New SqlCommand(sql, con)

                con.Open()

                Using reader As SqlDataReader =
                    cmd.ExecuteReader()

                    If Not reader.Read() Then
                        Throw New ApplicationException(
                            "Unable to verify roster staging tables."
                        )
                    End If

                    If Convert.ToInt32(reader("HasStaging")) = 0 OrElse
                       Convert.ToInt32(reader("HasArchive")) = 0 Then

                        Throw New ApplicationException(
                            "RosterUpload_Staging and FullRoster_Archive must be created before using safe roster upload."
                        )

                    End If

                End Using

            End Using

        End Using

    End Sub


    ' Reads [roster$] through the Microsoft ACE provider.
    ' Reads the [roster] worksheet directly from an .xlsx file by using
    ' DocumentFormat.OpenXml.dll. No Microsoft ACE/OLEDB provider is required.
    Private Function ReadRosterExcelSheet(ByVal workbookStream As Stream) As DataTable
        If workbookStream Is Nothing OrElse Not workbookStream.CanRead Then
            Throw New ApplicationException("The uploaded roster file could not be read.")
        End If

        Dim dt As New DataTable()

        ' Keep the column names exactly as the existing upload logic expects.
        dt.Columns.Add("DATE", GetType(Object))
        dt.Columns.Add("Time", GetType(Object))
        dt.Columns.Add("Flight", GetType(Object))
        dt.Columns.Add("ID", GetType(Object))
        dt.Columns.Add("NAME", GetType(Object))

        Try
            If workbookStream.CanSeek Then workbookStream.Position = 0
            Using document As SpreadsheetDocument =
                SpreadsheetDocument.Open(workbookStream, False)

                Dim workbookPart As WorkbookPart =
                    document.WorkbookPart

                If workbookPart Is Nothing OrElse
                   workbookPart.Workbook Is Nothing Then

                    Throw New ApplicationException(
                        "The Excel workbook is invalid."
                    )
                End If

                Dim rosterSheet As Sheet =
                    FindWorksheetByName(
                        workbookPart,
                        "roster"
                    )

                If rosterSheet Is Nothing Then

                    Throw New ApplicationException(
                        "Worksheet 'roster' was not found in the Excel file."
                    )
                End If

                Dim worksheetPart As WorksheetPart =
                    TryCast(
                        workbookPart.GetPartById(
                            rosterSheet.Id.Value
                        ), 
                        WorksheetPart
                    )

                If worksheetPart Is Nothing OrElse
                   worksheetPart.Worksheet Is Nothing Then

                    Throw New ApplicationException(
                        "Worksheet 'roster' could not be opened."
                    )
                End If

                Dim sheetData As SheetData =
                    worksheetPart.Worksheet.GetFirstChild(Of SheetData)()

                If sheetData Is Nothing Then

                    Throw New ApplicationException(
                        "Worksheet 'roster' does not contain any rows."
                    )
                End If

                Dim rows As List(Of Row) =
                    sheetData.Elements(Of Row)().ToList()

                If rows.Count = 0 Then
                    Return dt
                End If

                Dim headerMap As Dictionary(Of String, Integer) =
                    BuildRosterHeaderMap(
                        workbookPart,
                        rows(0)
                    )

                RequireRosterHeader(
                    headerMap,
                    "DATE"
                )

                RequireRosterHeader(
                    headerMap,
                    "TIME"
                )

                RequireRosterHeader(
                    headerMap,
                    "FLIGHT"
                )

                RequireRosterHeader(
                    headerMap,
                    "ID"
                )

                RequireRosterHeader(
                    headerMap,
                    "NAME"
                )

                For rowIndex As Integer = 1 To rows.Count - 1

                    Dim excelRow As Row =
                        rows(rowIndex)

                    Dim valuesByColumn As Dictionary(Of Integer, Cell) =
                        GetCellsByColumnIndex(excelRow)

                    Dim dateValue As Object =
                        GetOpenXmlCellValue(
                            workbookPart,
                            GetCellByHeader(
                                valuesByColumn,
                                headerMap,
                                "DATE"
                            )
                        )

                    Dim timeValue As Object =
                        GetOpenXmlCellValue(
                            workbookPart,
                            GetCellByHeader(
                                valuesByColumn,
                                headerMap,
                                "TIME"
                            )
                        )

                    Dim flightValue As Object =
                        GetOpenXmlCellValue(
                            workbookPart,
                            GetCellByHeader(
                                valuesByColumn,
                                headerMap,
                                "FLIGHT"
                            )
                        )

                    Dim idValue As Object =
                        GetOpenXmlCellValue(
                            workbookPart,
                            GetCellByHeader(
                                valuesByColumn,
                                headerMap,
                                "ID"
                            )
                        )

                    Dim nameValue As Object =
                        GetOpenXmlCellValue(
                            workbookPart,
                            GetCellByHeader(
                                valuesByColumn,
                                headerMap,
                                "NAME"
                            )
                        )

                    ' Ignore completely blank Excel rows.
                    If IsOpenXmlValueBlank(dateValue) AndAlso
                       IsOpenXmlValueBlank(timeValue) AndAlso
                       IsOpenXmlValueBlank(flightValue) AndAlso
                       IsOpenXmlValueBlank(idValue) AndAlso
                       IsOpenXmlValueBlank(nameValue) Then

                        Continue For
                    End If

                    Dim newRow As DataRow =
                        dt.NewRow()

                    newRow("DATE") =
                        If(
                            dateValue Is Nothing,
                            DBNull.Value,
                            dateValue
                        )

                    newRow("Time") =
                        If(
                            timeValue Is Nothing,
                            DBNull.Value,
                            timeValue
                        )

                    newRow("Flight") =
                        If(
                            flightValue Is Nothing,
                            DBNull.Value,
                            flightValue
                        )

                    newRow("ID") =
                        If(
                            idValue Is Nothing,
                            DBNull.Value,
                            idValue
                        )

                    newRow("NAME") =
                        If(
                            nameValue Is Nothing,
                            DBNull.Value,
                            nameValue
                        )

                    dt.Rows.Add(newRow)

                Next

            End Using

        Catch ex As ApplicationException
            Throw

        Catch ex As Exception

            Throw New ApplicationException(
                "Unable to read the .xlsx roster file with Open XML. " &
                ex.Message,
                ex
            )

        End Try

        Return dt

    End Function


    ' Finds a worksheet by name without requiring an exact case match.
    Private Function FindWorksheetByName(ByVal workbookPart As WorkbookPart,
                                         ByVal worksheetName As String) As Sheet

        If workbookPart Is Nothing OrElse
           workbookPart.Workbook Is Nothing OrElse
           workbookPart.Workbook.Sheets Is Nothing Then

            Return Nothing
        End If

        For Each sheet As Sheet In
            workbookPart.Workbook.Sheets.Elements(Of Sheet)()

            If String.Equals(
                Convert.ToString(sheet.Name),
                worksheetName,
                StringComparison.OrdinalIgnoreCase
            ) Then

                Return sheet

            End If

        Next

        Return Nothing

    End Function


    ' Builds a header-name -> Excel column-index lookup from the first row.
    Private Function BuildRosterHeaderMap(ByVal workbookPart As WorkbookPart,
                                          ByVal headerRow As Row) As Dictionary(Of String, Integer)

        Dim result As New Dictionary(Of String, Integer)(
            StringComparer.OrdinalIgnoreCase
        )

        If headerRow Is Nothing Then
            Return result
        End If

        Dim cells As Dictionary(Of Integer, Cell) =
            GetCellsByColumnIndex(headerRow)

        For Each pair As KeyValuePair(Of Integer, Cell) In cells

            Dim headerText As String =
                Convert.ToString(
                    GetOpenXmlCellValue(
                        workbookPart,
                        pair.Value
                    )
                ).Trim()

            If headerText <> "" Then

                Dim normalizedHeader As String =
                    NormalizeRosterHeader(headerText)

                If normalizedHeader <> "" AndAlso
                   Not result.ContainsKey(normalizedHeader) Then

                    result.Add(
                        normalizedHeader,
                        pair.Key
                    )

                End If

            End If

        Next

        Return result

    End Function


    ' Normalizes only the five roster header names used by TMS.
    Private Function NormalizeRosterHeader(ByVal headerText As String) As String

        Dim value As String =
            Convert.ToString(headerText).Trim().ToUpperInvariant()

        value =
            System.Text.RegularExpressions.Regex.Replace(
                value,
                "\s+",
                ""
            )

        Select Case value

            Case "DATE"
                Return "DATE"

            Case "TIME",
                 "PICKUPTIME",
                 "PICKUP"
                Return "TIME"

            Case "FLIGHT",
                 "FLT"
                Return "FLIGHT"

            Case "ID",
                 "CREWID",
                 "CID"
                Return "ID"

            Case "NAME",
                 "CREWNAME"
                Return "NAME"

        End Select

        Return value

    End Function


    Private Sub RequireRosterHeader(ByVal headerMap As Dictionary(Of String, Integer),
                                    ByVal headerName As String)

        If headerMap Is Nothing OrElse
           Not headerMap.ContainsKey(headerName) Then

            Throw New ApplicationException(
                "Required Excel column '" &
                headerName &
                "' was not found in worksheet 'roster'."
            )

        End If

    End Sub


    ' Returns all cells in one row keyed by zero-based Excel column index.
    ' This is required because Open XML omits physically empty cells.
    Private Function GetCellsByColumnIndex(ByVal excelRow As Row) As Dictionary(Of Integer, Cell)

        Dim result As New Dictionary(Of Integer, Cell)()

        If excelRow Is Nothing Then
            Return result
        End If

        Dim sequentialIndex As Integer = 0

        For Each cell As Cell In
            excelRow.Elements(Of Cell)()

            Dim columnIndex As Integer =
                sequentialIndex

            If cell.CellReference IsNot Nothing Then

                columnIndex =
                    GetExcelColumnIndex(
                        cell.CellReference.Value
                    )

            End If

            result(columnIndex) =
                cell

            sequentialIndex =
                columnIndex + 1

        Next

        Return result

    End Function


    Private Function GetCellByHeader(
        ByVal cells As Dictionary(Of Integer, Cell),
        ByVal headerMap As Dictionary(Of String, Integer),
        ByVal headerName As String
    ) As Cell

        If cells Is Nothing OrElse
           headerMap Is Nothing OrElse
           Not headerMap.ContainsKey(headerName) Then

            Return Nothing
        End If

        Dim columnIndex As Integer =
            headerMap(headerName)

        If Not cells.ContainsKey(columnIndex) Then
            Return Nothing
        End If

        Return cells(columnIndex)

    End Function


    ' Converts an Excel cell reference such as A1, E14 or AA27
    ' into a zero-based column index.
    Private Function GetExcelColumnIndex(ByVal cellReference As String) As Integer

        If String.IsNullOrWhiteSpace(cellReference) Then
            Return 0
        End If

        Dim columnNumber As Integer = 0

        For Each ch As Char In
            cellReference.ToUpperInvariant()

            If ch < "A"c OrElse ch > "Z"c Then
                Exit For
            End If

            columnNumber =
                (columnNumber * 26) +
                (AscW(ch) - AscW("A"c) + 1)

        Next

        If columnNumber <= 0 Then
            Return 0
        End If

        Return columnNumber - 1

    End Function


    ' Reads SharedString, InlineString, String, Boolean and normal numeric cells.
    '
    ' Numeric date/time cells are deliberately returned as their raw Excel
    ' numeric value. Existing TryConvertExcelDate and FormatExcelTime then
    ' convert those OA-date/time values exactly as the previous ACE reader did.
    Private Function GetOpenXmlCellValue(ByVal workbookPart As WorkbookPart,
                                         ByVal cell As Cell) As Object

        If cell Is Nothing Then
            Return Nothing
        End If

        If cell.DataType IsNot Nothing Then

            Select Case cell.DataType.Value

                Case CellValues.SharedString

                    If cell.CellValue Is Nothing Then
                        Return ""
                    End If

                    Dim sharedStringIndex As Integer

                    If Not Integer.TryParse(
                        cell.CellValue.Text,
                        sharedStringIndex
                    ) Then

                        Return ""
                    End If

                    Dim sharedStringPart As SharedStringTablePart =
                        workbookPart.SharedStringTablePart

                    If sharedStringPart Is Nothing OrElse
                       sharedStringPart.SharedStringTable Is Nothing Then

                        Return ""
                    End If

                    Dim items As List(Of SharedStringItem) =
                        sharedStringPart.SharedStringTable.
                            Elements(Of SharedStringItem)().
                            ToList()

                    If sharedStringIndex < 0 OrElse
                       sharedStringIndex >= items.Count Then

                        Return ""
                    End If

                    Return items(sharedStringIndex).InnerText


                Case CellValues.InlineString

                    If cell.InlineString Is Nothing Then
                        Return ""
                    End If

                    Return cell.InlineString.InnerText


                Case CellValues.String

                    If cell.CellValue Is Nothing Then
                        Return cell.InnerText
                    End If

                    Return cell.CellValue.Text


                Case CellValues.Boolean

                    If cell.CellValue Is Nothing Then
                        Return ""
                    End If

                    If cell.CellValue.Text = "1" Then
                        Return "TRUE"
                    End If

                    Return "FALSE"


                Case CellValues.Error

                    Return ""


                Case Else

                    If cell.CellValue Is Nothing Then
                        Return cell.InnerText
                    End If

                    Return cell.CellValue.Text

            End Select

        End If

        If cell.CellValue IsNot Nothing Then
            Return cell.CellValue.Text
        End If

        If cell.InlineString IsNot Nothing Then
            Return cell.InlineString.InnerText
        End If

        Return cell.InnerText

    End Function


    Private Function IsOpenXmlValueBlank(ByVal value As Object) As Boolean

        If value Is Nothing OrElse
           value Is DBNull.Value Then

            Return True
        End If

        Return String.IsNullOrWhiteSpace(
            Convert.ToString(value)
        )

    End Function


    Private Sub RequireExcelColumn(ByVal table As DataTable, ByVal columnName As String)
        If table Is Nothing OrElse Not table.Columns.Contains(columnName) Then
            Throw New ApplicationException("Required Excel column '" & columnName & "' was not found.")
        End If
    End Sub

    Private Function TryConvertExcelDate(ByVal value As Object,
                                         ByRef result As DateTime) As Boolean

        result = DateTime.MinValue

        If value Is Nothing OrElse
           value Is DBNull.Value Then

            Return False
        End If

        If TypeOf value Is DateTime Then

            result =
                DirectCast(
                    value, 
                    DateTime
                ).Date

            Return True

        End If

        Dim rawValue As String =
            Convert.ToString(value).Trim()

        If rawValue = "" Then
            Return False
        End If

        ' Excel/Open XML may return a numeric OLE Automation date.
        Dim numericDate As Double

        If Double.TryParse(
            rawValue,
            NumberStyles.Any,
            CultureInfo.InvariantCulture,
            numericDate
        ) AndAlso numericDate > 1 Then

            Try

                result =
                    DateTime.FromOADate(
                        numericDate
                    ).Date

                Return True

            Catch
            End Try

        End If

        ' Roster dates are normally entered as dd/MM/yyyy.
        ' Parse this explicitly so dates such as 19/08/2026 do not
        ' depend on the Windows/IIS server regional settings.
        Dim acceptedFormats() As String = {
            "dd/MM/yyyy",
            "d/M/yyyy",
            "dd/M/yyyy",
            "d/MM/yyyy",
            "dd-MM-yyyy",
            "d-M-yyyy",
            "yyyy-MM-dd",
            "yyyy/M/d"
        }

        If DateTime.TryParseExact(
            rawValue,
            acceptedFormats,
            CultureInfo.InvariantCulture,
            DateTimeStyles.AllowWhiteSpaces,
            result
        ) Then

            result = result.Date
            Return True

        End If

        ' Final fallback for genuine Date values formatted by Excel
        ' according to the server culture.
        Dim parsedDate As DateTime

        If DateTime.TryParse(
            rawValue,
            CultureInfo.CurrentCulture,
            DateTimeStyles.AllowWhiteSpaces,
            parsedDate
        ) Then

            result = parsedDate.Date
            Return True

        End If

        Return False

    End Function

    Private Function FormatExcelTime(ByVal value As Object) As String
        If value Is Nothing OrElse value Is DBNull.Value Then
            Return ""
        End If

        If TypeOf value Is DateTime Then
            Return DirectCast(value, DateTime).ToString("HH:mm")
        End If

        If TypeOf value Is TimeSpan Then
            Return DirectCast(value, TimeSpan).ToString("hh\:mm")
        End If

        Dim numericTime As Double
        If Double.TryParse(Convert.ToString(value), NumberStyles.Any, CultureInfo.InvariantCulture, numericTime) AndAlso numericTime >= 0 AndAlso numericTime < 1 Then
            Return DateTime.FromOADate(numericTime).ToString("HH:mm")
        End If

        Dim parsedDate As DateTime
        If DateTime.TryParse(Convert.ToString(value), parsedDate) Then
            Return parsedDate.ToString("HH:mm")
        End If

        Dim parsedSpan As TimeSpan
        If TimeSpan.TryParse(Convert.ToString(value), parsedSpan) Then
            Return parsedSpan.ToString("hh\:mm")
        End If

        Return SafeDatabaseString(value)
    End Function

    Private Function RosterDateAlreadyExists(ByVal con As SqlConnection, ByVal transaction As SqlTransaction, ByVal rosterDate As DateTime) As Boolean
        Dim sql As String = "SELECT COUNT(1) FROM FullRoster WHERE DAtee >= @DateFrom AND DAtee < DATEADD(DAY, 1, @DateFrom) AND RNum = 1"

        Using cmd As New SqlCommand(sql, con, transaction)
            cmd.Parameters.Add("@DateFrom", SqlDbType.DateTime).Value = rosterDate.Date
            Return Convert.ToInt32(cmd.ExecuteScalar()) > 0
        End Using
    End Function

    ' Searches the mobile directory by Crew ID, mobile number, or crew name.
    ' If more than one result is found, the user must select the correct crew member.
    Protected Sub btnCrewQuickSearch_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCrewQuickSearch.Click

        If IsTransportationUser() Then
            ShowError("Crew directory search is not permitted for Transportation Officers.")
            Return
        End If

        Dim searchValue As String = Convert.ToString(txtCrewQuickSearch.Text).Trim()

        ClearCrewSearchResult()
        pnlCrewSearchMatches.Visible = False
        gvCrewSearchMatches.DataSource = Nothing
        gvCrewSearchMatches.DataBind()

        If searchValue = "" Then
            ShowError("Please enter a Crew ID, mobile number, or crew name.")
            Return
        End If

        Try
            Dim resultTable As New DataTable()
            resultTable.Columns.Add("ID", GetType(Integer))
            resultTable.Columns.Add("Name", GetType(String))
            resultTable.Columns.Add("Phone", GetType(String))
            resultTable.Columns.Add("HomeAddress", GetType(String))

            Dim digitsOnly As String =
                New String(
                    searchValue.Where(
                        Function(ch) Char.IsDigit(ch)
                    ).ToArray()
                )

            Dim cleanedNumericInput As String =
                searchValue.Replace(" ", "").
                            Replace("-", "").
                            Replace("+", "").
                            Replace("(", "").
                            Replace(")", "")

            Dim isNumericSearch As Boolean =
                digitsOnly <> "" AndAlso
                digitsOnly.Length = cleanedNumericInput.Length

            Using con As New SqlConnection(ConnectionString)
                con.Open()

                ' Prevent a blocked directory lookup from freezing the roster screen.
                Using lockCmd As New SqlCommand("SET LOCK_TIMEOUT 3000;", con)
                    lockCmd.ExecuteNonQuery()
                End Using

                If isNumericSearch Then
                    ' FAST PATH 1: Crew ID exact match. This uses the ID key/index directly.
                    Dim crewID As Integer = 0

                    If Integer.TryParse(digitsOnly, crewID) AndAlso crewID > 0 Then
                        Using idCmd As New SqlCommand(
                            "SELECT TOP 1 ID, Name, Phone, HomeAddress " &
                            "FROM mobile WITH (NOLOCK) WHERE ID=@ID", con)

                            idCmd.CommandTimeout = 3
                            idCmd.Parameters.Add("@ID", SqlDbType.Int).Value = crewID

                            Using da As New SqlDataAdapter(idCmd)
                                da.Fill(resultTable)
                            End Using
                        End Using
                    End If

                    ' FAST PATH 2: only search Phone when the value was not an exact Crew ID.
                    If resultTable.Rows.Count = 0 AndAlso digitsOnly <> "" Then
                        Using phoneCmd As New SqlCommand(
                            "SELECT TOP 50 ID, Name, Phone, HomeAddress " &
                            "FROM mobile WITH (NOLOCK) " &
                            "WHERE Phone=@PhoneExact OR Phone LIKE @PhonePrefix " &
                            "ORDER BY CASE WHEN Phone=@PhoneExact THEN 0 ELSE 1 END, ID", con)

                            phoneCmd.CommandTimeout = 3
                            phoneCmd.Parameters.Add("@PhoneExact", SqlDbType.NVarChar, 120).Value = digitsOnly
                            phoneCmd.Parameters.Add("@PhonePrefix", SqlDbType.NVarChar, 121).Value = digitsOnly & "%"

                            Using da As New SqlDataAdapter(phoneCmd)
                                da.Fill(resultTable)
                            End Using
                        End Using
                    End If

                Else
                    ' FAST PATH 3: exact/prefix name search first.
                    Using nameCmd As New SqlCommand(
                        "SELECT TOP 50 ID, Name, Phone, HomeAddress " &
                        "FROM mobile WITH (NOLOCK) " &
                        "WHERE Name=@ExactName OR Name LIKE @PrefixName " &
                        "ORDER BY CASE WHEN Name=@ExactName THEN 0 ELSE 1 END, ID", con)

                        nameCmd.CommandTimeout = 3
                        nameCmd.Parameters.Add("@ExactName", SqlDbType.NVarChar, 200).Value = searchValue
                        nameCmd.Parameters.Add("@PrefixName", SqlDbType.NVarChar, 201).Value = searchValue & "%"

                        Using da As New SqlDataAdapter(nameCmd)
                            da.Fill(resultTable)
                        End Using
                    End Using

                    ' Fallback for a name fragment that is not at the beginning of Name.
                    If resultTable.Rows.Count = 0 Then
                        Using containsCmd As New SqlCommand(
                            "SELECT TOP 50 ID, Name, Phone, HomeAddress " &
                            "FROM mobile WITH (NOLOCK) WHERE Name LIKE @ContainsName ORDER BY ID", con)

                            containsCmd.CommandTimeout = 3
                            containsCmd.Parameters.Add("@ContainsName", SqlDbType.NVarChar, 202).Value =
                                "%" & searchValue & "%"

                            Using da As New SqlDataAdapter(containsCmd)
                                da.Fill(resultTable)
                            End Using
                        End Using
                    End If
                End If
            End Using

            If resultTable.Rows.Count = 0 Then
                ShowError("No crew record was found in the mobile table.")
                Return
            End If

            If resultTable.Rows.Count = 1 Then
                PopulateCrewSearchResult(resultTable.Rows(0))
                pnlCrewSearchMatches.Visible = False
            Else
                gvCrewSearchMatches.DataSource = resultTable
                gvCrewSearchMatches.DataBind()
                pnlCrewSearchMatches.Visible = True
                ClearCrewSearchResult()
            End If

            HideMessage()

            ScriptManager.RegisterStartupScript(
                updCrewDirectorySearch,
                updCrewDirectorySearch.GetType(),
                "OpenCrewSearch_" & DateTime.Now.Ticks.ToString(),
                "openCrewSearchPopup();",
                True
            )

            updCrewDirectorySearch.Update()

        Catch ex As SqlException
            If ex.Number = 1222 OrElse ex.Number = -2 Then
                ShowError("Crew search is busy. Please try again.")
            Else
                ShowError("Unable to search the mobile table: " & ex.Message)
            End If
        Catch ex As Exception
            ShowError("Unable to search the mobile table: " & ex.Message)
        End Try

    End Sub


    Private Sub PopulateCrewSearchResult(ByVal row As DataRow)

        If row Is Nothing Then
            Return
        End If

        txtCrewSearchID.Text =
            SafeDatabaseString(row("ID"))

        txtCrewSearchName.Text =
            SafeDatabaseString(row("Name")).
                Replace("?", "").
                Replace("*", "")

        txtCrewSearchPhone.Text =
            SafeDatabaseString(row("Phone"))

        txtCrewSearchAddress.Text =
            SafeDatabaseString(row("HomeAddress"))

    End Sub


    Protected Sub gvCrewSearchMatches_RowCommand(ByVal sender As Object,
                                                 ByVal e As GridViewCommandEventArgs) Handles gvCrewSearchMatches.RowCommand

        If e.CommandName <> "SelectCrew" Then
            Return
        End If

        If IsTransportationUser() Then
            ShowError("Crew directory search is not permitted for Transportation Officers.")
            Return
        End If

        Dim crewID As Integer

        If Not Integer.TryParse(
            Convert.ToString(e.CommandArgument),
            crewID
        ) Then
            ShowError("Invalid crew selection.")
            Return
        End If

        Try

            Dim dt As New DataTable()

            Using con As New SqlConnection(ConnectionString)

                Using cmd As New SqlCommand(
                    "SELECT TOP 1 ID, Name, Phone, HomeAddress " &
                    "FROM mobile WHERE ID=@ID",
                    con
                )

                    cmd.Parameters.Add(
                        "@ID",
                        SqlDbType.Int
                    ).Value = crewID

                    Using da As New SqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using

                End Using

            End Using

            If dt.Rows.Count = 0 Then
                ShowError("The selected crew record was not found.")
                Return
            End If

            PopulateCrewSearchResult(
                dt.Rows(0)
            )

            pnlCrewSearchMatches.Visible = False
            gvCrewSearchMatches.DataSource = Nothing
            gvCrewSearchMatches.DataBind()

            HideMessage()

            ScriptManager.RegisterStartupScript(
                updCrewDirectorySearch,
                updCrewDirectorySearch.GetType(),
                "OpenSelectedCrewSearch_" & DateTime.Now.Ticks.ToString(),
                "openCrewSearchPopup();",
                True
            )

            updCrewDirectorySearch.Update()

        Catch ex As Exception

            ShowError(
                "Unable to load the selected crew record: " &
                ex.Message
            )

        End Try

    End Sub


    Private Sub ClearCrewSearchResult()
        txtCrewSearchID.Text = ""
        txtCrewSearchName.Text = ""
        txtCrewSearchPhone.Text = ""
        txtCrewSearchAddress.Text = ""
    End Sub

    Private Sub LoadCrewDirectoryDetails(ByVal con As SqlConnection, ByVal transaction As SqlTransaction, ByVal item As ImportedRosterRow)
        Dim sql As String = "SELECT TOP 1 Name, Phone, HomeAddress, areaa FROM mobile WHERE ID = @CrewID"

        Using cmd As New SqlCommand(sql, con, transaction)
            cmd.Parameters.Add("@CrewID", SqlDbType.Int).Value = item.CrewID

            Using reader As SqlDataReader = cmd.ExecuteReader()
                If reader.Read() Then
                    item.ArabicName = SafeDatabaseString(reader("Name")).Replace("?", "").Replace("*", "")
                    item.Mobile = SafeDatabaseString(reader("Phone"))
                    item.Address = SafeDatabaseString(reader("HomeAddress"))
                    Integer.TryParse(SafeDatabaseString(reader("areaa")), item.Area)
                Else
                    item.ArabicName = "No Data"
                    item.Mobile = "No Data"
                    item.Address = "No Data"
                    item.Area = 10
                End If
            End Using
        End Using
    End Sub

    Private Function CalculateImportedBriefingTime(ByVal pickupTimeText As String, ByVal flightText As String) As String
        Dim pickupTime As TimeSpan

        If Not TryParseRosterTime(pickupTimeText, pickupTime) Then
            Return ""
        End If

        Return CalculateBriefingTime(pickupTime, flightText).ToString("hh\:mm")
    End Function

    Private Sub InsertImportedRosterRow(ByVal con As SqlConnection, ByVal transaction As SqlTransaction, ByVal item As ImportedRosterRow, ByVal cfValue As Integer, ByVal rowNumber As Integer)
        Dim sql As String =
            "INSERT INTO FullRoster " &
            "(FDate, PickupTime, Flight, CID, CEnName, CMobile, CArName, CAdd, GPSCallTime, Bus, Driver, GPSNote, Area, BrfTime, ArrTime, DMnote, late, CF, RNum, isinsert, GPSOfficer, DM, TransOfficer, DAtee) " &
            "VALUES (@FDate, @PickupTime, @Flight, @CID, @CEnName, @CMobile, @CArName, @CAdd, @GPSCallTime, @Bus, @Driver, @GPSNote, @Area, @BrfTime, @ArrTime, @DMnote, @late, @CF, @RNum, @isinsert, @GPSOfficer, @DM, @TransOfficer, @DAtee)"

        Using cmd As New SqlCommand(sql, con, transaction)
            cmd.Parameters.Add("@FDate", SqlDbType.NVarChar, 50).Value = item.FlightDate.ToString("dd/MM/yyyy")
            cmd.Parameters.Add("@PickupTime", SqlDbType.NVarChar, 50).Value = item.PickupTime
            cmd.Parameters.Add("@Flight", SqlDbType.NVarChar, 200).Value = item.Flight
            cmd.Parameters.Add("@CID", SqlDbType.Int).Value = item.CrewID
            cmd.Parameters.Add("@CEnName", SqlDbType.NVarChar, 200).Value = item.EnglishName
            cmd.Parameters.Add("@CMobile", SqlDbType.NVarChar, 100).Value = item.Mobile
            cmd.Parameters.Add("@CArName", SqlDbType.NVarChar, 200).Value = item.ArabicName
            cmd.Parameters.Add("@CAdd", SqlDbType.NVarChar, 300).Value = item.Address
            cmd.Parameters.Add("@GPSCallTime", SqlDbType.NVarChar, 50).Value = ""
            cmd.Parameters.Add("@Bus", SqlDbType.NVarChar, 100).Value = ""
            cmd.Parameters.Add("@Driver", SqlDbType.NVarChar, 100).Value = ""
            cmd.Parameters.Add("@GPSNote", SqlDbType.NVarChar, -1).Value = item.GPSNote
            cmd.Parameters.Add("@Area", SqlDbType.Int).Value = item.Area
            cmd.Parameters.Add("@BrfTime", SqlDbType.NVarChar, 50).Value = item.BriefingTime
            cmd.Parameters.Add("@ArrTime", SqlDbType.NVarChar, 50).Value = ""
            cmd.Parameters.Add("@DMnote", SqlDbType.NVarChar, -1).Value = ""
            cmd.Parameters.Add("@late", SqlDbType.NVarChar, 50).Value = "00:00:00"
            cmd.Parameters.Add("@CF", SqlDbType.Int).Value = cfValue
            cmd.Parameters.Add("@RNum", SqlDbType.Int).Value = rowNumber
            cmd.Parameters.Add("@isinsert", SqlDbType.Int).Value = 0
            cmd.Parameters.Add("@GPSOfficer", SqlDbType.Int).Value = 0
            cmd.Parameters.Add("@DM", SqlDbType.Int).Value = 0
            cmd.Parameters.Add("@TransOfficer", SqlDbType.Int).Value = 0
            cmd.Parameters.Add("@DAtee", SqlDbType.DateTime).Value = item.FlightDate.Date

            cmd.ExecuteNonQuery()
        End Using
    End Sub

    ' Loader logging is optional and intentionally runs OUTSIDE the
    ' live-roster transaction. This prevents any loader-table trigger or
    ' logging error from completing/invalidating the roster SqlTransaction.
    Private Sub TryWriteLoaderLog(ByVal originalFileName As String)

        Try
            Dim userText As String =
                SafeDatabaseString(Session("UserName"))

            If userText = "" Then
                userText =
                    SafeDatabaseString(Session("username"))
            End If

            Dim sql As String =
                "INSERT INTO loader VALUES " &
                "(@LoadedAt, @LoadedBy, @FileName)"

            Using logConnection As New SqlConnection(ConnectionString)

                Using cmd As New SqlCommand(
                    sql,
                    logConnection
                )

                    cmd.Parameters.Add(
                        "@LoadedAt",
                        SqlDbType.DateTime
                    ).Value = DateTime.Now

                    cmd.Parameters.Add(
                        "@LoadedBy",
                        SqlDbType.NVarChar,
                        100
                    ).Value = userText

                    cmd.Parameters.Add(
                        "@FileName",
                        SqlDbType.NVarChar,
                        500
                    ).Value = originalFileName

                    logConnection.Open()
                    cmd.ExecuteNonQuery()

                End Using

            End Using

        Catch
            ' Logging is optional.
            ' Never fail a successfully published roster because of loader logging.
        End Try

    End Sub

    <Serializable()>
    Private Class ImportedRosterRow
        Public FlightDate As DateTime
        Public PickupTime As String
        Public Flight As String
        Public CrewID As Integer
        Public EnglishName As String
        Public Mobile As String
        Public ArabicName As String
        Public Address As String
        Public Area As Integer
        Public GPSNote As String
        Public BriefingTime As String
        Public ValidationStatus As String
        Public ValidationMessage As String
    End Class

    Private Class StagedRosterSummary
        Public BatchID As Guid
        Public RosterDate As DateTime
        Public TotalRows As Integer
        Public ValidRows As Integer
        Public WarningRows As Integer
        Public ErrorRows As Integer
        Public ExistingLiveRows As Integer
        Public SourceFileName As String
    End Class




    ' Reduce the DB photo before it is returned through PageMethods.
    ' This prevents JavaScriptSerializer maxJsonLength errors.
    Private Shared Function PrepareCrewCardPhoto(ByVal originalBytes As Byte()) As String
        If originalBytes Is Nothing OrElse originalBytes.Length = 0 Then
            Return ""
        End If

        Try
            Using inputStream As New System.IO.MemoryStream(originalBytes)
                Using originalImage As System.Drawing.Image = System.Drawing.Image.FromStream(inputStream)
                    Const maxWidth As Integer = 320
                    Const maxHeight As Integer = 320

                    Dim scale As Double = Math.Min(
                        CDbl(maxWidth) / CDbl(originalImage.Width),
                        CDbl(maxHeight) / CDbl(originalImage.Height)
                    )

                    If scale > 1.0R Then
                        scale = 1.0R
                    End If

                    Dim newWidth As Integer = Math.Max(1, CInt(Math.Round(originalImage.Width * scale)))
                    Dim newHeight As Integer = Math.Max(1, CInt(Math.Round(originalImage.Height * scale)))

                    Using resized As New System.Drawing.Bitmap(newWidth, newHeight, System.Drawing.Imaging.PixelFormat.Format24bppRgb)
                        Using graphics As System.Drawing.Graphics = System.Drawing.Graphics.FromImage(resized)
                            graphics.Clear(System.Drawing.Color.White)
                            graphics.CompositingQuality = System.Drawing.Drawing2D.CompositingQuality.HighQuality
                            graphics.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic
                            graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.HighQuality
                            graphics.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality
                            graphics.DrawImage(originalImage, 0, 0, newWidth, newHeight)
                        End Using

                        Using outputStream As New System.IO.MemoryStream()
                            Dim jpegCodec As System.Drawing.Imaging.ImageCodecInfo = Nothing

                            For Each codec As System.Drawing.Imaging.ImageCodecInfo In System.Drawing.Imaging.ImageCodecInfo.GetImageEncoders()
                                If codec.FormatID = System.Drawing.Imaging.ImageFormat.Jpeg.Guid Then
                                    jpegCodec = codec
                                    Exit For
                                End If
                            Next

                            If jpegCodec IsNot Nothing Then
                                Using encoderParams As New System.Drawing.Imaging.EncoderParameters(1)
                                    encoderParams.Param(0) =
                                        New System.Drawing.Imaging.EncoderParameter(System.Drawing.Imaging.Encoder.Quality, 72L)
                                    resized.Save(outputStream, jpegCodec, encoderParams)
                                End Using
                            Else
                                resized.Save(outputStream, System.Drawing.Imaging.ImageFormat.Jpeg)
                            End If

                            Dim smallBytes As Byte() = outputStream.ToArray()

                            If smallBytes.Length > 350000 Then
                                Return ""
                            End If

                            Return "data:image/jpeg;base64," &
                                   Convert.ToBase64String(smallBytes)
                        End Using
                    End Using
                End Using
            End Using
        Catch
            ' System.Drawing is Windows-only: send the original photo if it is small enough
            If originalBytes.Length <= 350000 Then Return "data:image/jpeg;base64," & Convert.ToBase64String(originalBytes)
            Return ""
        End Try
    End Function

    ' Data returned to the roster page for the Crew Information Card.
    ' Fields are used instead of auto-properties for maximum compatibility
    ' with the ASP.NET JavaScriptSerializer used by PageMethods.
    Public Class CrewCardInfo
        Public CrewID As Integer
        Public EnglishName As String
        Public ArabicName As String
        Public Mobile As String
        Public Address As String
        Public Latitude As String
        Public Longitude As String
        Public HasLocation As Boolean
        Public PhotoDataUrl As String
        Public ShowMobile As Boolean
    End Class

    ' Crew Card is opened only by double-clicking the Crew ID on TMS.aspx.
    ' No Area is returned or displayed.
    <WebMethod(EnableSession:=True)>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Shared Function GetCrewHoverCard(ByVal crewID As String) As CrewCardInfo
        TmsAnnouncementStore.RequireAcknowledged()
        Dim parsedCrewID As Integer = 0

        If Not Integer.TryParse(Convert.ToString(crewID).Trim(), parsedCrewID) OrElse parsedCrewID <= 0 Then
            Throw New ApplicationException("A valid Crew ID is required.")
        End If

        If Not SharedCanViewCrewCard() Then
            Throw New UnauthorizedAccessException("Crew Card access is not permitted for the current user.")
        End If

        Dim setting As ConnectionStringSettings = ConfigurationManager.ConnectionStrings("constr")
        If setting Is Nothing Then
            Throw New ApplicationException("Connection string 'constr' was not found in Web.config.")
        End If

        Dim result As New CrewCardInfo()
        result.CrewID = parsedCrewID
        result.EnglishName = ""
        result.ArabicName = ""
        result.Mobile = ""
        result.Address = ""
        result.Latitude = ""
        result.Longitude = ""
        result.HasLocation = False
        result.PhotoDataUrl = ""
        result.ShowMobile = (SharedPermission() = PER_ADMIN OrElse SharedPermission() = PER_CONTROL_ROOM OrElse SharedPermission() = PER_SUPER_CONTROL_ROOM)

        Using con As New SqlConnection(setting.ConnectionString)
            con.Open()

            ' Do not let a blocked lookup hold the operations screen.
            Using lockCmd As New SqlCommand("SET LOCK_TIMEOUT 1500;", con)
                lockCmd.CommandTimeout = 2
                lockCmd.ExecuteNonQuery()
            End Using

            ' 1) FAST lookup from mobile by the exact Crew ID.
            ' ID equality can use the existing ID index/key and avoids LIKE/CONVERT scans.
            Try
                Using cmd As New SqlCommand(
                    "SELECT TOP 1 " &
                    "LTRIM(RTRIM(ISNULL(Name,N''))) AS CrewName," &
                    "LTRIM(RTRIM(ISNULL(Phone,N''))) AS Phone," &
                    "LTRIM(RTRIM(ISNULL(HomeAddress,N''))) AS HomeAddress," &
                    "xloc,yloc " &
                    "FROM mobile WITH (NOLOCK) WHERE ID=@ID", con)

                    cmd.CommandTimeout = 3
                    cmd.Parameters.Add("@ID", SqlDbType.Int).Value = parsedCrewID

                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        If reader.Read() Then
                            result.EnglishName = Convert.ToString(reader("CrewName")).Trim()
                            result.Address = Convert.ToString(reader("HomeAddress")).Trim()

                            If result.ShowMobile Then
                                result.Mobile = Convert.ToString(reader("Phone")).Trim()
                            End If

                            Dim longitude As Decimal = 0D
                            Dim latitude As Decimal = 0D
                            Dim longitudeOk As Boolean = False
                            Dim latitudeOk As Boolean = False

                            If reader("xloc") IsNot DBNull.Value Then
                                longitudeOk = Decimal.TryParse(
                                    Convert.ToString(reader("xloc")),
                                    NumberStyles.Any,
                                    CultureInfo.InvariantCulture,
                                    longitude)
                            End If

                            If reader("yloc") IsNot DBNull.Value Then
                                latitudeOk = Decimal.TryParse(
                                    Convert.ToString(reader("yloc")),
                                    NumberStyles.Any,
                                    CultureInfo.InvariantCulture,
                                    latitude)
                            End If

                            If longitudeOk AndAlso latitudeOk AndAlso
                               longitude >= -180D AndAlso longitude <= 180D AndAlso
                               latitude >= -90D AndAlso latitude <= 90D Then
                                result.Longitude = longitude.ToString("0.##########", CultureInfo.InvariantCulture)
                                result.Latitude = latitude.ToString("0.##########", CultureInfo.InvariantCulture)
                                result.HasLocation = True
                            End If
                        End If
                    End Using
                End Using
            Catch ex As SqlException
                ' FullRoster below can still provide the card when mobile is temporarily busy.
            End Try

            ' 2) Fill English/Arabic name and address from the latest roster record.
            ' This also covers a crew member not yet available in mobile.
            Try
                Using cmd As New SqlCommand(
                    "SELECT TOP 1 " &
                    "LTRIM(RTRIM(ISNULL(CEnName,N''))) AS CEnName," &
                    "LTRIM(RTRIM(ISNULL(CArName,N''))) AS CArName," &
                    "LTRIM(RTRIM(ISNULL(CMobile,N''))) AS CMobile," &
                    "LTRIM(RTRIM(ISNULL(CAdd,N''))) AS CAdd " &
                    "FROM FullRoster WITH (NOLOCK) WHERE CID=@CID ORDER BY RID DESC", con)

                    cmd.CommandTimeout = 3
                    cmd.Parameters.Add("@CID", SqlDbType.Int).Value = parsedCrewID

                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        If reader.Read() Then
                            Dim rosterEnglish As String = Convert.ToString(reader("CEnName")).Trim()
                            Dim rosterArabic As String = Convert.ToString(reader("CArName")).Trim()
                            Dim rosterAddress As String = Convert.ToString(reader("CAdd")).Trim()

                            If rosterEnglish <> "" AndAlso rosterEnglish <> "****" Then
                                result.EnglishName = rosterEnglish
                            End If

                            result.ArabicName = rosterArabic

                            If rosterAddress <> "" Then
                                result.Address = rosterAddress
                            End If

                            If result.ShowMobile AndAlso result.Mobile = "" Then
                                result.Mobile = Convert.ToString(reader("CMobile")).Trim()
                            End If
                        End If
                    End Using
                End Using
            Catch ex As SqlException
                ' Return whatever was already loaded from mobile.
            End Try

            ' 3) Picture is optional. A missing/busy CrewImages table never blocks the card.
            Try
                Using cmd As New SqlCommand(
                    "SELECT TOP 1 CrewImage FROM CrewImages WITH (NOLOCK) WHERE CrewID=@CrewID", con)
                    cmd.CommandTimeout = 2
                    cmd.Parameters.Add("@CrewID", SqlDbType.Int).Value = parsedCrewID

                    Dim value As Object = cmd.ExecuteScalar()
                    If value IsNot Nothing AndAlso value IsNot DBNull.Value Then
                        Dim bytes As Byte() = TryCast(value, Byte())
                        If bytes IsNot Nothing AndAlso bytes.Length > 0 Then
                            result.PhotoDataUrl = PrepareCrewCardPhoto(bytes)
                        End If
                    End If
                End Using
            Catch
                result.PhotoDataUrl = ""
            End Try
        End Using

        Return result
    End Function

    ' Data returned to the roster page for the selected crew location.
    Public Class CrewLocationInfo
        Public CrewID As Integer
        Public CrewName As String
        Public Address As String
        Public Latitude As Decimal
        Public Longitude As Decimal
    End Class


    ' Returns the exact crew coordinates stored in the mobile table.
    ' mobile.xloc = longitude and mobile.yloc = latitude.
    <WebMethod(EnableSession:=True)>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Shared Function GetCrewLocation(ByVal crewID As String) As CrewLocationInfo
        TmsAnnouncementStore.RequireAcknowledged()

        Dim parsedCrewID As Integer

        If Not Integer.TryParse(
            Convert.ToString(crewID).Trim(),
            parsedCrewID
        ) Then
            Throw New ApplicationException(
                "A valid Crew ID is required."
            )
        End If

        RequireSharedFullRosterPermission()

        Dim setting As ConnectionStringSettings =
            ConfigurationManager.ConnectionStrings("constr")

        If setting Is Nothing Then
            Throw New ApplicationException(
                "Connection string 'constr' was not found in Web.config."
            )
        End If

        Using con As New SqlConnection(setting.ConnectionString)

            Using cmd As New SqlCommand(
                "SELECT TOP 1 " &
                "ID, " &
                "LTRIM(RTRIM(ISNULL(Name,N''))) AS CrewName, " &
                "LTRIM(RTRIM(ISNULL(HomeAddress,N''))) AS HomeAddress, " &
                "xloc AS Longitude, " &
                "yloc AS Latitude " &
                "FROM mobile " &
                "WHERE ID=@CrewID",
                con
            )

                cmd.Parameters.Add(
                    "@CrewID",
                    SqlDbType.Int
                ).Value = parsedCrewID

                con.Open()

                Using reader As SqlDataReader =
                    cmd.ExecuteReader()

                    If Not reader.Read() Then
                        Return Nothing
                    End If

                    If reader("Longitude") Is DBNull.Value OrElse
                       reader("Latitude") Is DBNull.Value Then
                        Return Nothing
                    End If

                    Dim longitude As Decimal
                    Dim latitude As Decimal

                    If Not Decimal.TryParse(
                        Convert.ToString(reader("Longitude")),
                        System.Globalization.NumberStyles.Any,
                        System.Globalization.CultureInfo.InvariantCulture,
                        longitude
                    ) Then
                        If Not Decimal.TryParse(
                            Convert.ToString(reader("Longitude")),
                            longitude
                        ) Then
                            Return Nothing
                        End If
                    End If

                    If Not Decimal.TryParse(
                        Convert.ToString(reader("Latitude")),
                        System.Globalization.NumberStyles.Any,
                        System.Globalization.CultureInfo.InvariantCulture,
                        latitude
                    ) Then
                        If Not Decimal.TryParse(
                            Convert.ToString(reader("Latitude")),
                            latitude
                        ) Then
                            Return Nothing
                        End If
                    End If

                    If longitude < -180D OrElse
                       longitude > 180D OrElse
                       latitude < -90D OrElse
                       latitude > 90D Then
                        Return Nothing
                    End If

                    Dim result As New CrewLocationInfo()

                    result.CrewID = parsedCrewID
                    result.CrewName =
                        Convert.ToString(
                            reader("CrewName")
                        ).Trim()

                    result.Address =
                        Convert.ToString(
                            reader("HomeAddress")
                        ).Trim()

                    result.Longitude = longitude
                    result.Latitude = latitude

                    Return result

                End Using

            End Using

        End Using

    End Function


    ' Returns the locator URL without refreshing the roster page.
    <WebMethod(EnableSession:=True)>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Shared Function GetBusLocatorUrl(ByVal busNumber As String) As String
        TmsAnnouncementStore.RequireAcknowledged()

        busNumber =
            Convert.ToString(busNumber).Trim()

        If busNumber = "" Then
            Throw New ApplicationException(
                "The bus number is required."
            )
        End If

        RequireSharedBusPermission()

        Dim setting As ConnectionStringSettings =
            ConfigurationManager.ConnectionStrings("constr")

        If setting Is Nothing Then
            Throw New ApplicationException(
                "Connection string 'constr' was not found in Web.config."
            )
        End If

        Using con As New SqlConnection(setting.ConnectionString)

            Using cmd As New SqlCommand(
                "SELECT TOP 1 LTRIM(RTRIM(Locator)) " &
                "FROM locator " &
                "WHERE LTRIM(RTRIM(busnum)) = @BusNumber",
                con
            )

                cmd.Parameters.Add(
                    "@BusNumber",
                    SqlDbType.NVarChar,
                    100
                ).Value = busNumber

                con.Open()

                Dim result As Object =
                    cmd.ExecuteScalar()

                If result Is Nothing OrElse
                   result Is DBNull.Value Then
                    Return String.Empty
                End If

                Return Convert.ToString(result).Trim()

            End Using

        End Using

    End Function


    ' Opens the locator URL stored for the double-clicked bus number.
    Protected Sub btnOpenBusLocator_Click(ByVal sender As Object,
                                           ByVal e As EventArgs) Handles btnOpenBusLocator.Click

        HideMessage()

        Try
            Dim busNumber As String = If(hfLocatorBusNumber.Value, "").Trim()

            If busNumber = "" Then
                Throw New ApplicationException("The bus number is required.")
            End If

            Dim locatorUrl As String = ""

            Using con As New SqlConnection(ConnectionString)
                Using cmd As New SqlCommand(
                    "SELECT TOP 1 Locator " &
                    "FROM locator " &
                    "WHERE LTRIM(RTRIM(busnum))=@BusNumber",
                    con)

                    cmd.Parameters.Add(
                        "@BusNumber",
                        SqlDbType.NVarChar,
                        100).Value = busNumber

                    con.Open()

                    Dim result As Object = cmd.ExecuteScalar()

                    If result IsNot Nothing AndAlso result IsNot DBNull.Value Then
                        locatorUrl = Convert.ToString(result).Trim()
                    End If
                End Using
            End Using

            If locatorUrl = "" Then
                Throw New ApplicationException(
                    "No locator address was found for bus '" & busNumber & "'.")
            End If

            Dim script As String =
                "window.open('" &
                HttpUtility.JavaScriptStringEncode(locatorUrl) &
                "','BusLocatorWindow');" &
                "resumeRosterUpdate();"

            ScriptManager.RegisterStartupScript(
                Me,
                Me.GetType(),
                "OpenBusLocator_" & Guid.NewGuid().ToString("N"),
                script,
                True)

        Catch ex As Exception
            ScriptManager.RegisterStartupScript(
                Me,
                Me.GetType(),
                "CloseEmptyLocator_" & Guid.NewGuid().ToString("N"),
                "try{var w=window.open('','BusLocatorWindow');if(w){w.close();}}catch(e){}resumeRosterUpdate();",
                True)

            ShowError("Unable to open bus locator: " & ex.Message)
        Finally
            hfLocatorBusNumber.Value = ""
        End Try

    End Sub


    Protected Sub btnLogout_Click(ByVal sender As Object,
                                  ByVal e As EventArgs) Handles btnLogout.Click

        ' Remove all TMS authentication/session information.
        Session.Clear()
        Session.Abandon()

        ' Prevent the authenticated TMS page from being reused from cache.
        Response.Cache.SetCacheability(HttpCacheability.NoCache)
        Response.Cache.SetNoStore()
        Response.Cache.SetExpires(DateTime.UtcNow.AddYears(-1))

        Response.Redirect("login.aspx", False)
        Context.ApplicationInstance.CompleteRequest()

    End Sub



    <WebMethod(EnableSession:=True)>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Shared Function MarkPickupEmailSent(ByVal rosterRID As Integer) As String
        TmsAnnouncementStore.RequireAcknowledged()

        RequireSharedFullRosterPermission()

        If rosterRID <= 0 Then
            Throw New ArgumentException("Invalid roster RID.")
        End If

        Dim setting As ConnectionStringSettings =
            ConfigurationManager.ConnectionStrings("constr")

        If setting Is Nothing Then
            Throw New ApplicationException(
                "Connection string 'constr' was not found."
            )
        End If

        Using con As New SqlConnection(setting.ConnectionString)

            con.Open()

            Dim sql As String =
                "UPDATE FullRoster " &
                "SET CEnName = CASE " &
                "WHEN CHARINDEX(NCHAR(9993), ISNULL(CEnName,N'')) > 0 THEN CEnName " &
                "WHEN RIGHT(RTRIM(ISNULL(CEnName,N'')),4)=N' (?)' " &
                "THEN LEFT(RTRIM(ISNULL(CEnName,N'')), " &
                "LEN(RTRIM(ISNULL(CEnName,N'')))-4) + N' ' + NCHAR(9993) " &
                "ELSE LEFT(RTRIM(ISNULL(CEnName,N'')),46) + N' ' + NCHAR(9993) END " &
                "WHERE RID=@RID; " &
                "SELECT LTRIM(RTRIM(ISNULL(CEnName,N''))) " &
                "FROM FullRoster WHERE RID=@RID;"

            Using cmd As New SqlCommand(sql, con)

                cmd.Parameters.Add(
                    "@RID",
                    SqlDbType.Int
                ).Value = rosterRID

                Dim result As Object =
                    cmd.ExecuteScalar()

                If result Is Nothing OrElse
                   result Is DBNull.Value Then
                    Throw New ApplicationException(
                        "The roster record was not found."
                    )
                End If

                Return Convert.ToString(result).Trim()

            End Using

        End Using

    End Function


End Class





