Imports System
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Configuration
Imports System.Web
Imports System.Web.UI

Partial Public Class BusLocator
    Inherits System.Web.UI.Page

    Private Const PER_ADMIN As Integer = 3
    Private Const GLOBAL_LOCATOR_KEY As String = "9999"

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

        Response.ContentEncoding = System.Text.Encoding.UTF8
        Response.Charset = "utf-8"

        If Session("UserID") Is Nothing OrElse Session("per") Is Nothing Then
            Response.Redirect("login.aspx", False)
            Context.ApplicationInstance.CompleteRequest()
            Return
        End If

        If Not CanUseBusLocator() Then
            Response.StatusCode = 403
            Response.TrySkipIisCustomErrors = True
            lblMessage.Text =
                "Access denied. Bus Locator permission is required."
            Return
        End If

        If IsPostBack Then
            Return
        End If

        Try
            Dim locatorUrl As String =
                GetGlobalBusLocatorUrl()

            If locatorUrl = "" Then
                lblMessage.Text =
                    "The All Bus Locator link has not been configured yet."
                Return
            End If

            If Not IsAllowedLocatorUrl(locatorUrl) Then
                lblMessage.Text =
                    "The configured Bus Locator URL is not valid."
                Return
            End If

            Response.Redirect(locatorUrl, False)
            Context.ApplicationInstance.CompleteRequest()

        Catch ex As Exception
            lblMessage.Text =
                "Unable to open the Bus Locator: " &
                Server.HtmlEncode(ex.Message)
        End Try

    End Sub

    ' Admin always has access. Other users require BusLocatorAccess=1.
    Private Function CanUseBusLocator() As Boolean

        Dim permissionValue As Integer = 0
        Integer.TryParse(
            Convert.ToString(Session("per")),
            permissionValue)

        If permissionValue = PER_ADMIN Then
            Return True
        End If

        Dim userID As Integer = 0

        If Not Integer.TryParse(
            Convert.ToString(Session("UserID")),
            userID) Then

            Return False
        End If

        Using con As New SqlConnection(ConnectionString)

            con.Open()

            Using columnCmd As New SqlCommand(
                "SELECT CASE " &
                "WHEN COL_LENGTH('userr','BusLocatorAccess') IS NULL " &
                "THEN 0 ELSE 1 END",
                con)

                If Convert.ToInt32(
                    columnCmd.ExecuteScalar()) <> 1 Then

                    Return False
                End If
            End Using

            Using cmd As New SqlCommand(
                "SELECT TOP 1 ISNULL(BusLocatorAccess,0) " &
                "FROM [userr] WHERE ID=@ID",
                con)

                cmd.Parameters.Add(
                    "@ID",
                    SqlDbType.Int).Value = userID

                Dim value As Object =
                    cmd.ExecuteScalar()

                If value Is Nothing OrElse
                   value Is DBNull.Value Then

                    Return False
                End If

                Return Convert.ToBoolean(value)
            End Using

        End Using

    End Function

    ' Reads the single fleet-wide locator link.
    ' The existing locator table is reused with busnum='9999'.
    Private Function GetGlobalBusLocatorUrl() As String

        Using con As New SqlConnection(ConnectionString)

            Using cmd As New SqlCommand(
                "SELECT TOP 1 LTRIM(RTRIM(ISNULL(Locator,N''))) " &
                "FROM locator " &
                "WHERE UPPER(LTRIM(RTRIM(ISNULL(busnum,N''))))=@BusNumber",
                con)

                cmd.Parameters.Add(
                    "@BusNumber",
                    SqlDbType.NVarChar,
                    100).Value = GLOBAL_LOCATOR_KEY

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

    ' Allows only normal web locator links.
    Private Function IsAllowedLocatorUrl(ByVal url As String) As Boolean

        Dim parsed As Uri = Nothing

        If Not Uri.TryCreate(
            url,
            UriKind.Absolute,
            parsed) Then

            Return False
        End If

        Return parsed.Scheme = Uri.UriSchemeHttp OrElse
               parsed.Scheme = Uri.UriSchemeHttps

    End Function

End Class
