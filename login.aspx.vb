Imports System
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Configuration
Imports System.Drawing

Partial Class _Default
    Inherits System.Web.UI.Page

    Private ReadOnly Property ConnectionString As String
        Get
            Dim setting As ConnectionStringSettings =
                ConfigurationManager.ConnectionStrings("constr")

            If setting Is Nothing Then
                Throw New ApplicationException(
                    "Connection string 'constr' was not found in Web.config."
                )
            End If

            Return setting.ConnectionString
        End Get
    End Property


    Protected Sub Page_Load(ByVal sender As Object,
                            ByVal e As EventArgs) Handles Me.Load

        Response.ContentEncoding =
            System.Text.Encoding.UTF8

        Response.Charset = "utf-8"

        If Not IsPostBack Then

            Label1.Text = String.Empty
            TextBox1.Focus()

        End If

    End Sub


    Protected Sub ImageButton1_Click(
        ByVal sender As Object,
        ByVal e As ImageClickEventArgs
    ) Handles ImageButton1.Click

        Label1.Text = String.Empty
        Label1.ForeColor = Color.Red

        Dim loginValue As String =
            Convert.ToString(TextBox1.Text).Trim()

        Dim passwordValue As String =
            Convert.ToString(TextBox2.Text).Trim()

        If loginValue = String.Empty Then

            Label1.Text = "Please enter your username."
            TextBox1.Focus()
            Return

        End If

        If passwordValue = String.Empty Then

            Label1.Text = "Please enter your password."
            TextBox2.Focus()
            Return

        End If

        Try

            Dim userData As DataRow =
                ValidateUser(
                    loginValue,
                    passwordValue
                )

            If userData Is Nothing Then

                Label1.Text =
                    "Invalid username or password."

                TextBox2.Text = String.Empty
                TextBox2.Focus()

                Return

            End If

            If userData("per") IsNot DBNull.Value AndAlso Convert.ToInt32(userData("per")) = 6 Then
                Label1.Text = "This account is for the mobile app only."
                TextBox2.Text = String.Empty
                TextBox2.Focus()
                Return
            End If

            CreateUserSession(userData)

            Response.Redirect(
                "TMS.aspx",
                False
            )

            Context.ApplicationInstance.CompleteRequest()

        Catch ex As Exception

            Label1.Text =
                "Login error: " &
                Server.HtmlEncode(ex.Message)

        End Try

    End Sub


    Private Function ValidateUser(
        ByVal loginValue As String,
        ByVal passwordValue As String
    ) As DataRow

        Dim dt As New DataTable()

        Dim numericUserID As Integer = 0

        Dim isNumericID As Boolean =
            Integer.TryParse(
                loginValue,
                numericUserID
            )

        Dim sql As String =
            "SELECT TOP 1 " &
            "    ID, " &
            "    Name, " &
            "    ttime, " &
            "    per, " &
            "    [Password], " &
            "    Office " &
            "FROM userr " &
            "WHERE " &
            "( " &
            "    LTRIM(RTRIM(ISNULL(Name, ''))) = @LoginName " &
            "    OR " &
            "    (@UseUserID = 1 AND ID = @UserID) " &
            ") " &
            "AND LTRIM(RTRIM(ISNULL([Password], ''))) = @Password"

        Using con As New SqlConnection(ConnectionString)

            Using cmd As New SqlCommand(sql, con)

                cmd.Parameters.Add(
                    "@LoginName",
                    SqlDbType.NVarChar,
                    100
                ).Value = loginValue

                cmd.Parameters.Add(
                    "@Password",
                    SqlDbType.NVarChar,
                    50
                ).Value = passwordValue

                cmd.Parameters.Add(
                    "@UseUserID",
                    SqlDbType.Bit
                ).Value = isNumericID

                cmd.Parameters.Add(
                    "@UserID",
                    SqlDbType.Int
                ).Value =
                    If(
                        isNumericID,
                        numericUserID,
                        -1
                    )

                Using adapter As New SqlDataAdapter(cmd)
                    adapter.Fill(dt)
                End Using

            End Using

        End Using

        If dt.Rows.Count = 0 Then
            Return Nothing
        End If

        Return dt.Rows(0)

    End Function


    Private Sub CreateUserSession(
        ByVal userData As DataRow
    )

        Session.Clear()

        Session("UserID") =
            Convert.ToInt32(
                userData("ID")
            )

        Session("UserName") =
            Convert.ToString(
                userData("Name")
            ).Trim()

        Session("DisplayName") =
            Convert.ToString(
                userData("Name")
            ).Trim()

        If userData("per") Is DBNull.Value Then
            Session("per") = 0
        Else
            Session("per") =
                Convert.ToInt32(
                    userData("per")
                )
        End If

        If userData("Office") Is DBNull.Value Then
            Session("Office") = 0
        Else
            Session("Office") =
                Convert.ToInt32(
                    userData("Office")
                )
        End If

        If userData("ttime") Is DBNull.Value Then
            Session("ttime") = String.Empty
        Else
            Session("ttime") =
                Convert.ToString(
                    userData("ttime")
                ).Trim()
        End If

        Session("LoginTime") =
            DateTime.Now

        Session.Timeout = 525600

    End Sub

End Class