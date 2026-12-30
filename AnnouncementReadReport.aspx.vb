Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.IO
Imports System.Configuration

Partial Class AnnouncementReadReport
    Inherits System.Web.UI.Page

    Private ReadOnly conStr As String = ConfigurationManager.ConnectionStrings("constr").ConnectionString

    Public Overrides Sub VerifyRenderingInServerForm(ByVal control As Control)
    End Sub

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load

        If Not IsPostBack Then

            If IsAdmin() Then
                pnlReport.Visible = True
                pnlAccessDenied.Visible = False
                LoadReport()
            Else
                pnlReport.Visible = False
                pnlAccessDenied.Visible = True
            End If

        End If

    End Sub

    Private Function IsAdmin() As Boolean

        If Session("Permission") IsNot Nothing Then
            Return Session("Permission").ToString().Trim() = "3"
        End If

        Return False

    End Function

    Private Sub LoadReport()

        Dim dt As New DataTable()

        Using con As New SqlConnection(conStr)

            Dim sql As String =
                "SELECT A.AnnouncementID, " &
                "A.Title, " &
                "A.CreatedDate AS AnnouncementDate, " &
                "R.UserID, " &
                "R.UserName, " &
                "R.ReadDate " &
                "FROM MovementAnnouncements A " &
                "INNER JOIN MovementAnnouncementReads R ON R.AnnouncementID = A.AnnouncementID " &
                "WHERE 1=1 "

            If txtAnnouncementID.Text.Trim() <> "" Then
                sql &= "AND A.AnnouncementID = @AnnouncementID "
            End If

            If txtUserSearch.Text.Trim() <> "" Then
                sql &= "AND (R.UserID LIKE @UserSearch OR R.UserName LIKE @UserSearch) "
            End If

            sql &= "ORDER BY A.CreatedDate DESC, R.ReadDate DESC"

            Using cmd As New SqlCommand(sql, con)

                If txtAnnouncementID.Text.Trim() <> "" Then
                    cmd.Parameters.AddWithValue("@AnnouncementID", Convert.ToInt32(txtAnnouncementID.Text.Trim()))
                End If

                If txtUserSearch.Text.Trim() <> "" Then
                    cmd.Parameters.AddWithValue("@UserSearch", "%" & txtUserSearch.Text.Trim() & "%")
                End If

                Using da As New SqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using

            End Using

        End Using

        gvReport.DataSource = dt
        gvReport.DataBind()

    End Sub

    Protected Sub btnSearch_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnSearch.Click
        If IsAdmin() Then
            LoadReport()
        End If
    End Sub

    Protected Sub btnExcel_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnExcel.Click

        If Not IsAdmin() Then Exit Sub

        LoadReport()

        Response.Clear()
        Response.Buffer = True
        Response.AddHeader("content-disposition", "attachment;filename=AnnouncementReadReport.xls")
        Response.Charset = ""
        Response.ContentType = "application/vnd.ms-excel"
        Response.Write("<meta http-equiv='Content-Type' content='text/html; charset=utf-8' />")
        Response.Write("<style> td { mso-number-format:\@; } </style>")

        Using sw As New StringWriter()
            Using hw As New HtmlTextWriter(sw)

                gvReport.RenderControl(hw)

                Response.Output.Write(sw.ToString())
                Response.Flush()
                Response.End()

            End Using
        End Using

    End Sub

End Class
