Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Configuration
Imports System.IO
Imports System.Web.UI

Partial Class UserActivityLog
    Inherits System.Web.UI.Page

    Dim cs As String = ConfigurationManager.ConnectionStrings("constr").ConnectionString

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load

        If Session("ID") Is Nothing Then
            Response.Redirect("login.aspx")
            Exit Sub
        End If

      
        If Not IsPostBack Then
            txtFromDate.Text = DateTime.Now.ToString("yyyy-MM-01")
            txtToDate.Text = DateTime.Now.ToString("yyyy-MM-dd")
            LoadLogs()
        End If

    End Sub

    Protected Sub btnSearch_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnSearch.Click
        gvLogs.PageIndex = 0
        If Not IsPostBack Then

            txtFromDate.Text = DateTime.Now.ToString("yyyy-MM-01")
            txtToDate.Text = DateTime.Now.ToString("yyyy-MM-dd")

            LoadLogs()

        End If

    End Sub

    Private Sub LoadLogs()

        Using con As New SqlConnection(cs)

            Dim sql As String =
                "SELECT LogID, UserID, UserName, ActionType, PageName, RecordID, Details, IPAddress, LogDate " &
                "FROM UserActivityLog " &
                "WHERE LogDate >= @FromDate " &
                "AND LogDate < DATEADD(DAY,1,@ToDate) " &
                "AND (@UserName='' OR UserName LIKE '%' + @UserName + '%') " &
                "AND (@ActionType='' OR ActionType=@ActionType) " &
                "ORDER BY LogDate DESC"

            Using cmd As New SqlCommand(sql, con)

                cmd.Parameters.AddWithValue("@FromDate", txtFromDate.Text)
                cmd.Parameters.AddWithValue("@ToDate", txtToDate.Text)
                cmd.Parameters.AddWithValue("@UserName", txtUser.Text.Trim())
                cmd.Parameters.AddWithValue("@ActionType", ddlAction.SelectedValue)

                Dim dt As New DataTable()
                Dim da As New SqlDataAdapter(cmd)

                da.Fill(dt)

                gvLogs.DataSource = dt
                gvLogs.DataBind()

                lblMsg.Text = "عدد الحركات: " & dt.Rows.Count.ToString()

            End Using

        End Using

    End Sub

    Protected Sub gvLogs_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        gvLogs.PageIndex = e.NewPageIndex
        LoadLogs()
    End Sub

    Protected Sub btnExport_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnExport.Click

        gvLogs.AllowPaging = False
        LoadLogs()

        Response.Clear()
        Response.Buffer = True
        Response.AddHeader("content-disposition", "attachment;filename=UserActivityLog.xls")
        Response.Charset = ""
        Response.ContentType = "application/vnd.ms-excel"
        Response.ContentEncoding = System.Text.Encoding.UTF8
        Response.BinaryWrite(System.Text.Encoding.UTF8.GetPreamble())

        Using sw As New StringWriter()
            Using hw As New HtmlTextWriter(sw)

                gvLogs.RenderControl(hw)

                Response.Output.Write(sw.ToString())
                Response.Flush()
                Response.End()

            End Using
        End Using

    End Sub

    Public Overrides Sub VerifyRenderingInServerForm(ByVal control As Control)
        'Required for Excel export
    End Sub

End Class