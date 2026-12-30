Imports System
Imports System.Data
Imports System.Web
Imports System.Globalization
Partial Class TmsAnnouncementRequired
    Inherits System.Web.UI.Page
    Protected Overrides Sub OnInit(ByVal e As EventArgs)
        If TmsAnnouncementStore.UserID() = 0 Then Response.Redirect("login.aspx", True)
        If TmsAnnouncementStore.ViewingAs() Then Response.Redirect("TMS.aspx", True)
        ViewStateUserKey = Session.SessionID & ":" & TmsAnnouncementStore.UserID().ToString()
        Response.Cache.SetNoStore()
        MyBase.OnInit(e)
    End Sub
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        If Not IsPostBack Then LoadNotice()
    End Sub
    Private Sub LoadNotice()
        Try
            Dim dt As DataTable = TmsAnnouncementStore.Pending()
            If dt.Rows.Count = 0 Then Response.Redirect("TMS.aspx", True)
            Dim r As DataRow = dt.Rows(0)
            ViewState("AnnouncementID") = Convert.ToInt32(r("AnnouncementID"))
            ViewState("CreatedDate") = Convert.ToDateTime(r("CreatedDate"))
            litName.Text = TmsAnnouncementStore.UserName()
            litTitle.Text = Convert.ToString(r("Title"))
            litMessage.Text = Convert.ToString(r("Message"))
            litMeta.Text = "تعميم رقم " & Convert.ToString(r("AnnouncementID")) & " | " & Convert.ToDateTime(r("CreatedDate")).ToString("dd/MM/yyyy HH:mm", CultureInfo.InvariantCulture) & " | " & Convert.ToString(r("CreatedBy"))
            litRemaining.Text = If(dt.Rows.Count > 1, "التعاميم المتبقية: " & dt.Rows.Count.ToString(), "")
            chkRead.Checked = False
            pnlNotice.Visible = True
            btnRetry.Visible = False
        Catch ex As System.Threading.ThreadAbortException
            Throw
        Catch ex As Exception
            ShowFailure()
        End Try
    End Sub
    Private Sub ShowFailure()
        pnlNotice.Visible = False
        btnRetry.Visible = True
        lblError.Text = "تعذر التحقق من التعاميم. يرجى إعادة المحاولة أو التواصل مع مسؤول النظام."
    End Sub
    Protected Sub ConfirmRead(ByVal sender As Object, ByVal e As EventArgs) Handles btnConfirm.Click
        If Not chkRead.Checked Then
            lblError.Text = "يرجى تأكيد قراءة التعميم أولاً."
            Return
        End If
        Try
            TmsAnnouncementStore.Confirm(Convert.ToInt32(ViewState("AnnouncementID")), Convert.ToDateTime(ViewState("CreatedDate")))
            Response.Redirect("TmsAnnouncementRequired.aspx", True)
        Catch ex As System.Threading.ThreadAbortException
            Throw
        Catch ex As Exception
            ShowFailure()
        End Try
    End Sub
    Protected Sub Retry(ByVal sender As Object, ByVal e As EventArgs) Handles btnRetry.Click
        Response.Redirect("TmsAnnouncementRequired.aspx", True)
    End Sub
End Class
