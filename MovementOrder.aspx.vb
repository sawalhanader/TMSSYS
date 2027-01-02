Imports System
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Configuration
Imports System.Globalization
Imports System.Web
Imports System.Web.UI

Partial Class MovementOrder
    Inherits System.Web.UI.Page
    Private ReadOnly conStr As String = ConfigurationManager.ConnectionStrings("constr").ConnectionString

    Private Function TmsAuthenticatedID() As Integer
        Dim uid As Integer
        Dim role As Integer
        If Not Integer.TryParse(Convert.ToString(Session("UserID")), uid) OrElse uid <= 0 Then Return 0
        If Not Integer.TryParse(Convert.ToString(Session("per")), role) Then Return 0
        If role <> 2 AndAlso role <> 3 AndAlso role <> 4 AndAlso role <> 5 Then Return 0
        If String.IsNullOrWhiteSpace(Convert.ToString(Session("UserName"))) Then Return 0
        Return uid
    End Function

    Private Sub StopOrderRequest(ByVal expired As Boolean)
        Response.Clear()
        Response.Cache.SetNoStore()
        Response.TrySkipIisCustomErrors = True
        Response.StatusCode = If(expired, 401, 403)
        Response.ContentType = "text/html; charset=utf-8"
        Response.ContentEncoding = System.Text.Encoding.UTF8
        Dim officer As String = ""
        If Not expired AndAlso TmsAuthenticatedID() > 0 Then officer = Convert.ToString(Session("UserName")).Trim()
        Dim identity As String = ""
        If officer <> "" Then identity = "<section class='identity'><h2 lang='ar' dir='rtl'>السيد مأمور النقليات</h2><div class='name'>" & Server.HtmlEncode(officer) & "</div></section>"
        Dim arTitle As String = If(expired, "انتهت جلسة الدخول", "يمنع الدخول المباشر إلى نظام أوامر الحركة")
        Dim arText As String = If(expired, "يرجى تسجيل الدخول إلى نظام إدارة النقليات مجدداً.", "يرجى استخدام تبويب أوامر الحركة داخل نظام إدارة النقليات (TMS).")
        Dim enTitle As String = If(expired, "Your TMS session has expired.", "Direct access to Movement Orders is restricted.")
        Dim enText As String = If(expired, "Please sign in to TMS again.", "Please use the Orders tab within TMS.")
        Response.Write("<!doctype html><html lang='en'><head><meta charset='utf-8'><meta name='viewport' content='width=device-width,initial-scale=1'><title>TMS | Access Restricted</title><style>" &
            "*{box-sizing:border-box}body{margin:0;background:#f5f6f8;color:#171717;font-family:Tahoma,Arial,sans-serif;min-height:100vh;display:flex;align-items:center;justify-content:center;padding:24px}main{width:100%;max-width:740px;background:#fff;border:1px solid #e7e7e7;border-radius:22px;padding:32px;text-align:center;box-shadow:0 12px 44px rgba(0,0,0,.06)}.shield{width:64px;height:64px;border-radius:50%;background:#fbe9eb;display:grid;place-items:center;margin:0 auto 16px;color:#a40000}h1{font-size:22px;margin:0 0 12px}.brand,.foot{color:#666;font-size:13px}.brand{letter-spacing:1px;padding-bottom:22px;border-bottom:1px solid #e5e5e5}.identity{padding:30px 0 34px}.identity h2{display:inline-block;margin:0 0 18px;color:#a40000;font-size:clamp(24px,5vw,40px);font-weight:900;border-bottom:6px double #a40000;padding-bottom:8px}.name{font-size:clamp(24px,5vw,44px);font-weight:800;overflow-wrap:anywhere}.notice{max-width:540px;margin:24px auto 16px;padding:20px;background:#f8f8f9;border-radius:14px;font-size:15px;line-height:1.9}.notice p{margin:10px 0}.notice hr{border:0;border-top:1px solid #ddd;margin:18px 0}.foot{margin-top:16px}@media(max-width:480px){body{padding:12px}main{padding:20px}.notice{padding:14px}}</style></head><body><main>" &
            "<div class='shield' aria-hidden='true'><svg width='32' height='32' viewBox='0 0 24 24' fill='none' stroke='currentColor' stroke-width='1.8' stroke-linecap='round' stroke-linejoin='round'><path d='M12 2l8 4v6c0 5-4 8-8 10-4-2-8-5-8-10V6z'/><path d='M12 8v5M12 16h.01'/></svg></div><h1>Access Restricted</h1><div class='brand'>ROYAL JORDANIAN | TMS</div>" & identity &
            "<section class='notice'><div lang='ar' dir='rtl'><strong>" & Server.HtmlEncode(arTitle) & "</strong><p>" & Server.HtmlEncode(arText) & "</p></div><hr><strong>" & Server.HtmlEncode(enTitle) & "</strong><p>" & Server.HtmlEncode(enText) & "</p></section><div class='foot'>&#128274; Authorized TMS access only</div></main></body></html>")
        Response.End()
    End Sub

    ' Normal browser navigation guard; not a substitute for authenticated authorization.
    ' Allow the normal TMS workflow, same-origin iframe loads, and same-origin postbacks/AJAX requests.
    Private Function IsSameOriginHost(ByVal candidate As Uri) As Boolean
        If candidate Is Nothing OrElse Request.Url Is Nothing Then Return False
        Return String.Equals(candidate.Host, Request.Url.Host, StringComparison.OrdinalIgnoreCase)
    End Function

    Private Function IsOrderWorkflowEntry() As Boolean
        Dim secFetchSite As String = Convert.ToString(Request.Headers("Sec-Fetch-Site"))
        Dim secFetchDest As String = Convert.ToString(Request.Headers("Sec-Fetch-Dest"))
        Dim isSameOriginFetch As Boolean = String.Equals(secFetchSite, "same-origin", StringComparison.OrdinalIgnoreCase)
        Dim isPost As Boolean = String.Equals(Request.HttpMethod, "POST", StringComparison.OrdinalIgnoreCase)

        If isPost AndAlso Not String.Equals(secFetchSite, "cross-site", StringComparison.OrdinalIgnoreCase) Then
            Return True
        End If

        If isSameOriginFetch Then
            If String.Equals(secFetchDest, "iframe", StringComparison.OrdinalIgnoreCase) Then Return True
        End If

        Dim source As Uri = Nothing
        If Uri.TryCreate(Request.Headers("Referer"), UriKind.Absolute, source) AndAlso IsSameOriginHost(source) Then
            For Each allowedPage As String In New String() {"~/TMS.aspx", "~/MovementOrder.aspx"}
                If String.Equals(source.AbsolutePath, ResolveUrl(allowedPage), StringComparison.OrdinalIgnoreCase) Then Return True
            Next
        End If

        If isPost Then
            Dim origin As Uri = Nothing
            If Uri.TryCreate(Request.Headers("Origin"), UriKind.Absolute, origin) AndAlso IsSameOriginHost(origin) Then
                Return True
            End If
        End If

        Return False
    End Function

    Protected Overrides Sub OnPreInit(ByVal e As EventArgs)
        Dim uid As Integer = TmsAuthenticatedID()
        If uid <= 0 Then
            StopOrderRequest(True)
            Return
        End If
        If Not IsOrderWorkflowEntry() Then
            StopOrderRequest(False)
            Return
        End If
        ' Compatibility aliases, always copied from the authenticated TMS session.
        Session("ID") = uid.ToString(System.Globalization.CultureInfo.InvariantCulture)
        Session("Permission") = Convert.ToString(Session("per"))
        ViewStateUserKey = Session.SessionID & ":" & uid.ToString(System.Globalization.CultureInfo.InvariantCulture)
        MyBase.OnPreInit(e)
    End Sub

    Protected Sub btnLogout_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnLogout.Click
        ' Leave Orders without abandoning the shared TMS login session.
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "ReturnToTms", "window.top.location.href=" & System.Web.HttpUtility.JavaScriptStringEncode(ResolveUrl("~/TMS.aspx"), True) & ";", True)
    End Sub

    ' Legacy controls may still have explicit OnClick attributes in MovementOrder.aspx.
    ' Never allow this retired route to write acknowledgments.
    Protected Sub btnConfirmAnnouncements_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnConfirmAnnouncements.Click
        pnlAnnouncementPopup.Visible = False
        pnlConfirmMessage.Visible = False
    End Sub

    Protected Sub btnCloseConfirmation_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCloseConfirmation.Click
        pnlConfirmMessage.Visible = False
    End Sub

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        Response.ContentEncoding = System.Text.Encoding.UTF8
        Response.Charset = "utf-8"
        pnlReadReport.Visible = (Convert.ToString(Session("per")) = "3")
        btnLogout.Visible = False
        pnlAnnouncementPopup.Visible = False
        pnlConfirmMessage.Visible = False
        If Not IsPostBack Then
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "TmsAnnouncementsMoved", "(function(){var buttons=document.querySelectorAll('[onclick]');for(var i=0;i<buttons.length;i++){var s=buttons[i].getAttribute('onclick')||'';if(/(?:announcements|AnnouncementReadReport)\.aspx/i.test(s)){buttons[i].style.display='none';}}})();", True)
        End If
    End Sub
End Class
