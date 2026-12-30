<%@ Page Language="VB" AutoEventWireup="false" %>
<script runat="server">
Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
    If TmsAnnouncementStore.UserID() = 0 Then Response.Redirect("login.aspx", True)
    If Not TmsAnnouncementStore.Admin() Then Throw New UnauthorizedAccessException()
    Response.Redirect("announcements.aspx?view=report", True)
End Sub
</script>
