<%@ WebHandler Language="VB" Class="TMS_GPS_Live_Token" %>
Imports System
Imports System.Configuration
Imports System.Web
Imports System.Web.SessionState
Imports System.Web.Script.Serialization

Public Class TMS_GPS_Live_Token
    Implements IHttpHandler, IReadOnlySessionState
    Public Sub ProcessRequest(ByVal context As HttpContext) Implements IHttpHandler.ProcessRequest
        Dim response = context.Response
        response.ContentType = "application/json"
        response.Cache.SetCacheability(HttpCacheability.NoCache)
        response.Cache.SetNoStore()
        response.Cache.SetExpires(DateTime.UtcNow.AddMinutes(-1))
        response.TrySkipIisCustomErrors = True
        response.AppendHeader("X-Content-Type-Options", "nosniff")
        Dim js As New JavaScriptSerializer()
        Dim errorText As String = ""
        Dim status As Integer = 403
        Dim role As String = If(context.Session Is Nothing, "", Convert.ToString(context.Session("per")))
        Dim allowed As String = "," & If(ConfigurationManager.AppSettings("TmsGpsLiveRoles"), "3").Replace(" ", "") & ","
        If Not String.Equals(ConfigurationManager.AppSettings("TmsGpsLiveEnabled"), "true", StringComparison.OrdinalIgnoreCase) OrElse context.Session Is Nothing OrElse context.Session("UserID") Is Nothing OrElse Not ",2,3,4,5,".Contains("," & role & ",") OrElse Not HasGpsGrant(context) Then
            errorText = "Authorized live TMS GPS session required."
        ElseIf Not context.Request.IsSecureConnection AndAlso Not context.Request.IsLocal AndAlso Not String.Equals(ConfigurationManager.AppSettings("TmsGpsLiveAllowInternalHttp"), "true", StringComparison.OrdinalIgnoreCase) Then
            errorText = "HTTPS is required unless TmsGpsLiveAllowInternalHttp is explicitly enabled for an isolated trusted internal network."
        ElseIf context.Request.HttpMethod <> "POST" OrElse context.Request.Headers("X-TMS-GPS-Live") <> "V20" Then
            status = 405
            errorText = "Use the live TMS GPS page to connect."
        Else
            Dim token As String = Convert.ToString(ConfigurationManager.AppSettings("TmsLiveGpsToken")).Trim()
            If token = "" OrElse token = "YOUR_TRAK_LINK_TOKEN" OrElse token = "REPLACE_WITH_NEW_READ_ONLY_TOKEN" OrElse token = "YOUR_GPS_TOKEN" Then
                status = 503
                errorText = "Configure TmsLiveGpsToken in the live Web.config."
            Else
                response.Write(js.Serialize(New With {.token = token}))
                Return
            End If
        End If
        response.StatusCode = status
        response.Write(js.Serialize(New With {.error = errorText}))
    End Sub
    Private Function HasGpsGrant(ByVal context As HttpContext) As Boolean
        Dim id As Integer, role As Integer
        If Not Integer.TryParse(Convert.ToString(context.Session("UserID")), id) OrElse Not Integer.TryParse(Convert.ToString(context.Session("per")), role) Then Return False
        Try
            Using con As New Microsoft.Data.SqlClient.SqlConnection(ConfigurationManager.ConnectionStrings("constr").ConnectionString)
                Using cmd As New Microsoft.Data.SqlClient.SqlCommand("SELECT COUNT(*) FROM dbo.userr WHERE ID=@id AND per=@role AND (per=3 OR SpeedAlarmAccess=1 OR CrewGPSHoverAccess=1 OR CrewGPSNavigationAccess=1)", con)
                    cmd.Parameters.Add("@id", System.Data.SqlDbType.Int).Value=id
                    cmd.Parameters.Add("@role", System.Data.SqlDbType.Int).Value=role
                    con.Open()
                    Return Convert.ToInt32(cmd.ExecuteScalar())=1
                End Using
            End Using
        Catch
            Return False
        End Try
    End Function
    Public ReadOnly Property IsReusable As Boolean Implements IHttpHandler.IsReusable
        Get
            Return False
        End Get
    End Property
End Class
