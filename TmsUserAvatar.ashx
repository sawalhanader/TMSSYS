<%@ WebHandler Language="VB" Class="TmsUserAvatar" %>
Imports System
Imports System.Configuration
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Web
Imports System.Web.SessionState

Public Class TmsUserAvatar
    Implements IHttpHandler, IRequiresSessionState

    Public Sub ProcessRequest(ByVal context As HttpContext) Implements IHttpHandler.ProcessRequest
        context.Response.Cache.SetCacheability(HttpCacheability.NoCache)
        context.Response.Cache.SetNoStore()
        context.Response.Cache.SetExpires(DateTime.UtcNow.AddMinutes(-1))
        context.Response.AddHeader("X-Content-Type-Options", "nosniff")
        If context.Session Is Nothing OrElse context.Session("per") Is Nothing Then
            context.Response.StatusCode = 401
            Return
        End If
        Dim userId As Integer
        If Not Integer.TryParse(Convert.ToString(context.Session("UserID")), userId) OrElse userId <= 0 Then
            context.Response.StatusCode = 404
            Return
        End If
        Try
            Dim setting = ConfigurationManager.ConnectionStrings("constr")
            If setting Is Nothing Then setting = ConfigurationManager.ConnectionStrings("conStr")
            If setting Is Nothing Then Throw New ApplicationException("Missing TMS connection string.")
            Dim bytes As Byte() = Nothing
            Using con As New SqlConnection(setting.ConnectionString)
                Using cmd As New SqlCommand("SELECT UserPhoto FROM dbo.userr WHERE ID=@ID", con)
                    cmd.Parameters.Add("@ID", SqlDbType.Int).Value = userId
                    con.Open()
                    Dim value As Object = cmd.ExecuteScalar()
                    If value IsNot Nothing AndAlso value IsNot DBNull.Value Then bytes = DirectCast(value, Byte())
                End Using
            End Using
            If bytes Is Nothing OrElse bytes.Length < 3 Then
                context.Response.StatusCode = 404
                Return
            End If
            If bytes.Length >= 8 AndAlso bytes(0) = &H89 AndAlso bytes(1) = &H50 AndAlso bytes(2) = &H4E AndAlso bytes(3) = &H47 AndAlso bytes(4) = &HD AndAlso bytes(5) = &HA AndAlso bytes(6) = &H1A AndAlso bytes(7) = &HA Then
                context.Response.ContentType = "image/png"
            ElseIf bytes(0) = &HFF AndAlso bytes(1) = &HD8 AndAlso bytes(2) = &HFF Then
                context.Response.ContentType = "image/jpeg"
            Else
                context.Response.StatusCode = 404
                Return
            End If
            context.Response.BinaryWrite(bytes)
        Catch ex As Exception
            System.Diagnostics.Trace.TraceError("TmsUserAvatar: " & ex.ToString())
            context.Response.StatusCode = 404
        End Try
    End Sub

    Public ReadOnly Property IsReusable As Boolean Implements IHttpHandler.IsReusable
        Get
            Return False
        End Get
    End Property
End Class
