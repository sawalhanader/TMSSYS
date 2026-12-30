<%@ WebHandler Language="VB" Class="TmsAnnouncementTicker" %>
Imports System
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Globalization
Imports System.Collections.Generic
Imports System.Web
Imports System.Web.SessionState
Imports System.Web.Script.Serialization
Public Class TmsAnnouncementTicker
    Implements IHttpHandler, IReadOnlySessionState
    Public ReadOnly Property IsReusable As Boolean Implements IHttpHandler.IsReusable
        Get
            Return False
        End Get
    End Property
    Public Sub ProcessRequest(ByVal context As HttpContext) Implements IHttpHandler.ProcessRequest
        context.Response.ContentType = "application/json"
        context.Response.ContentEncoding = System.Text.Encoding.UTF8
        context.Response.Cache.SetCacheability(HttpCacheability.NoCache)
        context.Response.Cache.SetNoStore()
        context.Response.TrySkipIisCustomErrors = True
        If TmsAnnouncementStore.UserID() = 0 Then
            context.Response.StatusCode = 401
            context.Response.Write("[]")
            Return
        End If
        Try
            Dim result As New List(Of Object)()
            Dim sql As String = "SELECT A.AnnouncementID,A.Title,A.Message,A.CreatedDate,CASE WHEN EXISTS(SELECT 1 FROM dbo.MovementAnnouncementReads R WHERE R.AnnouncementID=A.AnnouncementID AND R.UserID=@u) THEN 0 ELSE 1 END AS Unread FROM dbo.MovementAnnouncements A WHERE A.IsActive=1 AND A.ShowOnTicker=1 ORDER BY Unread DESC,A.CreatedDate DESC,A.AnnouncementID DESC"
            Using c As SqlConnection = TmsAnnouncementStore.Connection(), cmd As New SqlCommand(sql,c)
                cmd.Parameters.Add("@u",SqlDbType.NVarChar,100).Value = TmsAnnouncementStore.UserID().ToString(CultureInfo.InvariantCulture)
                c.Open()
                Using r As SqlDataReader = cmd.ExecuteReader()
                    While r.Read()
                        result.Add(New With {.ID=Convert.ToInt32(r("AnnouncementID")), .Title=Convert.ToString(r("Title")), .Message=Convert.ToString(r("Message")), .[Date]=Convert.ToDateTime(r("CreatedDate")).ToString("dd/MM/yyyy HH:mm",CultureInfo.InvariantCulture), .Unread=Convert.ToInt32(r("Unread"))=1, .ViewOnly=TmsAnnouncementStore.ViewingAs()})
                    End While
                End Using
            End Using
            Dim serializer As New JavaScriptSerializer()
            serializer.MaxJsonLength = Integer.MaxValue
            context.Response.Write(serializer.Serialize(result))
        Catch ex As Exception
            context.Response.StatusCode = 500
            context.Response.Write("[]")
        End Try
    End Sub
End Class
