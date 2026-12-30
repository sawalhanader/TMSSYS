<%@ WebHandler Language="VB" Class="ArrivalBusSave" %>
Imports System
Imports System.Web
Imports System.Web.SessionState
Imports System.Configuration
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Text.RegularExpressions
Imports System.Web.Script.Serialization

Public Class ArrivalBusSave
    Implements IHttpHandler, IRequiresSessionState
    Public ReadOnly Property IsReusable As Boolean Implements IHttpHandler.IsReusable
        Get
            Return False
        End Get
    End Property
    Public Sub ProcessRequest(ctx As HttpContext) Implements IHttpHandler.ProcessRequest
        ctx.Response.ContentType = "application/json; charset=utf-8"
        ctx.Response.Cache.SetNoStore()
        Dim js As New JavaScriptSerializer()
        Try
            If ctx.Session Is Nothing OrElse ctx.Session("per") Is Nothing Then
                ctx.Response.StatusCode = 403
                Throw New Exception("Session expired. Please sign in again.")
            End If
            If ctx.Request.HttpMethod <> "POST" Then Throw New Exception("POST required")
            Dim id As Long
            If Not Long.TryParse(ctx.Request.Form("id"), id) OrElse id <= 0 Then Throw New Exception("Invalid arrival record")
            Dim entered As String = If(ctx.Request.Form("bus"), "").Trim()
            If entered <> "" AndAlso Not Regex.IsMatch(entered, "^(\d{1,3}|\d{2}-\d{4,6})$") Then Throw New Exception("Enter the last three digits or full bus number")
            Dim fullBus As String = "", driver As String = ""
            Dim cs As String = ConfigurationManager.ConnectionStrings("constr").ConnectionString
            Using cn As New SqlConnection(cs)
                cn.Open()
                If entered <> "" Then
                    Dim lookup As String = If(entered.Contains("-"), _
                        "SELECT TOP 1 Bus,drname FROM dbo.bus WHERE LTRIM(RTRIM(Bus))=@v", _
                        "SELECT TOP 1 Bus,drname FROM dbo.bus WHERE RIGHT('000'+LTRIM(RTRIM(CONVERT(varchar(50),Buss))),3)=RIGHT('000'+@v,3)")
                    Using cmd As New SqlCommand(lookup, cn)
                        cmd.Parameters.Add("@v", SqlDbType.NVarChar, 50).Value = entered
                        Using rd As SqlDataReader = cmd.ExecuteReader()
                            If Not rd.Read() Then Throw New Exception("Bus not found: " & entered)
                            fullBus = Convert.ToString(rd("Bus")).Trim()
                            driver = Convert.ToString(rd("drname")).Trim()
                        End Using
                    End Using
                    If driver = "" Then Throw New Exception("No driver assigned to " & fullBus)
                End If
                Using cmd As New SqlCommand("UPDATE dbo.CabinCrewArrival SET Bus=@bus, Driver=@driver WHERE ArrivalID=@id", cn)
                    cmd.Parameters.Add("@bus", SqlDbType.NVarChar, 100).Value = fullBus
                    cmd.Parameters.Add("@driver", SqlDbType.NVarChar, 100).Value = driver
                    cmd.Parameters.Add("@id", SqlDbType.BigInt).Value = id
                    If cmd.ExecuteNonQuery() <> 1 Then Throw New Exception("Arrival record not found")
                End Using
            End Using
            ctx.Response.Write(js.Serialize(New With {.ok = True, .bus = fullBus, .driver = driver}))
        Catch ex As Exception
            ctx.Response.Write(js.Serialize(New With {.ok = False, .error = ex.Message}))
        End Try
    End Sub
End Class
