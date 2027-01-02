<%@ WebHandler Language="VB" Class="TmsAdminSwitchUser" %>
Imports System
Imports System.Collections.Generic
Imports System.Configuration
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Web
Imports System.Web.Script.Serialization
Imports System.Web.Security
Imports System.Web.SessionState

Public Class TmsAdminSwitchUser
    Implements IHttpHandler, IRequiresSessionState

    Private Function Conn() As String
        Dim c = ConfigurationManager.ConnectionStrings("constr")
        If c Is Nothing Then c = ConfigurationManager.ConnectionStrings("conStr")
        If c Is Nothing Then Throw New ApplicationException("TMS database connection not configured.")
        Return c.ConnectionString
    End Function

    Private Function SessionInt(ByVal ctx As HttpContext, ByVal key As String) As Integer
        Dim val As Integer = 0
        Integer.TryParse(Convert.ToString(ctx.Session(key)), val)
        Return val
    End Function

    Private Sub Respond(ByVal ctx As HttpContext, ByVal status As Integer, ByVal result As Object)
        ctx.Response.StatusCode = status
        ctx.Response.ContentType = "application/json; charset=utf-8"
        ctx.Response.Write(New JavaScriptSerializer().Serialize(result))
    End Sub

    Private Function GetUser(ByVal con As SqlConnection, ByVal id As Integer) As DataRow
        Dim t As New DataTable()
        Using cmd As New SqlCommand("SELECT TOP 1 ID,Name,per,Office,ttime FROM dbo.userr WHERE ID=@ID", con)
            cmd.Parameters.Add("@ID", SqlDbType.Int).Value = id
            Using da As New SqlDataAdapter(cmd)
                da.Fill(t)
            End Using
        End Using
        If t.Rows.Count = 0 Then Return Nothing
        Return t.Rows(0)
    End Function

    Private Function ValidAdmin(ByVal con As SqlConnection, ByVal id As Integer) As Boolean
        Dim r = GetUser(con, id)
        Return r IsNot Nothing AndAlso Convert.ToInt32(r("per")) = 3
    End Function

    ' Ensure that audit logging exists before allowing any account switch.
    ' SQL Server 2008-compatible, and safe when the setup script was not run.
    Private Sub EnsureAuditTable(ByVal con As SqlConnection)
        Const sql As String = "IF OBJECT_ID(N'dbo.TmsUserSwitchAudit', N'U') IS NULL " & _
            "BEGIN " & _
            "CREATE TABLE dbo.TmsUserSwitchAudit (" & _
            "AuditID BIGINT IDENTITY(1,1) NOT NULL PRIMARY KEY," & _
            "AdminUserID INT NOT NULL," & _
            "TargetUserID INT NOT NULL," & _
            "Action VARCHAR(12) NOT NULL," & _
            "ClientIP NVARCHAR(45) NULL," & _
            "OccurredAtUTC DATETIME NOT NULL DEFAULT(GETUTCDATE())" & _
            ") END"
        Try
            Using cmd As New SqlCommand(sql, con)
                cmd.ExecuteNonQuery()
            End Using
        Catch ex As SqlException
            Throw New ApplicationException("Audit table dbo.TmsUserSwitchAudit is unavailable. Run 01_TmsUserSwitchAudit.sql in the GPS database and retry.", ex)
        End Try
    End Sub

    Private Sub Audit(ByVal con As SqlConnection, ByVal adminID As Integer, ByVal targetID As Integer, ByVal action As String, ByVal ip As String)
        Using cmd As New SqlCommand("INSERT INTO dbo.TmsUserSwitchAudit (AdminUserID,TargetUserID,Action,ClientIP,OccurredAtUTC) VALUES (@Admin,@Target,@Action,@IP,GETUTCDATE())", con)
            cmd.Parameters.Add("@Admin", SqlDbType.Int).Value = adminID
            cmd.Parameters.Add("@Target", SqlDbType.Int).Value = targetID
            cmd.Parameters.Add("@Action", SqlDbType.VarChar, 12).Value = action
            cmd.Parameters.Add("@IP", SqlDbType.NVarChar, 45).Value = If(ip, "")
            cmd.ExecuteNonQuery()
        End Using
    End Sub

    Public Sub ProcessRequest(ByVal ctx As HttpContext) Implements IHttpHandler.ProcessRequest
        ctx.Response.Cache.SetCacheability(HttpCacheability.NoCache)
        ctx.Response.Cache.SetNoStore()
        ctx.Response.AddHeader("X-Content-Type-Options", "nosniff")
        If ctx.Session Is Nothing OrElse ctx.Session("per") Is Nothing Then
            Respond(ctx, 401, New With {.ok=False, .error="Sign in to TMS first."}) : Return
        End If
        Dim adminID As Integer = SessionInt(ctx, "TmsOriginalAdminID")
        Dim actualID As Integer = SessionInt(ctx, "UserID")
        Dim impersonating As Boolean = adminID > 0
        If Not impersonating Then
            If SessionInt(ctx, "per") <> 3 OrElse actualID <= 0 Then
                Respond(ctx, 403, New With {.ok=False, .error="Administrator permission required."}) : Return
            End If
            adminID = actualID
        End If
        Dim failureStage As String = "database connection"
        Try
            Using con As New SqlConnection(Conn())
                con.Open()
                failureStage = "administrator authorization"
                If Not ValidAdmin(con, adminID) Then
                    Respond(ctx, 403, New With {.ok=False, .error="Original administrator is no longer authorized."}) : Return
                End If
                Dim action As String = Convert.ToString(ctx.Request.QueryString("action"))
                If ctx.Request.HttpMethod = "GET" AndAlso action = "list" Then
                    If ctx.Session("TmsSwitchToken") Is Nothing Then ctx.Session("TmsSwitchToken") = Guid.NewGuid().ToString("N")
                    Dim users As New List(Of Object)()
                    Using cmd As New SqlCommand("SELECT ID,Name FROM dbo.userr WHERE NULLIF(LTRIM(RTRIM(Name)),N'') IS NOT NULL ORDER BY Name,ID", con)
                        Using rd = cmd.ExecuteReader()
                            While rd.Read()
                                Dim uid As Integer = Convert.ToInt32(rd("ID"))
                                users.Add(New With {.id=uid,.name=Convert.ToString(rd("Name")).Trim(),.current=(uid=actualID)})
                            End While
                        End Using
                    End Using
                    Respond(ctx, 200, New With {.ok=True,.token=Convert.ToString(ctx.Session("TmsSwitchToken")),.impersonating=impersonating,.users=users})
                    Return
                End If
                If ctx.Request.HttpMethod <> "POST" OrElse action <> "switch" Then
                    Respond(ctx, 405, New With {.ok=False,.error="Method not allowed."}) : Return
                End If
                Dim supplied As String = ctx.Request.Headers("X-TMS-Switch-Token")
                Dim expected As String = Convert.ToString(ctx.Session("TmsSwitchToken"))
                If expected.Length <> 32 OrElse Not String.Equals(supplied, expected, StringComparison.Ordinal) OrElse
                   Not String.Equals(ctx.Request.Headers("X-Requested-With"), "XMLHttpRequest", StringComparison.Ordinal) Then
                    Respond(ctx, 403, New With {.ok=False,.error="Invalid switch request token."}) : Return
                End If
                Dim target As String = Convert.ToString(ctx.Request.Form("target"))
                Dim restoring As Boolean = target = "restore"
                If restoring AndAlso Not impersonating Then
                    Respond(ctx, 400, New With {.ok=False,.error="No switched account to restore."}) : Return
                End If
                Dim targetID As Integer = adminID
                If Not restoring AndAlso (Not Integer.TryParse(target, targetID) OrElse targetID <= 0) Then
                    Respond(ctx, 400, New With {.ok=False,.error="Select a valid user."}) : Return
                End If
                failureStage = "target user lookup"
                Dim r As DataRow = GetUser(con, targetID)
                If r Is Nothing Then
                    Respond(ctx, 404, New With {.ok=False,.error="User record not found."}) : Return
                End If
                ' Persist an audit event BEFORE altering session or authentication.
                failureStage = "audit-table initialization"
                EnsureAuditTable(con)
                failureStage = "audit insert"
                Audit(con, adminID, targetID, If(restoring,"RESTORE","SWITCH"), ctx.Request.UserHostAddress)
                failureStage = "session update"
                If Not impersonating AndAlso Not restoring Then
                    ctx.Session("TmsOriginalAdminID") = adminID
                End If
                ctx.Session("UserID") = targetID
                ctx.Session("UserName") = Convert.ToString(r("Name")).Trim()
                ctx.Session("DisplayName") = Convert.ToString(r("Name")).Trim()
                ctx.Session("per") = Convert.ToInt32(r("per"))
                ctx.Session("Office") = If(r("Office") Is DBNull.Value, 0, Convert.ToInt32(r("Office")))
                ctx.Session("ttime") = If(r("ttime") Is DBNull.Value, "", Convert.ToString(r("ttime")).Trim())
                ctx.Session("ID") = targetID.ToString(System.Globalization.CultureInfo.InvariantCulture)
                ctx.Session("Permission") = Convert.ToString(r("per"))
                ctx.Session("LoginTime") = DateTime.Now
                ctx.Session.Timeout = 525600
                If restoring Then ctx.Session.Remove("TmsOriginalAdminID")
                ctx.Session.Remove("TmsSwitchToken")
                Respond(ctx, 200, New With {.ok=True,.impersonating=Not restoring,.user=Convert.ToString(r("Name")).Trim()})
            End Using
        Catch ex As Exception
            Console.Error.WriteLine("TMS user switch failed during " & failureStage & ": " & ex.ToString())
            Dim safeMessage As String = "Unable to switch account. Check server logs and the GPS database."
            If TypeOf ex Is ApplicationException AndAlso ex.Message.StartsWith("Audit table dbo.TmsUserSwitchAudit", StringComparison.Ordinal) Then
                safeMessage = ex.Message
            ElseIf TypeOf ex Is SqlException Then
                Dim sqlError As SqlException = DirectCast(ex, SqlException)
                If failureStage = "audit insert" Then
                    safeMessage = "The account-switch audit record could not be written (SQL error " & sqlError.Number.ToString(System.Globalization.CultureInfo.InvariantCulture) & "). Verify that the app's GPS database user can INSERT into dbo.TmsUserSwitchAudit."
                Else
                    safeMessage = "A GPS database error occurred during " & failureStage & " (SQL error " & sqlError.Number.ToString(System.Globalization.CultureInfo.InvariantCulture) & "). Check the app's database connection and permissions."
                End If
            Else
                safeMessage = "Unable to switch account during " & failureStage & ". Check the server logs."
            End If
            Respond(ctx, 500, New With {.ok=False,.error=safeMessage})
        End Try
    End Sub

    Public ReadOnly Property IsReusable As Boolean Implements IHttpHandler.IsReusable
        Get
            Return False
        End Get
    End Property
End Class
