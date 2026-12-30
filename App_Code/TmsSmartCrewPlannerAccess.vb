Imports System
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Configuration
Imports System.Web

' Centralized, fail-closed permission used by TMS tab, standalone planner, and order transfer.
' Compatible with ASP.NET Web Site / App_Code and .NET Framework 4.0.
Public NotInheritable Class TmsSmartCrewPlannerAccess
    Private Sub New()
    End Sub

    Public Shared Function IsAllowed(ByVal context As HttpContext) As Boolean
        If context Is Nothing OrElse context.Session Is Nothing Then Return False
        Dim userId As Integer = 0
        Dim role As Integer = 0
        If Not Integer.TryParse(Convert.ToString(context.Session("UserID")), userId) OrElse userId <= 0 Then Return False
        If Not Integer.TryParse(Convert.ToString(context.Session("per")), role) Then Return False
        If role <> 2 AndAlso role <> 3 AndAlso role <> 4 AndAlso role <> 5 Then Return False

        Try
            Dim setting As ConnectionStringSettings = ConfigurationManager.ConnectionStrings("constr")
            If setting Is Nothing OrElse String.IsNullOrEmpty(setting.ConnectionString) Then Return False
            Using con As New SqlConnection(setting.ConnectionString)
                Using cmd As New SqlCommand(
                    "SELECT TOP 1 ISNULL(SmartCrewPlannerAccess,0) FROM dbo.userr WHERE ID=@UserID AND per=@Role", con)
                    cmd.Parameters.Add("@UserID", SqlDbType.Int).Value = userId
                    cmd.Parameters.Add("@Role", SqlDbType.Int).Value = role
                    con.Open()
                    Dim raw As Object = cmd.ExecuteScalar()
                    If raw Is Nothing OrElse raw Is DBNull.Value Then Return False
                    ' Administrator is always authorized if the authenticated account still exists with role 3.
                    If role = 3 Then Return True
                    Return Convert.ToBoolean(raw)
                End Using
            End Using
        Catch ex As Exception
            ' Deny by default if DB unavailable or permission column has not been installed.
            Return False
        End Try
    End Function
End Class
