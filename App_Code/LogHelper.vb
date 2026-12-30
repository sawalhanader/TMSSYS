Imports Microsoft.Data.SqlClient

Public Class LogHelper

    Public Shared Sub WriteLog(
        ByVal UserID As Integer,
        ByVal UserName As String,
        ByVal ActionType As String,
        ByVal PageName As String,
        ByVal RecordID As Integer,
        ByVal Details As String)

        Try

            Dim ConnStr As String =
                ConfigurationManager.ConnectionStrings("constr").ConnectionString

            Using con As New SqlConnection(ConnStr)

                Dim sql As String = "INSERT INTO UserActivityLog (UserID,UserName,ActionType,PageName,RecordID,Details,IPAddress)  VALUES(@UserID,@UserName,@ActionType,@PageName,@RecordID,@Details,@IP)"

                Dim cmd As New SqlCommand(sql, con)

                cmd.Parameters.AddWithValue("@UserID", UserID)
                cmd.Parameters.AddWithValue("@UserName", UserName)
                cmd.Parameters.AddWithValue("@ActionType", ActionType)
                cmd.Parameters.AddWithValue("@PageName", PageName)
                cmd.Parameters.AddWithValue("@RecordID", RecordID)
                cmd.Parameters.AddWithValue("@Details", Details)
                cmd.Parameters.AddWithValue("@IP", HttpContext.Current.Request.UserHostAddress)

                con.Open()
                cmd.ExecuteNonQuery()

            End Using

        Catch ex As Exception
            ' Optional error logging
        End Try

    End Sub

End Class