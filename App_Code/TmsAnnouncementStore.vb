Imports System
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Configuration
Imports System.Web
Imports System.Globalization

Public NotInheritable Class TmsAnnouncementStore
    Private Sub New()
    End Sub
    Public Shared Function UserID() As Integer
        Dim id As Integer = 0, p As Integer = 0
        Dim s As System.Web.SessionState.HttpSessionState = HttpContext.Current.Session
        If s Is Nothing Then Return 0
        Integer.TryParse(Convert.ToString(s("UserID")), id)
        Integer.TryParse(Convert.ToString(s("per")), p)
        If id <= 0 OrElse (p <> 2 AndAlso p <> 3 AndAlso p <> 4 AndAlso p <> 5) Then Return 0
        Return id
    End Function
    Public Shared Function ViewingAs() As Boolean
        Return HttpContext.Current.Session("TmsOriginalAdminID") IsNot Nothing
    End Function
    Public Shared Function Admin() As Boolean
        Return UserID() > 0 AndAlso Convert.ToString(HttpContext.Current.Session("per")) = "3" AndAlso Not ViewingAs()
    End Function
    Public Shared Function UserName() As String
        Dim s As System.Web.SessionState.HttpSessionState = HttpContext.Current.Session
        Dim n As String = Convert.ToString(s("UserName")).Trim()
        If n = "" Then n = Convert.ToString(s("DisplayName")).Trim()
        If n = "" Then n = UserID().ToString(CultureInfo.InvariantCulture)
        Return n
    End Function
    Public Shared Function Connection() As SqlConnection
        Return New SqlConnection(ConfigurationManager.ConnectionStrings("constr").ConnectionString)
    End Function
    Public Shared Function Pending() As DataTable
        If UserID() = 0 Then Throw New UnauthorizedAccessException()
        Dim dt As New DataTable()
        Using c As SqlConnection = Connection(), cmd As New SqlCommand("SELECT A.AnnouncementID,A.Title,A.Message,A.CreatedBy,A.CreatedDate FROM dbo.MovementAnnouncements A WHERE A.IsActive=1 AND NOT EXISTS (SELECT 1 FROM dbo.MovementAnnouncementReads R WHERE R.AnnouncementID=A.AnnouncementID AND R.UserID=@u) ORDER BY A.CreatedDate,A.AnnouncementID", c)
            cmd.Parameters.Add("@u", SqlDbType.NVarChar, 100).Value = UserID().ToString(CultureInfo.InvariantCulture)
            c.Open()
            Using r As SqlDataReader = cmd.ExecuteReader()
                dt.Load(r)
            End Using
        End Using
        Return dt
    End Function
    Public Shared Sub RequireAcknowledged()
        If UserID() = 0 Then Throw New UnauthorizedAccessException()
        If Not ViewingAs() AndAlso Pending().Rows.Count > 0 Then Throw New UnauthorizedAccessException("Please acknowledge the pending TMS announcements first.")
    End Sub
    Public Shared Sub Confirm(ByVal id As Integer, ByVal created As DateTime)
        If UserID() = 0 OrElse ViewingAs() Then Throw New UnauthorizedAccessException()
        Using c As SqlConnection = Connection()
            c.Open()
            Using tr As SqlTransaction = c.BeginTransaction(IsolationLevel.Serializable)
                Using cmd As New SqlCommand("INSERT INTO dbo.MovementAnnouncementReads (AnnouncementID,UserID,UserName,AnnouncementDate,ReadDate) SELECT A.AnnouncementID,@u,@n,A.CreatedDate,GETDATE() FROM dbo.MovementAnnouncements A WITH (UPDLOCK,HOLDLOCK) WHERE A.AnnouncementID=@id AND A.IsActive=1 AND A.CreatedDate=@d AND NOT EXISTS (SELECT 1 FROM dbo.MovementAnnouncementReads R WITH (UPDLOCK,HOLDLOCK) WHERE R.AnnouncementID=A.AnnouncementID AND R.UserID=@u)", c, tr)
                    cmd.Parameters.Add("@u", SqlDbType.NVarChar, 100).Value = UserID().ToString(CultureInfo.InvariantCulture)
                    cmd.Parameters.Add("@n", SqlDbType.NVarChar, 150).Value = UserName().Substring(0, Math.Min(150, UserName().Length))
                    cmd.Parameters.Add("@id", SqlDbType.Int).Value = id
                    cmd.Parameters.Add("@d", SqlDbType.DateTime).Value = created
                    cmd.ExecuteNonQuery()
                End Using
                tr.Commit()
            End Using
        End Using
    End Sub
End Class
