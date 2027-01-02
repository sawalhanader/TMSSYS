Imports System
Imports System.Collections.Generic
Imports System.Configuration
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Globalization
Imports System.Web
Imports System.Web.Services
Imports System.Web.Script.Services
Imports System.Web.UI

Partial Public Class CityTerminalShuttle
    Inherits Page

    Private Shared ReadOnly Property ConnectionString As String
        Get
            Dim setting As ConnectionStringSettings = ConfigurationManager.ConnectionStrings("constr")
            If setting Is Nothing Then Throw New ApplicationException("TMS database connection is not configured.")
            Return setting.ConnectionString
        End Get
    End Property

    Private Class Actor
        Public ID As Integer
        Public Name As String
        Public CanLocate As Boolean
    End Class

    Public Class Trip
        Public Property SlotMinute As Integer
        Public Property BusCode As String
        Public Property BusNumber As String
        Public Property DriverName As String
        Public Property Remarks As String
        Public Property UpdatedBy As String
        Public Property UpdatedAt As String
        Public Property Revision As String
    End Class

    Protected Sub Page_Init(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Init
        Response.Cache.SetCacheability(HttpCacheability.NoCache)
        Response.Cache.SetNoStore()
        Try
            Using con As New SqlConnection(ConnectionString)
                con.Open()
                RequireAccess(con, Nothing)
            End Using
        Catch ex As UnauthorizedAccessException
            Response.Clear()
            Response.StatusCode = 403
            Response.TrySkipIisCustomErrors = True
            Response.Write("Access denied. City Terminal Shuttle permission is required.")
            Response.End()
        End Try
    End Sub

    Private Shared Function RequireAccess(ByVal con As SqlConnection, ByVal tx As SqlTransaction) As Actor
        Dim ctx As HttpContext = HttpContext.Current
        Dim id As Integer, role As Integer
        If ctx Is Nothing OrElse ctx.Session Is Nothing OrElse Not Integer.TryParse(Convert.ToString(ctx.Session("UserID")), id) OrElse id <= 0 OrElse Not Integer.TryParse(Convert.ToString(ctx.Session("per")), role) Then
            Throw New UnauthorizedAccessException("Sign in to TMS first.")
        End If
        Using cmd As New SqlCommand("SELECT [Name],per,CityTerminalShuttleAccess,ISNULL(BusLocatorAccess,0) AS BusLocatorAccess FROM dbo.userr WHERE ID=@ID AND per=@Role", con, tx)
            cmd.Parameters.Add("@ID", SqlDbType.Int).Value = id
            cmd.Parameters.Add("@Role", SqlDbType.Int).Value = role
            Using r As SqlDataReader = cmd.ExecuteReader()
                If Not r.Read() Then Throw New UnauthorizedAccessException("Your TMS session is no longer authorized.")
                If role <> 3 AndAlso ((role <> 2 AndAlso role <> 4 AndAlso role <> 5) OrElse Not Convert.ToBoolean(r("CityTerminalShuttleAccess"))) Then
                    Throw New UnauthorizedAccessException("City Terminal Shuttle permission is required.")
                End If
                Dim name As String = Convert.ToString(r("Name")).Trim()
                If name = "" Then name = "User #" & id.ToString(CultureInfo.InvariantCulture)
                ' Use a conservative locator rule: admin or the explicit All Bus Locator grant.
                Return New Actor With {.ID = id, .Name = name, .CanLocate = (role = 3 OrElse Convert.ToBoolean(r("BusLocatorAccess")))}
            End Using
        End Using
    End Function

    Private Shared Sub RequireRequest()
        Dim ctx As HttpContext = HttpContext.Current
        If ctx Is Nothing OrElse ctx.Request.HttpMethod <> "POST" OrElse ctx.Request.Headers("X-TMS-Shuttle") <> "V35" Then
            Throw New UnauthorizedAccessException("Invalid shuttle request.")
        End If
    End Sub

    Private Shared Function ParseDay(ByVal raw As String) As DateTime
        Dim d As DateTime
        If Not DateTime.TryParseExact(raw, "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, d) Then
            Throw New ApplicationException("Enter the schedule date as dd/MM/yyyy.")
        End If
        If d.Year < 2000 OrElse d.Year > 2100 Then Throw New ApplicationException("Schedule date is outside the supported range.")
        Return d.Date
    End Function

    Private Shared Function ValidSlot(ByVal slot As Integer) As Boolean
        Return (slot >= 420 AndAlso slot <= 1410 AndAlso slot Mod 30 = 0) OrElse (slot >= 0 AndAlso slot <= 360 AndAlso slot Mod 60 = 0) OrElse slot = 390
    End Function

    Private Shared Function NowJordan() As DateTime
        Return DateTime.UtcNow.AddHours(3)
    End Function

    Private Shared Function DbNullIfEmpty(ByVal s As String) As Object
        If String.IsNullOrEmpty(s) Then Return DBNull.Value
        Return s
    End Function

    Private Shared Function ReadTrip(ByVal r As SqlDataReader) As Trip
        Return New Trip With {
            .SlotMinute = Convert.ToInt32(r("SlotMinute")),
            .BusCode = If(r("BusCode") Is DBNull.Value, "", Convert.ToString(r("BusCode"))),
            .BusNumber = Convert.ToString(r("BusNumber")),
            .DriverName = Convert.ToString(r("DriverName")),
            .Remarks = Convert.ToString(r("Remarks")),
            .UpdatedBy = Convert.ToString(r("UpdatedByUserName")),
            .UpdatedAt = Convert.ToDateTime(r("UpdatedAt")).ToString("dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture),
            .Revision = Convert.ToString(r("Revision"), CultureInfo.InvariantCulture)
        }
    End Function

    Private Shared Sub AddKey(ByVal cmd As SqlCommand, ByVal d As DateTime, ByVal slot As Integer)
        cmd.Parameters.Add("@Date", SqlDbType.Date).Value = d
        cmd.Parameters.Add("@Slot", SqlDbType.SmallInt).Value = slot
    End Sub

    Private Shared Sub AddBusCode(ByVal cmd As SqlCommand, ByVal parameter As String, ByVal code As String)
        Dim p As SqlParameter = cmd.Parameters.Add(parameter, SqlDbType.Int)
        If code = "" Then
            p.Value = DBNull.Value
        Else
            p.Value = Integer.Parse(code, CultureInfo.InvariantCulture)
        End If
    End Sub

    Private Shared Function Fail(ByVal ex As Exception) As Object
        If TypeOf ex Is UnauthorizedAccessException Then Return New With {.ok = False, .error = ex.Message}
        If TypeOf ex Is ApplicationException Then Return New With {.ok = False, .error = ex.Message}
        System.Diagnostics.Trace.TraceError("CityTerminalShuttle: " & ex.ToString())
        Dim msg As String = ex.Message
        If msg Is Nothing OrElse msg.Trim() = "" Then msg = "Unable to complete the shuttle request."
        Return New With {.ok = False, .error = msg}
    End Function

    <WebMethod(EnableSession:=True), ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Shared Function LoadDay(ByVal scheduleDate As String) As Object
        Try
            RequireRequest()
            Dim d As DateTime = ParseDay(scheduleDate)
            Dim trips As New List(Of Trip)()
            Using con As New SqlConnection(ConnectionString)
                con.Open()
                Dim user As Actor = RequireAccess(con, Nothing)
                Using cmd As New SqlCommand("SELECT SlotMinute,BusCode,BusNumber,DriverName,Remarks,UpdatedByUserName,UpdatedAt,Revision FROM dbo.CityTerminalShuttleSchedule WHERE ScheduleDate=@Date", con)
                    cmd.Parameters.Add("@Date", SqlDbType.Date).Value = d
                    Using r As SqlDataReader = cmd.ExecuteReader()
                        While r.Read()
                            Dim t As Trip = ReadTrip(r)
                            If t.BusCode <> "" Then t.BusCode = Integer.Parse(t.BusCode, CultureInfo.InvariantCulture).ToString("000", CultureInfo.InvariantCulture)
                            trips.Add(t)
                        End While
                    End Using
                End Using
                Return New With {.ok = True, .trips = trips, .canLocate = user.CanLocate, .nextDate = d.AddDays(1).ToString("dd/MM/yyyy", CultureInfo.InvariantCulture), .officer = user.Name}
            End Using
        Catch ex As Exception
            Return Fail(ex)
        End Try
    End Function

    <WebMethod(EnableSession:=True), ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Shared Function SaveTrip(ByVal scheduleDate As String, ByVal slotMinute As Integer, ByVal busCode As String, ByVal remarks As String, ByVal revision As String, ByVal refreshDriver As Boolean) As Object
        Try
            RequireRequest()
            Dim d As DateTime = ParseDay(scheduleDate)
            If Not ValidSlot(slotMinute) Then Throw New ApplicationException("Invalid scheduled trip time.")
            Dim expected As Long
            If Not Long.TryParse(revision, NumberStyles.None, CultureInfo.InvariantCulture, expected) OrElse expected < 0 Then Throw New ApplicationException("Invalid trip revision. Reload the schedule.")
            Dim code As String = If(busCode, "").Trim()
            If code <> "" AndAlso Not System.Text.RegularExpressions.Regex.IsMatch(code, "^[0-9]{3}$") Then Throw New ApplicationException("Enter the last three digits of the bus number, for example 088.")
            Dim note As String = If(remarks, "").Trim()
            If note.Length > 500 Then Throw New ApplicationException("Remarks cannot exceed 500 characters.")
            Using con As New SqlConnection(ConnectionString)
                con.Open()
                Using tx As SqlTransaction = con.BeginTransaction(IsolationLevel.Serializable)
                    Dim user As Actor = RequireAccess(con, tx)
                    Dim old As Trip = New Trip With {.SlotMinute = slotMinute, .BusCode = "", .BusNumber = "", .DriverName = "", .Remarks = "", .Revision = "0"}
                    Using cmd As New SqlCommand("SELECT SlotMinute,BusCode,BusNumber,DriverName,Remarks,UpdatedByUserName,UpdatedAt,Revision FROM dbo.CityTerminalShuttleSchedule WITH(UPDLOCK,HOLDLOCK) WHERE ScheduleDate=@Date AND SlotMinute=@Slot", con, tx)
                        AddKey(cmd, d, slotMinute)
                        Using r As SqlDataReader = cmd.ExecuteReader()
                            If r.Read() Then old = ReadTrip(r)
                        End Using
                    End Using
                    If old.BusCode <> "" Then old.BusCode = Integer.Parse(old.BusCode, CultureInfo.InvariantCulture).ToString("000", CultureInfo.InvariantCulture)
                    If old.Revision <> expected.ToString(CultureInfo.InvariantCulture) Then Throw New ApplicationException("Another officer changed this trip. Reload the schedule before saving again.")
                    Dim plate As String = "", driver As String = ""
                    If code <> "" Then
                        If code = old.BusCode AndAlso Not refreshDriver AndAlso old.BusNumber <> "" Then
                            plate = old.BusNumber
                            driver = old.DriverName
                        Else
                            Using cmd As New SqlCommand("SELECT TOP 1 LTRIM(RTRIM(Bus)) AS BusNumber, COALESCE(NULLIF(LTRIM(RTRIM(Driver)), N''), NULLIF(LTRIM(RTRIM(drname)), N''), N'') AS DriverName FROM dbo.bus WHERE RIGHT(N'000' + LTRIM(RTRIM(CONVERT(NVARCHAR(50), Buss))), 3) = @PaddedCode AND NULLIF(LTRIM(RTRIM(ISNULL(Bus,N''))),N'') IS NOT NULL ORDER BY CASE WHEN LTRIM(RTRIM(CONVERT(NVARCHAR(50), Buss))) = @RawCode THEN 0 ELSE 1 END, tdid", con, tx)
                                cmd.Parameters.Add("@PaddedCode", SqlDbType.NVarChar, 3).Value = code
                                cmd.Parameters.Add("@RawCode", SqlDbType.NVarChar, 10).Value = Integer.Parse(code, CultureInfo.InvariantCulture).ToString(CultureInfo.InvariantCulture)
                                Using r As SqlDataReader = cmd.ExecuteReader()
                                    If Not r.Read() Then Throw New ApplicationException("Bus " & code & " was not found.")
                                    plate = Convert.ToString(r("BusNumber")).Trim()
                                    driver = Convert.ToString(r("DriverName")).Trim()
                                End Using
                            End Using
                            If plate.Length > 30 Then plate = plate.Substring(0, 30)
                            If driver.Length > 100 Then driver = driver.Substring(0, 100)
                        End If
                    End If
                    If old.BusCode = code AndAlso old.BusNumber = plate AndAlso old.DriverName = driver AndAlso old.Remarks = note Then
                        tx.Commit()
                        Return New With {.ok = True, .trip = old}
                    End If
                    Dim nextRev As Long = expected + 1L
                    Dim stamp As DateTime = NowJordan()
                    Dim sql As String
                    If expected = 0 Then
                        sql = "INSERT dbo.CityTerminalShuttleSchedule(ScheduleDate,SlotMinute,BusCode,BusNumber,DriverName,Remarks,UpdatedByUserID,UpdatedByUserName,UpdatedAt,Revision) VALUES(@Date,@Slot,@Code,@Bus,@Driver,@Note,@User,@Name,@Stamp,@Revision)"
                    Else
                        sql = "UPDATE dbo.CityTerminalShuttleSchedule SET BusCode=@Code,BusNumber=@Bus,DriverName=@Driver,Remarks=@Note,UpdatedByUserID=@User,UpdatedByUserName=@Name,UpdatedAt=@Stamp,Revision=@Revision WHERE ScheduleDate=@Date AND SlotMinute=@Slot"
                    End If
                    Using cmd As New SqlCommand(sql, con, tx)
                        AddKey(cmd, d, slotMinute)
                        AddBusCode(cmd, "@Code", code)
                        cmd.Parameters.Add("@Bus", SqlDbType.NVarChar, 30).Value = DbNullIfEmpty(plate)
                        cmd.Parameters.Add("@Driver", SqlDbType.NVarChar, 100).Value = DbNullIfEmpty(driver)
                        cmd.Parameters.Add("@Note", SqlDbType.NVarChar, 500).Value = note
                        cmd.Parameters.Add("@User", SqlDbType.Int).Value = user.ID
                        cmd.Parameters.Add("@Name", SqlDbType.NVarChar, 100).Value = user.Name
                        cmd.Parameters.Add("@Stamp", SqlDbType.DateTime2).Value = stamp
                        cmd.Parameters.Add("@Revision", SqlDbType.BigInt).Value = nextRev
                        If cmd.ExecuteNonQuery() <> 1 Then Throw New ApplicationException("Trip was not saved.")
                    End Using
                    Using cmd As New SqlCommand("INSERT dbo.CityTerminalShuttleScheduleLog(ScheduleDate,SlotMinute,OldBusCode,NewBusCode,OldBusNumber,NewBusNumber,OldDriverName,NewDriverName,OldRemarks,NewRemarks,UserID,UserName,ChangeTime,Revision) VALUES(@Date,@Slot,@OldCode,@NewCode,@OldBus,@NewBus,@OldDriver,@NewDriver,@OldNote,@NewNote,@User,@Name,@Stamp,@Revision)", con, tx)
                        AddKey(cmd, d, slotMinute)
                        AddBusCode(cmd, "@OldCode", old.BusCode)
                        AddBusCode(cmd, "@NewCode", code)
                        cmd.Parameters.Add("@OldBus", SqlDbType.NVarChar, 30).Value = DbNullIfEmpty(old.BusNumber)
                        cmd.Parameters.Add("@NewBus", SqlDbType.NVarChar, 30).Value = DbNullIfEmpty(plate)
                        cmd.Parameters.Add("@OldDriver", SqlDbType.NVarChar, 100).Value = DbNullIfEmpty(old.DriverName)
                        cmd.Parameters.Add("@NewDriver", SqlDbType.NVarChar, 100).Value = DbNullIfEmpty(driver)
                        cmd.Parameters.Add("@OldNote", SqlDbType.NVarChar, 500).Value = old.Remarks
                        cmd.Parameters.Add("@NewNote", SqlDbType.NVarChar, 500).Value = note
                        cmd.Parameters.Add("@User", SqlDbType.Int).Value = user.ID
                        cmd.Parameters.Add("@Name", SqlDbType.NVarChar, 100).Value = user.Name
                        cmd.Parameters.Add("@Stamp", SqlDbType.DateTime2).Value = stamp
                        cmd.Parameters.Add("@Revision", SqlDbType.BigInt).Value = nextRev
                        cmd.ExecuteNonQuery()
                    End Using
                    tx.Commit()
                    Dim saved As New Trip With {.SlotMinute = slotMinute, .BusCode = code, .BusNumber = plate, .DriverName = driver, .Remarks = note, .UpdatedBy = user.Name, .UpdatedAt = stamp.ToString("dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture), .Revision = nextRev.ToString(CultureInfo.InvariantCulture)}
                    Return New With {.ok = True, .trip = saved}
                End Using
            End Using
        Catch ex As Exception
            Return Fail(ex)
        End Try
    End Function

    <WebMethod(EnableSession:=True), ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Shared Function GetLocator(ByVal busNumber As String) As Object
        Try
            RequireRequest()
            Dim plate As String = If(busNumber, "").Trim()
            If plate = "" OrElse plate.Length > 30 Then Throw New ApplicationException("Select a saved bus first.")
            Using con As New SqlConnection(ConnectionString)
                con.Open()
                Dim user As Actor = RequireAccess(con, Nothing)
                If Not user.CanLocate Then Throw New UnauthorizedAccessException("Bus Locator permission is required.")
                Using cmd As New SqlCommand("SELECT DISTINCT LTRIM(RTRIM(Locator)) FROM dbo.locator WHERE LTRIM(RTRIM(busnum))=@Bus AND NULLIF(LTRIM(RTRIM(ISNULL(Locator,N''))),N'') IS NOT NULL", con)
                    cmd.Parameters.Add("@Bus", SqlDbType.NVarChar, 100).Value = plate
                    Using r As SqlDataReader = cmd.ExecuteReader()
                        If Not r.Read() Then Throw New ApplicationException("No locator link is registered for this bus.")
                        Dim url As String = Convert.ToString(r(0))
                        If r.Read() Then Throw New ApplicationException("Multiple locator links are registered for this bus.")
                        Dim u As Uri = Nothing
                        If Not Uri.TryCreate(url, UriKind.Absolute, u) OrElse (u.Scheme <> Uri.UriSchemeHttp AndAlso u.Scheme <> Uri.UriSchemeHttps) Then Throw New ApplicationException("The registered locator link is invalid.")
                        Return New With {.ok = True, .url = url}
                    End Using
                End Using
            End Using
        Catch ex As Exception
            Return Fail(ex)
        End Try
    End Function

    Public ReadOnly Property InitialScheduleDate As String
        Get
            ' Before 07:00, use the operational day that began yesterday.
            Dim now As DateTime = NowJordan()
            If now.Hour < 7 Then now = now.AddDays(-1)
            Return now.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
        End Get
    End Property
End Class
