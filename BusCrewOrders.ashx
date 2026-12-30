<%@ WebHandler Language="VB" Class="TmsBusCrewOrders" %>
Imports System
Imports System.Collections.Generic
Imports System.Configuration
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Globalization
Imports System.Text
Imports System.Web
Imports System.Web.Script.Serialization
Imports System.Web.SessionState

' Read-only endpoint for the Driver/Bus popup on TMS.aspx.
' It never inserts, edits, closes, or deletes a movement order.
Public Class TmsBusCrewOrders
    Implements IHttpHandler, IRequiresSessionState

    Public Class OrderPickupResult
        Public Property orderID As Integer
        Public Property crewID As String
        Public Property pickupTime As String
        Public Property bus As String
        Public Property driver As String
    End Class

    Public ReadOnly Property IsReusable As Boolean Implements IHttpHandler.IsReusable
        Get
            Return False
        End Get
    End Property

    Public Sub ProcessRequest(ByVal context As HttpContext) Implements IHttpHandler.ProcessRequest
        context.Response.ContentType = "application/json"
        context.Response.ContentEncoding = Encoding.UTF8
        context.Response.Cache.SetCacheability(HttpCacheability.NoCache)
        context.Response.TrySkipIisCustomErrors = True

        Try
            If Not String.Equals(context.Request.HttpMethod, "POST", StringComparison.OrdinalIgnoreCase) Then
                context.Response.StatusCode = 405
                context.Response.Write("{""error"":""POST required""}")
                Return
            End If

            Dim role As Integer = 0
            Dim userID As Integer = 0
            Dim session As HttpSessionState = context.Session
            If session Is Nothing OrElse
               Not Integer.TryParse(Convert.ToString(session("per")), role) OrElse
               Not Integer.TryParse(Convert.ToString(session("UserID")), userID) OrElse
               userID <= 0 OrElse Not (role = 2 OrElse role = 3 OrElse role = 4 OrElse role = 5) Then
                context.Response.StatusCode = 403
                context.Response.Write("{""error"":""Access denied""}")
                Return
            End If

            Dim rosterDate As DateTime
            If Not DateTime.TryParseExact(Convert.ToString(context.Request.Form("date")),
                New String() {"dd/MM/yyyy", "d/M/yyyy", "yyyy-MM-dd", "yyyy-M-d"}, CultureInfo.InvariantCulture,
                DateTimeStyles.None, rosterDate) Then
                context.Response.StatusCode = 400
                context.Response.Write("{""error"":""Invalid date""}")
                Return
            End If
            If role <> 3 AndAlso Math.Abs((rosterDate.Date - Date.Today).TotalDays) > 1 Then
                context.Response.StatusCode = 403
                context.Response.Write("{""error"":""Date not permitted""}")
                Return
            End If

            Dim allIds As String = Convert.ToString(context.Request.Form("crewIds"))
            Dim ids As New List(Of Integer)()
            Dim seen As New HashSet(Of Integer)()
            For Each raw As String In allIds.Split(","c)
                Dim number As Integer
                If Integer.TryParse(raw.Trim(), number) AndAlso number > 0 Then
                    If Not seen.Contains(number) Then
                        seen.Add(number)
                        ids.Add(number)
                    End If
                End If
            Next
            If ids.Count = 0 OrElse ids.Count > 350 Then
                context.Response.StatusCode = 400
                context.Response.Write("{""error"":""Invalid crew selection""}")
                Return
            End If

            Dim setting As ConnectionStringSettings = ConfigurationManager.ConnectionStrings("constr")
            If setting Is Nothing Then Throw New ApplicationException("Missing 'constr' connection")

            Dim result As New List(Of OrderPickupResult)()
            Using con As New SqlConnection(setting.ConnectionString)
                con.Open()
                Using cmd As New SqlCommand()
                    cmd.Connection = con
                    cmd.CommandTimeout = 20
                    cmd.Parameters.Add("@RosterDate", SqlDbType.Date).Value = rosterDate.Date
                    Dim parameters As New List(Of String)()
                    For i As Integer = 0 To ids.Count - 1
                        Dim paramName As String = "@Crew" & i.ToString(CultureInfo.InvariantCulture)
                        parameters.Add(paramName)
                        ' The source ORDERPICKUP.ID can contain textual employee IDs,
                        ' including a mistaken trailing backslash (e.g. 26493\).
                        ' Use text parameters to avoid SQL Server implicitly converting
                        ' all ORDERPICKUP IDs to integers.
                        cmd.Parameters.Add(paramName, SqlDbType.NVarChar, 50).Value = ids(i).ToString(CultureInfo.InvariantCulture)
                    Next
                    cmd.CommandText =
                        "SELECT oi.orderID, normalized.CrewID AS CrewID, " &
                        "CASE WHEN op.PICKUPTIME IS NULL THEN '' ELSE LEFT(CONVERT(VARCHAR(8),op.PICKUPTIME,108),5) END AS PickupTime, " &
                        "RTRIM(ISNULL(oi.Bus,N'')) AS Bus, RTRIM(ISNULL(oi.DriverName,N'')) AS DriverName " &
                        "FROM dbo.ORDERinfo oi INNER JOIN dbo.ORDERPICKUP op ON op.orderID=oi.orderID " &
                        "CROSS APPLY (SELECT LTRIM(RTRIM(CONVERT(NVARCHAR(50), op.ID))) AS RawCrewID) rawID " &
                        "CROSS APPLY (SELECT CASE WHEN RIGHT(rawID.RawCrewID,1)=NCHAR(92) " &
                        "THEN LEFT(rawID.RawCrewID,LEN(rawID.RawCrewID)-1) " &
                        "ELSE rawID.RawCrewID END AS CrewID) normalized " &
                        "WHERE oi.[DATE]>=@RosterDate AND oi.[DATE]<DATEADD(DAY,1,@RosterDate) " &
                        "AND normalized.CrewID IN (" & String.Join(",", parameters.ToArray()) & ") " &
                        "ORDER BY oi.orderID, op.PICKUPTIME"
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            Dim item As New OrderPickupResult()
                            item.orderID = Convert.ToInt32(reader("orderID"))
                            item.crewID = Convert.ToString(reader("CrewID")).Trim()
                            item.pickupTime = Convert.ToString(reader("PickupTime")).Trim()
                            item.bus = Convert.ToString(reader("Bus")).Trim()
                            item.driver = Convert.ToString(reader("DriverName")).Trim()
                            result.Add(item)
                        End While
                    End Using
                End Using
            End Using
            Dim payload = New With {.orders = result}
            context.Response.Write(New JavaScriptSerializer().Serialize(payload))
        Catch ex As Exception
            ' Do not disclose database connection strings or raw SQL errors to officers.
            System.Diagnostics.Trace.TraceError("TMS BusCrewOrders lookup error: " & ex.ToString())
            context.Response.StatusCode = 500
            Dim isAdmin As Boolean = False
            Try
                isAdmin = context.Session IsNot Nothing AndAlso Convert.ToString(context.Session("per")) = "3"
            Catch
            End Try
            Dim publicError As String = "Unable to read movement orders"
            If isAdmin Then
                publicError &= ": " & ex.Message
            End If
            context.Response.Write(New JavaScriptSerializer().Serialize(New With {.error = publicError}))
        End Try
    End Sub
End Class
