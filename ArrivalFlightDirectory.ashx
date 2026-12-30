<%@ WebHandler Language="VB" Class="ArrivalFlightDirectory" %>
Imports System
Imports System.Web
Imports System.Web.SessionState
Imports System.Web.Script.Serialization
Imports System.Web.Caching
Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Text.RegularExpressions
Imports System.Collections.Generic
Imports System.Globalization

Public Class ArrivalFlightDirectory
    Implements IHttpHandler, IReadOnlySessionState

    Private Class FlightInfo
        Public origin As String = ""
        Public url As String = ""
    End Class

    Public Sub ProcessRequest(ctx As HttpContext) Implements IHttpHandler.ProcessRequest
        ctx.Response.ContentType = "application/json; charset=utf-8"
        ctx.Response.Cache.SetCacheability(HttpCacheability.NoCache)
        Dim serializer As New JavaScriptSerializer()
        If ctx.Session Is Nothing OrElse ctx.Session("per") Is Nothing Then
            ctx.Response.StatusCode = 403
            ctx.Response.Write(serializer.Serialize(New With {.ok = False, .error = "Session expired"}))
            Return
        End If
        Dim requested As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        For Each item As String In If(ctx.Request("flights"), "").Split(","c)
            Dim m As Match = Regex.Match(item.Trim(), "^RJ0*(\d{1,4})$", RegexOptions.IgnoreCase)
            If m.Success Then requested.Add("RJ" & Integer.Parse(m.Groups(1).Value, CultureInfo.InvariantCulture).ToString(CultureInfo.InvariantCulture))
            If requested.Count >= 150 Then Exit For
        Next
        Dim cacheKey As String = "TMS_AirportiaDirectory_v1"
        Dim allFlights As Dictionary(Of String, FlightInfo) = TryCast(HttpRuntime.Cache(cacheKey), Dictionary(Of String, FlightInfo))
        If allFlights Is Nothing Then
            allFlights = New Dictionary(Of String, FlightInfo)(StringComparer.OrdinalIgnoreCase)
            Try
                ServicePointManager.SecurityProtocol = ServicePointManager.SecurityProtocol Or CType(3072, SecurityProtocolType)
                Dim urls As String() = {"https://www.airportia.com/airlines/royal-jordanian/arrivals/", "https://www.airportia.com/airlines/royal-jordanian/flight-status/"}
                For Each source As String In urls
                    Dim req As HttpWebRequest = CType(WebRequest.Create(source), HttpWebRequest)
                    req.Timeout = 4500
                    req.ReadWriteTimeout = 4500
                    req.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120.0 Safari/537.36"
                    req.AutomaticDecompression = DecompressionMethods.GZip Or DecompressionMethods.Deflate
                    Dim html As String = ""
                    Using resp As HttpWebResponse = CType(req.GetResponse(), HttpWebResponse)
                        Using reader As New StreamReader(resp.GetResponseStream(), Encoding.UTF8)
                            html = reader.ReadToEnd()
                        End Using
                    End Using
                    html = HttpUtility.HtmlDecode(html).Replace("\/", "/")
                    Dim pattern As String = "(?:https?://(?:www\.)?airportia\.com)?/flights/(rj0*\d{1,4})/([a-z0-9-]+)/([a-z0-9-]+)/?"
                    For Each m As Match In Regex.Matches(html, pattern, RegexOptions.IgnoreCase)
                        Dim digits As Match = Regex.Match(m.Groups(1).Value, "\d+")
                        If Not digits.Success Then Continue For
                        Dim key As String = "RJ" & Integer.Parse(digits.Value, CultureInfo.InvariantCulture).ToString(CultureInfo.InvariantCulture)
                        If allFlights.ContainsKey(key) Then Continue For
                        Dim city As String = m.Groups(2).Value.Replace("-", " ")
                        Dim url As String = "https://www.airportia.com/flights/" & m.Groups(1).Value.ToLowerInvariant() & "/" & m.Groups(2).Value.ToLowerInvariant() & "/" & m.Groups(3).Value.ToLowerInvariant() & "/"
                        allFlights(key) = New FlightInfo With {.origin = CultureInfo.InvariantCulture.TextInfo.ToTitleCase(city), .url = url}
                    Next
                Next
            Catch
                ' Directory access is best effort. RJ status continues independently.
            End Try
            HttpRuntime.Cache.Insert(cacheKey, allFlights, Nothing, DateTime.Now.AddMinutes(10), Cache.NoSlidingExpiration)
        End If
        Dim matches As New Dictionary(Of String, FlightInfo)(StringComparer.OrdinalIgnoreCase)
        For Each key As String In requested
            If allFlights.ContainsKey(key) Then matches(key) = allFlights(key)
        Next
        ctx.Response.Write(serializer.Serialize(New With {.ok = True, .flights = matches}))
    End Sub

    Public ReadOnly Property IsReusable As Boolean Implements IHttpHandler.IsReusable
        Get
            Return False
        End Get
    End Property
End Class
