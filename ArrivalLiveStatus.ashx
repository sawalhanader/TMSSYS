<%@ WebHandler Language="VB" Class="ArrivalLiveStatus" %>
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Net
Imports System.Text
Imports System.Text.RegularExpressions
Imports System.Web
Imports System.Web.Script.Serialization
Imports System.Web.SessionState
Imports System.Web.Caching

Public Class ArrivalLiveStatus
    Implements IHttpHandler, IReadOnlySessionState

    Public ReadOnly Property IsReusable As Boolean Implements IHttpHandler.IsReusable
        Get
            Return False
        End Get
    End Property

    Public Sub ProcessRequest(ctx As HttpContext) Implements IHttpHandler.ProcessRequest
        ctx.Response.ContentType = "application/json; charset=utf-8"
        ctx.Response.Cache.SetCacheability(HttpCacheability.NoCache)
        Dim js As New JavaScriptSerializer()
        Try
            If ctx.Session Is Nothing OrElse ctx.Session("per") Is Nothing Then
                ctx.Response.StatusCode = 403
                Throw New Exception("Session expired")
            End If
            Dim d As DateTime
            If Not DateTime.TryParseExact(ctx.Request.QueryString("date"), New String() {"dd/MM/yyyy","d/M/yyyy"}, CultureInfo.InvariantCulture, DateTimeStyles.None, d) Then
                Throw New Exception("Invalid date")
            End If
            If d.Date <> DateTime.Today Then
                ctx.Response.Write(js.Serialize(New With {.ok=True, .source="today-only", .checked=DateTime.Now.ToString("HH:mm"), .flights=New Dictionary(Of String,Object)()}))
                Return
            End If
            Dim source As String = "RJ"
            Dim flights As Dictionary(Of String, Object) = TryCast(HttpRuntime.Cache("CabinArrivalLiveV5Origin_" & d.ToString("yyyyMMdd")), Dictionary(Of String, Object))
            If flights Is Nothing Then
                flights = New Dictionary(Of String,Object)(StringComparer.OrdinalIgnoreCase)
                Dim errors As New List(Of String)()
                Try
                    ParseRJ(Download("https://fly.rj.com/arrivals/"), flights)
                Catch ex As Exception
                    errors.Add("RJ: " & ex.Message)
                End Try
                If flights.Count=0 Then
                    source="QAIA"
                    Try
                        ParseQAIA(Download("https://www.qaiairport.com/en/arrivals-departures/"), flights)
                    Catch ex As Exception
                        errors.Add("QAIA: " & ex.Message)
                    End Try
                End If
                If flights.Count=0 Then
                    Throw New Exception("No flight statuses extracted. " & String.Join("; ", errors.ToArray()))
                End If
                HttpRuntime.Cache.Insert("CabinArrivalLiveV5Origin_" & d.ToString("yyyyMMdd"), flights, Nothing, DateTime.Now.AddMinutes(5), Cache.NoSlidingExpiration)
            Else
                source="RJ/QAIA cached"
            End If
            ctx.Response.Write(js.Serialize(New With {.ok=True, .source=source, .checked=DateTime.Now.ToString("dd/MM/yyyy HH:mm"), .flights=flights}))
        Catch ex As Exception
            ctx.Response.Write(js.Serialize(New With {.ok=False, .error=ex.Message}))
        End Try
    End Sub

    Private Function Download(url As String) As String
        ServicePointManager.SecurityProtocol=CType(3072,SecurityProtocolType)
        Using wc As New WebClient()
            wc.Encoding=Encoding.UTF8
            wc.Headers(HttpRequestHeader.UserAgent)="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120.0 Safari/537.36"
            Return wc.DownloadString(url)
        End Using
    End Function

    Private Sub AddFlight(flights As Dictionary(Of String,Object), flight As String, time As String, status As String, Optional origin As String = "")
        Dim key=Regex.Replace(flight.ToUpperInvariant(),"[^A-Z0-9]","")
        If Not Regex.IsMatch(key,"^RJ\d{2,4}$") Then Return
        Dim st=status.Trim()
        If st.Equals("ARR",StringComparison.OrdinalIgnoreCase) OrElse st.Equals("Landed",StringComparison.OrdinalIgnoreCase) Then st="Arrived"
        flights(key)=New With {.time=time.Trim(),.status=st,.origin=origin.Trim()}
    End Sub

    Private Sub ParseRJ(html As String, flights As Dictionary(Of String,Object))
        ' Original pattern from the installed ArrivalSchedule.aspx.
        Dim plain As String=WebUtility.HtmlDecode(Regex.Replace(Regex.Replace(html,"<br\s*/?>"," ",RegexOptions.IgnoreCase),"<[^>]+>"," "))
        plain=Regex.Replace(plain,"\s+"," ").Trim()
        Dim pattern As String="(RJ\s*\d{3,4})\s+(.*?)\s+(AMMAN\s*[-(]\s*AMM[)]?)\s+(QUEEN ALIA INTL\. AIRPORT)\s+(\d{2}:\d{2}(?:\s*\([+-]\))?)\s+(\d{2}:\d{2}(?:\s*\([+-]\))?)\s+([A-Z0-9-]+)\s+([A-Z0-9-]+)\s+(Arrived|Scheduled|Delayed|Canceled|Cancelled|Airborne|ARR)\b"
        For Each m As Match In Regex.Matches(plain,pattern,RegexOptions.IgnoreCase)
            AddFlight(flights,m.Groups(1).Value,m.Groups(6).Value,m.Groups(9).Value,m.Groups(2).Value)
        Next
        If flights.Count>0 Then Return
        ' Row-based fallback when HTML columns change.
        Dim rows As String=Regex.Replace(html,"</tr\s*>",vbLf,RegexOptions.IgnoreCase)
        For Each raw As String In rows.Split(New Char(){ChrW(10)})
            Dim line As String=WebUtility.HtmlDecode(Regex.Replace(raw,"<[^>]+>"," "))
            line=Regex.Replace(line,"\s+"," ").Trim()
            If line.IndexOf("AMM",StringComparison.OrdinalIgnoreCase)<0 Then Continue For
            Dim fm=Regex.Match(line,"\bRJ\s*\d{2,4}\b",RegexOptions.IgnoreCase)
            Dim sm=Regex.Match(line,"\b(Arrived|Scheduled|Delayed|Canceled|Cancelled|Airborne|ARR)\b",RegexOptions.IgnoreCase)
            Dim times=Regex.Matches(line,"\b\d{2}:\d{2}\b")
            If fm.Success AndAlso sm.Success AndAlso times.Count>=2 Then
                Dim origin As String = ""
                Dim afterFlight As String = line.Substring(fm.Index + fm.Length)
                Dim destination As Match = Regex.Match(afterFlight, "\bAMMAN\s*[-(]\s*AMM\b", RegexOptions.IgnoreCase)
                If destination.Success Then origin = afterFlight.Substring(0, destination.Index).Trim()
                AddFlight(flights,fm.Value,times(1).Value,sm.Value,origin)
            End If
        Next
    End Sub

    Private Sub ParseQAIA(html As String, flights As Dictionary(Of String,Object))
        ' Fallback to the QAIA arrivals section only. Avoid departure status collisions.
        Dim anchor As Integer=html.IndexOf("Arrivals",StringComparison.OrdinalIgnoreCase)
        If anchor<0 Then Return
        Dim after As String=html.Substring(anchor)
        Dim rows As String=Regex.Replace(after,"</tr\s*>",vbLf,RegexOptions.IgnoreCase)
        For Each raw As String In rows.Split(New Char(){ChrW(10)})
            Dim line As String=WebUtility.HtmlDecode(Regex.Replace(raw,"<[^>]+>"," "))
            line=Regex.Replace(line,"\s+"," ").Trim()
            Dim fm=Regex.Match(line,"\bRJ\s*\d{2,4}\b",RegexOptions.IgnoreCase)
            Dim sm=Regex.Match(line,"\b(Arrived|Landed|Scheduled|Delayed|Canceled|Cancelled)\b",RegexOptions.IgnoreCase)
            Dim times=Regex.Matches(line,"\b\d{2}:\d{2}\b")
            If fm.Success AndAlso sm.Success AndAlso times.Count>=2 Then
                AddFlight(flights,fm.Value,times(times.Count-1).Value,sm.Value)
            End If
        Next
    End Sub
End Class
