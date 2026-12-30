<%@ WebHandler Language="VB" Class="ArrivalAirportiaLink" %>
Imports System
Imports System.Web
Imports System.Web.SessionState
Imports System.Web.Caching
Imports System.Web.Script.Serialization
Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Text.RegularExpressions
Imports System.Globalization
Imports System.Collections.Generic

Public Class ArrivalAirportiaLink
    Implements IHttpHandler, IReadOnlySessionState

    Private Class RouteResult
        Public Origin As String = ""
        Public Target As String = ""
        Public Source As String = ""
    End Class

    Public Sub ProcessRequest(ctx As HttpContext) Implements IHttpHandler.ProcessRequest
        If ctx.Session Is Nothing OrElse ctx.Session("per") Is Nothing Then
            Fail(ctx, 403, "TMS session expired.")
            Return
        End If
        Dim raw As String = If(ctx.Request.QueryString("flight"), "").Trim().ToUpperInvariant()
        Dim fm As Match = Regex.Match(raw, "^RJ\s*0*(\d{1,4})$", RegexOptions.IgnoreCase)
        If Not fm.Success Then
            Fail(ctx, 400, "Invalid RJ flight number.")
            Return
        End If
        Dim flight As String = "rj" & Integer.Parse(fm.Groups(1).Value, CultureInfo.InvariantCulture).ToString(CultureInfo.InvariantCulture)
        Dim selected As DateTime = Date.Today
        Dim dateRaw As String = If(ctx.Request.QueryString("date"), "")
        If dateRaw <> "" AndAlso Not DateTime.TryParseExact(dateRaw, New String() {"dd/MM/yyyy", "d/M/yyyy"}, CultureInfo.InvariantCulture, DateTimeStyles.None, selected) Then
            Fail(ctx, 400, "Invalid selected date.")
            Return
        End If
        Dim station As String = If(ctx.Request.QueryString("station"), "").Trim().ToUpperInvariant()
        ' When the page already knows the origin, use it directly.
        ' This avoids a second remote lookup on each click.
        Dim suppliedOrigin As String = If(ctx.Request.QueryString("origin"), "").Trim()
        ' Origin is a hint, never proof of the Airportia URL.
        ' Resolve against the Airportia directory or a verified page.
        ' Never make the officer wait for server-side Airportia verification.
        ' The browser opens Airportia directly. Some airport-specific slugs can
        ' differ from city slugs, so an actual cached directory URL takes priority.
        Dim cacheKey As String = "TMS_Airportia_Feed_v9_" & flight
        Dim result As RouteResult = TryCast(HttpRuntime.Cache(cacheKey), RouteResult)
        If result Is Nothing Then result = New RouteResult()

        If String.Equals(ctx.Request.QueryString("mode"), "info", StringComparison.OrdinalIgnoreCase) Then
            ctx.Response.ContentType = "application/json; charset=utf-8"
            Dim serializer As New JavaScriptSerializer()
            ctx.Response.Write(serializer.Serialize(New With {.ok = True, .flight = flight.ToUpperInvariant(), .origin = suppliedOrigin, .hasLink = (result.Target <> "")}))
            Return
        End If

        Dim target As String = result.Target
        If target = "" AndAlso suppliedOrigin <> "" Then
            Dim citySlug As String = SlugFromOrigin(suppliedOrigin)
            If citySlug <> "" Then
                target = "https://www.airportia.com/flights/" & flight & "/" & citySlug & "/amman/"
            End If
        End If
        If target = "" Then
            ' If no origin was supplied, discover the exact URL from Airportia.
            ' Cache only a genuine discovered link, never a guessed one.
            Dim directoryResult As RouteResult = Resolve(flight, station)
            target = directoryResult.Target
            If target <> "" Then
                HttpRuntime.Cache.Insert(cacheKey, directoryResult, Nothing, DateTime.UtcNow.AddHours(6), Cache.NoSlidingExpiration)
            End If
        End If
        If target = "" Then
            Fail(ctx, 404, "Origin missing for " & flight.ToUpperInvariant() & ". Please refresh the arrival schedule and try again.")
            Return
        End If
        ctx.Response.Redirect(target, False)
        ctx.ApplicationInstance.CompleteRequest()
    End Sub

    Private Function SlugFromOrigin(ByVal input As String) As String
        Dim s As String = Regex.Replace(HttpUtility.HtmlDecode(If(input, "")).Trim().ToLowerInvariant(), "\s+", " ")
        If s = "" Then Return ""

        ' RJ examples:
        ' CAIRO (CAI) CAIRO INTERNATIONAL AIRPORT -> cairo
        ' DETROIT (DTW) DETROIT METRO WAYNE CO AIRPORT -> detroit
        ' LARNACA (LCA) LARNACA AIRPORT -> larnaca
        ' BEIRUT (BEY) RAFIC HARIRI INTERNATIONAL -> beirut
        ' Keep multiword cities such as New York and Sharm El Sheikh.
        Dim airportCode As Match = Regex.Match(s, "^(.+?)\s*\(\s*[a-z]{3}\s*\)(?:\s|$)", RegexOptions.IgnoreCase)
        If airportCode.Success Then
            s = airportCode.Groups(1).Value.Trim()
        Else
            ' MADINAH - MED PR MOHAMMAD BIN ABDULAZIZ INTL AIRPORT -> madinah
            Dim dashedCode As Match = Regex.Match(s, "^(.+?)\s*[-\u2013]\s*[a-z]{3}(?:\s|$)", RegexOptions.IgnoreCase)
            If dashedCode.Success Then
                s = dashedCode.Groups(1).Value.Trim()
            End If
            ' Also handle feeds that omit the parentheses around the IATA code.
            Dim bareCode As Match = Regex.Match(s, "^(.+?)\s+[a-z]{3}\s+(.+)$", RegexOptions.IgnoreCase)
            If bareCode.Success Then
                Dim beforeCode As String = bareCode.Groups(1).Value.Trim()
                Dim afterCode As String = bareCode.Groups(2).Value.Trim()
                ' Only split if the airport description repeats the city name.
                If afterCode = beforeCode OrElse afterCode.StartsWith(beforeCode & " ", StringComparison.OrdinalIgnoreCase) Then
                    s = beforeCode
                End If
            End If
        End If

        ' Preserve multiword cities. These are city aliases, not flight mappings.
        Dim aliases As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase) From {
            {"istanbul", "istanbul"}, {"washington", "washington"},
            {"london", "london"}, {"new york", "new-york"},
            {"paris", "paris"}, {"rome", "rome"},
            {"chicago", "chicago"}, {"detroit", "detroit"},
            {"frankfurt", "frankfurt"}, {"dubai", "dubai"},
            {"amman", "amman"}, {"marka", "amman"},
            {"sharm el sheikh", "sharm-el-sheikh"}, {"jeddah", "jeddah"},
            {"manchester", "manchester"}, {"bangkok", "bangkok"}
        }
        For Each pair As KeyValuePair(Of String, String) In aliases
            If s = pair.Key OrElse s.StartsWith(pair.Key & " ", StringComparison.OrdinalIgnoreCase) Then Return pair.Value
        Next
        s = Regex.Replace(s, "\b(international|intl|airport|terminal|airfield)\b", " ")
        s = Regex.Replace(s, "[^a-z0-9]+", "-").Trim("-"c)
        If s.Length > 70 Then Return ""
        Return s
    End Function

    Private Function Resolve(flight As String, station As String) As RouteResult
        Dim answer As New RouteResult()
        ' Airportia directory: prefer a real, route-specific link over constructed URLs.
        Dim airportia As String() = {
            "https://www.airportia.com/airlines/royal-jordanian/arrivals/",
            "https://www.airportia.com/airlines/royal-jordanian/"
        }
        For Each url As String In airportia
            Try
                Dim path As String = ExtractAirportiaPath(Download(url), flight)
                If path <> "" Then
                    answer.Target = "https://www.airportia.com" & path
                    answer.Origin = CityFromSlug(Regex.Match(path, "/flights/[^/]+/([^/]+)/").Groups(1).Value)
                    answer.Source = "Airportia RJ directory"
                    Return answer
                End If
            Catch
            End Try
        Next
        ' Official arrivals: RJ/QAIA for AMM; Amman City Airport for ADJ.
        Dim boards As New List(Of String)()
        If station.Contains("ADJ") OrElse station.Contains("MARKA") Then
            boards.Add("https://ammancityairport.jo/en/flights?mode=arrivals")
            boards.Add("https://fly.rj.com/arrivals/")
        Else
            boards.Add("https://fly.rj.com/arrivals/")
            boards.Add("https://www.qaiairport.com/en/arrivals-departures/")
            boards.Add("https://ammancityairport.jo/en/flights?mode=arrivals")
        End If
        For Each board As String In boards
            Try
                Dim city As String = FindOriginInBoard(Download(board), flight)
                If city = "" Then Continue For
                answer.Origin = city
                answer.Source = If(board.Contains("ammancityairport"), "ADJ arrivals", If(board.Contains("qaiairport"), "QAIA arrivals", "RJ arrivals"))
                Dim slug As String = SlugFromOrigin(city)
                If slug = "" Then Continue For
                ' Both QAIA and ADJ are in Amman. Airportia uses city slugs.
                Dim candidate As String = "https://www.airportia.com/flights/" & flight & "/" & slug & "/amman/"
                If ValidFlightPage(candidate, flight) Then
                    answer.Target = candidate
                    Return answer
                End If
            Catch
            End Try
        Next
        Return answer
    End Function

    Private Function ExtractAirportiaPath(html As String, flight As String) As String
        Dim decoded As String = HttpUtility.HtmlDecode(html).Replace("\/", "/").Replace("\u002F", "/").Replace("\u002f", "/")
        Dim pattern As String = "(?:https?://(?:www\.)?airportia\.com)?(/flights/" & Regex.Escape(flight) & "/[a-z0-9-]+/[a-z0-9-]+/)"
        Dim m As Match = Regex.Match(decoded, pattern, RegexOptions.IgnoreCase)
        If Not m.Success Then Return ""
        Return m.Groups(1).Value.ToLowerInvariant()
    End Function

    Private Function FindOriginInBoard(html As String, flight As String) As String
        Dim decoded As String = HttpUtility.HtmlDecode(html)
        Dim plain As String = Regex.Replace(decoded, "<br\s*/?>", " ", RegexOptions.IgnoreCase)
        plain = Regex.Replace(plain, "<[^>]+>", " ")
        plain = Regex.Replace(plain, "\s+", " ").Trim()
        ' The RJ arrivals board has: flight, origin, AMMAN - AMM, airport, times, status.
        ' Match the same column order as the working ArrivalLiveStatus handler.
        Dim pattern As String = "\bRJ\s*0*" & Regex.Escape(flight.Substring(2)) & "\s+(.{2,90}?)\s+AMMAN\s*[-(]\s*AMM\b"
        Dim m As Match = Regex.Match(plain, pattern, RegexOptions.IgnoreCase)
        If m.Success Then
            Dim candidate As String = CleanCity(m.Groups(1).Value)
            If candidate <> "" Then Return candidate
        End If
        ' Row-based fallback for other airport boards, including ADJ.
        Dim rows As String = Regex.Replace(decoded, "</(?:tr|li)\s*>", vbLf, RegexOptions.IgnoreCase)
        For Each raw As String In rows.Split(New Char() {ChrW(10)})
            Dim line As String = Regex.Replace(raw, "<[^>]+>", " ")
            line = Regex.Replace(line, "\s+", " ").Trim()
            Dim fm As Match = Regex.Match(line, "\bRJ\s*0*" & Regex.Escape(flight.Substring(2)) & "\b", RegexOptions.IgnoreCase)
            If Not fm.Success Then Continue For
            Dim afterFlight As String = line.Substring(fm.Index + fm.Length).Trim()
            Dim amman As Match = Regex.Match(afterFlight, "\bAMMAN\s*[-(]\s*AMM\b", RegexOptions.IgnoreCase)
            If amman.Success Then
                Dim city As String = CleanCity(afterFlight.Substring(0, amman.Index))
                If city <> "" Then Return city
            End If
            Dim named As Match = Regex.Match(line, "\b(?:From|Origin)\s*:?\s*([A-Za-z][A-Za-z .'-]{2,35})", RegexOptions.IgnoreCase)
            If named.Success Then
                Dim city As String = CleanCity(named.Groups(1).Value)
                If city <> "" Then Return city
            End If
        Next
        Return ""
    End Function

    Private Function CleanCity(value As String) As String
        Dim v As String = Regex.Replace(value, "\([^)]*\)", " ").Trim()
        v = Regex.Replace(v, "\b(?:INTL|INTERNATIONAL|AIRPORT|QUEEN ALIA|SCHEDULED|ARRIVED|DELAYED)\b.*$", "", RegexOptions.IgnoreCase).Trim()
        v = Regex.Replace(v, "\s+", " ")
        If v.Length < 3 OrElse v.Length > 45 OrElse Regex.IsMatch(v, "\d{2}:\d{2}") Then Return ""
        If Not Regex.IsMatch(v, "^[A-Za-z][A-Za-z .'-]+$") Then Return ""
        Return CultureInfo.InvariantCulture.TextInfo.ToTitleCase(v.ToLowerInvariant())
    End Function

    Private Function Slug(city As String) As String
        Dim value As String = city.ToLowerInvariant().Replace("'", "")
        value = Regex.Replace(value, "[^a-z0-9]+", "-").Trim("-"c)
        Return value
    End Function

    Private Function CityFromSlug(slug As String) As String
        Return CultureInfo.InvariantCulture.TextInfo.ToTitleCase(slug.Replace("-", " "))
    End Function

    Private Function ValidFlightPage(url As String, flight As String) As Boolean
        Try
            Dim html As String = Download(url)
            If html.Length < 200 Then Return False
            If Regex.IsMatch(html, "<title[^>]*>[^<]*(404|page not found)", RegexOptions.IgnoreCase) Then Return False
            Return html.IndexOf(flight, StringComparison.OrdinalIgnoreCase) >= 0
        Catch
            Return False
        End Try
    End Function

    Private Function Download(url As String) As String
        ServicePointManager.SecurityProtocol = ServicePointManager.SecurityProtocol Or CType(3072, SecurityProtocolType)
        Dim req As HttpWebRequest = CType(WebRequest.Create(url), HttpWebRequest)
        req.Method = "GET"
        req.Timeout = 2500
        req.ReadWriteTimeout = 2500
        req.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120.0 Safari/537.36"
        req.AutomaticDecompression = DecompressionMethods.GZip Or DecompressionMethods.Deflate
        Using response As HttpWebResponse = CType(req.GetResponse(), HttpWebResponse)
            Using reader As New StreamReader(response.GetResponseStream(), Encoding.UTF8)
                Return reader.ReadToEnd()
            End Using
        End Using
    End Function

    Private Sub Fail(ctx As HttpContext, code As Integer, message As String)
        ctx.Response.Clear()
        ctx.Response.StatusCode = code
        ctx.Response.TrySkipIisCustomErrors = True
        ctx.Response.ContentType = "text/html; charset=utf-8"
        ctx.Response.Write("<!doctype html><html><head><meta charset=""utf-8""><title>Airportia</title></head><body style=""font:16px Arial;margin:40px auto;max-width:750px""><h3>Airportia flight link unavailable</h3><p>" & HttpUtility.HtmlEncode(message) & "</p></body></html>")
    End Sub

    Public ReadOnly Property IsReusable As Boolean Implements IHttpHandler.IsReusable
        Get
            Return False
        End Get
    End Property
End Class
