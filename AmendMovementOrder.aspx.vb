
Imports System
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Globalization
Imports System.Collections.Generic
Imports System.Configuration
Imports System.Text
Imports System.Web.UI
Imports System.Web.UI.WebControls
Imports System.Linq

Partial Class AmendMovementOrder
    Inherits System.Web.UI.Page

    Private ReadOnly conStr As String =
        ConfigurationManager.ConnectionStrings("constr").ConnectionString

    Private Function TmsAuthenticatedID() As Integer
        Dim uid As Integer
        Dim role As Integer
        If Not Integer.TryParse(Convert.ToString(Session("UserID")), uid) OrElse uid <= 0 Then Return 0
        If Not Integer.TryParse(Convert.ToString(Session("per")), role) Then Return 0
        If role <> 2 AndAlso role <> 3 AndAlso role <> 4 AndAlso role <> 5 Then Return 0
        If String.IsNullOrWhiteSpace(Convert.ToString(Session("UserName"))) Then Return 0
        Return uid
    End Function

    Private Sub StopOrderRequest(ByVal expired As Boolean)
        Response.Clear()
        Response.Cache.SetNoStore()
        Response.TrySkipIisCustomErrors = True
        Response.StatusCode = If(expired, 401, 403)
        Response.ContentType = "text/html; charset=utf-8"
        Response.ContentEncoding = System.Text.Encoding.UTF8
        Dim officer As String = ""
        If Not expired AndAlso TmsAuthenticatedID() > 0 Then officer = Convert.ToString(Session("UserName")).Trim()
        Dim identity As String = ""
        If officer <> "" Then identity = "<section class='identity'><h2 lang='ar' dir='rtl'>السيد مأمور النقليات</h2><div class='name'>" & Server.HtmlEncode(officer) & "</div></section>"
        Dim arTitle As String = If(expired, "انتهت جلسة الدخول", "يمنع الدخول المباشر إلى نظام أوامر الحركة")
        Dim arText As String = If(expired, "يرجى تسجيل الدخول إلى نظام إدارة النقليات مجدداً.", "يرجى استخدام تبويب أوامر الحركة داخل نظام إدارة النقليات (TMS).")
        Dim enTitle As String = If(expired, "Your TMS session has expired.", "Direct access to Movement Orders is restricted.")
        Dim enText As String = If(expired, "Please sign in to TMS again.", "Please use the Orders tab within TMS.")
        Response.Write("<!doctype html><html lang='en'><head><meta charset='utf-8'><meta name='viewport' content='width=device-width,initial-scale=1'><title>TMS | Access Restricted</title><style>" &
            "*{box-sizing:border-box}body{margin:0;background:#f5f6f8;color:#171717;font-family:Tahoma,Arial,sans-serif;min-height:100vh;display:flex;align-items:center;justify-content:center;padding:24px}main{width:100%;max-width:740px;background:#fff;border:1px solid #e7e7e7;border-radius:22px;padding:32px;text-align:center;box-shadow:0 12px 44px rgba(0,0,0,.06)}.shield{width:64px;height:64px;border-radius:50%;background:#fbe9eb;display:grid;place-items:center;margin:0 auto 16px;color:#a40000}h1{font-size:22px;margin:0 0 12px}.brand,.foot{color:#666;font-size:13px}.brand{letter-spacing:1px;padding-bottom:22px;border-bottom:1px solid #e5e5e5}.identity{padding:30px 0 34px}.identity h2{display:inline-block;margin:0 0 18px;color:#a40000;font-size:clamp(24px,5vw,40px);font-weight:900;border-bottom:6px double #a40000;padding-bottom:8px}.name{font-size:clamp(24px,5vw,44px);font-weight:800;overflow-wrap:anywhere}.notice{max-width:540px;margin:24px auto 16px;padding:20px;background:#f8f8f9;border-radius:14px;font-size:15px;line-height:1.9}.notice p{margin:10px 0}.notice hr{border:0;border-top:1px solid #ddd;margin:18px 0}.foot{margin-top:16px}@media(max-width:480px){body{padding:12px}main{padding:20px}.notice{padding:14px}}</style></head><body><main>" &
            "<div class='shield' aria-hidden='true'><svg width='32' height='32' viewBox='0 0 24 24' fill='none' stroke='currentColor' stroke-width='1.8' stroke-linecap='round' stroke-linejoin='round'><path d='M12 2l8 4v6c0 5-4 8-8 10-4-2-8-5-8-10V6z'/><path d='M12 8v5M12 16h.01'/></svg></div><h1>Access Restricted</h1><div class='brand'>ROYAL JORDANIAN | TMS</div>" & identity &
            "<section class='notice'><div lang='ar' dir='rtl'><strong>" & Server.HtmlEncode(arTitle) & "</strong><p>" & Server.HtmlEncode(arText) & "</p></div><hr><strong>" & Server.HtmlEncode(enTitle) & "</strong><p>" & Server.HtmlEncode(enText) & "</p></section><div class='foot'>&#128274; Authorized TMS access only</div></main></body></html>")
        Response.End()
    End Sub

    Protected Overrides Sub OnPreInit(ByVal e As EventArgs)
        Dim uid As Integer = TmsAuthenticatedID()
        If uid <= 0 Then
            StopOrderRequest(True)
            Return
        End If
        ' Compatibility aliases, always copied from the authenticated TMS session.
        Session("ID") = uid.ToString(System.Globalization.CultureInfo.InvariantCulture)
        Session("Permission") = Convert.ToString(Session("per"))
        ViewStateUserKey = Session.SessionID & ":" & uid.ToString(System.Globalization.CultureInfo.InvariantCulture)
        MyBase.OnPreInit(e)
    End Sub

    Protected Property OriginalCreatorText As String
        Get
            Return Convert.ToString(ViewState("OriginalCreatorText"))
        End Get
        Set(ByVal value As String)
            ViewState("OriginalCreatorText") = value
        End Set
    End Property

    ' Insert a print-visible officer caption beside the existing order-number control.
    ' This avoids replacing the current ASPX markup or introducing new server-control IDs.
    Private Sub RegisterOfficerPrintStyle()
        Dim css As String = _
            ".tms-officer-vehicle-heading{display:grid!important;grid-template-columns:minmax(0,1fr) auto!important;direction:ltr!important;width:100%!important;max-width:none!important;box-sizing:border-box!important;align-items:center!important;gap:8px!important;margin:0 0 4px!important;}.tms-officer-vehicle-heading>.tms-print-officer-box{grid-column:1!important;grid-row:1!important;justify-self:start!important;margin-left:0!important;margin-right:auto!important;}.tms-officer-vehicle-heading>.tms-vehicle-caption{grid-column:2!important;grid-row:1!important;justify-self:end!important;direction:rtl!important;text-align:right!important;margin:0!important;}" & _
            ".tms-print-officer-row{display:block!important;clear:both!important;width:100%!important;text-align:left!important;direction:ltr!important;margin:4px 0!important;box-sizing:border-box!important;break-inside:avoid!important;}" & _
            ".tms-print-officer-box{display:inline-flex!important;direction:rtl!important;align-items:center!important;gap:6px!important;padding:2px 6px!important;border:1px solid #7f0000!important;border-radius:4px!important;background:#fff!important;max-width:100%!important;box-sizing:border-box!important;font-size:inherit!important;line-height:1.35!important;break-inside:avoid!important;}" & _
            ".tms-print-officer-title{display:inline-block!important;font-size:inherit!important;font-family:inherit!important;font-weight:bold!important;color:#7f0000!important;text-decoration:none!important;border-bottom:3px double currentColor!important;padding-bottom:1px!important;white-space:nowrap!important;}" & _
            ".tms-print-officer-name{display:inline-block!important;font-size:inherit!important;font-family:inherit!important;font-weight:bold!important;color:#7f0000!important;text-align:center!important;overflow-wrap:anywhere!important;}" & _
            "@media print{.tms-print-officer-box{border-color:#000!important;background:#fff!important;}.tms-print-officer-title{color:#000!important;border-bottom:3px double #000!important;}.tms-print-officer-name{color:#000!important;}}"
        Dim js As String = "(function(){var s=document.getElementById('tmsOfficerPrintStyle');" & _
            "if(!s){s=document.createElement('style');s.id='tmsOfficerPrintStyle';s.type='text/css';document.head.appendChild(s);}" & _
            "s.textContent=" & System.Web.HttpUtility.JavaScriptStringEncode(css, True) & ";})();"
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "TmsOfficerPrintStyle", js, True)
    End Sub

    Protected Sub ShowOriginalCreator(ByVal sender As Object, ByVal e As EventArgs) Handles Me.PreRender
        RegisterOfficerPrintStyle()
        If lblOrderPill Is Nothing Then Return
        Dim js As String = "(function(){var old=document.getElementById('tmsOriginalOfficerBox');if(old)old.remove();" & _
            "var anchor=document.getElementById(" & System.Web.HttpUtility.JavaScriptStringEncode(lblOrderPill.ClientID, True) & ");" & _
            "var value=" & System.Web.HttpUtility.JavaScriptStringEncode(OriginalCreatorText, True) & ";" & _
            "if(!anchor||!value)return;var root=anchor.closest('[id$=printArea]')||document.getElementById('printArea');if(!root)return;" & _
            "var group=anchor.closest('.order-number');var wrap=root.querySelector('.tms-officer-vehicle-heading');var heading=null;var label=" & System.Web.HttpUtility.JavaScriptStringEncode("بيانات المركبة", True) & ";" & _
            "var nodes=root.querySelectorAll('h1,h2,h3,h4,h5,h6,div,span,p,legend,strong,b,td,th');for(var i=0;i<nodes.length;i++){var n=nodes[i];if(!n.contains(anchor)&&n.textContent.trim().replace(/\s+/g,' ')===label){if(!heading||heading.contains(n))heading=n;}}" & _
            "if(heading){while(heading.parentElement&&heading.parentElement!==root&&!heading.parentElement.contains(anchor)&&heading.parentElement.textContent.trim().replace(/\s+/g,' ')===label){heading=heading.parentElement;}}" & _
            "var row=document.createElement('div');row.id='tmsOriginalOfficerBox';row.className='tms-print-officer-row';" & _
            "var box=document.createElement('span');box.className='tms-print-officer-box';box.dir='rtl';" & _
            "var title=document.createElement('span');title.className='tms-print-officer-title';title.textContent=" & System.Web.HttpUtility.JavaScriptStringEncode("مأمور النقليات", True) & ";" & _
            "var name=document.createElement('span');name.className='tms-print-officer-name';name.dir='auto';name.textContent=value;box.appendChild(title);box.appendChild(name);if(!wrap&&heading){var fs=window.getComputedStyle(heading).fontSize;wrap=document.createElement('div');wrap.className='tms-officer-vehicle-heading';wrap.style.setProperty('font-size',fs,'important');heading.parentNode.insertBefore(wrap,heading);heading.classList.add('tms-vehicle-caption');wrap.appendChild(heading);}if(wrap){var caption=wrap.querySelector('.tms-vehicle-caption');if(caption){var fs=window.getComputedStyle(caption).fontSize;box.style.setProperty('font-size',fs,'important');}box.id='tmsOriginalOfficerBox';wrap.insertBefore(box,wrap.firstChild);}else{row.style.setProperty('text-align','left','important');row.appendChild(box);root.insertBefore(row,root.firstChild);}" & _
            "})();"
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "TmsOriginalOfficerCaption", js, True)
    End Sub

    Protected Property CrewMapData As String
        Get
            Dim value As Object = ViewState("CrewMapData")

            If value Is Nothing Then
                Return String.Empty
            End If

            Return value.ToString()
        End Get

        Set(ByVal value As String)
            ViewState("CrewMapData") = value
        End Set
    End Property


    '=========================================================
    ' QUICK CREW ROUTE ANALYSIS
    ' Pickup  : farthest -> nearest to airport
    ' Drop-off: nearest  -> farthest from airport
    ' Uses GeofencePoints coordinates and keeps the row data together.
    '=========================================================
    Private Class RouteCrewRow
        Public OriginalIndex As Integer
        Public CrewID As String
        Public CrewName As String
        Public CrewAddress As String
        Public CrewTime As String
        Public Latitude As Double
        Public Longitude As Double
        Public AirportDistance As Double
        Public CrewArea As Integer
        Public BaseLatitude As Double
        Public BaseLongitude As Double
        Public HasLocation As Boolean
    End Class

    Private Const RouteAirportLat As Double = 31.717886505070354
    Private Const RouteAirportLng As Double = 35.968139619793966
    Private Const RouteCityTerminalLat As Double = 31.957180248018982
    Private Const RouteCityTerminalLng As Double = 35.856465416174458

    Private Function RouteDistanceKm(ByVal lat1 As Double, ByVal lon1 As Double, ByVal lat2 As Double, ByVal lon2 As Double) As Double
        Const earthRadiusKm As Double = 6371.0088
        Dim dLat As Double = (lat2 - lat1) * Math.PI / 180.0
        Dim dLon As Double = (lon2 - lon1) * Math.PI / 180.0
        Dim a As Double = Math.Sin(dLat / 2.0) * Math.Sin(dLat / 2.0) + Math.Cos(lat1 * Math.PI / 180.0) * Math.Cos(lat2 * Math.PI / 180.0) * Math.Sin(dLon / 2.0) * Math.Sin(dLon / 2.0)
        Return earthRadiusKm * 2.0 * Math.Atan2(Math.Sqrt(a), Math.Sqrt(1.0 - a))
    End Function

    Private Sub LoadRouteCoordinates(ByVal rows As System.Collections.Generic.List(Of RouteCrewRow))
        Using con As New SqlConnection(conStr)
            con.Open()

            Const sql As String =
                "SELECT " &
                "AVG(CAST(g.Latitude AS FLOAT)) AS Latitude, " &
                "AVG(CAST(g.Longitude AS FLOAT)) AS Longitude, " &
                "ISNULL((SELECT TOP 1 CONVERT(NVARCHAR(20), fr.Area) " &
                "        FROM FullRoster fr " &
                "        WHERE LTRIM(RTRIM(CONVERT(NVARCHAR(50), fr.CID)))=@ID " &
                "          AND fr.Area IS NOT NULL " &
                "          AND LTRIM(RTRIM(CONVERT(NVARCHAR(20), fr.Area)))<>'' " &
                "        ORDER BY fr.DAtee DESC), 1) AS CrewArea " &
                "FROM GeofencePoints g " &
                "WHERE LTRIM(RTRIM(CONVERT(NVARCHAR(50), g.ID)))=@ID " &
                "  AND g.Latitude IS NOT NULL " &
                "  AND g.Longitude IS NOT NULL"

            For Each row As RouteCrewRow In rows
                If String.IsNullOrWhiteSpace(row.CrewID) Then Continue For

                Using cmd As New SqlCommand(sql, con)
                    cmd.Parameters.Add("@ID", SqlDbType.NVarChar, 50).Value = row.CrewID.Trim()

                    Using dr As SqlDataReader = cmd.ExecuteReader()
                        If dr.Read() AndAlso
                           Not Convert.IsDBNull(dr("Latitude")) AndAlso
                           Not Convert.IsDBNull(dr("Longitude")) Then

                            row.Latitude = Convert.ToDouble(dr("Latitude"))
                            row.Longitude = Convert.ToDouble(dr("Longitude"))

                            row.CrewArea = 1
                            If Not Convert.IsDBNull(dr("CrewArea")) Then
                                Dim parsedArea As Integer
                                If Integer.TryParse(dr("CrewArea").ToString().Trim(), parsedArea) AndAlso parsedArea = 2 Then
                                    row.CrewArea = 2
                                End If
                            End If

                            If row.CrewArea = 2 Then
                                row.BaseLatitude = RouteCityTerminalLat
                                row.BaseLongitude = RouteCityTerminalLng
                            Else
                                row.CrewArea = 1
                                row.BaseLatitude = RouteAirportLat
                                row.BaseLongitude = RouteAirportLng
                            End If

                            ' AirportDistance is retained as the existing property name,
                            ' but now represents distance to the crew member's correct base.
                            row.AirportDistance =
                                RouteDistanceKm(
                                    row.BaseLatitude,
                                    row.BaseLongitude,
                                    row.Latitude,
                                    row.Longitude
                                )

                            row.HasLocation = True
                        End If
                    End Using
                End Using
            Next
        End Using
    End Sub

    Private Function BuildRouteOrder(ByVal located As System.Collections.Generic.List(Of RouteCrewRow), ByVal pickupMode As Boolean) As System.Collections.Generic.List(Of RouteCrewRow)
        Dim result As New System.Collections.Generic.List(Of RouteCrewRow)()
        Dim remaining As New System.Collections.Generic.List(Of RouteCrewRow)(located)
        While remaining.Count > 0
            Dim chosen As RouteCrewRow = Nothing
            If result.Count = 0 Then
                For Each candidate As RouteCrewRow In remaining
                    If chosen Is Nothing OrElse (pickupMode AndAlso candidate.AirportDistance > chosen.AirportDistance) OrElse (Not pickupMode AndAlso candidate.AirportDistance < chosen.AirportDistance) Then chosen = candidate
                Next
            Else
                Dim previous As RouteCrewRow = result(result.Count - 1)
                Dim bestLeg As Double = Double.MaxValue
                For Each candidate As RouteCrewRow In remaining
                    Dim directionOK As Boolean = If(pickupMode, candidate.AirportDistance <= previous.AirportDistance + 0.05, candidate.AirportDistance >= previous.AirportDistance - 0.05)
                    If directionOK Then
                        Dim leg As Double = RouteDistanceKm(previous.Latitude, previous.Longitude, candidate.Latitude, candidate.Longitude)
                        If chosen Is Nothing OrElse leg < bestLeg Then
                            chosen = candidate
                            bestLeg = leg
                        End If
                    End If
                Next
                If chosen Is Nothing Then
                    For Each candidate As RouteCrewRow In remaining
                        If chosen Is Nothing OrElse (pickupMode AndAlso candidate.AirportDistance > chosen.AirportDistance) OrElse (Not pickupMode AndAlso candidate.AirportDistance < chosen.AirportDistance) Then chosen = candidate
                    Next
                End If
            End If
            result.Add(chosen)
            remaining.Remove(chosen)
        End While
        Return result
    End Function

    Private Function AnalyzeAndReorderRoute(ByVal pickupMode As Boolean, ByVal applyChanges As Boolean, ByVal notifyOfficer As Boolean) As Boolean
        Dim rows As New System.Collections.Generic.List(Of RouteCrewRow)()
        For i As Integer = 1 To 10
            Dim row As New RouteCrewRow()
            row.OriginalIndex = i
            If pickupMode Then
                row.CrewID = GetTxt("arrid" & i).Trim()
                row.CrewName = GetTxt("arrname" & i)
                row.CrewAddress = GetTxt("arrAddress_" & i)
                row.CrewTime = GetTxt("ArrTime_" & i)
            Else
                row.CrewID = GetTxt("txtUpID_" & i).Trim()
                row.CrewName = GetTxt("txtUpName_" & i)
                row.CrewAddress = GetTxt("txtUpAddress_" & i)
                row.CrewTime = GetTxt("txtUpTime_" & i)
            End If
            If row.CrewID <> "" OrElse row.CrewName.Trim() <> "" OrElse row.CrewAddress.Trim() <> "" Then rows.Add(row)
        Next
        If rows.Count < 2 Then Return False

        LoadRouteCoordinates(rows)
        Dim located As New System.Collections.Generic.List(Of RouteCrewRow)()
        Dim missing As New System.Collections.Generic.List(Of RouteCrewRow)()
        For Each row As RouteCrewRow In rows
            If row.HasLocation Then located.Add(row) Else missing.Add(row)
        Next
        If located.Count < 2 Then Return False

        Dim ordered As System.Collections.Generic.List(Of RouteCrewRow) = BuildRouteOrder(located, pickupMode)
        For Each row As RouteCrewRow In missing
            ordered.Add(row)
        Next

        Dim changed As Boolean = False
        For i As Integer = 0 To ordered.Count - 1
            If ordered(i).OriginalIndex <> i + 1 Then changed = True
        Next
        If Not changed Then Return False

        ' Analysis-only mode: report that a different order is recommended,
        ' but do not change any officer-entered row yet.
        If Not applyChanges Then Return True

        For i As Integer = 1 To 10
            If pickupMode Then ClearPickupRow(i) Else ClearArrivalRow(i)
        Next
        For i As Integer = 0 To ordered.Count - 1
            Dim row As RouteCrewRow = ordered(i)
            If pickupMode Then
                SetPickupRow(i + 1, row.CrewID, row.CrewName, row.CrewAddress, row.CrewTime)
            Else
                SetArrivalRow(i + 1, row.CrewID, row.CrewName, row.CrewAddress)
                SetTxt("txtUpTime_" & (i + 1).ToString(), row.CrewTime)
            End If
        Next

        ' No second notification after rearrangement. The officer already confirmed the decision.

        Return True
    End Function

    Private Function HasMultipleRouteCrew() As Boolean
        Dim crewCount As Integer = 0

        For i As Integer = 1 To 10
            If GetTxt("arrid" & i).Trim() <> "" OrElse
               GetTxt("arrname" & i).Trim() <> "" OrElse
               GetTxt("arrAddress_" & i).Trim() <> "" Then
                crewCount += 1
            End If

            If GetTxt("txtUpID_" & i).Trim() <> "" OrElse
               GetTxt("txtUpName_" & i).Trim() <> "" OrElse
               GetTxt("txtUpAddress_" & i).Trim() <> "" Then
                crewCount += 1
            End If

            If crewCount > 1 Then Return True
        Next

        Return False
    End Function

    Private Sub SaveOfficerRouteSnapshot()
        Dim values As New List(Of String)()

        For i As Integer = 1 To 10
            values.Add(GetTxt("arrid" & i))
            values.Add(GetTxt("arrname" & i))
            values.Add(GetTxt("arrAddress_" & i))
            values.Add(GetTxt("ArrTime_" & i))

            values.Add(GetTxt("txtUpID_" & i))
            values.Add(GetTxt("txtUpName_" & i))
            values.Add(GetTxt("txtUpAddress_" & i))
            values.Add(GetTxt("txtUpTime_" & i))
        Next

        ViewState("OfficerRouteSnapshot") = values.ToArray()
    End Sub

    Private Sub RestoreOfficerRouteSnapshot()
        Dim raw As Object = ViewState("OfficerRouteSnapshot")
        If raw Is Nothing Then Return

        Dim values() As String = TryCast(raw, String())
        If values Is Nothing OrElse values.Length <> 80 Then Return

        Dim p As Integer = 0

        For i As Integer = 1 To 10
            SetTxt("arrid" & i, values(p)) : p += 1
            SetTxt("arrname" & i, values(p)) : p += 1
            SetTxt("arrAddress_" & i, values(p)) : p += 1
            SetTxt("ArrTime_" & i, values(p)) : p += 1

            SetTxt("txtUpID_" & i, values(p)) : p += 1
            SetTxt("txtUpName_" & i, values(p)) : p += 1
            SetTxt("txtUpAddress_" & i, values(p)) : p += 1
            SetTxt("txtUpTime_" & i, values(p)) : p += 1
        Next
    End Sub

    Private Sub AskOfficerForRouteDecision(ByVal pickupChanged As Boolean, ByVal arrivalChanged As Boolean)
        Dim message As String =
            TmsSmartKmValidator.Arabic("\u0647\u0644 \u062A\u0631\u064A\u062F \u0625\u0639\u0627\u062F\u0629 \u062A\u0631\u062A\u064A\u0628 \u0627\u0644\u0637\u0627\u0642\u0645 \u062D\u0633\u0628 \u0627\u0644\u0645\u0648\u0627\u0642\u0639 \u0642\u0628\u0644 \u062D\u0641\u0638 \u0627\u0644\u062A\u0639\u062F\u064A\u0644\u061F")

        Dim js As String =
            "showRouteDecisionModal('" &
            EscapeJavaScriptString(message) &
            "','" & btnRouteYes.ClientID &
            "','" & btnRouteNo.ClientID & "');"

        ScriptManager.RegisterStartupScript(
            Me,
            Me.GetType(),
            "RouteDecision_" & DateTime.Now.Ticks.ToString(),
            js,
            True
        )
    End Sub

    Protected Sub btnRouteYes_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRouteYes.Click
        ' Not used. Confirmation is handled client-side before postback.
    End Sub

    Protected Sub btnRouteNo_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRouteNo.Click
        ' Not used. Confirmation is handled client-side before postback.
    End Sub

    Protected Sub Page_PreRender_RouteAnalysis(ByVal sender As Object, ByVal e As EventArgs) Handles Me.PreRender
        ' Intentionally empty. Amendment rows must never be rearranged automatically.
    End Sub

    ' Close-on-save is reserved for an order opened by a direct order-number link.
    ' Orders opened from this page's own search results remain editable after save.
    Private Function IsLinkedOrderRequest() As Boolean
        Dim orderID As Integer
        Dim source As String = Convert.ToString(Request.QueryString("src"))
        Return Integer.TryParse(Convert.ToString(Request.QueryString("orderID")), orderID) AndAlso
               orderID > 0 AndAlso
               (String.Equals(source, "UnclosedOrders", StringComparison.OrdinalIgnoreCase) OrElse
                String.Equals(source, "DailyReport", StringComparison.OrdinalIgnoreCase))
    End Function

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load

        Response.ContentEncoding =
            System.Text.Encoding.UTF8

        Response.Charset = "utf-8"

        If Not IsPostBack Then
            txtSearchDate.Text = DateTime.Today.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
            btnUpdate.Text = "حفظ وطباعة"

            Panel1.Visible = False
            footerBar.Visible = False

            If Request.QueryString("src") IsNot Nothing Then

                Dim sourcePage As String =
                    Request.QueryString("src")

                If sourcePage = "UnclosedOrders" Then

                    If Request.QueryString("orderID") IsNot Nothing Then

                        Dim orderID As Integer
                        If Integer.TryParse(Request.QueryString("orderID"), orderID) Then

                            lblOrderPill.Text = orderID.ToString()

                            hfOrderID.Value = orderID.ToString()

                            hfEditVisible.Value = "1"

                            pnlEdit.Visible = True
                            pnlEdit.Enabled = True
                            upSearch.Visible = False

                            Panel1.Visible = True
                            Panel1.Enabled = True
                            footerBar.Visible = True

                            LoadOrder(orderID)
                            LoadPickup(orderID)
                            LoadArrivel(orderID)
                            upEdit.Update()

                        End If

                    End If

                ElseIf sourcePage = "DailyReport" Then

                    If Request.QueryString("orderID") IsNot Nothing Then

                        Dim orderID As Integer

                        If Integer.TryParse(Request.QueryString("orderID"), orderID) Then

                            lblOrderPill.Text = orderID.ToString()

                            hfOrderID.Value = orderID.ToString()

                            hfEditVisible.Value = "1"

                            pnlEdit.Visible = True
                            pnlEdit.Enabled = True
                            upSearch.Visible = False

                            Panel1.Visible = False
                            footerBar.Visible = False

                            LoadOrder(orderID)
                            LoadPickup(orderID)
                            LoadArrivel(orderID)

                            upEdit.Update()

                        End If

                    End If

                End If

            End If

            If upSearch.Visible Then LoadSearchBusOptions()
        End If

    End Sub
    Private Sub LoadOrderFromQueryString(
        ByVal showMileage As Boolean,
        ByVal enableMileage As Boolean,
        ByVal hideFooter As Boolean
    )

        If Request.QueryString("orderID") Is Nothing Then
            Exit Sub
        End If

        Dim orderID As Integer

        If Not Integer.TryParse(
            Request.QueryString("orderID"),
            orderID
        ) Then
            Exit Sub
        End If

        lblOrderPill.Text = orderID.ToString()
        hfOrderID.Value = orderID.ToString()
        hfEditVisible.Value = "1"

        pnlEdit.Visible = True
        upSearch.Visible = False
        pnlEdit.Enabled = False

        Panel1.Visible = showMileage
        Panel1.Enabled = enableMileage
        footerBar.Visible = Not hideFooter

        LoadOrder(orderID)
        LoadPickup(orderID)
        LoadArrivel(orderID)

        upEdit.Update()

    End Sub

    '=========================================================
    ' MAP - SAME METHOD USED IN order.aspx
    ' GeofencePoints.ID = crew ID
    '=========================================================
    Private Function EscapeJavaScriptString(ByVal value As String) As String
        If value Is Nothing Then
            Return String.Empty
        End If

        Return value _
            .Replace("\", "\\") _
            .Replace("""", "\""") _
            .Replace("'", "\'") _
            .Replace(vbCr, "\r") _
            .Replace(vbLf, "\n")

    End Function

    Protected Sub lnkCloseMap_Click(
    ByVal sender As Object,
    ByVal e As EventArgs
) Handles lnkCloseMap.Click

        pnlCrewMap.Visible = False

        pnlEdit.Visible = True
        Panel1.Visible = True
        footerBar.Visible = True

        upEdit.Update()

    End Sub

    Protected Sub lnkShowCrewMap_Click(
     ByVal sender As Object,
     ByVal e As EventArgs
 ) Handles lnkShowCrewMap.Click

        LoadCrewMapFromCurrentPage()

        lblMapOrderNumber.Text =
            lblOrderPill.Text

        pnlCrewMap.Visible = True
        pnlEdit.Visible = True
        pnlEdit.Enabled = True
        Panel1.Visible = True
        footerBar.Visible = True

        upEdit.Update()

        Dim js As New StringBuilder()

        js.AppendLine("setTimeout(function(){")

        js.AppendLine(
            "if(typeof LoadCrewMap !== 'function'){" &
            "alert('LoadCrewMap function not found');" &
            "return;" &
            "}"
        )

        js.AppendLine(
            "if(typeof AddCrew !== 'function'){" &
            "alert('AddCrew function not found');" &
            "return;" &
            "}"
        )

        js.AppendLine(
            "if(typeof drawCrewRoute !== 'function'){" &
            "alert('drawCrewRoute function not found');" &
            "return;" &
            "}"
        )

        js.AppendLine("LoadCrewMap();")

        If String.IsNullOrWhiteSpace(CrewMapData) Then

            js.AppendLine(
                "document.getElementById('routeSummary').innerHTML=" &
                """<span class='route-error'>" &
                TmsSmartKmValidator.Arabic("\u0644\u0645 \u064A\u062A\u0645 \u0627\u0644\u0639\u062B\u0648\u0631 \u0639\u0644\u0649 \u0646\u0642\u0627\u0637 \u0645\u0646 \u0642\u0627\u0639\u062F\u0629 \u0627\u0644\u0628\u064A\u0627\u0646\u0627\u062A.") &
                "</span>"";"
            )

        Else

            js.AppendLine("setTimeout(function(){")
            js.AppendLine(CrewMapData)
            js.AppendLine("var allAreaPoints=pickupRoutePoints.concat(arrivalRoutePoints);")
            js.AppendLine("var cityCount=allAreaPoints.filter(function(p){return p.CrewArea===2;}).length;")
            js.AppendLine("var airportCount=allAreaPoints.filter(function(p){return p.CrewArea===1;}).length;")
            js.AppendLine("selectRouteStart(cityCount>airportCount?'CITY_TERMINAL':'AIRPORT');")

            js.AppendLine(
                "document.getElementById('routeSummary').innerHTML=" &
                TmsSmartKmValidator.Arabic("""\u0627\u062E\u062A\u0631 \u0646\u0642\u0637\u0629 \u0627\u0644\u0628\u062F\u0627\u064A\u0629: \u0627\u0644\u0645\u0637\u0627\u0631 \u0623\u0648 \u0645\u0628\u0646\u0649 \u0627\u0644\u0645\u062F\u064A\u0646\u0629."";")
            )

            js.AppendLine("},800);")

        End If

        js.AppendLine("},1000);")

        ScriptManager.RegisterStartupScript(
            upEdit,
            upEdit.GetType(),
            "CrewMap_" & DateTime.Now.Ticks.ToString(),
            js.ToString(),
            True
        )

    End Sub

    Private Function FindControlRecursive(ByVal root As Control, ByVal id As String) As Control
        If root Is Nothing Then
            Return Nothing
        End If

        If root.ID = id Then
            Return root
        End If

        For Each child As Control In root.Controls

            Dim found As Control =
                FindControlRecursive(child, id)

            If found IsNot Nothing Then
                Return found
            End If

        Next

        Return Nothing

    End Function
    Private Sub AddCrewFromPage(ByVal sb As StringBuilder, ByVal con As SqlConnection, ByVal crewType As String, ByVal idCtrl As String, ByVal nameCtrl As String, ByVal addressCtrl As String, ByVal timeCtrl As String)

        Dim txtID As TextBox =
            TryCast(
                FindControlRecursive(
                    Me.Page,
                    idCtrl
                ), 
                TextBox
            )

        Dim txtName As TextBox =
            TryCast(
                FindControlRecursive(
                    Me.Page,
                    nameCtrl
                ), 
                TextBox
            )

        Dim txtAddress As TextBox =
            TryCast(
                FindControlRecursive(
                    Me.Page,
                    addressCtrl
                ), 
                TextBox
            )

        Dim txtTime As TextBox =
            TryCast(
                FindControlRecursive(
                    Me.Page,
                    timeCtrl
                ), 
                TextBox
            )

        If txtID Is Nothing Then
            Exit Sub
        End If

        Dim crewID As String =
            txtID.Text.Trim()

        If crewID = String.Empty Then
            Exit Sub
        End If

        Dim crewName As String = String.Empty
        Dim displayedAddress As String = String.Empty
        Dim routeTime As String = String.Empty

        If txtName IsNot Nothing Then
            crewName = txtName.Text.Trim()
        End If

        If txtAddress IsNot Nothing Then
            displayedAddress = txtAddress.Text.Trim()
        End If

        If txtTime IsNot Nothing Then
            routeTime = txtTime.Text.Trim()
        End If

        Const sql As String =
            "SELECT TOP 1 " &
            "       ID, " &
            "       GeofenceName, " &
            "       Latitude, " &
            "       Longitude " &
            "FROM GeofencePoints " &
            "WHERE CONVERT(NVARCHAR(50), ID) = @ID " &
            "  AND Latitude IS NOT NULL " &
            "  AND Longitude IS NOT NULL"

        Using cmd As New SqlCommand(
            sql,
            con
        )

            cmd.Parameters.Add(
                "@ID",
                SqlDbType.NVarChar,
                50
            ).Value = crewID

            Using dr As SqlDataReader =
                cmd.ExecuteReader()

                If dr.Read() Then

                    Dim poiName As String =
                        Convert.ToString(
                            dr("GeofenceName")
                        ).Trim()

                    Dim latitude As Decimal =
                        Convert.ToDecimal(
                            dr("Latitude")
                        )

                    Dim longitude As Decimal =
                        Convert.ToDecimal(
                            dr("Longitude")
                        )

                    sb.AppendFormat(
                        CultureInfo.InvariantCulture,
                        "AddCrew(""{0}"",""{1}"",""{2}"",{3},{4},""{5}"",""{6}"",""{7}"");",
                        EscapeJavaScriptString(crewID),
                        EscapeJavaScriptString(crewName),
                        EscapeJavaScriptString(poiName),
                        latitude,
                        longitude,
                        EscapeJavaScriptString(
                            crewType.ToUpperInvariant()
                        ),
                        EscapeJavaScriptString(
                            displayedAddress
                        ),
                        EscapeJavaScriptString(
                            routeTime
                        )
                    )

                    sb.AppendLine()

                End If

            End Using

        End Using

    End Sub

    '=========================================================
    ' SEARCH / CLEAR
    '=========================================================
    Private Sub LoadCrewMapFromCurrentPage()

        Dim script As New StringBuilder()
        Dim missingIDs As New List(Of String)()

        Dim pickupIDs() As TextBox = {
            arrid1, arrid2, arrid3, arrid4, arrid5,
            arrid6, arrid7, arrid8, arrid9, arrid10
        }

        Dim pickupNames() As TextBox = {
            arrname1, arrname2, arrname3, arrname4, arrname5,
            arrname6, arrname7, arrname8, arrname9, arrname10
        }

        Dim arrivalIDs() As TextBox = {
            txtUpID_1, txtUpID_2, txtUpID_3, txtUpID_4, txtUpID_5,
            txtUpID_6, txtUpID_7, txtUpID_8, txtUpID_9, txtUpID_10
        }

        Dim arrivalNames() As TextBox = {
            txtUpName_1, txtUpName_2, txtUpName_3, txtUpName_4, txtUpName_5,
            txtUpName_6, txtUpName_7, txtUpName_8, txtUpName_9, txtUpName_10
        }

        Using con As New SqlConnection(conStr)

            con.Open()

            ' Pickup points first
            For i As Integer = 0 To pickupIDs.Length - 1

                AddCrewPoint(
                    script,
                    missingIDs,
                    con,
                    pickupIDs(i),
                    pickupNames(i),
                    "PICKUP"
                )

            Next

            ' Arrival points second
            For i As Integer = 0 To arrivalIDs.Length - 1

                AddCrewPoint(
                    script,
                    missingIDs,
                    con,
                    arrivalIDs(i),
                    arrivalNames(i),
                    "ARRIVAL"
                )

            Next

        End Using

        CrewMapData = script.ToString()

        If missingIDs.Count > 0 Then

            CrewMapData &=
                TmsSmartKmValidator.Arabic("alert('\u0644\u0645 \u064A\u062A\u0645 \u0627\u0644\u0639\u062B\u0648\u0631 \u0639\u0644\u0649 \u0627\u0644\u0645\u0648\u0627\u0642\u0639 \u0644\u0644\u0623\u0631\u0642\u0627\u0645 \u0627\u0644\u062A\u0627\u0644\u064A\u0629: ") &
                EscapeJavaScriptString(
                    String.Join(TmsSmartKmValidator.Arabic("\u060C "), missingIDs.ToArray())
                ) &
                "');"

        End If

    End Sub
    Private Sub AddCrewPoint(ByVal script As StringBuilder, ByVal missingIDs As List(Of String), ByVal con As SqlConnection, ByVal idTextBox As TextBox, ByVal nameTextBox As TextBox, ByVal crewType As String)

        If idTextBox Is Nothing Then
            Exit Sub
        End If

        Dim crewID As String =
            idTextBox.Text.Trim()

        If crewID = String.Empty Then
            Exit Sub
        End If

        Dim crewName As String =
            String.Empty

        If nameTextBox IsNot Nothing Then
            crewName = nameTextBox.Text.Trim()
        End If

        Dim crewArea As Integer = 1
        Const areaSql As String =
            "SELECT TOP 1 CONVERT(NVARCHAR(20), Area) FROM dbo.FullRoster " &
            "WHERE LTRIM(RTRIM(CONVERT(NVARCHAR(50), CID)))=@CID " &
            "AND Area IS NOT NULL AND LTRIM(RTRIM(CONVERT(NVARCHAR(20), Area)))<>'' " &
            "ORDER BY DAtee DESC"
        Using areaCmd As New SqlCommand(areaSql, con)
            areaCmd.Parameters.Add("@CID", SqlDbType.NVarChar, 50).Value = crewID
            Dim rawArea As Object = areaCmd.ExecuteScalar()
            Dim parsedArea As Integer
            If rawArea IsNot Nothing AndAlso Integer.TryParse(Convert.ToString(rawArea).Trim(), parsedArea) AndAlso parsedArea = 2 Then
                crewArea = 2
            End If
        End Using

        Const sql As String =
      "SELECT " &
      "    CONVERT(NVARCHAR(50), ID) AS ID, " &
      "    MAX(GeofenceName) AS GeofenceName, " &
      "    AVG(CAST(Latitude AS FLOAT)) AS Latitude, " &
      "    AVG(CAST(Longitude AS FLOAT)) AS Longitude " &
      "FROM GeofencePoints " &
      "WHERE LTRIM(RTRIM(CONVERT(NVARCHAR(50), ID))) = @ID " &
      "  AND Latitude IS NOT NULL " &
      "  AND Longitude IS NOT NULL " &
      "GROUP BY CONVERT(NVARCHAR(50), ID);"

        Using cmd As New SqlCommand(sql, con)

            cmd.Parameters.Add(
                "@ID",
                SqlDbType.NVarChar,
                50
            ).Value = crewID

            Using reader As SqlDataReader =
                cmd.ExecuteReader()

                If reader.Read() Then

                    Dim poiName As String =
                        Convert.ToString(
                            reader("GeofenceName")
                        ).Trim()

                    Dim latitude As Double =
                        Convert.ToDouble(
                            reader("Latitude")
                        )

                    Dim longitude As Double =
                        Convert.ToDouble(
                            reader("Longitude")
                        )

                    script.AppendFormat(
                        CultureInfo.InvariantCulture,
                        "AddCrew(""{0}"",""{1}"",""{2}"",{3},{4},""{5}"",{6});",
                        EscapeJavaScriptString(crewID),
                        EscapeJavaScriptString(crewName),
                        EscapeJavaScriptString(poiName),
                        latitude,
                        longitude,
                        crewType,
                        crewArea
                    )

                    script.AppendLine()

                Else

                    Dim missingDescription As String =
                        crewID

                    If crewName <> String.Empty Then

                        missingDescription &=
                            " - " &
                            crewName

                    End If

                    If Not missingIDs.Contains(
                        missingDescription
                    ) Then

                        missingIDs.Add(
                            missingDescription
                        )

                    End If

                End If

            End Using

        End Using

    End Sub

    Private Sub AddCrewFromPage(
    ByVal script As StringBuilder,
    ByVal con As SqlConnection,
    ByVal crewType As String,
    ByVal idControlID As String,
    ByVal nameControlID As String
)

        Dim txtID As TextBox =
            TryCast(
                FindControlRecursive(
                    Me.Page,
                    idControlID
                ), 
                TextBox
            )

        Dim txtName As TextBox =
            TryCast(
                FindControlRecursive(
                    Me.Page,
                    nameControlID
                ), 
                TextBox
            )

        If txtID Is Nothing Then
            Exit Sub
        End If

        Dim crewID As String =
            txtID.Text.Trim()

        If crewID = String.Empty Then
            Exit Sub
        End If

        Dim crewName As String =
            String.Empty

        If txtName IsNot Nothing Then
            crewName = txtName.Text.Trim()
        End If

        Const sql As String =
            "SELECT TOP 1 " &
            "       ID, " &
            "       GeofenceName, " &
            "       Latitude, " &
            "       Longitude " &
            "FROM GeofencePoints " &
            "WHERE CONVERT(NVARCHAR(50), ID) = @ID " &
            "  AND Latitude IS NOT NULL " &
            "  AND Longitude IS NOT NULL;"

        Using cmd As New SqlCommand(sql, con)

            cmd.Parameters.Add(
                "@ID",
                SqlDbType.NVarChar,
                50
            ).Value = crewID

            Using reader As SqlDataReader =
                cmd.ExecuteReader()

                If reader.Read() Then

                    Dim poiName As String =
                        Convert.ToString(
                            reader("GeofenceName")
                        ).Trim()

                    Dim latitude As Double =
                        Convert.ToDouble(
                            reader("Latitude")
                        )

                    Dim longitude As Double =
                        Convert.ToDouble(
                            reader("Longitude")
                        )

                    script.AppendFormat(
                        CultureInfo.InvariantCulture,
                        "AddCrew(""{0}"",""{1}"",""{2}"",{3},{4},""{5}"");",
                        EscapeJavaScriptString(crewID),
                        EscapeJavaScriptString(crewName),
                        EscapeJavaScriptString(poiName),
                        latitude,
                        longitude,
                        crewType.ToUpperInvariant()
                    )

                    script.AppendLine()

                End If

            End Using

        End Using

    End Sub
    Protected Sub btnClear_Click(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles btnClear.Click

        txtSearchOrderNo.Text = String.Empty
        txtSearchDate.Text = DateTime.Today.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
        txtSearchBus.Text = String.Empty
        LoadSearchBusOptions()
        lblSearchMsg.Text = String.Empty
        lblSaveMsg.Text = String.Empty

        gvOrders.DataSource = Nothing
        gvOrders.DataBind()

        hfEditVisible.Value = "0"

        SetEditVisible(False)
        ClearEdit()

        upEdit.Update()
        upSearch.Update()

    End Sub

    Protected Sub btnSearch_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnSearch.Click

        lblSearchMsg.Text = String.Empty
        lblSaveMsg.Text = String.Empty

        Const sql As String =
            "SELECT orderID, CreatorID, [DATE], DriverName, Bus, " &
            "       StartTime, EndTime " &
            "FROM [GPS].[dbo].[ORDERinfo] " &
            "WHERE (@orderID IS NULL OR orderID = @orderID) " &
            "  AND (@MoveDate IS NULL OR CONVERT(date,[DATE]) = @MoveDate) " &
            "  AND (@Bus IS NULL OR Bus LIKE N'%' + @Bus + N'%') " &
            "ORDER BY orderID DESC;"

        Using con As New SqlConnection(conStr)

            Using cmd As New SqlCommand(sql, con)

                Dim orderID As Integer

                If Integer.TryParse(
                    txtSearchOrderNo.Text.Trim(),
                    orderID
                ) Then

                    cmd.Parameters.Add(
                        "@orderID",
                        SqlDbType.Int
                    ).Value = orderID

                Else

                    cmd.Parameters.Add(
                        "@orderID",
                        SqlDbType.Int
                    ).Value = DBNull.Value

                End If

                Dim movementDate As Date

                If TryParseTmsDate(txtSearchDate.Text, movementDate) Then

                    cmd.Parameters.Add(
                        "@MoveDate",
                        SqlDbType.Date
                    ).Value = movementDate.Date

                Else

                    cmd.Parameters.Add(
                        "@MoveDate",
                        SqlDbType.Date
                    ).Value = DBNull.Value

                End If

                Dim bus As String =
                    txtSearchBus.Text.Trim()

                If bus <> String.Empty Then

                    cmd.Parameters.Add(
                        "@Bus",
                        SqlDbType.NVarChar,
                        50
                    ).Value = bus

                Else

                    cmd.Parameters.Add(
                        "@Bus",
                        SqlDbType.NVarChar,
                        50
                    ).Value = DBNull.Value

                End If

                Dim result As New DataTable()

                Using adapter As New SqlDataAdapter(cmd)
                    adapter.Fill(result)
                End Using

                gvOrders.DataSource = result
                gvOrders.DataBind()

                If result.Rows.Count = 0 Then

                    lblSearchMsg.ForeColor =
                        Drawing.Color.Red

                    lblSearchMsg.Text =
                        TmsSmartKmValidator.Arabic("\u0644\u0627 \u062A\u0648\u062C\u062F \u0646\u062A\u0627\u0626\u062C.")

                Else

                    lblSearchMsg.ForeColor =
                        Drawing.Color.Green

                    lblSearchMsg.Text =
                        TmsSmartKmValidator.Arabic("\u062A\u0645 \u0627\u0644\u0639\u062B\u0648\u0631 \u0639\u0644\u0649 ") &
                        result.Rows.Count.ToString() &
                        TmsSmartKmValidator.Arabic(" \u0646\u062A\u064A\u062C\u0629.")

                End If

            End Using

        End Using

        upEdit.Update()

    End Sub

    '=========================================================
    ' LOAD ORDER
    '=========================================================

    Private Function TryParseTmsDate(ByVal input As String, ByRef result As DateTime) As Boolean
        Dim formats() As String = {"dd/MM/yyyy", "d/M/yyyy", "yyyy-MM-dd", "yyyy-M-d"}
        Return DateTime.TryParseExact(If(input, "").Trim(), formats, CultureInfo.InvariantCulture,
                                      DateTimeStyles.None, result)
    End Function

    Private Function CurrentPickupLookupDate(ByRef result As DateTime) As Boolean
        If TryParseTmsDate(PICKDATE.Text, result) Then Return True
        If TryParseTmsDate(txtMoveDate.Text, result) Then
            PICKDATE.Text = result.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
            Return True
        End If
        lblSaveMsg.ForeColor = Drawing.Color.DarkRed
        lblSaveMsg.Text = "يرجى إدخال تاريخ حركة صحيح قبل البحث عن الطاقم."
        Return False
    End Function

    Private Function IsCrewSavePostback() As Boolean
        Return String.Equals(Request.Form(hfCrewSavePostback.UniqueID), "1", StringComparison.Ordinal) OrElse
               String.Equals(Request.Form(hfRouteRequest.UniqueID), "YES", StringComparison.OrdinalIgnoreCase) OrElse
               String.Equals(Request.Form(hfRouteRequest.UniqueID), "NO", StringComparison.OrdinalIgnoreCase) OrElse
               String.Equals(Request.Form("__EVENTTARGET"), btnUpdate.UniqueID, StringComparison.Ordinal)
    End Function

    Private Sub LoadOrder(
        ByVal orderID As Integer
    )
        OriginalCreatorText = String.Empty

        Panel1.Visible = True
        footerBar.Visible = True

        Const sql As String =
            "SELECT orderID, [DATE], DriverName, Bus, StartTime, EndTime, " &
            "       Startkm, Endkm, Notes, CreatorID, " &
            "(SELECT TOP 1 u.[Name] FROM dbo.userr u WHERE u.ID=h.CreatorID) AS CreatorName " &
            "FROM [GPS].[dbo].[ORDERinfo] h " &
            "WHERE orderID = @orderID;"

        Using con As New SqlConnection(conStr)

            Using cmd As New SqlCommand(sql, con)

                cmd.Parameters.Add(
                    "@orderID",
                    SqlDbType.Int
                ).Value = orderID

                con.Open()

                Using reader As SqlDataReader =
                    cmd.ExecuteReader()

                    If reader.Read() Then
                        Dim originalID As Integer
                        Dim originalName As String = DbString(reader("CreatorName"))
                        If Integer.TryParse(DbString(reader("CreatorID")), originalID) AndAlso originalID > 0 Then
                            OriginalCreatorText = If(String.IsNullOrWhiteSpace(originalName), "غير متوفر", originalName)
                        Else
                            OriginalCreatorText = "غير مسجل"
                        End If

                        hfOrderID.Value =
                            orderID.ToString()

                        If Not IsDBNull(
                            reader("DATE")
                        ) Then

                            txtMoveDate.Text =
                                Convert.ToDateTime(
                                    reader("DATE")
                                ).ToString(
                                    "dd/MM/yyyy", CultureInfo.InvariantCulture
                                )

                        Else

                            txtMoveDate.Text =
                                String.Empty

                        End If

                        txtDriver.Text =
                            DbString(
                                reader("DriverName")
                            )

                        txtBusNo.Text =
                            DbString(
                                reader("Bus")
                            )

                        txtStart.Text =
                            DbTimeString(
                                reader("StartTime")
                            )

                        txtEnd.Text =
                            DbTimeString(
                                reader("EndTime")
                            )

                        txtNotes.Text =
                            DbString(
                                reader("Notes")
                            )

                        txtStartMileage.Text =
                            DbString(
                                reader("Startkm")
                            )

                        txtEndMileage.Text =
                            DbString(
                                reader("Endkm")
                            )

                    End If

                End Using

            End Using

        End Using

        PICKDATE.Text = txtMoveDate.Text

        hfCrewSavePostback.Value = "0"

    End Sub

    Private Sub LoadArrivel(
        ByVal orderID As Integer
    )

        For i As Integer = 1 To 10

            SetTxt(
                "txtUpID_" & i.ToString(),
                String.Empty
            )

            SetTxt(
                "txtUpName_" & i.ToString(),
                String.Empty
            )

            SetTxt(
                "txtUpAddress_" & i.ToString(),
                String.Empty
            )

            SetTxt(
                "txtUpTime_" & i.ToString(),
                String.Empty
            )

        Next

        Const sql As String =
            "SELECT [ID], [Name], [ADD], [TIME] " &
            "FROM [GPS].[dbo].[ORDERARRIVAL] " &
            "WHERE orderID = @orderID " &
            "ORDER BY CASE WHEN [SortOrder] IS NULL THEN 1 ELSE 0 END, [SortOrder], [ID];"

        Using con As New SqlConnection(conStr)

            Using cmd As New SqlCommand(sql, con)

                cmd.Parameters.Add(
                    "@orderID",
                    SqlDbType.Int
                ).Value = orderID

                con.Open()

                Using reader As SqlDataReader =
                    cmd.ExecuteReader()

                    Dim rowIndex As Integer = 1

                    While reader.Read() AndAlso
                          rowIndex <= 10

                        SetTxt(
                            "txtUpID_" &
                            rowIndex.ToString(),
                            DbString(
                                reader("ID")
                            )
                        )

                        SetTxt(
                            "txtUpName_" &
                            rowIndex.ToString(),
                            DbString(
                                reader("Name")
                            )
                        )

                        SetTxt(
                            "txtUpAddress_" &
                            rowIndex.ToString(),
                            DbString(
                                reader("ADD")
                            )
                        )

                        SetTxt(
                            "txtUpTime_" &
                            rowIndex.ToString(),
                            DbTimeString(
                                reader("TIME")
                            )
                        )

                        rowIndex += 1

                    End While

                End Using

            End Using

        End Using

    End Sub

    Private Sub LoadPickup(
        ByVal orderID As Integer
    )

        For i As Integer = 1 To 10

            SetTxt(
                "arrid" & i.ToString(),
                String.Empty
            )

            SetTxt(
                "arrname" & i.ToString(),
                String.Empty
            )

            SetTxt(
                "arrAddress_" & i.ToString(),
                String.Empty
            )

            SetTxt(
                "ArrTime_" & i.ToString(),
                String.Empty
            )

        Next

        Const sql As String =
            "SELECT [ID], [Name], [ADD], [PICKUPTIME] " &
            "FROM [GPS].[dbo].[ORDERPICKUP] " &
            "WHERE orderID = @orderID " &
            "ORDER BY CASE WHEN [SortOrder] IS NULL THEN 1 ELSE 0 END, [SortOrder], [ID];"

        Using con As New SqlConnection(conStr)

            Using cmd As New SqlCommand(sql, con)

                cmd.Parameters.Add(
                    "@orderID",
                    SqlDbType.Int
                ).Value = orderID

                con.Open()

                Using reader As SqlDataReader =
                    cmd.ExecuteReader()

                    Dim rowIndex As Integer = 1

                    While reader.Read() AndAlso
                          rowIndex <= 10

                        SetTxt(
                            "arrid" &
                            rowIndex.ToString(),
                            DbString(
                                reader("ID")
                            )
                        )

                        SetTxt(
                            "arrname" &
                            rowIndex.ToString(),
                            DbString(
                                reader("Name")
                            )
                        )

                        SetTxt(
                            "arrAddress_" &
                            rowIndex.ToString(),
                            DbString(
                                reader("ADD")
                            )
                        )

                        SetTxt(
                            "ArrTime_" &
                            rowIndex.ToString(),
                            DbTimeString(
                                reader("PICKUPTIME")
                            )
                        )

                        rowIndex += 1

                    End While

                End Using

            End Using

        End Using

    End Sub

    '=========================================================
    ' SAVE UPDATE
    '=========================================================


    ' ============================================================
    ' MOVEMENT ORDER: CREW DUPLICATE GUARD (20/10/2026)
    ' Same work date, same movement direction, same employee.
    ' All same-day repeated movements in the same direction need officer confirmation.
    ' A second journey can legitimately be more than 60 minutes later.
    ' New and amended orders are checked before any database writes.
    ' ============================================================
    Private Class CrewDuplicateInput
        Public ID As String
        Public Direction As String
        Public CrewTime As String
    End Class

    Private Function CrewDuplicateInputs() As List(Of CrewDuplicateInput)
        Dim result As New List(Of CrewDuplicateInput)()
        For i As Integer = 1 To 10
            Dim pickupID As String = GetTxt("arrid" & i).Trim()
            If pickupID <> "" Then
                result.Add(New CrewDuplicateInput With {.ID = pickupID, .Direction = "PICKUP", .CrewTime = GetTxt("ArrTime_" & i).Trim()})
            End If
            Dim arrivalID As String = GetTxt("txtUpID_" & i).Trim()
            If arrivalID <> "" Then
                result.Add(New CrewDuplicateInput With {.ID = arrivalID, .Direction = "ARRIVAL", .CrewTime = GetTxt("txtUpTime_" & i).Trim()})
            End If
        Next
        Return result
    End Function

    Private Function FindExistingCrewOrders(ByVal con As SqlConnection,
                                            ByVal tr As SqlTransaction,
                                            ByVal movementDate As DateTime,
                                            ByVal currentOrderID As Integer,
                                            ByVal defaultStartTime As String) As String
        Dim entered As List(Of CrewDuplicateInput) = CrewDuplicateInputs()
        If entered.Count = 0 Then Return ""

        ' Read the actual saved crew rows, rather than checking an order header alone.
        ' Excluding the edited order is essential: its own rows are not duplicates.
        Const sql As String =
            "SELECT h.orderID, LTRIM(RTRIM(CONVERT(NVARCHAR(50), c.ID))) AS CrewID, " &
            "       'PICKUP' AS Direction, CONVERT(NVARCHAR(30),c.PICKUPTIME) AS CrewTime, " &
            "       CONVERT(NVARCHAR(30),h.StartTime) AS HeaderTime " &
            "FROM dbo.ORDERinfo h INNER JOIN dbo.ORDERPICKUP c ON c.orderID=h.orderID " &
            "WHERE h.[DATE] >= @Day AND h.[DATE] < DATEADD(day, 1, @Day) AND h.orderID<>@CurrentOrderID " &
            "UNION ALL " &
            "SELECT h.orderID, LTRIM(RTRIM(CONVERT(NVARCHAR(50), c.ID))) AS CrewID, " &
            "       'ARRIVAL' AS Direction, CONVERT(NVARCHAR(30),c.[TIME]) AS CrewTime, " &
            "       CONVERT(NVARCHAR(30),h.StartTime) AS HeaderTime " &
            "FROM dbo.ORDERinfo h INNER JOIN dbo.ORDERARRIVAL c ON c.orderID=h.orderID " &
            "WHERE h.[DATE] >= @Day AND h.[DATE] < DATEADD(day, 1, @Day) AND h.orderID<>@CurrentOrderID"

        ' SQL-side crew filtering means the database does not return every crew
        ' movement on this date and filter it in VB.NET.
        Dim pickupIDs As New List(Of String)()
        Dim arrivalIDs As New List(Of String)()
        For Each item As CrewDuplicateInput In entered
            If item.Direction = "PICKUP" Then
                If Not pickupIDs.Contains(item.ID) Then pickupIDs.Add(item.ID)
            ElseIf item.Direction = "ARRIVAL" Then
                If Not arrivalIDs.Contains(item.ID) Then arrivalIDs.Add(item.ID)
            End If
        Next
        Dim filteredSql As String = sql
        ' Conditions are inserted before UNION ALL and on the second branch.
        Dim pickupFilter As String = " AND 1=0 "
        Dim arrivalFilter As String = " AND 1=0 "
        If pickupIDs.Count > 0 Then
            Dim terms As New List(Of String)()
            For i As Integer = 0 To pickupIDs.Count - 1
                terms.Add("@p" & i.ToString(CultureInfo.InvariantCulture))
            Next
            pickupFilter = " AND LTRIM(RTRIM(CONVERT(NVARCHAR(50),c.ID))) IN (" & String.Join(",", terms.ToArray()) & ") "
        End If
        If arrivalIDs.Count > 0 Then
            Dim terms As New List(Of String)()
            For i As Integer = 0 To arrivalIDs.Count - 1
                terms.Add("@a" & i.ToString(CultureInfo.InvariantCulture))
            Next
            arrivalFilter = " AND LTRIM(RTRIM(CONVERT(NVARCHAR(50),c.ID))) IN (" & String.Join(",", terms.ToArray()) & ") "
        End If
        filteredSql = filteredSql.Replace("h.orderID<>@CurrentOrderID", "h.orderID<>@CurrentOrderID" & pickupFilter)
        Dim secondStart As Integer = filteredSql.IndexOf("UNION ALL", StringComparison.Ordinal)
        If secondStart >= 0 Then
            filteredSql = filteredSql.Substring(0, secondStart) &
                filteredSql.Substring(secondStart).Replace("h.orderID<>@CurrentOrderID" & pickupFilter,
                    "h.orderID<>@CurrentOrderID" & arrivalFilter)
        End If
        Dim matches As New SortedDictionary(Of Integer, HashSet(Of String))()
        Using cmd As New SqlCommand(filteredSql, con, tr)
            For i As Integer = 0 To pickupIDs.Count - 1
                cmd.Parameters.Add("@p" & i.ToString(CultureInfo.InvariantCulture), SqlDbType.NVarChar, 50).Value = pickupIDs(i)
            Next
            For i As Integer = 0 To arrivalIDs.Count - 1
                cmd.Parameters.Add("@a" & i.ToString(CultureInfo.InvariantCulture), SqlDbType.NVarChar, 50).Value = arrivalIDs(i)
            Next
            cmd.Parameters.Add("@Day", SqlDbType.Date).Value = movementDate.Date
            cmd.Parameters.Add("@CurrentOrderID", SqlDbType.Int).Value = currentOrderID
            Using reader As SqlDataReader = cmd.ExecuteReader()
                While reader.Read()
                    Dim otherOrderID As Integer = Convert.ToInt32(reader("orderID"))
                    Dim savedID As String = Convert.ToString(reader("CrewID")).Trim()
                    Dim savedDirection As String = Convert.ToString(reader("Direction")).Trim()
                    Dim savedRowTime As String = Convert.ToString(reader("CrewTime")).Trim()
                    Dim savedHeaderTime As String = Convert.ToString(reader("HeaderTime")).Trim()
                    Dim savedTime As String = If(savedRowTime <> "", savedRowTime, savedHeaderTime)
                    If savedID = "" Then Continue While

                    For Each item As CrewDuplicateInput In entered
                        If Not String.Equals(item.ID, savedID, StringComparison.OrdinalIgnoreCase) OrElse
                           Not String.Equals(item.Direction, savedDirection, StringComparison.Ordinal) Then Continue For

                        ' Any second same-day movement for this crew and direction is reviewed,
                        ' even if the times differ (a genuine repeat pickup/drop-off).
                        If Not matches.ContainsKey(otherOrderID) Then matches.Add(otherOrderID, New HashSet(Of String)(StringComparer.OrdinalIgnoreCase))
                        matches(otherOrderID).Add(savedID)
                    Next
                End While
            End Using
        End Using
        If matches.Count = 0 Then Return ""

        Dim html As New StringBuilder()
        html.Append("<div dir='rtl' style='display:block;max-width:850px;text-align:right;border:1px solid #b71c1c;border-radius:9px;background:#fff4f4;padding:12px;margin:10px 0;color:#7f0000;font-family:Tahoma'>")
        html.Append(TmsSmartKmValidator.Arabic("<strong>\u26A0 \u062A\u0645 \u0627\u0644\u0639\u062B\u0648\u0631 \u0639\u0644\u0649 \u062D\u0631\u0643\u0629 \u0633\u0627\u0628\u0642\u0629 \u0644\u0646\u0641\u0633 \u0627\u0644\u0637\u0627\u0642\u0645 \u2014 \u064A\u0644\u0632\u0645 \u062A\u0623\u0643\u064A\u062F \u0631\u062D\u0644\u0629 \u0625\u0639\u0627\u062F\u0629 \u0627\u0644\u0646\u0642\u0644.</strong><div style='color:#333;margin:7px 0'>"))
        html.Append(TmsSmartKmValidator.Arabic("\u062A\u0645 \u0627\u0644\u0639\u062B\u0648\u0631 \u0639\u0644\u0649 \u0646\u0641\u0633 \u0627\u0644\u0645\u0648\u0638\u0641 \u0641\u064A \u0623\u0645\u0631 \u062D\u0631\u0643\u0629 \u0622\u062E\u0631 \u0628\u0646\u0641\u0633 \u0627\u0644\u062A\u0627\u0631\u064A\u062E \u0648\u0646\u0648\u0639 \u0627\u0644\u062D\u0631\u0643\u0629. \u0625\u0630\u0627 \u0643\u0627\u0646\u062A \u0647\u0630\u0647 \u0631\u062D\u0644\u0629 \u062B\u0627\u0646\u064A\u0629 \u0641\u0639\u0644\u064A\u0629\u060C \u064A\u0645\u0643\u0646\u0643 \u062A\u0623\u0643\u064A\u062F \u0627\u0644\u062D\u0641\u0638 \u0643\u0625\u0639\u0627\u062F\u0629 \u0627\u0635\u0637\u062D\u0627\u0628 / \u0625\u064A\u0635\u0627\u0644. \u0648\u0625\u0644\u0627 \u064A\u0631\u062C\u0649 \u062A\u0639\u062F\u064A\u0644 \u0623\u0645\u0631 \u0627\u0644\u062D\u0631\u0643\u0629 \u0627\u0644\u0633\u0627\u0628\u0642."))
        html.Append("</div><ul style='margin:6px 0;padding-right:20px'>")
        For Each pair As KeyValuePair(Of Integer, HashSet(Of String)) In matches
            Dim orderNo As String = pair.Key.ToString(CultureInfo.InvariantCulture)
            Dim ids As New List(Of String)(pair.Value)
            ids.Sort(StringComparer.OrdinalIgnoreCase)
            html.Append(TmsSmartKmValidator.Arabic("<li>\u0627\u0644\u0645\u0648\u0638\u0641: <b>")).Append(System.Web.HttpUtility.HtmlEncode(String.Join(TmsSmartKmValidator.Arabic("\u060C "), ids.ToArray())))
            html.Append(TmsSmartKmValidator.Arabic("</b> \u2014 \u0623\u0645\u0631 \u062D\u0631\u0643\u0629 \u0631\u0642\u0645 <b>")).Append(orderNo).Append("</b> — ")
            html.Append("<a target='_blank' rel='noopener' style='color:#074b9b;text-decoration:underline;font-weight:bold' href='AmendMovementOrder.aspx?src=UnclosedOrders&amp;orderID=")
            html.Append(orderNo).Append("' onclick=""window.open(this.href,'TMSAmendOrder").Append(orderNo).Append(TmsSmartKmValidator.Arabic("','width=1250,height=850,scrollbars=yes,resizable=yes');return false;"">\u0641\u062A\u062D \u0648\u062A\u0639\u062F\u064A\u0644 \u0623\u0645\u0631 \u0627\u0644\u062D\u0631\u0643\u0629</a></li>"))
        Next
        html.Append(TmsSmartKmValidator.Arabic("</ul><div style='font-size:12px;color:#555'>\u0627\u0644\u062A\u062D\u0642\u0642: \u0646\u0641\u0633 \u0627\u0644\u0645\u0648\u0638\u0641\u060C \u0646\u0641\u0633 \u062A\u0627\u0631\u064A\u062E \u0627\u0644\u062D\u0631\u0643\u0629 \u0648\u0646\u0641\u0633 \u0627\u0644\u0627\u062A\u062C\u0627\u0647. \u062A\u0638\u0647\u0631 \u0631\u0633\u0627\u0644\u0629 \u0627\u0644\u062A\u0623\u0643\u064A\u062F \u062D\u062A\u0649 \u0644\u0648 \u0627\u062E\u062A\u0644\u0641 \u0627\u0644\u062A\u0648\u0642\u064A\u062A\u060C \u0644\u0627\u062D\u062A\u0645\u0627\u0644 \u0648\u062C\u0648\u062F \u0631\u062D\u0644\u0629 \u0625\u0639\u0627\u062F\u0629 \u0646\u0642\u0644 \u0641\u0639\u0644\u064A\u0629.</div></div>"))
        Return html.ToString()
    End Function

    ' Repeat pickup/drop-off: explicit one-time confirmation bound to the same order details.
    ' The conflicting order list is recomputed INSIDE the SQL transaction on confirmation.
    Private Function RepeatCrewSignature(ByVal conflictHtml As String, ByVal currentOrderID As Integer) As String
        Dim values As New List(Of String)()
        values.Add(Convert.ToString(Session("UserID")))
        values.Add(currentOrderID.ToString(CultureInfo.InvariantCulture))
        values.Add(If(conflictHtml, ""))
        values.Add(txtBusNo.Text.Trim())
        values.Add(txtMoveDate.Text.Trim())
        values.Add(txtStart.Text.Trim())
        values.Add(txtEnd.Text.Trim())
        values.Add(txtDriver.Text.Trim())
        values.Add(txtStartMileage.Text.Trim())
        values.Add(txtEndMileage.Text.Trim())
        values.Add(txtNotes.Text)
        For i As Integer = 1 To 10
            values.Add(GetTxt("arrid" & i))
            values.Add(GetTxt("arrname" & i))
            values.Add(GetTxt("arrAddress_" & i))
            values.Add(GetTxt("ArrTime_" & i))
            values.Add(GetTxt("txtUpID_" & i))
            values.Add(GetTxt("txtUpName_" & i))
            values.Add(GetTxt("txtUpAddress_" & i))
            values.Add(GetTxt("txtUpTime_" & i))
        Next
        Dim joined As New StringBuilder()
        For Each v As String In values
            Dim value As String = If(v, "")
            joined.Append(value.Length.ToString(CultureInfo.InvariantCulture)).Append(":").Append(value)
        Next
        Using sha As System.Security.Cryptography.SHA256 = System.Security.Cryptography.SHA256.Create()
            Return Convert.ToBase64String(sha.ComputeHash(Encoding.UTF8.GetBytes(joined.ToString())))
        End Using
    End Function

    Private Sub ResetRepeatCrewConfirmation()
        ViewState("RepeatCrewPendingSignature") = Nothing
        ViewState("RepeatCrewPendingUtcTicks") = Nothing
        ViewState("RepeatCrewAccepted") = Nothing
        pnlRepeatCrewConfirm.Visible = False
        litRepeatCrewConflicts.Text = ""
    End Sub

    Private Sub ShowRepeatCrewConfirmation(ByVal conflictHtml As String, ByVal currentOrderID As Integer)
        ViewState("RepeatCrewPendingSignature") = RepeatCrewSignature(conflictHtml, currentOrderID)
        ViewState("RepeatCrewPendingUtcTicks") = DateTime.UtcNow.Ticks
        ViewState("RepeatCrewAccepted") = Nothing
        litRepeatCrewConflicts.Text = conflictHtml
        pnlRepeatCrewConfirm.Visible = True
        lblSaveMsg.Text = ""
    End Sub

    Private Function IsRepeatCrewConfirmationValid(ByVal conflictHtml As String, ByVal currentOrderID As Integer) As Boolean
        If Not Object.Equals(ViewState("RepeatCrewAccepted"), True) Then Return False
        Dim ticks As Long
        If Not Long.TryParse(Convert.ToString(ViewState("RepeatCrewPendingUtcTicks")), ticks) Then Return False
        Dim age As TimeSpan = DateTime.UtcNow.Subtract(New DateTime(ticks, DateTimeKind.Utc))
        If age.TotalSeconds < 0 OrElse age.TotalMinutes > 10 Then Return False
        Return String.Equals(Convert.ToString(ViewState("RepeatCrewPendingSignature")),
                             RepeatCrewSignature(conflictHtml, currentOrderID), StringComparison.Ordinal)
    End Function

    Protected Sub btnCancelRepeatCrew_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCancelRepeatCrew.Click
        ResetRepeatCrewConfirmation()
        lblSaveMsg.ForeColor = System.Drawing.Color.DarkRed
        lblSaveMsg.Text = TmsSmartKmValidator.Arabic("\u062A\u0645 \u0625\u0644\u063A\u0627\u0621 \u0627\u0644\u062D\u0641\u0638. \u064A\u0645\u0643\u0646\u0643 \u062A\u0639\u062F\u064A\u0644 \u0628\u064A\u0627\u0646\u0627\u062A \u0627\u0644\u062D\u0631\u0643\u0629 \u0623\u0648 \u0641\u062A\u062D \u0623\u0645\u0631 \u0627\u0644\u062D\u0631\u0643\u0629 \u0627\u0644\u0633\u0627\u0628\u0642.")
        SetEditVisible(True)
        upEdit.Update()
    End Sub

    Protected Sub btnConfirmRepeatCrew_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnConfirmRepeatCrew.Click
        If String.IsNullOrEmpty(Convert.ToString(ViewState("RepeatCrewPendingSignature"))) Then
            ResetRepeatCrewConfirmation()
            lblSaveMsg.Text = TmsSmartKmValidator.Arabic("\u0627\u0646\u062A\u0647\u0649 \u062A\u0623\u0643\u064A\u062F \u0625\u0639\u0627\u062F\u0629 \u0627\u0644\u0646\u0642\u0644. \u0627\u0636\u063A\u0637 \u062D\u0641\u0638 \u0644\u0644\u062A\u062D\u0642\u0642 \u0645\u0631\u0629 \u0623\u062E\u0631\u0649.")
        SetEditVisible(True)
        upEdit.Update()
            Return
        End If
        ' No second route-rearrangement prompt. Preserve the officer-approved sequence.
        ViewState("RepeatCrewAccepted") = True
        hfRouteRequest.Value = "NO"
        btnUpdate_Click(btnUpdate, EventArgs.Empty)
    End Sub

    Private Sub LockCrewOrderValidation(ByVal con As SqlConnection, ByVal tr As SqlTransaction)
        ' Serialize saves made by these two modified pages so a second officer
        ' cannot pass validation before the first officer commits the same crew.
        Using cmd As New SqlCommand("DECLARE @result INT; EXEC @result = sys.sp_getapplock @Resource='TMS.CrewMovementOrderSave', @LockMode='Exclusive', @LockOwner='Transaction', @LockTimeout=15000; SELECT @result;", con, tr)
            Dim lockStatus As Integer = Convert.ToInt32(cmd.ExecuteScalar())
            If lockStatus < 0 Then Throw New ApplicationException(TmsSmartKmValidator.Arabic("\u062A\u0639\u0630\u0631 \u062D\u062C\u0632 \u0623\u0645\u0631 \u0627\u0644\u062D\u0631\u0643\u0629 \u0644\u0644\u062A\u062D\u0642\u0642 \u0645\u0646 \u0627\u0644\u062A\u0643\u0631\u0627\u0631. \u064A\u0631\u062C\u0649 \u0625\u0639\u0627\u062F\u0629 \u0627\u0644\u0645\u062D\u0627\u0648\u0644\u0629."))
        End Using
    End Sub

    ' Output ASCII-only JavaScript literals for Arabic in legacy ASP.NET Web Forms.
    Private Function TmsKmJsLiteral(ByVal value As String) As String
        Dim encoded As String = System.Web.HttpUtility.JavaScriptStringEncode(If(value, ""))
        Dim sb As New System.Text.StringBuilder("""")
        For Each c As Char In encoded
            Dim number As Integer = Convert.ToInt32(c)
            If number > 127 Then
                sb.Append("\u").Append(number.ToString("x4", CultureInfo.InvariantCulture))
            Else
                sb.Append(c)
            End If
        Next
        sb.Append("""")
        Return sb.ToString()
    End Function

    ' If the officer supplies an ending odometer reading, this amendment closes
    ' the movement and must include a real, positive travelled distance and end time.
    ' Run before any route rearrangement or SQL UPDATE/DELETE/INSERT.
    Private Function CheckMovementClosingFields(ByVal startMileage As Decimal?, ByVal endMileage As Decimal?) As Boolean
        Dim rawEndKm As String = If(txtEndMileage.Text, String.Empty).Trim()
        If rawEndKm = String.Empty Then Return True 'An open movement can be amended without closing it.

        Dim problems As New List(Of String)()
        Dim focusClientID As String = txtEndMileage.ClientID
        Dim rawStartKm As String = If(txtStartMileage.Text, String.Empty).Trim()

        If Not endMileage.HasValue Then
            problems.Add(TmsSmartKmValidator.Arabic("\u2022 \u0642\u0631\u0627\u0621\u0629 \u0627\u0644\u0639\u062F\u0627\u062F \u0639\u0646\u062F \u0627\u0644\u0639\u0648\u062F\u0629 \u063A\u064A\u0631 \u0635\u062D\u064A\u062D\u0629. \u0623\u062F\u062E\u0644 \u0631\u0642\u0645\u0627\u064B \u0635\u062D\u064A\u062D\u0627\u064B."))
        ElseIf endMileage.Value < 0D Then
            problems.Add(TmsSmartKmValidator.Arabic("\u2022 \u0642\u0631\u0627\u0621\u0629 \u0627\u0644\u0639\u062F\u0627\u062F \u0639\u0646\u062F \u0627\u0644\u0639\u0648\u062F\u0629 \u0644\u0627 \u064A\u0645\u0643\u0646 \u0623\u0646 \u062A\u0643\u0648\u0646 \u0633\u0627\u0644\u0628\u0629."))
        End If

        If rawStartKm = String.Empty Then
            problems.Add(TmsSmartKmValidator.Arabic("\u2022 \u064A\u062C\u0628 \u0625\u062F\u062E\u0627\u0644 \u0642\u0631\u0627\u0621\u0629 \u0627\u0644\u0639\u062F\u0627\u062F \u0639\u0646\u062F \u0627\u0644\u062A\u062D\u0631\u0643 \u0642\u0628\u0644 \u0625\u063A\u0644\u0627\u0642 \u0627\u0644\u062D\u0631\u0643\u0629."))
            focusClientID = txtStartMileage.ClientID
        ElseIf Not startMileage.HasValue OrElse startMileage.Value < 0D Then
            problems.Add(TmsSmartKmValidator.Arabic("\u2022 \u0642\u0631\u0627\u0621\u0629 \u0627\u0644\u0639\u062F\u0627\u062F \u0639\u0646\u062F \u0627\u0644\u062A\u062D\u0631\u0643 \u063A\u064A\u0631 \u0635\u062D\u064A\u062D\u0629."))
            focusClientID = txtStartMileage.ClientID
        ElseIf endMileage.HasValue AndAlso endMileage.Value <= startMileage.Value Then
            problems.Add(TmsSmartKmValidator.Arabic("\u2022 \u0642\u0631\u0627\u0621\u0629 \u0627\u0644\u0639\u062F\u0627\u062F \u0639\u0646\u062F \u0627\u0644\u0639\u0648\u062F\u0629 \u064A\u062C\u0628 \u0623\u0646 \u062A\u0643\u0648\u0646 \u0623\u0643\u0628\u0631 \u0645\u0646 \u0642\u0631\u0627\u0621\u0629 \u0627\u0644\u0639\u062F\u0627\u062F \u0639\u0646\u062F \u0627\u0644\u062A\u062D\u0631\u0643\u060C \u0648\u0644\u0627 \u064A\u062C\u0648\u0632 \u0623\u0646 \u062A\u0643\u0648\u0646 \u0627\u0644\u0645\u0633\u0627\u0641\u0629 \u0635\u0641\u0631\u0627\u064B \u0623\u0648 \u0633\u0627\u0644\u0628\u0629."))
        End If

        If String.IsNullOrWhiteSpace(txtEnd.Text) Then
            problems.Add(TmsSmartKmValidator.Arabic("\u2022 \u0648\u0642\u062A \u0627\u0644\u0639\u0648\u062F\u0629 \u0625\u0644\u0632\u0627\u0645\u064A \u0639\u0646\u062F \u0625\u062F\u062E\u0627\u0644 \u0642\u0631\u0627\u0621\u0629 \u0627\u0644\u0639\u062F\u0627\u062F \u0627\u0644\u0646\u0647\u0627\u0626\u064A\u0629. \u0623\u062F\u062E\u0644 \u0648\u0642\u062A \u0627\u0644\u0639\u0648\u062F\u0629 \u062B\u0645 \u0627\u062D\u0641\u0638."))
            If problems.Count = 1 Then focusClientID = txtEnd.ClientID
        End If

        If problems.Count = 0 Then Return True

        ' An old route/duplicate confirmation must not authorize a later changed form.
        hfRouteRequest.Value = String.Empty
        ResetRepeatCrewConfirmation()
        lblSaveMsg.Text = String.Empty
        SetEditVisible(True)
        upEdit.Update()

        Dim message As String = String.Join(vbLf, problems.ToArray())
        Dim js As String = "showMovementCloseValidation(" & _
                           TmsKmJsLiteral(message) & "," & _
                           System.Web.HttpUtility.JavaScriptStringEncode(focusClientID, True) & ");"
        ScriptManager.RegisterStartupScript(Me, Me.GetType(),
            "MovementCloseValidation_" & Guid.NewGuid().ToString("N"), js, True)
        Return False
    End Function

    ' The approved warning is bound to exact form + existing DB values + history signature.
    Private Function SmartKmAmendFormSignature(ByVal orderID As Integer, ByVal check As TmsSmartKmValidator.Assessment,
                                               ByVal dbSignature As String) As String
        Return TmsAuthenticatedID().ToString(CultureInfo.InvariantCulture) & "|" & orderID.ToString(CultureInfo.InvariantCulture) & "|" &
            txtMoveDate.Text.Trim() & "|" & txtBusNo.Text.Trim() & "|" &
            txtStart.Text.Trim() & "|" & txtEnd.Text.Trim() & "|" &
            txtStartMileage.Text.Trim() & "|" & txtEndMileage.Text.Trim() & "|" &
            dbSignature & "|" & check.Signature()
    End Function

    Private Sub ResetSmartAmendKm()
        pnlSmartAmendKm.Visible = False
        ViewState("SmartAmendSignature") = Nothing
        ViewState("SmartAmendCreated") = Nothing
        ViewState("SmartAmendApproved") = Nothing
        txtSmartAmendReason.Text = ""
    End Sub

    Private Function SmartAmendUserID() As Integer
        Return TmsAuthenticatedID()
    End Function

    Private Sub ShowSmartAmendKm(ByVal warning As TmsSmartKmValidator.Assessment,
                                 ByVal signature As String, ByVal orderID As Integer)
        ViewState("SmartAmendSignature") = signature
        ViewState("SmartAmendCreated") = DateTime.UtcNow.Ticks.ToString(CultureInfo.InvariantCulture)
        ViewState("SmartAmendApproved") = Nothing
        Dim isSevere As Boolean = (warning.Level = "SEVERE")
        Dim manager As Boolean = TmsSmartKmValidator.IsManager(Session("per"))
        lblSmartAmendKm.Text = Server.HtmlEncode(TmsSmartKmValidator.Arabic("\u0623\u0645\u0631 \u0627\u0644\u062D\u0631\u0643\u0629: ") & orderID.ToString() & vbLf & warning.Message & vbLf &
                                  If(isSevere AndAlso Not manager, TmsSmartKmValidator.Arabic("\u0647\u0630\u0627 \u0627\u0644\u062A\u062D\u0630\u064A\u0631 \u064A\u062A\u0637\u0644\u0628 \u0645\u062F\u064A\u0631 \u0627\u0644\u0646\u0638\u0627\u0645\u060C \u064A\u0631\u062C\u0649 \u062A\u0635\u062D\u064A\u062D \u0627\u0644\u0642\u0631\u0627\u0621\u0629 \u0623\u0648 \u0627\u0644\u0631\u062C\u0648\u0639 \u0625\u0644\u064A\u0647."), ""))
        btnSmartAmendConfirm.Visible = (Not isSevere OrElse manager)
        pnlSmartAmendReason.Visible = isSevere AndAlso manager
        pnlSmartAmendKm.Visible = True
        SetEditVisible(True)
        upEdit.Update()
    End Sub

    Protected Sub btnSmartAmendCancel_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnSmartAmendCancel.Click
        ResetSmartAmendKm()
        SetEditVisible(True)
        upEdit.Update()
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "focusKmCancel_" & Guid.NewGuid().ToString("N"),
            "setTimeout(function(){var el=document.getElementById(" &
            System.Web.HttpUtility.JavaScriptStringEncode(txtEndMileage.ClientID, True) &
            ");if(el){el.focus();el.select();}},100);", True)
    End Sub

    Protected Sub btnSmartAmendConfirm_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnSmartAmendConfirm.Click
        Dim ticks As Long
        If String.IsNullOrWhiteSpace(Convert.ToString(ViewState("SmartAmendSignature"))) OrElse
           Not Long.TryParse(Convert.ToString(ViewState("SmartAmendCreated")), ticks) OrElse
           DateTime.UtcNow.Subtract(New DateTime(ticks, DateTimeKind.Utc)).TotalMinutes > 5D Then
            ResetSmartAmendKm()
            lblSaveMsg.Text = TmsSmartKmValidator.Arabic("\u0627\u0646\u062A\u0647\u062A \u0635\u0644\u0627\u062D\u064A\u0629 \u0627\u0644\u062A\u0623\u0643\u064A\u062F. \u0627\u0636\u063A\u0637 \u062D\u0641\u0638 \u0645\u0631\u0629 \u0623\u062E\u0631\u0649 \u0644\u0644\u062A\u062D\u0642\u0642 \u0645\u0646 \u0627\u0644\u0642\u0631\u0627\u0621\u0627\u062A.")
            SetEditVisible(True)
            upEdit.Update()
            Return
        End If
        ' End-user cannot forge manager permission: role is checked again during Save.
        ViewState("SmartAmendApproved") = True
        pnlSmartAmendKm.Visible = False
        ' Do not replace the officer's earlier route choice: only an explicit YES
        ' from the original save control may trigger rearrangement.
        btnUpdate_Click(btnUpdate, EventArgs.Empty)
    End Sub

    Protected Sub btnUpdate_Click(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles btnUpdate.Click
        lblSaveMsg.Text = String.Empty
        hfCrewSavePostback.Value = "0"

        Dim orderID As Integer

        If Not Integer.TryParse(
            hfOrderID.Value,
            orderID
        ) Then

            lblSaveMsg.ForeColor =
                Drawing.Color.Red

            lblSaveMsg.Text =
                TmsSmartKmValidator.Arabic("\u0627\u062E\u062A\u0631 \u0623\u0645\u0631 \u062D\u0631\u0643\u0629 \u0645\u0646 \u0627\u0644\u0646\u062A\u0627\u0626\u062C \u0623\u0648\u0644\u0627\u064B.")

            Return

        End If

        Dim movementDate As Date

        If Not TryParseTmsDate(txtMoveDate.Text, movementDate) Then

            lblSaveMsg.ForeColor =
                Drawing.Color.Red

            lblSaveMsg.Text =
                TmsSmartKmValidator.Arabic("\u062A\u0627\u0631\u064A\u062E \u0627\u0644\u062A\u062D\u0631\u0643 \u063A\u064A\u0631 \u0635\u062D\u064A\u062D.")

            Return

        End If

        Dim startMileage As Decimal? =
            ParseNullableDecimal(
                txtStartMileage.Text
            )

        Dim endMileage As Decimal? =
            ParseNullableDecimal(
                txtEndMileage.Text
            )

        ' Never write an invalid closing KM or a closing KM without end time.
        If Not CheckMovementClosingFields(startMileage, endMileage) Then Return

        Using con As New SqlConnection(conStr)

            con.Open()

            Using transaction As SqlTransaction =
                con.BeginTransaction()

                Try
                    LockCrewOrderValidation(con, transaction)
                    ' Assess realistic trip distance BEFORE routing, crew edits, or order update.
                    Dim priorStart As Object = DBNull.Value
                    Dim priorEnd As Object = DBNull.Value
                    Dim dbSignature As String = ""
                    Using cmdCurrent As New SqlCommand(
                        "SELECT startkm,endkm,[DATE],Bus,StartTime,EndTime FROM dbo.ORDERinfo WITH (UPDLOCK,ROWLOCK) WHERE orderID=@ID", con, transaction)
                        cmdCurrent.Parameters.Add("@ID", SqlDbType.Int).Value = orderID
                        Using rd As SqlDataReader = cmdCurrent.ExecuteReader()
                            If Not rd.Read() Then Throw New ApplicationException(TmsSmartKmValidator.Arabic("\u0623\u0645\u0631 \u0627\u0644\u062D\u0631\u0643\u0629 \u063A\u064A\u0631 \u0645\u0648\u062C\u0648\u062F."))
                            priorStart = rd("startkm")
                            priorEnd = rd("endkm")
                            dbSignature = Convert.ToString(rd("startkm")) & "|" & Convert.ToString(rd("endkm")) & "|" &
                                Convert.ToString(rd("DATE")) & "|" & Convert.ToString(rd("Bus")).Trim() & "|" &
                                Convert.ToString(rd("StartTime")) & "|" & Convert.ToString(rd("EndTime"))
                        End Using
                    End Using
                    Dim smartWarning As TmsSmartKmValidator.Assessment = Nothing
                    If startMileage.HasValue AndAlso endMileage.HasValue Then
                        smartWarning = TmsSmartKmValidator.Evaluate(con, transaction, orderID, movementDate,
                                txtBusNo.Text.Trim(), startMileage.Value, endMileage.Value)
                        If smartWarning.Level = "HARD" Then
                            transaction.Rollback()
                            ResetSmartAmendKm()
                            SetEditVisible(True)
                            upEdit.Update()
                            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "smartKmHard_" & Guid.NewGuid().ToString("N"),
                                "showMovementCloseValidation(" &
                                TmsKmJsLiteral(smartWarning.Message) & "," &
                                System.Web.HttpUtility.JavaScriptStringEncode(If(smartWarning.FocusField = "startkm", txtStartMileage.ClientID, txtEndMileage.ClientID), True) & ");", True)
                            Return
                        End If
                        If smartWarning.Level <> "OK" Then
                            Dim signature As String = SmartKmAmendFormSignature(orderID, smartWarning, dbSignature)
                            Dim ticks As Long
                            Dim validApproval As Boolean = Object.Equals(ViewState("SmartAmendApproved"), True) AndAlso
                                String.Equals(Convert.ToString(ViewState("SmartAmendSignature")), signature, StringComparison.Ordinal) AndAlso
                                Long.TryParse(Convert.ToString(ViewState("SmartAmendCreated")), ticks)
                            If validApproval Then
                                validApproval = DateTime.UtcNow.Subtract(New DateTime(ticks, DateTimeKind.Utc)).TotalMinutes <= 5D
                            End If
                            If validApproval AndAlso smartWarning.Level = "SEVERE" Then
                                validApproval = TmsSmartKmValidator.IsManager(Session("per")) AndAlso
                                                txtSmartAmendReason.Text.Trim().Length >= 10
                            End If
                            If validApproval Then validApproval = (SmartAmendUserID() > 0)
                            If Not validApproval Then
                                transaction.Rollback()
                                If Object.Equals(ViewState("SmartAmendApproved"), True) AndAlso
                                    smartWarning.Level = "SEVERE" AndAlso TmsSmartKmValidator.IsManager(Session("per")) AndAlso
                                    txtSmartAmendReason.Text.Trim().Length < 10 Then
                                    lblSaveMsg.Text = TmsSmartKmValidator.Arabic("\u0627\u0643\u062A\u0628 \u0633\u0628\u0628 \u0627\u0644\u0627\u0633\u062A\u062B\u0646\u0627\u0621 (10 \u0623\u062D\u0631\u0641 \u0639\u0644\u0649 \u0627\u0644\u0623\u0642\u0644) \u062B\u0645 \u0623\u0643\u062F \u0645\u062C\u062F\u062F\u0627\u064B.")
                                End If
                                ShowSmartAmendKm(smartWarning, signature, orderID)
                                Return
                            End If
                            TmsSmartKmValidator.WriteOverride(con, transaction, orderID, "AmendMovementOrder", txtBusNo.Text.Trim(),
                                priorStart, priorEnd, startMileage.Value, endMileage.Value, smartWarning, SmartAmendUserID(),
                                If(smartWarning.Level = "SEVERE", txtSmartAmendReason.Text.Trim(), "Confirmed unusual distance by officer"))
                        End If
                    End If

                    Dim routeDecision As String =
                        hfRouteRequest.Value.Trim().ToUpperInvariant()

                    hfRouteRequest.Value = String.Empty

                    If routeDecision = "YES" Then
                        ' Geographic rearrangement is allowed ONLY after explicit client-side YES.
                        Try
                                        AnalyzeAndReorderRoute(True, True, False)
                                        AnalyzeAndReorderRoute(False, True, False)
                        Catch routeEx As Exception
                                        ' Route analysis must never prevent the amendment from being saved.
                        End Try

                    Else
                        ' NO (or no decision): save exactly the sequence posted by the browser.
                        ' No geographic rearrangement is executed.
                    End If

                    Dim conflictHtml As String = FindExistingCrewOrders(con, transaction, movementDate, orderID, txtStart.Text.Trim())
                    Dim confirmedRepeatCrew As Boolean = False
                    If conflictHtml <> "" Then
                        If Not IsRepeatCrewConfirmationValid(conflictHtml, orderID) Then
                            transaction.Rollback()
                            ShowRepeatCrewConfirmation(conflictHtml, orderID)
                            SetEditVisible(True)
                            upEdit.Update()
                            Return
                        End If
                        confirmedRepeatCrew = True
                    End If
                    ResetRepeatCrewConfirmation()

                    Const sqlInfo As String =
                        "UPDATE [GPS].[dbo].[ORDERinfo] " &
                        "SET [DATE] = @DATE, " &
                        "    Bus = @Bus, " &
                        "    DriverName = @DriverName, " &
                        "    StartTime = @StartTime, " &
                        "    EndTime = @EndTime, " &
                        "    StartKM = @StartKM, " &
                        "    EndKM = @EndKM, " &
                        "    Notes = @Notes " &
                        "WHERE orderID = @orderID;"

                    Using cmdInfo As New SqlCommand(
                        sqlInfo,
                        con,
                        transaction
                    )

                        cmdInfo.Parameters.Add(
                            "@DATE",
                            SqlDbType.Date
                        ).Value = movementDate.Date

                        cmdInfo.Parameters.Add(
                            "@Bus",
                            SqlDbType.NVarChar,
                            50
                        ).Value = txtBusNo.Text.Trim()

                        cmdInfo.Parameters.Add(
                            "@DriverName",
                            SqlDbType.NVarChar,
                            200
                        ).Value = txtDriver.Text.Trim()

                        cmdInfo.Parameters.Add(
                            "@Notes",
                            SqlDbType.NVarChar,
                            -1
                        ).Value = txtNotes.Text.Trim()

                        cmdInfo.Parameters.Add(
                            "@StartTime",
                            SqlDbType.NVarChar,
                            20
                        ).Value = txtStart.Text.Trim()

                        cmdInfo.Parameters.Add(
                            "@EndTime",
                            SqlDbType.NVarChar,
                            20
                        ).Value = txtEnd.Text.Trim()

                        cmdInfo.Parameters.Add(
                            "@StartKM",
                            SqlDbType.Decimal
                        ).Value =
                            If(
                                startMileage.HasValue,
                                CType(
                                    startMileage.Value,
                                    Object
                                ),
                                DBNull.Value
                            )

                        cmdInfo.Parameters.Add(
                            "@EndKM",
                            SqlDbType.Decimal
                        ).Value =
                            If(
                                endMileage.HasValue,
                                CType(
                                    endMileage.Value,
                                    Object
                                ),
                                DBNull.Value
                            )

                        cmdInfo.Parameters.Add(
                            "@orderID",
                            SqlDbType.Int
                        ).Value = orderID

                        cmdInfo.ExecuteNonQuery()

                    End Using

                    DeleteOrderChildren(
                        con,
                        transaction,
                        orderID
                    )

                    InsertArrivalRows(
                        con,
                        transaction,
                        orderID
                    )

                    InsertPickupRows(
                        con,
                        transaction,
                        orderID
                    )

                    transaction.Commit()
                    ResetSmartAmendKm()

                    lblSaveMsg.ForeColor =
                        Drawing.Color.Green

                    lblSaveMsg.Text =
                        TmsSmartKmValidator.Arabic("\u062A\u0645 \u062D\u0641\u0638 \u0627\u0644\u062A\u0639\u062F\u064A\u0644 \u0628\u0646\u062C\u0627\u062D \u2705") & If(confirmedRepeatCrew, TmsSmartKmValidator.Arabic(" (\u0625\u0639\u0627\u062F\u0629 \u0627\u0635\u0637\u062D\u0627\u0628 / \u0625\u064A\u0635\u0627\u0644 \u0645\u0624\u0643\u062F\u0629)"), "")

                    Try
                    LogHelper.WriteLog(
                        TmsAuthenticatedID(),
                        Session("UserName"),
                        "Edit Order",
                        "AmendMovementOrder",
                        orderID,
                        If(confirmedRepeatCrew, "Updated order details - confirmed repeat pickup/drop-off", "Updated order details")
                    )
                    Catch logEx As Exception
                        System.Diagnostics.Trace.TraceError("AmendMovementOrder log failure, order " & orderID.ToString() & ": " & logEx.ToString())
                    End Try

                    ' Keep the saved order visible while the officer decides whether to print.
                    ' After the choice, only direct-link amendments try to close the window.
                    SetEditVisible(True)
                    footerBar.Visible = True
                    Dim isOrderClosed As Boolean =
                        (Not String.IsNullOrWhiteSpace(txtEndMileage.Text)) AndAlso
                        (Not String.IsNullOrWhiteSpace(txtEnd.Text))
                    Panel1.Visible = Not isOrderClosed
                    pnlEdit.Visible = True
                    hfEditVisible.Value = "1"
                    hfRouteRequest.Value = String.Empty
                    hfCrewSavePostback.Value = "0"
                    btnUpdate.Text = "حفظ وطباعة"
                    ScriptManager.RegisterStartupScript(
                        upEdit, upEdit.GetType(),
                        "AskPrintSavedAmendment_" & Guid.NewGuid().ToString("N"),
                        "tmsAmendSavedSuccessfully(" & If(IsLinkedOrderRequest(), "true", "false") & ");", True)

                Catch ex As Exception

                    Try
                        transaction.Rollback()
                    Catch
                    End Try

                    lblSaveMsg.ForeColor =
                        Drawing.Color.Red

                    lblSaveMsg.Text =
                        ex.Message

                    SetEditVisible(True)

                End Try

            End Using

        End Using

        upEdit.Update()
        upSearch.Update()

    End Sub

    Private Sub DeleteOrderChildren(
        ByVal con As SqlConnection,
        ByVal transaction As SqlTransaction,
        ByVal orderID As Integer
    )

        Using cmd As New SqlCommand(
            "DELETE FROM [GPS].[dbo].[ORDERARRIVAL] " &
            "WHERE orderID = @orderID; " &
            "DELETE FROM [GPS].[dbo].[ORDERPICKUP] " &
            "WHERE orderID = @orderID;",
            con,
            transaction
        )

            cmd.Parameters.Add(
                "@orderID",
                SqlDbType.Int
            ).Value = orderID

            cmd.ExecuteNonQuery()

        End Using

    End Sub

    Private Sub InsertArrivalRows(
        ByVal con As SqlConnection,
        ByVal transaction As SqlTransaction,
        ByVal orderID As Integer
    )

        Const sql As String =
            "INSERT INTO [GPS].[dbo].[ORDERARRIVAL] " &
            "(orderID,[ID],[Name],[ADD],[TIME],[SortOrder]) " &
            "VALUES (@orderID,@ID,@Name,@ADD,@TIME,@SortOrder);"

        Dim insertedIds As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)

        For i As Integer = 1 To 10

            Dim employeeID As String =
                GetTxt(
                    "txtUpID_" &
                    i.ToString()
                ).Trim()

            Dim employeeName As String =
                GetTxt(
                    "txtUpName_" &
                    i.ToString()
                ).Trim()

            Dim employeeAddress As String =
                GetTxt(
                    "txtUpAddress_" &
                    i.ToString()
                ).Trim()

            Dim employeeTime As String =
                GetTxt(
                    "txtUpTime_" &
                    i.ToString()
                ).Trim()

            If employeeID <> String.Empty AndAlso insertedIds.Add(employeeID) Then

                Using cmd As New SqlCommand(
                    sql,
                    con,
                    transaction
                )

                    cmd.Parameters.Add(
                        "@orderID",
                        SqlDbType.Int
                    ).Value = orderID

                    cmd.Parameters.Add(
                        "@ID",
                        SqlDbType.NVarChar,
                        50
                    ).Value = employeeID

                    cmd.Parameters.Add(
                        "@Name",
                        SqlDbType.NVarChar,
                        200
                    ).Value = employeeName

                    cmd.Parameters.Add(
                        "@ADD",
                        SqlDbType.NVarChar,
                        500
                    ).Value = employeeAddress

                    cmd.Parameters.Add(
                        "@TIME",
                        SqlDbType.NVarChar,
                        20
                    ).Value = employeeTime

                    cmd.Parameters.Add("@SortOrder", SqlDbType.Int).Value = i
                    cmd.ExecuteNonQuery()

                End Using

            End If

        Next

    End Sub

    Private Sub InsertPickupRows(
        ByVal con As SqlConnection,
        ByVal transaction As SqlTransaction,
        ByVal orderID As Integer
    )

        Const sql As String =
            "INSERT INTO [GPS].[dbo].[ORDERPICKUP] " &
            "(orderID,[ID],[Name],[ADD],[PICKUPTIME],[SortOrder]) " &
            "VALUES (@orderID,@ID,@Name,@ADD,@PICKUPTIME,@SortOrder);"

        Dim insertedIds As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)

        For i As Integer = 1 To 10

            Dim employeeID As String =
                GetTxt(
                    "arrid" &
                    i.ToString()
                ).Trim()

            Dim employeeName As String =
                GetTxt(
                    "arrname" &
                    i.ToString()
                ).Trim()

            Dim employeeAddress As String =
                GetTxt(
                    "arrAddress_" &
                    i.ToString()
                ).Trim()

            Dim pickupTime As String =
                GetTxt(
                    "ArrTime_" &
                    i.ToString()
                ).Trim()

            If employeeID <> String.Empty AndAlso insertedIds.Add(employeeID) Then

                Using cmd As New SqlCommand(
                    sql,
                    con,
                    transaction
                )

                    cmd.Parameters.Add(
                        "@orderID",
                        SqlDbType.Int
                    ).Value = orderID

                    cmd.Parameters.Add(
                        "@ID",
                        SqlDbType.NVarChar,
                        50
                    ).Value = employeeID

                    cmd.Parameters.Add(
                        "@Name",
                        SqlDbType.NVarChar,
                        200
                    ).Value = employeeName

                    cmd.Parameters.Add(
                        "@ADD",
                        SqlDbType.NVarChar,
                        500
                    ).Value = employeeAddress

                    cmd.Parameters.Add(
                        "@PICKUPTIME",
                        SqlDbType.NVarChar,
                        20
                    ).Value = pickupTime

                    cmd.Parameters.Add("@SortOrder", SqlDbType.Int).Value = i
                    cmd.ExecuteNonQuery()

                End Using

            End If

        Next

    End Sub

    '=========================================================
    ' GRID OPEN / DELETE
    '=========================================================

    ' Keep the original OPEN command and its postback wiring. Only change its presentation.
    Private Function FindOrderOpenButton(ByVal root As Control) As IButtonControl
        Dim button As IButtonControl = TryCast(root, IButtonControl)
        If button IsNot Nothing AndAlso String.Equals(button.CommandName, "OPEN", StringComparison.OrdinalIgnoreCase) Then
            Return button
        End If
        For Each child As Control In root.Controls
            Dim found As IButtonControl = FindOrderOpenButton(child)
            If found IsNot Nothing Then Return found
        Next
        Return Nothing
    End Function
    Protected Sub PresentOrderNumberLinks(ByVal sender As Object, ByVal e As EventArgs) Handles Me.PreRender
        If gvOrders Is Nothing OrElse gvOrders.HeaderRow Is Nothing Then Return
        Dim numberColumn As Integer = -1
        Dim header As GridViewRow = gvOrders.HeaderRow
        For i As Integer = 0 To gvOrders.Columns.Count - 1
            Dim field As BoundField = TryCast(gvOrders.Columns(i), BoundField)
            If field IsNot Nothing AndAlso String.Equals(field.DataField, "orderID", StringComparison.OrdinalIgnoreCase) Then
                numberColumn = i
            End If
            If i < header.Cells.Count Then
                Dim caption As String = System.Web.HttpUtility.HtmlDecode(header.Cells(i).Text).Trim()
                If (field IsNot Nothing AndAlso String.Equals(field.DataField, "CreatorID", StringComparison.OrdinalIgnoreCase)) OrElse caption = "ضابط النقليات" Then
                    header.Cells(i).Text = "مأمور النقليات"
                End If
            End If
        Next
        If numberColumn < 0 OrElse numberColumn >= header.Cells.Count Then Return
        header.Cells(numberColumn).Style.Remove("display")
        If gvOrders.FooterRow IsNot Nothing AndAlso numberColumn < gvOrders.FooterRow.Cells.Count Then
            gvOrders.FooterRow.Cells(numberColumn).Style.Remove("display")
        End If
        For Each row As GridViewRow In gvOrders.Rows
            If numberColumn >= row.Cells.Count OrElse row.RowIndex >= gvOrders.DataKeys.Count Then Continue For
            Dim original As LinkButton = Nothing
            Dim openColumn As Integer = -1
            For i As Integer = 0 To row.Cells.Count - 1
                If i = numberColumn Then Continue For
                original = TryCast(FindOrderOpenButton(row.Cells(i)), LinkButton)
                If original IsNot Nothing Then
                    openColumn = i
                    Exit For
                End If
            Next
            If original Is Nothing Then Continue For
            original.Text = "فتح"
            original.ToolTip = "فتح أمر الحركة"
            If openColumn < header.Cells.Count Then header.Cells(openColumn).Text = gvOrders.Columns(openColumn).HeaderText
            Dim cell As TableCell = row.Cells(numberColumn)
            cell.Style.Remove("display")
            Dim orderNo As String = Convert.ToString(gvOrders.DataKeys(row.RowIndex).Value, CultureInfo.InvariantCulture)
            ' Order number opens the full amendment in a separate window; Fath keeps the existing inline OPEN command.
            Dim link As New HyperLink()
            link.Text = Server.HtmlEncode(orderNo)
            link.NavigateUrl = ResolveUrl("~/AmendMovementOrder.aspx?orderID=" & Server.UrlEncode(orderNo) & "&src=UnclosedOrders")
            link.Target = "_blank"
            link.ToolTip = "فتح أمر الحركة " & orderNo
            link.Attributes("onclick") = "return !window.open(this.href,'orderPopup','width=1200,height=800,scrollbars=yes,resizable=yes');"
            link.Style("color") = "#0055cc"
            link.Style("font-weight") = "bold"
            link.Style("text-decoration") = "underline"
            cell.Text = String.Empty
            cell.Controls.Clear()
            cell.Controls.Add(link)
        Next
    End Sub

    Protected Sub gvOrders_RowCommand(
        ByVal sender As Object,
        ByVal e As GridViewCommandEventArgs
    )

        If e.CommandName <> "OPEN" Then
            Return
        End If

        lblSaveMsg.Text = String.Empty

        Dim rowIndex As Integer

        If Not Integer.TryParse(
            Convert.ToString(
                e.CommandArgument
            ),
            rowIndex
        ) Then
            Return
        End If

        Dim orderID As Integer =
            Convert.ToInt32(
                gvOrders.DataKeys(
                    rowIndex
                ).Value
            )

        lblOrderPill.Text =
            orderID.ToString()

        LoadOrder(orderID)
        LoadArrivel(orderID)
        LoadPickup(orderID)

        Panel1.Visible = True
        footerBar.Visible = True

        SetEditVisible(True)

        upEdit.Update()

        ScriptManager.RegisterStartupScript(
            Me,
            Me.GetType(),
            "scrollPrintArea",
            "setTimeout(function(){scrollToId('printArea');},200);",
            True
        )

    End Sub
    Protected Sub gvOrders_RowDeleting(
    ByVal sender As Object,
    ByVal e As GridViewDeleteEventArgs
)
        'The event is already connected in the ASPX using OnRowDeleting.
        'This request guard prevents accidental duplicate execution.
        Const deleteGuardKey As String =
            "AmendMovementOrder_OrderDeleteHandled"

        If Context.Items(deleteGuardKey) IsNot Nothing Then
            e.Cancel = True
            Exit Sub
        End If

        Context.Items(deleteGuardKey) = True
        e.Cancel = True

        lblSaveMsg.Text = String.Empty

        Try
            If e.RowIndex < 0 OrElse
               e.RowIndex >= gvOrders.DataKeys.Count Then

                Throw New ApplicationException(
                    TmsSmartKmValidator.Arabic("\u062A\u0639\u0630\u0631 \u062A\u062D\u062F\u064A\u062F \u0623\u0645\u0631 \u0627\u0644\u062D\u0631\u0643\u0629 \u0627\u0644\u0645\u0637\u0644\u0648\u0628 \u062D\u0630\u0641\u0647.")
                )
            End If

            Dim orderID As Integer

            If Not Integer.TryParse(
                Convert.ToString(
                    gvOrders.DataKeys(e.RowIndex).Value
                ),
                orderID
            ) Then

                Throw New ApplicationException(
                    TmsSmartKmValidator.Arabic("\u0631\u0642\u0645 \u0623\u0645\u0631 \u0627\u0644\u062D\u0631\u0643\u0629 \u063A\u064A\u0631 \u0635\u062D\u064A\u062D.")
                )
            End If

            Using con As New SqlConnection(conStr)

                con.Open()

                Using transaction As SqlTransaction =
                    con.BeginTransaction()

                    Try
                        Const sql As String =
                            "DELETE FROM [GPS].[dbo].[ORDERARRIVAL] " &
                            "WHERE orderID = @orderID; " &
                            "DELETE FROM [GPS].[dbo].[ORDERPICKUP] " &
                            "WHERE orderID = @orderID; " &
                            "DELETE FROM [GPS].[dbo].[ORDERinfo] " &
                            "WHERE orderID = @orderID;"

                        Using cmd As New SqlCommand(
                            sql,
                            con,
                            transaction
                        )
                            cmd.Parameters.Add(
                                "@orderID",
                                SqlDbType.Int
                            ).Value = orderID

                            cmd.ExecuteNonQuery()
                        End Using

                        transaction.Commit()

                    Catch
                        transaction.Rollback()
                        Throw
                    End Try

                End Using
            End Using

            lblSaveMsg.ForeColor =
                Drawing.Color.Green

            lblSaveMsg.Text =
                TmsSmartKmValidator.Arabic("\u062A\u0645 \u062D\u0630\u0641 \u0623\u0645\u0631 \u0627\u0644\u062D\u0631\u0643\u0629 \u0631\u0642\u0645 ") &
                orderID.ToString() &
                TmsSmartKmValidator.Arabic(" \u0628\u0646\u062C\u0627\u062D \u2705")

            LogHelper.WriteLog(
                TmsAuthenticatedID(),
                Session("UserName"),
                "Delete Order",
                "AmendMovementOrder",
                orderID,
                "Order deleted"
            )

            btnSearch_Click(
                Me,
                EventArgs.Empty
            )

        Catch ex As Exception

            lblSaveMsg.ForeColor =
                Drawing.Color.Red

            lblSaveMsg.Text =
                TmsSmartKmValidator.Arabic("\u062E\u0637\u0623 \u0623\u062B\u0646\u0627\u0621 \u0627\u0644\u062D\u0630\u0641: ") &
                ex.Message

        End Try
    End Sub

    Protected Sub gvOrders_SelectedIndexChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles gvOrders.SelectedIndexChanged

        If gvOrders.SelectedDataKey Is Nothing Then
            Exit Sub
        End If

        Dim orderID As Integer =
            Convert.ToInt32(
                gvOrders.SelectedDataKey.Value
            )

        hfOrderID.Value =
            orderID.ToString()

        hfEditVisible.Value = "1"
        pnlEdit.Visible = True
        footerBar.Visible = True
        Panel1.Visible = True
        lblOrderPill.Text = orderID.ToString()

        LoadOrder(orderID)
        LoadPickup(orderID)
        LoadArrivel(orderID)

        upEdit.Update()

    End Sub

    '=========================================================
    ' BUS LOOKUP
    '=========================================================

    Protected Sub txtBusNo_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles txtBusNo.TextChanged

        LookupBus(
            txtBusNo,
            txtDriver
        )

        pnlEdit.Visible = True
        Panel1.Visible = True
        footerBar.Visible = True

        upEdit.Update()

    End Sub
    ' Search selector uses the current vehicle master list. Manual input is
    ' still accepted (including historical vehicles); the existing SQL search
    ' remains parameterized. Selection submits btnSearch, not TextChanged.
    Private Sub LoadSearchBusOptions()
        Dim buses As New List(Of String)()
        Const sql As String =
            "SELECT DISTINCT LTRIM(RTRIM(CONVERT(NVARCHAR(50), Bus))) AS Bus " &
            "FROM [GPS].[dbo].[bus] " &
            "WHERE Bus IS NOT NULL AND LTRIM(RTRIM(CONVERT(NVARCHAR(50), Bus))) <> N'' " &
            "ORDER BY Bus;"
        Try
            Using con As New SqlConnection(conStr)
                Using cmd As New SqlCommand(sql, con)
                    con.Open()
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            buses.Add(Convert.ToString(reader("Bus")).Trim())
                        End While
                    End Using
                End Using
            End Using
        Catch ex As Exception
            ' Preserve manual search if the vehicle list cannot be loaded.
            System.Diagnostics.Trace.TraceError("AmendMovementOrder vehicle list: " & ex.ToString())
        End Try
        Dim serializer As New System.Web.Script.Serialization.JavaScriptSerializer()
        hfSearchBusOptions.Value = serializer.Serialize(buses)
    End Sub
    Private Sub LookupBus(
        ByVal busTextBox As TextBox,
        ByVal driverTextBox As TextBox
    )

        Dim searchValue As String =
            busTextBox.Text.Trim()

        If searchValue = String.Empty Then
            Exit Sub
        End If

        ' Do not search again if the complete bus number is already displayed.
        If searchValue.Contains("-") Then
            Exit Sub
        End If

        ' Keep digits only.
        Dim digits As String =
            New String(
                searchValue.Where(
                    Function(c) Char.IsDigit(c)
                ).ToArray()
            )

        If digits = String.Empty Then

            busTextBox.Text = String.Empty

            If driverTextBox IsNot Nothing Then
                driverTextBox.Text = String.Empty
            End If

            Exit Sub

        End If

        ' Keep the last three digits.
        If digits.Length > 3 Then

            digits =
                digits.Substring(
                    digits.Length - 3
                )

        End If

        ' Add leading zeros:
        ' 2   becomes 002
        ' 02  becomes 002
        ' 002 remains 002
        digits = digits.PadLeft(3, "0"c)

        Const sql As String =
            "SELECT TOP 1 " &
            "       Bus, " &
            "       drname, " &
            "       Buss " &
            "FROM [GPS].[dbo].[bus] " &
            "WHERE RIGHT(" &
            "          N'000' + " &
            "          LTRIM(RTRIM(CONVERT(NVARCHAR(50), Buss))), " &
            "          3" &
            "      ) = @LastThree;"

        Using con As New SqlConnection(conStr)

            Using cmd As New SqlCommand(sql, con)

                cmd.Parameters.Add(
                    "@LastThree",
                    SqlDbType.NVarChar,
                    3
                ).Value = digits

                con.Open()

                Using reader As SqlDataReader =
                    cmd.ExecuteReader()

                    If reader.Read() Then

                        busTextBox.Text =
                            Convert.ToString(
                                reader("Bus")
                            ).Trim()

                        If driverTextBox IsNot Nothing Then

                            driverTextBox.Text =
                                Convert.ToString(
                                    reader("drname")
                                ).Trim()

                        End If

                    Else

                        If driverTextBox IsNot Nothing Then
                            driverTextBox.Text = String.Empty
                        End If

                        busTextBox.Text = digits

                    End If

                End Using

            End Using

        End Using

    End Sub
    '=========================================================
    ' PICKUP LOOKUP
    '=========================================================

    Private Sub pickup(
        ByVal crewID As String,
        ByVal rowIndex As Integer
    )

        If IsCrewSavePostback() Then Return
        If String.IsNullOrWhiteSpace(
            crewID
        ) Then

            Exit Sub

        End If

        Dim movementDate As Date

        If Not CurrentPickupLookupDate(movementDate) Then

            PICKDATE.Focus()
            Exit Sub

        End If

        Const sql As String =
            "SELECT TOP 1 CID, CArName, CAdd, PickupTime " &
            "FROM FullRoster " &
            "WHERE CONVERT(NVARCHAR(50), CID) = @CID " &
            "  AND CONVERT(date, DAtee) = @MovementDate;"

        Try

            Using con As New SqlConnection(conStr)

                Using cmd As New SqlCommand(sql, con)

                    cmd.Parameters.Add(
                        "@CID",
                        SqlDbType.NVarChar,
                        50
                    ).Value = crewID.Trim()

                    cmd.Parameters.Add(
                        "@MovementDate",
                        SqlDbType.Date
                    ).Value = movementDate.Date

                    con.Open()

                    Using reader As SqlDataReader =
                        cmd.ExecuteReader()

                        If reader.Read() Then

                            SetPickupRow(
                                rowIndex,
                                DbString(
                                    reader("CID")
                                ),
                                DbString(
                                    reader("CArName")
                                ),
                                DbString(
                                    reader("CAdd")
                                ),
                                DbTimeString(
                                    reader("PickupTime")
                                )
                            )

                        Else
                            lblSaveMsg.ForeColor = Drawing.Color.DarkRed
                            lblSaveMsg.Text = "لم يتم العثور على الموظف. لم يتم حذف البيانات المدخلة."
                        End If

                    End Using

                End Using

            End Using

        Catch ex As Exception
            lblSaveMsg.ForeColor = Drawing.Color.DarkRed
            lblSaveMsg.Text = "فشل البحث عن الطاقم: " & Server.HtmlEncode(ex.Message)

            Return

        End Try

        footerBar.Visible = True
        Panel1.Visible = True
        upEdit.Update()

    End Sub

    Private Sub pickuppicker(
        ByVal searchText As String,
        ByVal rowIndex As Integer
    )

        If IsCrewSavePostback() Then Return
        Dim movementDate As Date

        If Not CurrentPickupLookupDate(movementDate) Then
            Exit Sub
        End If

        searchText = searchText.Trim()

        If searchText = String.Empty Then

            Exit Sub

        End If

        Try

            Using con As New SqlConnection(conStr)

                con.Open()

                If IsNumeric(searchText) Then

                    Const sqlID As String =
                        "SELECT TOP 1 CID, CArName, CAdd, PickupTime " &
                        "FROM FullRoster " &
                        "WHERE CONVERT(NVARCHAR(50), CID) = @CID " &
                        "  AND CONVERT(date, DAtee) = @MovementDate;"

                    Using cmd As New SqlCommand(
                        sqlID,
                        con
                    )

                        cmd.Parameters.Add(
                            "@CID",
                            SqlDbType.NVarChar,
                            50
                        ).Value = searchText

                        cmd.Parameters.Add(
                            "@MovementDate",
                            SqlDbType.Date
                        ).Value = movementDate.Date

                        Using reader As SqlDataReader =
                            cmd.ExecuteReader()

                            If reader.Read() Then

                                SetPickupRow(
                                    rowIndex,
                                    DbString(
                                        reader("CID")
                                    ),
                                    DbString(
                                        reader("CArName")
                                    ),
                                    DbString(
                                        reader("CAdd")
                                    ),
                                    DbTimeString(
                                        reader("PickupTime")
                                    )
                                )

                            Else
                                lblSaveMsg.ForeColor =
                                    Drawing.Color.Red

                                lblSaveMsg.Text =
                                    TmsSmartKmValidator.Arabic("\u0644\u0627 \u062A\u0648\u062C\u062F \u0646\u062A\u064A\u062C\u0629 \u0644\u0647\u0630\u0627 \u0627\u0644\u0631\u0642\u0645 \u0641\u064A \u0647\u0630\u0627 \u0627\u0644\u062A\u0627\u0631\u064A\u062E.")

                            End If

                        End Using

                    End Using

                Else

                    Const sqlName As String =
                        "SELECT TOP 50 CID, CArName, CAdd, PickupTime " &
                        "FROM FullRoster " &
                        "WHERE CArName LIKE N'%' + @Name + N'%' " &
                        "  AND CONVERT(date, DAtee) = @MovementDate " &
                        "  AND (GPSNote IS NULL OR GPSNote <> N'Alone') " &
                        "ORDER BY CArName;"

                    Dim result As New DataTable()

                    Using cmd As New SqlCommand(
                        sqlName,
                        con
                    )

                        cmd.Parameters.Add(
                            "@Name",
                            SqlDbType.NVarChar,
                            200
                        ).Value = searchText

                        cmd.Parameters.Add(
                            "@MovementDate",
                            SqlDbType.Date
                        ).Value = movementDate.Date

                        Using adapter As New SqlDataAdapter(cmd)
                            adapter.Fill(result)
                        End Using

                    End Using

                    If result.Rows.Count = 0 Then
                        lblSaveMsg.ForeColor =
                            Drawing.Color.Red

                        lblSaveMsg.Text =
                            TmsSmartKmValidator.Arabic("\u0644\u0627 \u062A\u0648\u062C\u062F \u0646\u062A\u0627\u0626\u062C \u0644\u0647\u0630\u0627 \u0627\u0644\u0627\u0633\u0645 \u0641\u064A \u0647\u0630\u0627 \u0627\u0644\u062A\u0627\u0631\u064A\u062E.")

                    ElseIf result.Rows.Count = 1 Then

                        SetPickupRow(
                            rowIndex,
                            result.Rows(0)("CID").ToString(),
                            result.Rows(0)("CArName").ToString(),
                            result.Rows(0)("CAdd").ToString(),
                            result.Rows(0)("PickupTime").ToString()
                        )

                    Else

                        ShowPickupPopup(
                            result,
                            rowIndex
                        )

                    End If

                End If

            End Using

        Catch ex As Exception
            lblSaveMsg.ForeColor = Drawing.Color.DarkRed
            lblSaveMsg.Text = "فشل البحث عن الطاقم: " & Server.HtmlEncode(ex.Message)

            Return

        End Try

        upEdit.Update()
        footerBar.Visible = True
        Panel1.Visible = True

    End Sub

    Private Sub SetPickupRow(
        ByVal rowIndex As Integer,
        ByVal crewID As String,
        ByVal crewName As String,
        ByVal address As String,
        ByVal pickupTime As String
    )

        SetTxt(
            "arrid" &
            rowIndex.ToString(),
            crewID
        )

        SetTxt(
            "arrname" &
            rowIndex.ToString(),
            crewName
        )

        SetTxt(
            "arrAddress_" &
            rowIndex.ToString(),
            address
        )

        SetTxt(
            "ArrTime_" &
            rowIndex.ToString(),
            pickupTime
        )

    End Sub

    Private Sub ClearPickupRow(
        ByVal rowIndex As Integer
    )

        SetPickupRow(
            rowIndex,
            String.Empty,
            String.Empty,
            String.Empty,
            String.Empty
        )

        footerBar.Visible = True
        Panel1.Visible = True

    End Sub

    Private Sub ShowPickupPopup(
        ByVal result As DataTable,
        ByVal rowIndex As Integer
    )

        hfPickRow.Value =
            rowIndex.ToString()

        gvPickPopup.DataSource =
            result

        gvPickPopup.DataBind()

        pnlPickPopup.Visible =
            True

        footerBar.Visible = True
        Panel1.Visible = True

        upEdit.Update()

    End Sub

    Protected Sub gvPickPopup_RowCommand(
        ByVal sender As Object,
        ByVal e As GridViewCommandEventArgs
    )

        If e.CommandName <> "Choose" Then
            Return
        End If

        Dim rowIndex As Integer =
            Convert.ToInt32(
                e.CommandArgument
            )

        Dim crewID As String =
            gvPickPopup.DataKeys(
                rowIndex
            ).Value.ToString()

        Dim row As GridViewRow =
            gvPickPopup.Rows(
                rowIndex
            )

        Dim crewName As String =
            Server.HtmlDecode(
                row.Cells(2).Text
            )

        Dim address As String =
            Server.HtmlDecode(
                row.Cells(3).Text
            )

        Dim pickupTime As String =
            Server.HtmlDecode(
                row.Cells(4).Text
            )

        Dim targetRow As Integer =
            Convert.ToInt32(
                hfPickRow.Value
            )

        SetPickupRow(
            targetRow,
            crewID,
            crewName,
            address,
            pickupTime
        )

        pnlPickPopup.Visible = False

        footerBar.Visible = True
        Panel1.Visible = True

        upEdit.Update()

    End Sub

    Protected Sub btnClosePopup_Click(
        ByVal sender As Object,
        ByVal e As EventArgs
    )

        pnlPickPopup.Visible = False
        upEdit.Update()

    End Sub

    '=========================================================
    ' ARRIVAL LOOKUP
    '=========================================================

    Private Sub arrival(
        ByVal crewID As String,
        ByVal rowIndex As Integer
    )

        If IsCrewSavePostback() Then Return
        If String.IsNullOrWhiteSpace(
            crewID
        ) Then

            Exit Sub

        End If

        Const sql As String =
            "SELECT TOP 1 ID, Name, HomeAddress " &
            "FROM mobile " &
            "WHERE CONVERT(NVARCHAR(50), ID) = @ID;"

        Try

            Using con As New SqlConnection(conStr)

                Using cmd As New SqlCommand(sql, con)

                    cmd.Parameters.Add(
                        "@ID",
                        SqlDbType.NVarChar,
                        50
                    ).Value = crewID.Trim()

                    con.Open()

                    Using reader As SqlDataReader =
                        cmd.ExecuteReader()

                        If reader.Read() Then

                            SetArrivalRow(
                                rowIndex,
                                DbString(
                                    reader("ID")
                                ),
                                DbString(
                                    reader("Name")
                                ),
                                DbString(
                                    reader("HomeAddress")
                                )
                            )

                        Else
                            lblSaveMsg.ForeColor = Drawing.Color.DarkRed
                            lblSaveMsg.Text = "لم يتم العثور على الموظف. لم يتم حذف البيانات المدخلة."
                        End If

                    End Using

                End Using

            End Using

        Catch ex As Exception
            lblSaveMsg.ForeColor = Drawing.Color.DarkRed
            lblSaveMsg.Text = "فشل البحث عن الطاقم: " & Server.HtmlEncode(ex.Message)

            Return

        End Try

        footerBar.Visible = True
        Panel1.Visible = True
        upEdit.Update()

    End Sub

    Private Sub arrivalpicker(
        ByVal searchText As String,
        ByVal rowIndex As Integer
    )

        If IsCrewSavePostback() Then Return
        searchText = searchText.Trim()

        If searchText = String.Empty Then

            Exit Sub

        End If

        Try

            Using con As New SqlConnection(conStr)

                con.Open()

                If IsNumeric(searchText) Then

                    Const sqlID As String =
                        "SELECT TOP 1 ID, Name, HomeAddress " &
                        "FROM mobile " &
                        "WHERE LTRIM(RTRIM(CONVERT(NVARCHAR(50), ID))) = @ID;"

                    Using cmd As New SqlCommand(
                        sqlID,
                        con
                    )

                        cmd.Parameters.Add(
                            "@ID",
                            SqlDbType.NVarChar, 50
                        ).Value = searchText

                        Using reader As SqlDataReader =
                            cmd.ExecuteReader()

                            If reader.Read() Then

                                SetArrivalRow(
                                    rowIndex,
                                    DbString(
                                        reader("ID")
                                    ),
                                    DbString(
                                        reader("Name")
                                    ),
                                    DbString(
                                        reader("HomeAddress")
                                    )
                                )

                            Else
                                lblSaveMsg.ForeColor =
                                    Drawing.Color.Red

                                lblSaveMsg.Text =
                                    TmsSmartKmValidator.Arabic("\u0644\u0627 \u062A\u0648\u062C\u062F \u0646\u062A\u064A\u062C\u0629 \u0644\u0647\u0630\u0627 \u0627\u0644\u0631\u0642\u0645.")

                            End If

                        End Using

                    End Using

                Else

                    Const sqlName As String =
                        "SELECT TOP 100 ID, Name, HomeAddress " &
                        "FROM mobile " &
                        "WHERE Name LIKE N'%' + @Name + N'%' " &
                        "ORDER BY Name;"

                    Dim result As New DataTable()

                    Using cmd As New SqlCommand(
                        sqlName,
                        con
                    )

                        cmd.Parameters.Add(
                            "@Name",
                            SqlDbType.NVarChar,
                            200
                        ).Value = searchText

                        Using adapter As New SqlDataAdapter(cmd)
                            adapter.Fill(result)
                        End Using

                    End Using

                    If result.Rows.Count = 0 Then
                        lblSaveMsg.ForeColor =
                            Drawing.Color.Red

                        lblSaveMsg.Text =
                            TmsSmartKmValidator.Arabic("\u0644\u0627 \u062A\u0648\u062C\u062F \u0646\u062A\u0627\u0626\u062C \u0644\u0647\u0630\u0627 \u0627\u0644\u0627\u0633\u0645.")

                    ElseIf result.Rows.Count = 1 Then

                        SetArrivalRow(
                            rowIndex,
                            result.Rows(0)("ID").ToString(),
                            result.Rows(0)("Name").ToString(),
                            result.Rows(0)("HomeAddress").ToString()
                        )

                    Else

                        ShowArrivalPopup(
                            result,
                            rowIndex
                        )

                    End If

                End If

            End Using

        Catch ex As Exception
            lblSaveMsg.ForeColor = Drawing.Color.DarkRed
            lblSaveMsg.Text = "فشل البحث عن الطاقم: " & Server.HtmlEncode(ex.Message)

            Return

        End Try

        upEdit.Update()
        footerBar.Visible = True
        Panel1.Visible = True

    End Sub

    Private Sub SetArrivalRow(
        ByVal rowIndex As Integer,
        ByVal employeeID As String,
        ByVal employeeName As String,
        ByVal address As String
    )

        SetTxt(
            "txtUpID_" &
            rowIndex.ToString(),
            employeeID
        )

        SetTxt(
            "txtUpName_" &
            rowIndex.ToString(),
            employeeName
        )

        SetTxt(
            "txtUpAddress_" &
            rowIndex.ToString(),
            address
        )

    End Sub

    Private Sub ClearArrivalRow(
        ByVal rowIndex As Integer
    )

        SetArrivalRow(
            rowIndex,
            String.Empty,
            String.Empty,
            String.Empty
        )

        footerBar.Visible = True
        Panel1.Visible = True

    End Sub

    Private Sub ShowArrivalPopup(
        ByVal result As DataTable,
        ByVal rowIndex As Integer
    )

        hfArrRow.Value =
            rowIndex.ToString()

        gvArrPopup.DataSource =
            result

        gvArrPopup.DataBind()

        pnlArrPopup.Visible =
            True

        footerBar.Visible = True
        Panel1.Visible = True

        upEdit.Update()

    End Sub

    Protected Sub gvArrPopup_RowCommand(
        ByVal sender As Object,
        ByVal e As GridViewCommandEventArgs
    )

        If e.CommandName <> "Choose" Then
            Return
        End If

        Dim rowIndex As Integer =
            Convert.ToInt32(
                e.CommandArgument
            )

        Dim employeeID As String =
            gvArrPopup.DataKeys(
                rowIndex
            ).Value.ToString()

        Dim row As GridViewRow =
            gvArrPopup.Rows(
                rowIndex
            )

        Dim employeeName As String =
            Server.HtmlDecode(
                row.Cells(2).Text
            )

        Dim address As String =
            Server.HtmlDecode(
                row.Cells(3).Text
            )

        Dim targetRow As Integer =
            Convert.ToInt32(
                hfArrRow.Value
            )

        SetArrivalRow(
            targetRow,
            employeeID,
            employeeName,
            address
        )

        pnlArrPopup.Visible = False

        footerBar.Visible = True
        Panel1.Visible = True

        upEdit.Update()

    End Sub

    Protected Sub btnCloseArrPopup_Click(
        ByVal sender As Object,
        ByVal e As EventArgs
    )

        pnlArrPopup.Visible = False
        upEdit.Update()

    End Sub

    '=========================================================
    ' TEXT CHANGED EVENTS
    '=========================================================

    Protected Sub arrid1_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles arrid1.TextChanged

        pickup(arrid1.Text, 1)

    End Sub

    Protected Sub arrid2_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles arrid2.TextChanged

        pickup(arrid2.Text, 2)

    End Sub

    Protected Sub arrid3_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles arrid3.TextChanged

        pickup(arrid3.Text, 3)

    End Sub

    Protected Sub arrid4_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles arrid4.TextChanged

        pickup(arrid4.Text, 4)

    End Sub

    Protected Sub arrid5_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles arrid5.TextChanged

        pickup(arrid5.Text, 5)

    End Sub

    Protected Sub arrid6_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles arrid6.TextChanged

        pickup(arrid6.Text, 6)

    End Sub

    Protected Sub arrid7_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles arrid7.TextChanged

        pickup(arrid7.Text, 7)

    End Sub

    Protected Sub arrid8_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles arrid8.TextChanged

        pickup(arrid8.Text, 8)

    End Sub

    Protected Sub arrid9_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles arrid9.TextChanged

        pickup(arrid9.Text, 9)

    End Sub

    Protected Sub arrid10_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles arrid10.TextChanged

        pickup(arrid10.Text, 10)

    End Sub

    Protected Sub arrname1_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles arrname1.TextChanged

        pickuppicker(arrname1.Text, 1)

    End Sub

    Protected Sub arrname2_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles arrname2.TextChanged

        pickuppicker(arrname2.Text, 2)

    End Sub

    Protected Sub arrname3_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles arrname3.TextChanged

        pickuppicker(arrname3.Text, 3)

    End Sub

    Protected Sub arrname4_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles arrname4.TextChanged

        pickuppicker(arrname4.Text, 4)

    End Sub

    Protected Sub arrname5_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles arrname5.TextChanged

        pickuppicker(arrname5.Text, 5)

    End Sub

    Protected Sub arrname6_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles arrname6.TextChanged

        pickuppicker(arrname6.Text, 6)

    End Sub

    Protected Sub arrname7_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles arrname7.TextChanged

        pickuppicker(arrname7.Text, 7)

    End Sub

    Protected Sub arrname8_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles arrname8.TextChanged

        pickuppicker(arrname8.Text, 8)

    End Sub

    Protected Sub arrname9_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles arrname9.TextChanged

        pickuppicker(arrname9.Text, 9)

    End Sub

    Protected Sub arrname10_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles arrname10.TextChanged

        pickuppicker(arrname10.Text, 10)

    End Sub

    Protected Sub txtUpID_1_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles txtUpID_1.TextChanged

        arrival(txtUpID_1.Text, 1)

    End Sub

    Protected Sub txtUpID_2_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles txtUpID_2.TextChanged

        arrival(txtUpID_2.Text, 2)

    End Sub

    Protected Sub txtUpID_3_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles txtUpID_3.TextChanged

        arrival(txtUpID_3.Text, 3)

    End Sub

    Protected Sub txtUpID_4_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles txtUpID_4.TextChanged

        arrival(txtUpID_4.Text, 4)

    End Sub

    Protected Sub txtUpID_5_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles txtUpID_5.TextChanged

        arrival(txtUpID_5.Text, 5)

    End Sub

    Protected Sub txtUpID_6_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles txtUpID_6.TextChanged

        arrival(txtUpID_6.Text, 6)

    End Sub

    Protected Sub txtUpID_7_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles txtUpID_7.TextChanged

        arrival(txtUpID_7.Text, 7)

    End Sub

    Protected Sub txtUpID_8_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles txtUpID_8.TextChanged

        arrival(txtUpID_8.Text, 8)

    End Sub

    Protected Sub txtUpID_9_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles txtUpID_9.TextChanged

        arrival(txtUpID_9.Text, 9)

    End Sub

    Protected Sub txtUpID_10_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles txtUpID_10.TextChanged

        arrival(txtUpID_10.Text, 10)

    End Sub

    Protected Sub txtUpName_1_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles txtUpName_1.TextChanged

        arrivalpicker(txtUpName_1.Text, 1)

    End Sub

    Protected Sub txtUpName_2_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles txtUpName_2.TextChanged

        arrivalpicker(txtUpName_2.Text, 2)

    End Sub

    Protected Sub txtUpName_3_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles txtUpName_3.TextChanged

        arrivalpicker(txtUpName_3.Text, 3)

    End Sub

    Protected Sub txtUpName_4_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles txtUpName_4.TextChanged

        arrivalpicker(txtUpName_4.Text, 4)

    End Sub

    Protected Sub txtUpName_5_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles txtUpName_5.TextChanged

        arrivalpicker(txtUpName_5.Text, 5)

    End Sub

    Protected Sub txtUpName_6_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles txtUpName_6.TextChanged

        arrivalpicker(txtUpName_6.Text, 6)

    End Sub

    Protected Sub txtUpName_7_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles txtUpName_7.TextChanged

        arrivalpicker(txtUpName_7.Text, 7)

    End Sub

    Protected Sub txtUpName_8_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles txtUpName_8.TextChanged

        arrivalpicker(txtUpName_8.Text, 8)

    End Sub

    Protected Sub txtUpName_9_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles txtUpName_9.TextChanged

        arrivalpicker(txtUpName_9.Text, 9)

    End Sub

    Protected Sub txtUpName_10_TextChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles txtUpName_10.TextChanged

        arrivalpicker(txtUpName_10.Text, 10)

    End Sub

    '=========================================================
    ' HELPERS
    '=========================================================

    Private Function FindTxt(
        ByVal id As String
    ) As TextBox

        Return TryCast(
            FindControlRecursive(
                pnlEdit,
                id
            ), 
            TextBox
        )

    End Function


    '==============================================
    ' CREW ROW DELETE / COMPACT - BOTH MOVEMENT TABLES
    ' Client posts the displayed order (including disabled fields). Apply the
    ' entire snapshot after TextChanged handlers, so neither old address nor
    ' old time remains attached to the wrong crew member.
    '==============================================
    Protected Sub btnCrewRowUpdate_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCrewRowUpdate.Click
        Try
            Dim json As String = hfCrewRowUpdate.Value
            If String.IsNullOrWhiteSpace(json) OrElse json.Length > 30000 Then Throw New ApplicationException("Invalid row data")
            Dim serializer As New System.Web.Script.Serialization.JavaScriptSerializer()
            Dim tables As Dictionary(Of String, List(Of List(Of String))) =
                serializer.Deserialize(Of Dictionary(Of String, List(Of List(Of String))))(json)
            If tables Is Nothing OrElse Not tables.ContainsKey("pickup") OrElse Not tables.ContainsKey("arrival") Then
                Throw New ApplicationException("Incomplete row data")
            End If
            Dim pickupRows As List(Of List(Of String)) = tables("pickup")
            Dim arrivalRows As List(Of List(Of String)) = tables("arrival")
            If pickupRows Is Nothing OrElse arrivalRows Is Nothing OrElse pickupRows.Count <> 10 OrElse arrivalRows.Count <> 10 Then
                Throw New ApplicationException("Unexpected row count")
            End If
            For i As Integer = 0 To 9
                If pickupRows(i) Is Nothing OrElse arrivalRows(i) Is Nothing OrElse
                   pickupRows(i).Count <> 4 OrElse arrivalRows(i).Count <> 4 Then
                    Throw New ApplicationException("Invalid crew row")
                End If
                For Each value As String In pickupRows(i)
                    If value IsNot Nothing AndAlso value.Length > 1000 Then Throw New ApplicationException("Crew field too long")
                Next
                For Each value As String In arrivalRows(i)
                    If value IsNot Nothing AndAlso value.Length > 1000 Then Throw New ApplicationException("Crew field too long")
                Next
            Next
            ' The existing TextBoxes retain their original IDs; we shift all four
            ' values, rather than physically removing ASP.NET server controls.
            For i As Integer = 1 To 10
                Dim p As List(Of String) = pickupRows(i - 1)
                Dim a As List(Of String) = arrivalRows(i - 1)
                SetTxt("arrid" & i.ToString(), If(p(0), ""))
                SetTxt("arrname" & i.ToString(), If(p(1), ""))
                SetTxt("arrAddress_" & i.ToString(), If(p(2), ""))
                SetTxt("ArrTime_" & i.ToString(), If(p(3), ""))
                SetTxt("txtUpID_" & i.ToString(), If(a(0), ""))
                SetTxt("txtUpName_" & i.ToString(), If(a(1), ""))
                SetTxt("txtUpAddress_" & i.ToString(), If(a(2), ""))
                SetTxt("txtUpTime_" & i.ToString(), If(a(3), ""))
            Next
            ' A crew removal invalidates any prior repeat-trip approval.
            ViewState("RepeatCrewPendingSignature") = Nothing
            ViewState("RepeatCrewPendingUtcTicks") = Nothing
            ViewState("RepeatCrewAccepted") = Nothing
            pnlRepeatCrewConfirm.Visible = False
            hfRouteRequest.Value = String.Empty
        Catch ex As Exception
            lblSearchMsg.ForeColor = Drawing.Color.DarkRed
            lblSearchMsg.Text = TmsSmartKmValidator.Arabic("\u062A\u0639\u0630\u0631 \u062D\u0630\u0641 \u0627\u0644\u0633\u0637\u0631. \u064A\u0631\u062C\u0649 \u0627\u0644\u0645\u062D\u0627\u0648\u0644\u0629 \u0645\u0631\u0629 \u0623\u062E\u0631\u0649.")
        Finally
            hfCrewRowUpdate.Value = String.Empty
            upEdit.Update()
        End Try
    End Sub

    Private Sub SetTxt(
        ByVal id As String,
        ByVal value As String
    )

        Dim textBox As TextBox =
            FindTxt(id)

        If textBox IsNot Nothing Then
            textBox.Text = value
        End If

    End Sub

    Private Function GetTxt(
        ByVal id As String
    ) As String

        Dim textBox As TextBox =
            FindTxt(id)

        If textBox Is Nothing Then
            Return String.Empty
        End If

        Return textBox.Text

    End Function

    Private Sub SetEditVisible(
        ByVal isVisible As Boolean
    )

        pnlEdit.Visible =
            isVisible

        hfEditVisible.Value =
            If(
                isVisible,
                "1",
                "0"
            )

    End Sub

    Private Sub ClearEdit()
        OriginalCreatorText = String.Empty

        hfOrderID.Value = String.Empty

        txtMoveDate.Text = String.Empty
        txtBusNo.Text = String.Empty
        txtDriver.Text = String.Empty
        txtStart.Text = String.Empty
        txtEnd.Text = String.Empty
        txtNotes.Text = String.Empty
        txtStartMileage.Text = String.Empty
        txtEndMileage.Text = String.Empty

        For i As Integer = 1 To 10

            ClearPickupRow(i)
            ClearArrivalRow(i)

        Next

    End Sub

    Private Sub ResetForm()
        OriginalCreatorText = String.Empty

        hfOrderID.Value = String.Empty
        hfOrderNo.Value = String.Empty
        lblOrderPill.Text = String.Empty

        txtBusNo.Text = String.Empty
        txtDriver.Text = String.Empty
        txtMoveDate.Text = String.Empty
        txtStart.Text = String.Empty
        txtEnd.Text = String.Empty
        txtNotes.Text = String.Empty
        txtStartMileage.Text = String.Empty
        txtEndMileage.Text = String.Empty

        For i As Integer = 1 To 10

            SetPickupRow(
                i,
                String.Empty,
                String.Empty,
                String.Empty,
                String.Empty
            )

            SetArrivalRow(
                i,
                String.Empty,
                String.Empty,
                String.Empty
            )

            SetTxt(
                "txtUpTime_" &
                i.ToString(),
                String.Empty
            )

        Next

    End Sub

    Private Function ParseNullableDecimal(
        ByVal value As String
    ) As Decimal?

        Dim result As Decimal

        If Decimal.TryParse(
            value.Trim(),
            result
        ) Then

            Return result

        End If

        Return Nothing

    End Function

    Private Function DbString(
        ByVal value As Object
    ) As String

        If value Is Nothing OrElse
           value Is DBNull.Value Then

            Return String.Empty

        End If

        Return Convert.ToString(value).Trim()

    End Function

    Private Function DbTimeString(
        ByVal value As Object
    ) As String

        If value Is Nothing OrElse
           value Is DBNull.Value Then

            Return String.Empty

        End If

        If TypeOf value Is TimeSpan Then

            Return DirectCast(
                value, 
                TimeSpan
            ).ToString(
                "hh\:mm"
            )

        End If

        If TypeOf value Is DateTime Then

            Return DirectCast(
                value, 
                DateTime
            ).ToString(
                "HH:mm"
            )

        End If

        Return Convert.ToString(value).Trim()

    End Function

End Class
