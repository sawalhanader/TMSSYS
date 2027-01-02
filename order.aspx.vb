Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Configuration
Imports System.Web.Security
Imports System.Globalization
Imports System.Diagnostics
Imports System.Security.Principal
Imports System.Threading
Imports System.Net
Imports System.Drawing
Imports System.IO
Imports WebTextBox = System.Web.UI.WebControls.TextBox
Imports iTextSharp.text
Imports iTextSharp.text.pdf
Imports iFont = iTextSharp.text.Font
Imports System.Text
Imports System.Web.Script.Serialization


Partial Class order
    Inherits System.Web.UI.Page

    Private Class BusOfficeItem

        Public Property BusNumber As String
        Public Property MobileNumber As String
        Public Property OfficeCode As String
        Public Property DeviceName As String

    End Class
    Private ReadOnly Property conStr As String
        Get
            Dim setting As ConnectionStringSettings = ConfigurationManager.ConnectionStrings("constr")
            If setting Is Nothing Then Throw New ConfigurationErrorsException("Connection string 'constr' is missing.")
            Return setting.ConnectionString
        End Get
    End Property
    Public CrewMapData As String = ""
    Public BusOfficeData As String = "[]"

    Private Sub LoadBusOfficeData()

        Dim buses As New List(Of BusOfficeItem)()

        Dim sql As String =
            "SELECT " &
            "BusNumber, " &
            "MobileNumber, " &
            "OfficeCode, " &
            "ISNULL(DeviceName, '') AS DeviceName " &
            "FROM dbo.BusWhatsAppDevices " &
            "WHERE IsActive = 1 " &
"ORDER BY BusNumber"

        Using con As New SqlConnection(conStr)

            Using cmd As New SqlCommand(sql, con)

                con.Open()

                Using dr As SqlDataReader =
                    cmd.ExecuteReader()

                    While dr.Read()

                        buses.Add(
                            New BusOfficeItem With {
                                .BusNumber =
                                    dr("BusNumber").ToString().Trim(),
                                .MobileNumber =
                                    dr("MobileNumber").ToString().Trim(),
                                .OfficeCode =
                                    dr("OfficeCode").ToString().Trim().ToUpperInvariant(),
                                .DeviceName =
                                    dr("DeviceName").ToString().Trim()
                            }
                        )

                    End While

                End Using

            End Using

        End Using

        Dim serializer As New JavaScriptSerializer()

        BusOfficeData =
            serializer.Serialize(buses)

    End Sub

    Protected Sub lnkShowCrewMap_Click(ByVal sender As Object, ByVal e As EventArgs)

        LoadCrewMapFromCurrentPage()

        LoadBusOfficeData()

        pnlCrewMap.Visible = True

        upMain.Update()

        ScriptManager.RegisterStartupScript(
            upMain,
            upMain.GetType(),
            "LoadMap",
            "setTimeout(function(){" &
            "LoadCrewMap();" &
            "loadOfficeBusList();" &
            "},1000);",
            True
        )

    End Sub

    Protected Sub lnkCloseMap_Click(ByVal sender As Object, ByVal e As EventArgs)

        pnlCrewMap.Visible = False

    End Sub
    Private Function FindControlRecursive(ByVal root As Control, ByVal id As String) As Control

        If root.ID = id Then
            Return root
        End If

        For Each c As Control In root.Controls
            Dim t As Control = FindControlRecursive(c, id)
            If t IsNot Nothing Then
                Return t
            End If
        Next

        Return Nothing

    End Function
    Private Sub LoadCrewMapFromCurrentPage()

        Dim sb As New StringBuilder()

        Using con As New SqlConnection(
            ConfigurationManager.ConnectionStrings("constr").ConnectionString
        )

            con.Open()

            '=========================================
            ' ARRIVAL LOCATIONS FIRST
            '=========================================
            For i As Integer = 1 To 10

                AddCrewFromPage(
                    sb,
                    con,
                    "ARRIVAL",
                    "arrid" & i,
                    "arrname" & i,
                    "arrAddress_" & i
                )

            Next

            '=========================================
            ' PICKUP LOCATIONS SECOND
            '=========================================
            For i As Integer = 1 To 10

                AddCrewFromPage(
                    sb,
                    con,
                    "PICKUP",
                    "txtUpID_" & i,
                    "txtUpName_" & i,
                    "txtUpAddress_" & i
                )

            Next

        End Using

        If sb.Length = 0 Then

            CrewMapData =
                "alert('No matching POI found. Check address text vs GeofenceName.');"

        Else

            CrewMapData = sb.ToString()

        End If

    End Sub
    Private Sub AddCrewFromPage(
        ByVal sb As StringBuilder,
        ByVal con As SqlConnection,
        ByVal crewType As String,
        ByVal idCtrl As String,
        ByVal nameCtrl As String,
        ByVal addressCtrl As String
    )

        Dim txtID As TextBox =
            TryCast(
                FindControlRecursive(Me.Page, idCtrl), 
                TextBox
            )

        Dim txtName As TextBox =
            TryCast(
                FindControlRecursive(Me.Page, nameCtrl), 
                TextBox
            )

        Dim txtAddress As TextBox =
            TryCast(
                FindControlRecursive(Me.Page, addressCtrl), 
                TextBox
            )

        If txtID Is Nothing OrElse
           txtAddress Is Nothing Then

            Exit Sub

        End If

        If String.IsNullOrWhiteSpace(txtID.Text) OrElse
           String.IsNullOrWhiteSpace(txtAddress.Text) Then

            Exit Sub

        End If

        Dim crewID As String =
            txtID.Text.Trim()

        Dim crewName As String = ""

        If txtName IsNot Nothing Then
            crewName = txtName.Text.Trim()
        End If

        Using cmd As New SqlCommand(
            "SELECT TOP 1 " &
            "ID, GeofenceName, Latitude, Longitude " &
            "FROM GeofencePoints " &
            "WHERE ID = @ID",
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
                        dr("GeofenceName").ToString()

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
                        "AddCrew(""{0}"",""{1}"",""{2}"",{3},{4},""{5}"");",
                        EscapeJavaScriptString(crewID),
                        EscapeJavaScriptString(crewName),
                        EscapeJavaScriptString(poiName),
                        latitude,
                        longitude,
                        EscapeJavaScriptString(
                            crewType.ToUpperInvariant()
                        )
                    )

                    sb.AppendLine()

                End If

            End Using

        End Using

    End Sub
    Private Function EscapeJavaScriptString(
    ByVal value As String
) As String

        If value Is Nothing Then
            Return ""
        End If

        Return value _
            .Replace("\", "\\") _
            .Replace("""", "\""") _
            .Replace("'", "\'") _
            .Replace(vbCr, "\r") _
            .Replace(vbLf, "\n")

    End Function
    Private Sub RestoreFocusAfterPostBack()

        If hfNextFocus.Value.Trim() <> "" Then

            Dim nextID As String = hfNextFocus.Value.Trim()

            ScriptManager.RegisterStartupScript(Me, Me.GetType(),
                "restoreFocus",
                "setTimeout(function(){ var x=document.getElementById('" & nextID & "'); if(x){x.focus(); x.select();} },200);",
                True)

            hfNextFocus.Value = ""

        End If

    End Sub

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
    Private Const RouteCityTerminalLng As Double = 35.85646541617446

    Private Function RouteDistanceKm(ByVal lat1 As Double, ByVal lon1 As Double, ByVal lat2 As Double, ByVal lon2 As Double) As Double
        Const earthRadiusKm As Double = 6371.0088
        Dim dLat As Double = (lat2 - lat1) * Math.PI / 180.0
        Dim dLon As Double = (lon2 - lon1) * Math.PI / 180.0
        Dim a As Double = Math.Sin(dLat / 2.0) * Math.Sin(dLat / 2.0) + Math.Cos(lat1 * Math.PI / 180.0) * Math.Cos(lat2 * Math.PI / 180.0) * Math.Sin(dLon / 2.0) * Math.Sin(dLon / 2.0)
        Return earthRadiusKm * 2.0 * Math.Atan2(Math.Sqrt(a), Math.Sqrt(1.0 - a))
    End Function

    Private Sub LoadRouteCoordinates(ByVal rows As System.Collections.Generic.List(Of RouteCrewRow))
        Using con As New SqlConnection(ConfigurationManager.ConnectionStrings("constr").ConnectionString)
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
                                If Integer.TryParse(dr("CrewArea").ToString().Trim(), parsedArea) Then
                                    If parsedArea = 2 Then
                                        row.CrewArea = 2
                                    End If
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
                row.CrewID = CType(FindControl("txtUpID_" & i), WebTextBox).Text.Trim()
                row.CrewName = CType(FindControl("txtUpName_" & i), WebTextBox).Text
                row.CrewAddress = CType(FindControl("txtUpAddress_" & i), WebTextBox).Text
                row.CrewTime = CType(FindControl("txtUpTime_" & i), WebTextBox).Text
            Else
                row.CrewID = CType(FindControl("arrid" & i), WebTextBox).Text.Trim()
                row.CrewName = CType(FindControl("arrname" & i), WebTextBox).Text
                row.CrewAddress = CType(FindControl("arrAddress_" & i), WebTextBox).Text
                row.CrewTime = CType(FindControl("ArrTime_" & i), WebTextBox).Text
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
                CType(FindControl("ArrTime_" & (i + 1)), WebTextBox).Text = row.CrewTime
            End If
        Next

        ' No second notification after rearrangement. The officer already confirmed the decision.

        Return True
    End Function

    Private Sub AskOfficerForRouteDecision(ByVal pickupChanged As Boolean, ByVal arrivalChanged As Boolean)
        Dim changeText As String

        If pickupChanged AndAlso arrivalChanged Then
            changeText = "ترتيب الصعود والنزول"
        ElseIf pickupChanged Then
            changeText = "ترتيب الصعود"
        Else
            changeText = "ترتيب النزول"
        End If

        Dim message As String =
            "تم العثور على ترتيب أفضل حسب مواقع الطاقم لـ " & changeText & "." &
            " هل تريد اعتماد الترتيب المقترح؟"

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
        ViewState("RouteDecision") = "YES"
        Button2_Click(Button2, EventArgs.Empty)
    End Sub

    Protected Sub btnRouteNo_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRouteNo.Click
        ViewState("RouteDecision") = "NO"
        Button2_Click(Button2, EventArgs.Empty)
    End Sub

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

    Protected Sub Page_PreRender_RouteAnalysis(ByVal sender As Object, ByVal e As EventArgs) Handles Me.PreRender
        RegisterOfficerPrintStyle()
        ' Never rearrange automatically. Route changes require officer confirmation during Save/Update.
        If Label2 Is Nothing Then Return
        Dim js As String = "(function(){var old=document.getElementById('tmsOriginalOfficerBox');if(old)old.remove();" & _
            "var anchor=document.getElementById(" & System.Web.HttpUtility.JavaScriptStringEncode(Label2.ClientID, True) & ");" & _
            "var value=anchor?anchor.textContent.trim():'';" & _
            "if(!anchor||!value)return;var root=anchor.closest('[id$=printArea]')||document.getElementById('printArea');if(!root)return;" & _
            "var group=anchor.closest('.order-number');var wrap=root.querySelector('.tms-officer-vehicle-heading');var heading=null;var label=" & System.Web.HttpUtility.JavaScriptStringEncode("بيانات المركبة", True) & ";" & _
            "var nodes=root.querySelectorAll('h1,h2,h3,h4,h5,h6,div,span,p,legend,strong,b,td,th');for(var i=0;i<nodes.length;i++){var n=nodes[i];if(!n.contains(anchor)&&n.textContent.trim().replace(/\s+/g,' ')===label){if(!heading||heading.contains(n))heading=n;}}" & _
            "if(heading){while(heading.parentElement&&heading.parentElement!==root&&!heading.parentElement.contains(anchor)&&heading.parentElement.textContent.trim().replace(/\s+/g,' ')===label){heading=heading.parentElement;}}" & _
            "var row=document.createElement('div');row.id='tmsOriginalOfficerBox';row.className='tms-print-officer-row';" & _
            "var box=document.createElement('span');box.className='tms-print-officer-box';box.dir='rtl';" & _
            "var title=document.createElement('span');title.className='tms-print-officer-title';title.textContent=" & System.Web.HttpUtility.JavaScriptStringEncode("مأمور النقليات", True) & ";" & _
            "var name=document.createElement('span');name.className='tms-print-officer-name';name.dir='auto';name.textContent=value;box.appendChild(title);box.appendChild(name);if(!wrap&&heading){var fs=window.getComputedStyle(heading).fontSize;wrap=document.createElement('div');wrap.className='tms-officer-vehicle-heading';wrap.style.setProperty('font-size',fs,'important');heading.parentNode.insertBefore(wrap,heading);heading.classList.add('tms-vehicle-caption');wrap.appendChild(heading);}if(wrap){var caption=wrap.querySelector('.tms-vehicle-caption');if(caption){var fs=window.getComputedStyle(caption).fontSize;box.style.setProperty('font-size',fs,'important');}box.id='tmsOriginalOfficerBox';wrap.insertBefore(box,wrap.firstChild);}else{row.style.setProperty('text-align','left','important');row.appendChild(box);root.insertBefore(row,root.firstChild);}" & _
            "var labelText=/م[أا]مور\s+النقليات/;var scope=group||anchor.parentElement;if(group&&labelText.test(group.textContent)&&!group.querySelector('[id$=lblOrderNumber],[id$=spOrderNumber]')&&group.textContent.replace(value,'').replace(labelText,'').replace(/[\s:：]/g,'')===''){group.style.display='none';}else{anchor.style.display='none';Array.prototype.forEach.call(scope.querySelectorAll('span,label,b,strong'),function(n){if(n!==anchor&&!n.contains(anchor)&&labelText.test(n.textContent)&&n.textContent.replace(labelText,'').replace(/[\s:：]/g,'')==='')n.style.display='none';});}" & _
            "})();"
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "TmsOriginalOfficerCaption", js, True)
    End Sub

    ' Use only server-side session identity. TMS and the legacy order login use different keys.
    Private Function GetCurrentCreatorID() As Integer
        Return TmsAuthenticatedID()
    End Function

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

    ' Normal browser navigation guard; not a substitute for authenticated authorization.
    ' Allow the normal TMS workflow, same-origin iframe loads, and same-origin postbacks/AJAX requests.
    Private Function IsSameOriginHost(ByVal candidate As Uri) As Boolean
        If candidate Is Nothing OrElse Request.Url Is Nothing Then Return False
        Return String.Equals(candidate.Host, Request.Url.Host, StringComparison.OrdinalIgnoreCase)
    End Function

    Private Function IsOrderWorkflowEntry() As Boolean
        Dim secFetchSite As String = Convert.ToString(Request.Headers("Sec-Fetch-Site"))
        Dim secFetchDest As String = Convert.ToString(Request.Headers("Sec-Fetch-Dest"))
        Dim isSameOriginFetch As Boolean = String.Equals(secFetchSite, "same-origin", StringComparison.OrdinalIgnoreCase)
        Dim isPost As Boolean = String.Equals(Request.HttpMethod, "POST", StringComparison.OrdinalIgnoreCase)

        If isPost AndAlso Not String.Equals(secFetchSite, "cross-site", StringComparison.OrdinalIgnoreCase) Then
            Return True
        End If

        If isSameOriginFetch Then
            If String.Equals(secFetchDest, "iframe", StringComparison.OrdinalIgnoreCase) Then Return True
        End If

        Dim source As Uri = Nothing
        If Uri.TryCreate(Request.Headers("Referer"), UriKind.Absolute, source) AndAlso IsSameOriginHost(source) Then
            For Each allowedPage As String In New String() {"~/TMS.aspx", "~/MovementOrder.aspx", "~/order.aspx", "~/SmartCrewPlanner.aspx", "~/CityTerminalRegistration.aspx"}
                If String.Equals(source.AbsolutePath, ResolveUrl(allowedPage), StringComparison.OrdinalIgnoreCase) Then Return True
            Next
        End If

        If isPost Then
            Dim origin As Uri = Nothing
            If Uri.TryCreate(Request.Headers("Origin"), UriKind.Absolute, origin) AndAlso IsSameOriginHost(origin) Then
                Return True
            End If
        End If

        Return False
    End Function

    Protected Overrides Sub OnPreInit(ByVal e As EventArgs)
        Dim uid As Integer = TmsAuthenticatedID()
        If uid <= 0 Then
            StopOrderRequest(True)
            Return
        End If
        If Not IsOrderWorkflowEntry() Then
            StopOrderRequest(False)
            Return
        End If
        ' Compatibility aliases, always copied from the authenticated TMS session.
        Session("ID") = uid.ToString(System.Globalization.CultureInfo.InvariantCulture)
        Session("Permission") = Convert.ToString(Session("per"))
        ViewStateUserKey = Session.SessionID & ":" & uid.ToString(System.Globalization.CultureInfo.InvariantCulture)
        MyBase.OnPreInit(e)
    End Sub

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        If IsPostBack Then
            RestoreFocusAfterPostBack()
        End If
        lblOrderNumber.Visible = False
        Button3.Visible = False
        spOrderNumber.Visible = False
        Button1.Visible = False

        Dim u As String = Convert.ToString(Session("UserName"))
        If String.IsNullOrWhiteSpace(u) OrElse GetCurrentCreatorID() <= 0 Then
            ' Do not recreate the identity from client-supplied RJUser/userid cookies.
            ' End this request so postback handlers cannot run without a valid session.
            StopOrderRequest(True)
            Return
        End If

        Dim creatorName As String = ""
        Using con As New SqlConnection(conStr)
            Using cmd As New SqlCommand("SELECT TOP 1 [Name] FROM dbo.userr WHERE ID=@ID", con)
                cmd.Parameters.Add("@ID", SqlDbType.Int).Value = GetCurrentCreatorID()
                con.Open()
                creatorName = Convert.ToString(cmd.ExecuteScalar()).Trim()
            End Using
        End Using
        Label2.Text = Server.HtmlEncode(If(String.IsNullOrWhiteSpace(creatorName), "غير متوفر", creatorName))

    End Sub

    Private _busLookupDone As Boolean = False

    Private Function NormalizeDigits(ByVal value As String) As String
        If String.IsNullOrEmpty(value) Then Return ""
        Dim sb As New StringBuilder(value.Length)
        For Each ch As Char In value
            If Char.IsDigit(ch) Then
                sb.Append(CInt(Char.GetNumericValue(ch)).ToString(CultureInfo.InvariantCulture))
            End If
        Next
        Return sb.ToString()
    End Function

    Private Function CurrentPickupLookupDate(ByRef moveD As Date) As Boolean
        If Date.TryParse(PICKDATE.Text.Trim(), moveD) Then Return True
        If Date.TryParse(TextBox10.Text.Trim(), moveD) Then
            PICKDATE.Text = moveD.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
            Return True
        End If
        Return False
    End Function

    Protected Sub TextBox21_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles TextBox21.TextChanged
        If _busLookupDone Then Return
        _busLookupDone = True

        Dim enteredBusNumber As String = TextBox21.Text.Trim()
        If enteredBusNumber = "" Then
            txtDriverName.Text = ""
            upMain.Update()
            Return
        End If
        If enteredBusNumber.Contains("-") Then Return

        Dim digits As String = NormalizeDigits(enteredBusNumber)
        If digits = "" Then
            txtDriverName.Text = ""
            upMain.Update()
            Return
        End If
        If digits.Length > 3 Then digits = digits.Substring(digits.Length - 3)

        Dim sql As String =
            "SELECT TOP 1 Bus, " &
            "COALESCE(NULLIF(LTRIM(RTRIM(Driver)), N''), NULLIF(LTRIM(RTRIM(drname)), N'')) AS drname " &
            "FROM dbo.Bus " &
            "WHERE RIGHT(N'000' + LTRIM(RTRIM(CONVERT(NVARCHAR(50), Buss))), 3) = @PaddedBusDigits " &
            "ORDER BY CASE WHEN LTRIM(RTRIM(CONVERT(NVARCHAR(50), Buss))) = @BusDigits THEN 0 ELSE 1 END, tdid"

        Try
            Using con As New SqlConnection(conStr)
                Using cmd As New SqlCommand(sql, con)

                    cmd.Parameters.Add("@BusDigits", SqlDbType.NVarChar, 20).Value = digits
                    cmd.Parameters.Add("@PaddedBusDigits", SqlDbType.NVarChar, 3).Value = digits.PadLeft(3, "0"c)

                    con.Open()

                    Using rdr As SqlDataReader = cmd.ExecuteReader()
                        If rdr.Read() Then
                            TextBox21.Text = Convert.ToString(rdr("Bus")).Trim()
                            txtDriverName.Text = Convert.ToString(rdr("drname")).Trim()
                            lblSaveMsg.Text = ""
                        Else
                            txtDriverName.Text = ""
                            lblSaveMsg.ForeColor = System.Drawing.Color.DarkRed
                            lblSaveMsg.Text = "لم يتم العثور على مركبة بالرقم " & Server.HtmlEncode(digits.PadLeft(3, "0"c)) & "."
                        End If
                    End Using
                End Using
            End Using
        Catch ex As Exception
            txtDriverName.Text = ""
            lblSaveMsg.ForeColor = System.Drawing.Color.DarkRed
            lblSaveMsg.Text = "تعذر البحث عن بيانات المركبة: " & Server.HtmlEncode(ex.Message)
        End Try

        upMain.Update()
        upSave.Update()

    End Sub

    Protected Sub btnLookupBus_Click(ByVal sender As Object, ByVal e As EventArgs)
        TextBox21_TextChanged(TextBox21, EventArgs.Empty)
    End Sub

    Private Sub pickup(ByVal textbox As String, ByVal textid As Integer)

        Dim txtID As WebTextBox = CType(FindControl("txtUpID_" & textid), WebTextBox)
        Dim txtName As WebTextBox = CType(FindControl("txtUpName_" & textid), WebTextBox)
        Dim txtAddress As WebTextBox = CType(FindControl("txtUpAddress_" & textid), WebTextBox)
        Dim txtTime As WebTextBox = CType(FindControl("txtUpTime_" & textid), WebTextBox)

        Dim rawID As String = txtID.Text.Trim()
        If rawID = "" Then
            ClearPickupRow(textid)
            upMain.Update()
            Exit Sub
        End If

        Dim moveD As Date
        If Not CurrentPickupLookupDate(moveD) Then
            lblSaveMsg.ForeColor = System.Drawing.Color.DarkRed
            lblSaveMsg.Text = "يرجى إدخال تاريخ صعود صحيح أولاً."
            PICKDATE.Focus()
            upMain.Update()
            upSave.Update()
            Exit Sub
        End If

        Dim lookupID As String = NormalizeDigits(rawID)
        If lookupID = "" Then lookupID = rawID

        Dim sql As String =
            "SELECT TOP 1 CID, CArName, CAdd, PickupTime " &
            "FROM FullRoster " &
            "WHERE LTRIM(RTRIM(CONVERT(NVARCHAR(50), CID))) = @CID " &
            "  AND CONVERT(date, DAtee) = @D"

        Try
            Using con As New SqlConnection(conStr)
                Using cmd As New SqlCommand(sql, con)

                    cmd.Parameters.Add("@CID", SqlDbType.NVarChar, 50).Value = lookupID
                    cmd.Parameters.Add("@D", SqlDbType.Date).Value = moveD.Date

                    Dim dt As New System.Data.DataTable()

                    Using da As New SqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using

                    If dt.Rows.Count = 0 Then
                        ClearPickupRow(textid)
                        lblSaveMsg.ForeColor = System.Drawing.Color.DarkRed
                        lblSaveMsg.Text = "لا توجد نتيجة لهذا الرقم في هذا التاريخ."
                    Else
                        txtID.Text = Convert.ToString(dt.Rows(0)("CID")).Trim()
                        txtName.Text = Convert.ToString(dt.Rows(0)("CArName")).Trim()
                        txtAddress.Text = Convert.ToString(dt.Rows(0)("CAdd")).Trim()
                        txtTime.Text = Convert.ToString(dt.Rows(0)("PickupTime")).Trim()
                        lblSaveMsg.Text = ""
                    End If
                End Using
            End Using
        Catch ex As Exception
            lblSaveMsg.ForeColor = System.Drawing.Color.DarkRed
            lblSaveMsg.Text = "فشل البحث عن الموظف: " & Server.HtmlEncode(ex.Message)
        End Try

        upMain.Update()
        upSave.Update()
    End Sub

    Private Sub arrival(ByVal textboxar As String, ByVal textid As Integer)

        Dim txtID As WebTextBox = CType(FindControl("arrid" & textid), WebTextBox)
        Dim rawID As String = txtID.Text.Trim()

        If rawID = "" Then
            ClearArrivalRow(textid)
            upMain.Update()
            Exit Sub
        End If

        Dim lookupID As String = NormalizeDigits(rawID)
        If lookupID = "" Then lookupID = rawID

        Dim sql As String =
            "SELECT TOP 1 ID, Name, HomeAddress " &
            "FROM mobile " &
            "WHERE LTRIM(RTRIM(CONVERT(NVARCHAR(50), ID))) = @ID"

        Try
            Using con As New SqlConnection(conStr)
                Using cmd As New SqlCommand(sql, con)

                    cmd.Parameters.Add("@ID", SqlDbType.NVarChar, 50).Value = lookupID

                    Dim dt As New System.Data.DataTable()

                    Using da As New SqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using

                    If dt.Rows.Count = 0 Then
                        ClearArrivalRow(textid)
                        lblSaveMsg.ForeColor = System.Drawing.Color.DarkRed
                        lblSaveMsg.Text = "لا توجد نتيجة لهذا الرقم."
                    Else
                        txtID.Text = Convert.ToString(dt.Rows(0)("ID")).Trim()
                        CType(FindControl("arrname" & textid), WebTextBox).Text = Convert.ToString(dt.Rows(0)("Name")).Trim()
                        CType(FindControl("arrAddress_" & textid), WebTextBox).Text = Convert.ToString(dt.Rows(0)("HomeAddress")).Trim()
                        lblSaveMsg.Text = ""
                    End If
                End Using
            End Using
        Catch ex As Exception
            lblSaveMsg.ForeColor = System.Drawing.Color.DarkRed
            lblSaveMsg.Text = "فشل البحث عن الموظف: " & Server.HtmlEncode(ex.Message)
        End Try

        upMain.Update()
        upSave.Update()
    End Sub

    Private Sub pickuppicker(ByVal keyText As String, ByVal textid As Integer)

        Dim txtName As WebTextBox = CType(FindControl("txtUpName_" & textid), WebTextBox)

        If txtName.Text.Trim() = "" Then
            SetPickupRow(textid, "", "", "", "")
            upMain.Update()
            Exit Sub
        End If

        Dim moveD As Date
        If Not CurrentPickupLookupDate(moveD) Then
            lblSaveMsg.ForeColor = System.Drawing.Color.DarkRed
            lblSaveMsg.Text = "يرجى إدخال تاريخ صعود صحيح أولاً."
            PICKDATE.Focus()
            upMain.Update()
            upSave.Update()
            Exit Sub
        End If

        keyText = keyText.Trim()
        If keyText = "" Then Exit Sub

        Dim normalizedKey As String = NormalizeDigits(keyText)
        Dim isDigitsOnly As Boolean = (normalizedKey <> "" AndAlso normalizedKey.Length = keyText.Length)
        If Not isDigitsOnly AndAlso keyText.Length < 2 Then Exit Sub

        Try
            Using con As New SqlConnection(conStr)
                con.Open()

                If isDigitsOnly Then

                    Dim sql As String =
                        "SELECT TOP 1 CID, CArName, CAdd, PickupTime " &
                        "FROM FullRoster " &
                        "WHERE LTRIM(RTRIM(CONVERT(NVARCHAR(50), CID))) = @CID " &
                        "  AND CONVERT(date, DAtee) = @D " &
                        "ORDER BY CID"

                    Using cmd As New SqlCommand(sql, con)

                        cmd.Parameters.Add("@CID", SqlDbType.NVarChar, 50).Value = normalizedKey
                        cmd.Parameters.Add("@D", SqlDbType.Date).Value = moveD.Date

                        Using rdr As SqlDataReader = cmd.ExecuteReader()
                            If rdr.Read() Then
                                SetPickupRow(textid,
                                             Convert.ToString(rdr("CID")).Trim(),
                                             Convert.ToString(rdr("CArName")).Trim(),
                                             Convert.ToString(rdr("CAdd")).Trim(),
                                             Convert.ToString(rdr("PickupTime")).Trim())
                                lblSaveMsg.Text = ""
                            Else
                                ClearPickupRow(textid)
                                lblSaveMsg.ForeColor = System.Drawing.Color.DarkRed
                                lblSaveMsg.Text = "لا توجد نتيجة لهذا الرقم في هذا التاريخ."
                            End If
                        End Using
                    End Using

                Else

                    Dim dt As New System.Data.DataTable()

                    Dim sql As String =
                        "SELECT TOP 50 CID, CArName, CAdd, PickupTime " &
                        "FROM FullRoster " &
                        "WHERE CONVERT(date, DAtee) = @D " &
                        "  AND ISNULL(GPSNote, N'') <> N'Alone' " &
                        "  AND CArName LIKE N'%' + @Name + N'%' " &
                        "ORDER BY CArName"
                    Using cmd As New SqlCommand(sql, con)
                        cmd.Parameters.Add("@D", SqlDbType.Date).Value = moveD.Date
                        cmd.Parameters.Add("@Name", SqlDbType.NVarChar, 200).Value = keyText
                        Using da As New SqlDataAdapter(cmd)
                            da.Fill(dt)
                        End Using
                    End Using

                    If dt.Rows.Count = 0 Then
                        ClearPickupRow(textid)
                        lblSaveMsg.ForeColor = System.Drawing.Color.DarkRed
                        lblSaveMsg.Text = "لا توجد نتائج لهذا الاسم في هذا التاريخ."
                    ElseIf dt.Rows.Count = 1 Then
                        SetPickupRow(textid,
                                     Convert.ToString(dt.Rows(0)("CID")).Trim(),
                                     Convert.ToString(dt.Rows(0)("CArName")).Trim(),
                                     Convert.ToString(dt.Rows(0)("CAdd")).Trim(),
                                     Convert.ToString(dt.Rows(0)("PickupTime")).Trim())
                        lblSaveMsg.Text = ""
                    Else
                        lblSaveMsg.Text = ""
                        ShowPickupPopup(dt, textid)
                    End If

                End If
            End Using
        Catch ex As Exception
            lblSaveMsg.ForeColor = System.Drawing.Color.DarkRed
            lblSaveMsg.Text = "فشل البحث عن الموظف: " & Server.HtmlEncode(ex.Message)
        End Try

        upMain.Update()
        upSave.Update()
    End Sub

    Private Sub arrivalpicker(ByVal keyText As String, ByVal textid As Integer)

        If CType(FindControl("arrname" & textid), WebTextBox).Text.Trim() = "" Then
            SetArrivalRow(textid, "", "", "")
            upMain.Update()
            Exit Sub
        End If

        keyText = keyText.Trim()
        If keyText = "" Then Exit Sub

        Dim normalizedKey As String = NormalizeDigits(keyText)
        Dim isDigitsOnly As Boolean = (normalizedKey <> "" AndAlso normalizedKey.Length = keyText.Length)
        If Not isDigitsOnly AndAlso keyText.Length < 2 Then Exit Sub

        Try
            Using con As New SqlConnection(conStr)
                con.Open()

                If isDigitsOnly Then

                    Dim sql As String =
                        "SELECT TOP 1 ID, Name, HomeAddress " &
                        "FROM mobile " &
                        "WHERE LTRIM(RTRIM(CONVERT(NVARCHAR(50), ID))) = @ID"
                    Using cmd As New SqlCommand(sql, con)

                        cmd.Parameters.Add("@ID", SqlDbType.NVarChar, 50).Value = normalizedKey

                        Using rdr As SqlDataReader = cmd.ExecuteReader()
                            If rdr.Read() Then
                                SetArrivalRow(textid,
                                              Convert.ToString(rdr("ID")).Trim(),
                                              Convert.ToString(rdr("Name")).Trim(),
                                              Convert.ToString(rdr("HomeAddress")).Trim())
                                lblSaveMsg.Text = ""
                            Else
                                ClearArrivalRow(textid)
                                lblSaveMsg.ForeColor = System.Drawing.Color.DarkRed
                                lblSaveMsg.Text = "لا توجد نتيجة لهذا الرقم."
                            End If
                        End Using
                    End Using

                Else

                    Dim dt As New System.Data.DataTable()

                    Dim sql As String =
                        "SELECT TOP 100 ID, Name, HomeAddress " &
                        "FROM mobile " &
                        "WHERE Name LIKE N'%' + @Name + N'%' " &
                        "ORDER BY Name"

                    Using cmd As New SqlCommand(sql, con)

                        cmd.Parameters.Add("@Name", SqlDbType.NVarChar, 200).Value = keyText

                        Using da As New SqlDataAdapter(cmd)
                            da.Fill(dt)
                        End Using
                    End Using

                    If dt.Rows.Count = 0 Then
                        ClearArrivalRow(textid)
                        lblSaveMsg.ForeColor = System.Drawing.Color.DarkRed
                        lblSaveMsg.Text = "لا توجد نتائج لهذا الاسم."
                    ElseIf dt.Rows.Count = 1 Then
                        SetArrivalRow(textid,
                                      Convert.ToString(dt.Rows(0)("ID")).Trim(),
                                      Convert.ToString(dt.Rows(0)("Name")).Trim(),
                                      Convert.ToString(dt.Rows(0)("HomeAddress")).Trim())
                        lblSaveMsg.Text = ""
                    Else
                        lblSaveMsg.Text = ""
                        ShowArrivalPopup(dt, textid)
                    End If

                End If
            End Using
        Catch ex As Exception
            lblSaveMsg.ForeColor = System.Drawing.Color.DarkRed
            lblSaveMsg.Text = "فشل البحث عن الموظف: " & Server.HtmlEncode(ex.Message)
        End Try

        upMain.Update()
        upSave.Update()
    End Sub

    ' Same-day, same-direction duplicate check. Always performed inside the
    ' creation transaction, after obtaining the same application lock as Amend.
    Private Function CreateRepeatSignature() As String
        Dim parts As New List(Of String) From {
            GetCurrentCreatorID().ToString(CultureInfo.InvariantCulture), TextBox10.Text.Trim(),
            TextBox21.Text.Trim(), txtStartTime.Text.Trim(), txtDriverName.Text.Trim()
        }
        For i As Integer = 1 To 10
            For Each prefix As String In New String() {"txtUpID_", "txtUpName_", "txtUpAddress_", "txtUpTime_", "arrid", "arrname", "arrAddress_", "ArrTime_"}
                Dim field As WebTextBox = TryCast(FindControl(prefix & i.ToString()), WebTextBox)
                parts.Add(If(field Is Nothing, "", field.Text.Trim()))
            Next
        Next
        Dim input As String = String.Join(ChrW(30), parts.ToArray())
        Using sha As System.Security.Cryptography.SHA256 = System.Security.Cryptography.SHA256.Create()
            Return Convert.ToBase64String(sha.ComputeHash(Encoding.UTF8.GetBytes(input)))
        End Using
    End Function

    Private Function FindCreateRepeatCrew(ByVal con As SqlConnection, ByVal tr As SqlTransaction, ByVal workDate As Date) As String
        Dim entered As New Dictionary(Of String, HashSet(Of String))(StringComparer.OrdinalIgnoreCase)
        For i As Integer = 1 To 10
            Dim p As WebTextBox = TryCast(FindControl("txtUpID_" & i), WebTextBox)
            Dim a As WebTextBox = TryCast(FindControl("arrid" & i), WebTextBox)
            If p IsNot Nothing AndAlso p.Text.Trim() <> "" Then
                If Not entered.ContainsKey("PICKUP") Then entered.Add("PICKUP", New HashSet(Of String)(StringComparer.OrdinalIgnoreCase))
                entered("PICKUP").Add(p.Text.Trim())
            End If
            If a IsNot Nothing AndAlso a.Text.Trim() <> "" Then
                If Not entered.ContainsKey("ARRIVAL") Then entered.Add("ARRIVAL", New HashSet(Of String)(StringComparer.OrdinalIgnoreCase))
                entered("ARRIVAL").Add(a.Text.Trim())
            End If
        Next
        If entered.Count = 0 Then Return ""
        Dim sql As String =
            "SELECT h.orderID, LTRIM(RTRIM(CONVERT(NVARCHAR(50),c.ID))) AS CrewID, 'PICKUP' AS Direction " &
            "FROM dbo.ORDERinfo h JOIN dbo.ORDERPICKUP c ON c.orderID=h.orderID " &
            "WHERE h.[DATE]>=@Day AND h.[DATE]<DATEADD(day,1,@Day) " &
            "UNION ALL SELECT h.orderID,LTRIM(RTRIM(CONVERT(NVARCHAR(50),c.ID))),'ARRIVAL' " &
            "FROM dbo.ORDERinfo h JOIN dbo.ORDERARRIVAL c ON c.orderID=h.orderID " &
            "WHERE h.[DATE]>=@Day AND h.[DATE]<DATEADD(day,1,@Day)"
        Dim matches As New SortedDictionary(Of Integer, HashSet(Of String))()
        Using cmd As New SqlCommand(sql, con, tr)
            cmd.Parameters.Add("@Day", SqlDbType.Date).Value = workDate.Date
            Using reader As SqlDataReader = cmd.ExecuteReader()
                While reader.Read()
                    Dim direction As String = Convert.ToString(reader("Direction"))
                    Dim crewID As String = Convert.ToString(reader("CrewID")).Trim()
                    If entered.ContainsKey(direction) AndAlso entered(direction).Contains(crewID) Then
                        Dim otherID As Integer = Convert.ToInt32(reader("orderID"))
                        If Not matches.ContainsKey(otherID) Then matches.Add(otherID, New HashSet(Of String)(StringComparer.OrdinalIgnoreCase))
                        matches(otherID).Add(crewID & " (" & direction & ")")
                    End If
                End While
            End Using
        End Using
        If matches.Count = 0 Then Return ""
        Dim html As New StringBuilder()
        html.Append("<p>تم العثور على نفس الموظف في أمر حركة آخر بنفس التاريخ والاتجاه. تأكد أن هذه رحلة ثانية فعلية قبل الحفظ.</p><ul>")
        For Each pair As KeyValuePair(Of Integer, HashSet(Of String)) In matches
            Dim id As String = pair.Key.ToString(CultureInfo.InvariantCulture)
            Dim ids As New List(Of String)(pair.Value)
            ids.Sort(StringComparer.OrdinalIgnoreCase)
            html.Append("<li>الموظف: <b>").Append(System.Web.HttpUtility.HtmlEncode(String.Join("، ", ids.ToArray())))
            html.Append("</b> — أمر حركة رقم <b>").Append(id).Append("</b> — <a target='_blank' rel='noopener' href='AmendMovementOrder.aspx?src=UnclosedOrders&amp;orderID=")
            html.Append(id).Append("'>فتح وتعديل أمر الحركة</a></li>")
        Next
        html.Append("</ul>")
        Return html.ToString()
    End Function

    Protected Sub btnCreateRepeatConfirm_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCreateRepeatConfirm.Click
        Dim ticks As Long
        Dim valid As Boolean = Long.TryParse(Convert.ToString(ViewState("CreateRepeatTicks")), ticks) AndAlso
            String.Equals(Convert.ToString(ViewState("CreateRepeatSignature")), CreateRepeatSignature(), StringComparison.Ordinal)
        If valid Then valid = DateTime.UtcNow.Subtract(New DateTime(ticks, DateTimeKind.Utc)).TotalMinutes <= 10
        If Not valid Then
            ViewState("CreateRepeatAccepted") = Nothing
            pnlCreateRepeatConfirm.Visible = False
            lblSaveMsg.Text = "انتهى تأكيد الرحلة الثانية. يرجى الحفظ من جديد."
            upSave.Update()
            Return
        End If
        ViewState("CreateRepeatAccepted") = True
        ViewState("RouteDecision") = "NO"
        pnlCreateRepeatConfirm.Visible = False
        Button2_Click(Button2, EventArgs.Empty)
    End Sub

    Protected Sub btnCreateRepeatCancel_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCreateRepeatCancel.Click
        ViewState("CreateRepeatAccepted") = Nothing
        ViewState("CreateRepeatSignature") = Nothing
        ViewState("CreateRepeatTicks") = Nothing
        pnlCreateRepeatConfirm.Visible = False
        lblSaveMsg.Text = "تم إلغاء الحفظ. يمكنك تعديل بيانات الطاقم."
        upSave.Update()
    End Sub

    Protected Sub Button2_Click(ByVal sender As Object, ByVal e As EventArgs) Handles Button2.Click
        Dim creator As Integer = GetCurrentCreatorID()
        If creator <= 0 OrElse String.IsNullOrWhiteSpace(Convert.ToString(Session("UserName"))) Then
            lblSaveMsg.ForeColor = System.Drawing.Color.Red
            lblSaveMsg.Text = "تعذر تحديد رقم المستخدم، يرجى تسجيل الدخول مجدداً."
            upSave.Update()
            Return
        End If
        If TextBox21.Text.Trim() = "" OrElse TextBox10.Text.Trim() = "" OrElse txtStartTime.Text.Trim() = "" Then
            lblSaveMsg.ForeColor = System.Drawing.Color.Red
            lblSaveMsg.Text = "يرجى تعبئت الحقول الاجباريه ❌"
            upSave.Update()
            Exit Sub
        End If

        For i As Integer = 1 To 10
            Dim p As WebTextBox = TryCast(FindControl("txtUpID_" & i), WebTextBox)
            Dim pn As WebTextBox = TryCast(FindControl("txtUpName_" & i), WebTextBox)
            Dim pa As WebTextBox = TryCast(FindControl("txtUpAddress_" & i), WebTextBox)
            Dim pt As WebTextBox = TryCast(FindControl("txtUpTime_" & i), WebTextBox)
            Dim ar As WebTextBox = TryCast(FindControl("arrid" & i), WebTextBox)
            Dim an As WebTextBox = TryCast(FindControl("arrname" & i), WebTextBox)
            Dim aa As WebTextBox = TryCast(FindControl("arrAddress_" & i), WebTextBox)
            Dim at As WebTextBox = TryCast(FindControl("ArrTime_" & i), WebTextBox)
            If (p IsNot Nothing AndAlso p.Text.Trim() = "" AndAlso
                ((pn IsNot Nothing AndAlso pn.Text.Trim() <> "") OrElse (pa IsNot Nothing AndAlso pa.Text.Trim() <> "") OrElse (pt IsNot Nothing AndAlso pt.Text.Trim() <> ""))) OrElse
               (ar IsNot Nothing AndAlso ar.Text.Trim() = "" AndAlso
                ((an IsNot Nothing AndAlso an.Text.Trim() <> "") OrElse (aa IsNot Nothing AndAlso aa.Text.Trim() <> "") OrElse (at IsNot Nothing AndAlso at.Text.Trim() <> ""))) Then
                lblSaveMsg.Text = "يوجد سطر به بيانات بدون رقم موظف (السطر " & i.ToString() & "). يرجى تصحيحه قبل الحفظ."
                upSave.Update()
                Return
            End If
        Next

        Dim routeDecision As String = Convert.ToString(ViewState("RouteDecision")).Trim().ToUpperInvariant()
        ViewState("RouteDecision") = Nothing

        Try
            If routeDecision = "" Then
                Dim pickupChanged As Boolean = AnalyzeAndReorderRoute(True, False, False)
                Dim arrivalChanged As Boolean = AnalyzeAndReorderRoute(False, False, False)

                If pickupChanged OrElse arrivalChanged Then
                    AskOfficerForRouteDecision(pickupChanged, arrivalChanged)
                    Return
                End If

            ElseIf routeDecision = "YES" Then
                AnalyzeAndReorderRoute(True, True, False)
                AnalyzeAndReorderRoute(False, True, False)
            End If

        Catch routeEx As Exception
            ' Route analysis is optional and must never stop creation of an order.
            ' If location/Area data cannot be analyzed, save the officer's current order as entered.
            ViewState("RouteDecision") = Nothing
        End Try

        ' YES = rearranged before this point.
        ' NO or route-analysis failure = keep current officer-entered order.
        ' All paths continue to the original database save code.

        Dim savedOrderID As Integer = 0
        Dim savedBusPlate As String = TextBox21.Text.Trim()

        Try
            Using con As New SqlConnection(conStr)
                con.Open()

                Dim tr As SqlTransaction = con.BeginTransaction()

                Try
                    Using lockCmd As New SqlCommand("DECLARE @r INT; EXEC @r=sys.sp_getapplock @Resource='TMS.CrewMovementOrderSave',@LockMode='Exclusive',@LockOwner='Transaction',@LockTimeout=15000; SELECT @r;", con, tr)
                        If Convert.ToInt32(lockCmd.ExecuteScalar()) < 0 Then Throw New ApplicationException("تعذر التحقق من تكرار الطاقم. حاول مجدداً.")
                    End Using
                    Dim checkDate As Date
                    If Not Date.TryParse(TextBox10.Text.Trim(), checkDate) Then Throw New ApplicationException("تاريخ أمر الحركة غير صحيح.")
                    Dim conflictHtml As String = FindCreateRepeatCrew(con, tr, checkDate)
                    If conflictHtml <> "" Then
                        Dim signature As String = CreateRepeatSignature()
                        Dim accepted As Boolean = Object.Equals(ViewState("CreateRepeatAccepted"), True) AndAlso
                            String.Equals(Convert.ToString(ViewState("CreateRepeatSignature")), signature, StringComparison.Ordinal)
                        Dim ticks As Long
                        If accepted Then
                            accepted = Long.TryParse(Convert.ToString(ViewState("CreateRepeatTicks")), ticks)
                            If accepted Then accepted = DateTime.UtcNow.Subtract(New DateTime(ticks, DateTimeKind.Utc)).TotalMinutes <= 10
                        End If
                        If Not accepted Then
                            tr.Rollback()
                            ViewState("CreateRepeatAccepted") = Nothing
                            ViewState("CreateRepeatSignature") = signature
                            ViewState("CreateRepeatTicks") = DateTime.UtcNow.Ticks
                            litCreateRepeatConflicts.Text = conflictHtml
                            pnlCreateRepeatConfirm.Visible = True
                            upSave.Update()
                            Return
                        End If
                    End If
                    ViewState("CreateRepeatAccepted") = Nothing
                    ViewState("CreateRepeatSignature") = Nothing
                    ViewState("CreateRepeatTicks") = Nothing
                    pnlCreateRepeatConfirm.Visible = False

                    Dim nextOrderID As Integer

                    Using cmd As New SqlCommand("SELECT ISNULL(MAX(orderID), 0) + 1 FROM dbo.ORDERinfo", con, tr)

                        nextOrderID = Convert.ToInt32(cmd.ExecuteScalar())
                    End Using

                    Dim sqlInfo As String = "INSERT INTO dbo.ORDERinfo (orderID, CreatorID, [DATE], DriverName, Bus, StartTime, EndTime, startkm, endkm,Notes)  VALUES(@orderID, @CreatorID, @DATE, @DriverName, @Bus, @StartTime, @EndTime, @StartMileage, @EndMileage,@Notes) "

                    Using cmd As New SqlCommand(sqlInfo, con, tr)



                        Dim d As Date
                        Dim sm As Integer
                        Dim em As Integer

                        cmd.Parameters.Add("@orderID", SqlDbType.Int).Value = nextOrderID
                        cmd.Parameters.Add("@CreatorID", SqlDbType.Int).Value = creator

                        If Date.TryParse(TextBox10.Text.Trim(), d) Then
                            cmd.Parameters.Add("@DATE", SqlDbType.Date).Value = d.Date
                        Else
                            cmd.Parameters.Add("@DATE", SqlDbType.Date).Value = DBNull.Value
                        End If

                        cmd.Parameters.Add("@DriverName", SqlDbType.NVarChar, 200).Value = txtDriverName.Text.Trim()
                        cmd.Parameters.Add("@Bus", SqlDbType.NVarChar, 50).Value = savedBusPlate
                        cmd.Parameters.Add("@StartTime", SqlDbType.NVarChar, 10).Value = txtStartTime.Text.Trim()
                        cmd.Parameters.Add("@EndTime", SqlDbType.NVarChar, 10).Value = txtEndTime.Text.Trim()
                        cmd.Parameters.AddWithValue("@Notes", txtNotes.Text.Trim())
                        If Integer.TryParse(txtStartMileage.Text.Trim(), sm) Then
                            cmd.Parameters.Add("@StartMileage", SqlDbType.Int).Value = sm
                        Else
                            cmd.Parameters.Add("@StartMileage", SqlDbType.Int).Value = DBNull.Value
                        End If

                        If Integer.TryParse(txtEndMileage.Text.Trim(), em) Then
                            cmd.Parameters.Add("@EndMileage", SqlDbType.Int).Value = em
                        Else
                            cmd.Parameters.Add("@EndMileage", SqlDbType.Int).Value = DBNull.Value
                        End If

                        cmd.ExecuteNonQuery()
                    End Using

                    Dim insertedPickups As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
                    Dim insertedArrivals As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)

                    For ii As Integer = 1 To 10

                        Dim upID As String = CType(FindControl("txtUpID_" & ii), WebTextBox).Text.Trim()

                        If upID <> "" AndAlso insertedPickups.Add(upID) Then
                            Dim sqlPickup As String = "                                INSERT INTO dbo.ORDERPICKUP(orderID, ID, NAME, [ADD], PICKUPTIME, SortOrder) VALUES(@orderID, @ID, @NAME, @ADD, @PICKUPTIME, @SortOrder)"


                            Using cmd As New SqlCommand(sqlPickup, con, tr)

                                cmd.Parameters.Add("@orderID", SqlDbType.Int).Value = nextOrderID
                                cmd.Parameters.Add("@ID", SqlDbType.NVarChar, 50).Value = upID
                                cmd.Parameters.Add("@NAME", SqlDbType.NVarChar, 100).Value = CType(FindControl("txtUpName_" & ii), WebTextBox).Text.Trim()
                                cmd.Parameters.Add("@ADD", SqlDbType.NVarChar, 200).Value = CType(FindControl("txtUpAddress_" & ii), WebTextBox).Text.Trim()
                                cmd.Parameters.Add("@PICKUPTIME", SqlDbType.NVarChar, 20).Value = CType(FindControl("txtUpTime_" & ii), WebTextBox).Text.Trim()
                                cmd.Parameters.Add("@SortOrder", SqlDbType.Int).Value = ii
                                cmd.ExecuteNonQuery()
                            End Using
                        End If

                        Dim arrID As String = CType(FindControl("arrid" & ii), WebTextBox).Text.Trim()

                        If arrID <> "" AndAlso insertedArrivals.Add(arrID) Then
                            Dim sqlArrival As String = " INSERT INTO dbo.ORDERARRIVAL (orderID, ID, NAME, [ADD], [TIME], SortOrder)   VALUES  (@orderID, @ID, @NAME, @ADD, @TIME, @SortOrder) "

                            Using cmd As New SqlCommand(sqlArrival, con, tr)

                                cmd.Parameters.Add("@orderID", SqlDbType.Int).Value = nextOrderID
                                cmd.Parameters.Add("@ID", SqlDbType.NVarChar, 50).Value = arrID
                                cmd.Parameters.Add("@NAME", SqlDbType.NVarChar, 100).Value = CType(FindControl("arrname" & ii), WebTextBox).Text.Trim()
                                cmd.Parameters.Add("@ADD", SqlDbType.NVarChar, 200).Value = CType(FindControl("arrAddress_" & ii), WebTextBox).Text.Trim()
                                cmd.Parameters.Add("@TIME", SqlDbType.NVarChar, 20).Value = CType(FindControl("ArrTime_" & ii), WebTextBox).Text.Trim()
                                cmd.Parameters.Add("@SortOrder", SqlDbType.Int).Value = ii
                                cmd.ExecuteNonQuery()
                            End Using
                        End If

                    Next

                    tr.Commit()
                    savedOrderID = nextOrderID

                Catch
                    If tr.Connection IsNot Nothing Then tr.Rollback()
                    Throw
                End Try
            End Using
        Catch ex As Exception
            lblSaveMsg.ForeColor = System.Drawing.Color.Red
            lblSaveMsg.Text = "تعذر حفظ أمر الحركة: " & Server.HtmlEncode(ex.Message)
            upSave.Update()
            Return
        End Try

        ' Optional mobile notification and push delivery run after commit so
        ' missing/unavailable mobile support tables can never block order creation.
        Dim pushWarning As String = ""
        Try
            Using notifyCon As New SqlConnection(conStr)
                notifyCon.Open()
                Dim mobileAccountUserID As Integer? = GetMobileAccountForBus(notifyCon, Nothing, savedBusPlate)
                If mobileAccountUserID.HasValue Then
                    SaveMobileOrderNotification(notifyCon, Nothing, mobileAccountUserID.Value, savedOrderID, savedBusPlate)
                    pushWarning = SendMobileOrderPush(mobileAccountUserID.Value, savedOrderID, savedBusPlate)
                End If
            End Using
        Catch notifyEx As Exception
            System.Diagnostics.Trace.TraceWarning("Mobile notification skipped for order {0}: {1}", savedOrderID, notifyEx.Message)
            pushWarning = "تم حفظ أمر الحركة، لكن تعذر إنشاء الإشعار داخل التطبيق."
        End Try

        lblOrderNumber.Text = savedOrderID.ToString()
        lblSaveMsg.ForeColor = If(pushWarning = "", System.Drawing.Color.Green, System.Drawing.Color.DarkOrange)
        lblSaveMsg.Text = "تم حفظ أمر الحركة رقم " & savedOrderID & " بنجاح ✅" &
            If(pushWarning = "", "", "<br />" & Server.HtmlEncode(pushWarning))
        LogHelper.WriteLog(creator, Session("UserName"), "Create Order", "MovementOrder", savedOrderID, "Created movement order")
        Button3.Visible = False
        lblOrderNumber.Visible = True
        spOrderNumber.Visible = True
        Button1.Visible = True
        If Not String.IsNullOrWhiteSpace(txtEndMileage.Text) AndAlso Not String.IsNullOrWhiteSpace(txtEndTime.Text) Then
            pnlMileageReturn.Visible = False
        End If
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "PrintNewMovementOrder_" & savedOrderID.ToString(), "window.setTimeout(function(){window.print();},350);", True)

        upMain.Update()
        upSave.Update()
    End Sub

    Private Function GetMobileAccountForBus(ByVal con As SqlConnection,
                                            ByVal tran As SqlTransaction,
                                            ByVal busPlate As String) As Integer?
        Using cmd As New SqlCommand(
            "IF OBJECT_ID(N'dbo.MobileBusDriverAccounts', N'U') IS NULL " &
            "SELECT CAST(NULL AS INT); " &
            "ELSE " &
            "SELECT TOP 1 assignment.UserID " &
            "FROM dbo.Bus AS b " &
            "INNER JOIN dbo.MobileBusDriverAccounts AS assignment " &
            "ON assignment.BusID=b.tdid " &
            "WHERE LTRIM(RTRIM(ISNULL(b.Bus,N'')))=LTRIM(RTRIM(@BusPlate));", con, tran)
            cmd.Parameters.Add("@BusPlate", SqlDbType.NVarChar, 50).Value = busPlate
            Dim value As Object = cmd.ExecuteScalar()
            If value Is Nothing OrElse value Is DBNull.Value Then Return Nothing
            Return Convert.ToInt32(value, CultureInfo.InvariantCulture)
        End Using
    End Function

    Private Sub SaveMobileOrderNotification(ByVal con As SqlConnection,
                                            ByVal tran As SqlTransaction,
                                            ByVal userId As Integer,
                                            ByVal orderId As Integer,
                                            ByVal busPlate As String)
        Using cmd As New SqlCommand(
            "IF OBJECT_ID(N'dbo.notifications', N'U') IS NOT NULL " &
            "INSERT INTO dbo.notifications ([user],[text],[order],[datetime]) " &
            "VALUES (@UserID,@Text,@OrderID,GETDATE());", con, tran)
            cmd.Parameters.Add("@UserID", SqlDbType.Int).Value = userId
            cmd.Parameters.Add("@Text", SqlDbType.NVarChar, -1).Value =
                "تم إضافة أمر حركة رقم " & orderId.ToString(CultureInfo.InvariantCulture) &
                " للحافلة " & busPlate
            cmd.Parameters.Add("@OrderID", SqlDbType.Int).Value = orderId
            cmd.ExecuteNonQuery()
        End Using
    End Sub

    Private Function SendMobileOrderPush(ByVal userId As Integer,
                                         ByVal orderId As Integer,
                                         ByVal busPlate As String) As String
        Try
            Dim appId As String = Convert.ToString(Environment.GetEnvironmentVariable("ONESIGNAL_APP_ID")).Trim()
            Dim apiKey As String = Convert.ToString(Environment.GetEnvironmentVariable("ONESIGNAL_REST_API_KEY")).Trim()
            If appId = "" OrElse apiKey = "" Then
                System.Diagnostics.Trace.TraceWarning("OneSignal push configuration is missing for order {0}.", orderId)
                Return "خدمة الإشعارات الفورية غير مفعلة؛ تم حفظ الإشعار داخل التطبيق."
            End If

            Dim subscriptions As New List(Of String)()
            Using con As New SqlConnection(conStr)
                Using cmd As New SqlCommand(
                    "SELECT DISTINCT LTRIM(RTRIM(onesignalId)) FROM dbo.devices " &
                    "WHERE [user]=@UserID AND NULLIF(LTRIM(RTRIM(ISNULL(onesignalId,N''))),N'') IS NOT NULL", con)
                    cmd.Parameters.Add("@UserID", SqlDbType.Int).Value = userId
                    con.Open()
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            subscriptions.Add(Convert.ToString(reader.GetValue(0)).Trim())
                        End While
                    End Using
                End Using
            End Using

            If subscriptions.Count = 0 Then
                System.Diagnostics.Trace.TraceWarning("No OneSignal subscriptions are registered for mobile user {0}.", userId)
                Return "لا يوجد جهاز مسجل للإشعارات لهذا الحساب؛ تم حفظ الإشعار داخل التطبيق."
            End If

            Dim payload As New Dictionary(Of String, Object) From {
                {"app_id", appId},
                {"target_channel", "push"},
                {"include_subscription_ids", subscriptions},
                {"headings", New Dictionary(Of String, String) From {
                    {"en", "New movement order"},
                    {"ar", "أمر حركة جديد"}
                }},
                {"contents", New Dictionary(Of String, String) From {
                    {"en", "Bus " & busPlate & " has a new movement order #" & orderId.ToString(CultureInfo.InvariantCulture)},
                    {"ar", "تم إضافة أمر حركة للحافلة " & busPlate & " رقم " & orderId.ToString(CultureInfo.InvariantCulture)}
                }},
                {"data", New Dictionary(Of String, Object) From {
                    {"type", "dispatch"},
                    {"oid", orderId}
                }}
            }

            Dim request As HttpWebRequest =
                CType(WebRequest.Create("https://api.onesignal.com/notifications"), HttpWebRequest)
            request.Method = "POST"
            request.ContentType = "application/json"
            request.Headers(HttpRequestHeader.Authorization) = "Key " & apiKey
            request.Timeout = 10000
            request.ReadWriteTimeout = 10000
            Dim requestBody As Byte() =
                Encoding.UTF8.GetBytes(New JavaScriptSerializer().Serialize(payload))
            request.ContentLength = requestBody.Length
            Using requestStream As Stream = request.GetRequestStream()
                requestStream.Write(requestBody, 0, requestBody.Length)
            End Using

            Using response As HttpWebResponse = CType(request.GetResponse(), HttpWebResponse)
                If CInt(response.StatusCode) < 200 OrElse CInt(response.StatusCode) >= 300 Then
                    System.Diagnostics.Trace.TraceError(
                        "OneSignal returned HTTP {0} for new-order push {1}.",
                        CInt(response.StatusCode),
                        orderId)
                    Return "تعذر إرسال الإشعار الفوري؛ تم حفظ الإشعار داخل التطبيق."
                End If
            End Using
            Return ""
        Catch ex As WebException
            Dim statusCode As Integer? = Nothing
            Dim response As HttpWebResponse = TryCast(ex.Response, HttpWebResponse)
            If response IsNot Nothing Then statusCode = CInt(response.StatusCode)
            If statusCode.HasValue Then
                System.Diagnostics.Trace.TraceError(
                    "OneSignal returned HTTP {0} for new-order push {1}: {2}",
                    statusCode.Value,
                    orderId,
                    ex.Message)
                Return "تعذر إرسال الإشعار الفوري؛ تم حفظ الإشعار داخل التطبيق."
            End If
            System.Diagnostics.Trace.TraceError("OneSignal request failed for order {0}: {1}", orderId, ex.Message)
            If ex.Status = WebExceptionStatus.Timeout Then
                Return "انتهت مهلة إرسال الإشعار الفوري؛ تم حفظ الإشعار داخل التطبيق."
            End If
            Return "تعذر إرسال الإشعار الفوري؛ تم حفظ الإشعار داخل التطبيق."
        Catch ex As SqlException
            System.Diagnostics.Trace.TraceError("Could not load OneSignal subscriptions for order {0}: {1}", orderId, ex.Message)
            Return "تعذر إرسال الإشعار الفوري؛ تم حفظ الإشعار داخل التطبيق."
        Catch ex As InvalidOperationException
            System.Diagnostics.Trace.TraceError("Could not prepare OneSignal push for order {0}: {1}", orderId, ex.Message)
            Return "تعذر إرسال الإشعار الفوري؛ تم حفظ الإشعار داخل التطبيق."
        Catch ex As ArgumentException
            System.Diagnostics.Trace.TraceError("OneSignal push configuration is invalid for order {0}: {1}", orderId, ex.Message)
            Return "تعذر إرسال الإشعار الفوري؛ تم حفظ الإشعار داخل التطبيق."
        Catch ex As FormatException
            System.Diagnostics.Trace.TraceError("OneSignal push configuration is invalid for order {0}: {1}", orderId, ex.Message)
            Return "تعذر إرسال الإشعار الفوري؛ تم حفظ الإشعار داخل التطبيق."
        End Try
    End Function

    Private Sub SetArrivalRow(ByVal i As Integer, ByVal empId As String, ByVal nm As String, ByVal add As String)
        SetTxt1("arrid" & i, empId)
        SetTxt1("arrname" & i, nm)
        SetTxt1("arrAddress_" & i, add)
    End Sub

    Private Sub ClearArrivalRow(ByVal i As Integer)
        SetArrivalRow(i, "", "", "")
    End Sub

    Private Sub SetPickupRow(ByVal i As Integer, ByVal cid As String, ByVal nm As String, ByVal add As String, ByVal tm As String)
        SetTxt1("txtUpID_" & i, cid)
        SetTxt1("txtUpName_" & i, nm)
        SetTxt1("txtUpAddress_" & i, add)
        SetTxt1("txtUpTime_" & i, tm)
    End Sub

    Private Sub ClearPickupRow(ByVal i As Integer)
        SetPickupRow(i, "", "", "", "")
    End Sub

    Private Sub SetTxt1(ByVal ctrlId As String, ByVal value As String)
        Dim c = TryCast(printArea.FindControl(ctrlId), WebTextBox)
        If c IsNot Nothing Then c.Text = value
    End Sub

    Private Sub ShowPickupPopup(ByVal dt As System.Data.DataTable, ByVal rowIndex As Integer)
        hfPickRow.Value = rowIndex.ToString()
        gvPickPopup.DataSource = dt
        gvPickPopup.DataBind()
        pnlPickPopup.Visible = True
        upMain.Update()
    End Sub

    Private Sub ShowArrivalPopup(ByVal dt As System.Data.DataTable, ByVal rowIndex As Integer)
        hfArrRow.Value = rowIndex.ToString()
        gvArrPopup.DataSource = dt
        gvArrPopup.DataBind()
        pnlArrPopup.Visible = True
        upMain.Update()
    End Sub

    Protected Sub gvPickPopup_RowCommand(ByVal sender As Object, ByVal e As GridViewCommandEventArgs)
        If e.CommandName <> "Choose" Then Return

        Dim rowIndex As Integer = Convert.ToInt32(e.CommandArgument)
        Dim cid As String = gvPickPopup.DataKeys(rowIndex).Value.ToString()
        Dim row = gvPickPopup.Rows(rowIndex)

        Dim name As String = Server.HtmlDecode(row.Cells(2).Text)
        Dim add As String = Server.HtmlDecode(row.Cells(3).Text)
        Dim tm As String = Server.HtmlDecode(row.Cells(4).Text)

        Dim targetRow As Integer = Convert.ToInt32(hfPickRow.Value)
        SetPickupRow(targetRow, cid, name, add, tm)

        pnlPickPopup.Visible = False
        FocusNextName()
        upMain.Update()

    End Sub
    Private Sub FocusNextName()

        If hfNextFocus.Value = "" Then Exit Sub

        Dim currentID As String = hfNextFocus.Value
        Dim nextID As String = ""

        If currentID.StartsWith("txtUpName_") Then

            Dim n As Integer =
                Convert.ToInt32(currentID.Replace("txtUpName_", ""))

            If n < 10 Then
                nextID = "txtUpName_" & (n + 1)
            End If

        ElseIf currentID.StartsWith("arrname") Then

            Dim n As Integer =
                Convert.ToInt32(currentID.Replace("arrname", ""))

            If n < 10 Then
                nextID = "arrname" & (n + 1)
            End If

        End If

        If nextID <> "" Then
            Dim ctrl As Control = FindControlRecursive(Me.Page, nextID)
            If ctrl IsNot Nothing Then
                ScriptManager.RegisterStartupScript(
                    Me,
                    Me.GetType(),
                    "FocusNextName",
                    "setTimeout(function(){ var x=document.getElementById('" & EscapeJavaScriptString(ctrl.ClientID) & "'); if(x){x.focus(); x.select();} },200);",
                    True
                )
            End If
        End If

    End Sub

    Protected Sub gvArrPopup_RowCommand(ByVal sender As Object, ByVal e As GridViewCommandEventArgs)
        If e.CommandName <> "Choose" Then Return

        Dim rowIndex As Integer = Convert.ToInt32(e.CommandArgument)
        Dim empId As String = gvArrPopup.DataKeys(rowIndex).Value.ToString()
        Dim row = gvArrPopup.Rows(rowIndex)

        Dim nm As String = Server.HtmlDecode(row.Cells(2).Text)
        Dim add As String = Server.HtmlDecode(row.Cells(3).Text)

        Dim targetRow As Integer = Convert.ToInt32(hfArrRow.Value)
        SetArrivalRow(targetRow, empId, nm, add)

        pnlArrPopup.Visible = False
        upMain.Update()
    End Sub

    Protected Sub btnClosePopup_Click(ByVal sender As Object, ByVal e As EventArgs)
        pnlPickPopup.Visible = False
        upMain.Update()
    End Sub

    Protected Sub btnCloseArrPopup_Click(ByVal sender As Object, ByVal e As EventArgs)
        pnlArrPopup.Visible = False
        upMain.Update()
    End Sub

    Protected Sub Button1_Click(ByVal sender As Object, ByVal e As EventArgs) Handles Button1.Click
        Response.Redirect("order.aspx", True)
    End Sub

    Protected Sub txtUpID_1_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtUpID_1.TextChanged
        pickup(txtUpID_1.Text, 1)
    End Sub

    Protected Sub txtUpID_2_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtUpID_2.TextChanged
        pickup(txtUpID_2.Text, 2)
    End Sub

    Protected Sub txtUpID_3_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtUpID_3.TextChanged
        pickup(txtUpID_3.Text, 3)
    End Sub

    Protected Sub txtUpID_4_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtUpID_4.TextChanged
        pickup(txtUpID_4.Text, 4)
    End Sub

    Protected Sub txtUpID_5_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtUpID_5.TextChanged
        pickup(txtUpID_5.Text, 5)
    End Sub

    Protected Sub txtUpID_6_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtUpID_6.TextChanged
        pickup(txtUpID_6.Text, 6)
    End Sub

    Protected Sub txtUpID_7_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtUpID_7.TextChanged
        pickup(txtUpID_7.Text, 7)
    End Sub

    Protected Sub txtUpID_8_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtUpID_8.TextChanged
        pickup(txtUpID_8.Text, 8)
    End Sub

    Protected Sub txtUpID_9_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtUpID_9.TextChanged
        pickup(txtUpID_9.Text, 9)
    End Sub

    Protected Sub txtUpID_10_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtUpID_10.TextChanged
        pickup(txtUpID_10.Text, 10)
    End Sub

    Protected Sub txtUpName_1_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtUpName_1.TextChanged
        pickuppicker(txtUpName_1.Text, 1)
    End Sub

    Protected Sub txtUpName_2_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtUpName_2.TextChanged
        pickuppicker(txtUpName_2.Text, 2)
    End Sub

    Protected Sub txtUpName_3_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtUpName_3.TextChanged
        pickuppicker(txtUpName_3.Text, 3)
    End Sub

    Protected Sub txtUpName_4_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtUpName_4.TextChanged
        pickuppicker(txtUpName_4.Text, 4)
    End Sub

    Protected Sub txtUpName_5_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtUpName_5.TextChanged
        pickuppicker(txtUpName_5.Text, 5)
    End Sub

    Protected Sub txtUpName_6_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtUpName_6.TextChanged
        pickuppicker(txtUpName_6.Text, 6)
    End Sub

    Protected Sub txtUpName_7_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtUpName_7.TextChanged
        pickuppicker(txtUpName_7.Text, 7)
    End Sub

    Protected Sub txtUpName_8_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtUpName_8.TextChanged
        pickuppicker(txtUpName_8.Text, 8)
    End Sub

    Protected Sub txtUpName_9_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtUpName_9.TextChanged
        pickuppicker(txtUpName_9.Text, 9)
    End Sub

    Protected Sub txtUpName_10_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtUpName_10.TextChanged
        pickuppicker(txtUpName_10.Text, 10)
    End Sub

    Protected Sub arrid1_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles arrid1.TextChanged
        arrival(arrid1.Text, 1)
    End Sub

    Protected Sub arrid2_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles arrid2.TextChanged
        arrival(arrid2.Text, 2)
    End Sub

    Protected Sub arrid3_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles arrid3.TextChanged
        arrival(arrid3.Text, 3)
    End Sub

    Protected Sub arrid4_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles arrid4.TextChanged
        arrival(arrid4.Text, 4)
    End Sub

    Protected Sub arrid5_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles arrid5.TextChanged
        arrival(arrid5.Text, 5)
    End Sub

    Protected Sub arrid6_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles arrid6.TextChanged
        arrival(arrid6.Text, 6)
    End Sub

    Protected Sub arrid7_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles arrid7.TextChanged
        arrival(arrid7.Text, 7)
    End Sub

    Protected Sub arrid8_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles arrid8.TextChanged
        arrival(arrid8.Text, 8)
    End Sub

    Protected Sub arrid9_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles arrid9.TextChanged
        arrival(arrid9.Text, 9)
    End Sub

    Protected Sub arrid10_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles arrid10.TextChanged
        arrival(arrid10.Text, 10)
    End Sub

    Protected Sub arrname1_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles arrname1.TextChanged
        arrivalpicker(arrname1.Text, 1)
    End Sub

    Protected Sub arrname2_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles arrname2.TextChanged
        arrivalpicker(arrname2.Text, 2)
    End Sub

    Protected Sub arrname3_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles arrname3.TextChanged
        arrivalpicker(arrname3.Text, 3)
    End Sub

    Protected Sub arrname4_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles arrname4.TextChanged
        arrivalpicker(arrname4.Text, 4)
    End Sub

    Protected Sub arrname5_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles arrname5.TextChanged
        arrivalpicker(arrname5.Text, 5)
    End Sub

    Protected Sub arrname6_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles arrname6.TextChanged
        arrivalpicker(arrname6.Text, 6)
    End Sub

    Protected Sub arrname7_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles arrname7.TextChanged
        arrivalpicker(arrname7.Text, 7)
    End Sub

    Protected Sub arrname8_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles arrname8.TextChanged
        arrivalpicker(arrname8.Text, 8)
    End Sub

    Protected Sub arrname9_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles arrname9.TextChanged
        arrivalpicker(arrname9.Text, 9)
    End Sub

    Protected Sub arrname10_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles arrname10.TextChanged
        arrivalpicker(arrname10.Text, 10)
    End Sub

    
    Protected Sub txtStartTime_TextChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles txtStartTime.TextChanged

    End Sub
End Class