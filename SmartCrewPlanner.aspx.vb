Imports System
Imports System.Collections.Generic
Imports System.Configuration
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Globalization
Imports System.Linq
Imports System.Text
Imports System.Text.RegularExpressions
Imports System.Web
Imports System.Web.UI

' Phase 1: read-only draft planner. No changes to FullRoster or movement orders.
Partial Public Class SmartCrewPlanner
    Inherits System.Web.UI.Page

    Private Const FlightCrewCapacity As Integer = 6 ' One of 7 seats reserved for driver per operational rule.
    Private Const AirportBusCount As Integer = 14
    Private Const CityBusCount As Integer = 8
    Private Const AirportLat As Double = 31.717659787525204
    Private Const AirportLon As Double = 35.967999683176735
    Private Const CityLat As Double = 31.957188550542256
    Private Const CityLon As Double = 35.85651570410834
    Private Const ShuttleConservativeMinutes As Integer = 40
    Private Const PickupStopSeconds As Integer = 60
    Private Const DropOffStopSeconds As Integer = 60
    ' Geographic separation is a mandatory condition, not a score boost.
    ' 8 km is a conservative AIR-LINE screen, not a road-distance calculation.
    Private Const MaxCrewSeparationKm As Double = 8.0
    ' ADJ geodesic reference: Marka / Amman Civil Airport, ICAO OJAM.
    Private Const AdjLat As Double = 31.9727
    Private Const AdjLon As Double = 35.9916
    ' These are provisional straight-line DETOUR limits (not road distance or ETA).
    Private Const MaxAdjDetourKm As Double = 8.0
    Private Const MaxAdjDetourRatio As Double = 0.4

    Private NotInheritable Class Duty
        Public RID As Long
        Public CID As String = ""
        Public Name As String = ""
        Public ArabicName As String = ""
        Public Address As String = ""
        Public AddressKey As String = ""
        Public MobileAddress As String = ""
        Public Corridor As String = ""
        Public LocationSource As String = ""
        Public Flight As String = ""
        Public BrfRaw As Object
        Public PickupMinute As Integer = -1
        Public BriefingMinute As Integer = -1
        Public DepartureMinute As Integer = -1
        Public Area As Integer
        Public Route As String = ""
        Public GpsNote As String = ""
        Public DMnote As String = ""
        Public Bus As String = ""
        Public Driver As String = ""
        Public Latitude As Double = Double.NaN
        Public Longitude As Double = Double.NaN
        Public ReviewReason As String = ""
        Public Advisory As String = ""
    End Class

    Private NotInheritable Class Draft
        Public Area As Integer
        Public Route As String = ""
        Public Corridor As String = ""
        Public Capacity As Integer
        Public FirstPickup As Integer
        Public LastPickup As Integer
        Public Items As New List(Of Duty)()
        Public TransferToken As String = ""
        Public OptimizationNote As String = ""
    End Class

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        Response.Charset = "utf-8"
        Response.ContentEncoding = Encoding.UTF8
        Response.Cache.SetCacheability(HttpCacheability.NoCache)
        Response.Cache.SetNoStore()
        ' Authorization is enforced on every request (including postbacks and draft transfer URLs).
        ' Role 3 (Admin) is always allowed; other officers need SmartCrewPlannerAccess in dbo.userr.
        If Not TmsSmartCrewPlannerAccess.IsAllowed(System.Web.HttpContext.Current) Then
            Response.StatusCode = 403
            Response.TrySkipIisCustomErrors = True
            Response.Write("<!doctype html><html><head><meta charset='utf-8'></head><body>Access denied. Contact the TMS administrator for Smart Crew Planner permission.</body></html>")
            Response.End() ' Stop the Web Forms lifecycle, including postback events.
            Return
        End If
        ' The transfer endpoint shares the planner's existing authentication check.
        ' Each one-use token maps to a server-side snapshot of a draft, not browser data.
        ' QueryString returns Nothing when opened normally (without ?transfer=...).
        ' Checking for parameter presence avoids sending the ordinary planner page
        ' into the one-time movement-order preparation handler.
        If Request.QueryString("transfer") IsNot Nothing Then
            PrepareDraftOrder()
            Return
        End If
        If Not IsPostBack Then
            txtDate.Text = DateTime.Today.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
            GeneratePlan()
        End If
    End Sub

    Protected Sub btnGenerate_Click(ByVal sender As Object, ByVal e As EventArgs)
        GeneratePlan()
    End Sub


    Private Sub PrepareDraftOrder()
        ' The URL parameter can be Nothing; never call Trim() on a null String.
        Dim token As String = If(Request.QueryString("transfer"), String.Empty).Trim()
        Dim parsed As Guid
        If token.Length <> 32 OrElse Not Guid.TryParseExact(token, "N", parsed) Then
            Response.StatusCode = 400
            lblError.Text = "Invalid planner draft link. Regenerate the drafts and try again."
            Return
        End If

        Dim drafts = TryCast(Session("SmartPlannerDraftTransfers"), Dictionary(Of String, DataTable))
        Dim prepared As DataTable = Nothing
        If drafts Is Nothing OrElse Not drafts.TryGetValue(token, prepared) OrElse
           prepared Is Nothing OrElse prepared.Rows.Count < 1 OrElse prepared.Rows.Count > 10 Then
            lblError.Text = "This draft has expired or was already prepared. Regenerate drafts and try again."
            Return
        End If
        If Not prepared.Columns.Contains("CrewID") OrElse
           Not prepared.Columns.Contains("CrewName") OrElse
           Not prepared.Columns.Contains("Address") OrElse
           Not prepared.Columns.Contains("PickupTime") OrElse
           Not prepared.Columns.Contains("OrderDate") Then
            lblError.Text = "The draft data is incomplete; regenerate drafts."
            Return
        End If
        For Each row As DataRow In prepared.Rows
            Dim t As DateTime
            If Convert.ToString(row("CrewID")).Trim() = "" OrElse
               Not DateTime.TryParseExact(Convert.ToString(row("PickupTime")), "HH:mm",
                                          CultureInfo.InvariantCulture, DateTimeStyles.None, t) OrElse
               Not TypeOf row("OrderDate") Is DateTime Then
                lblError.Text = "The draft contains incomplete crew or pickup data."
                Return
            End If
        Next

        ' Consume token to prevent inadvertently preparing the same draft repeatedly.
        Dim snapshot As DataTable = prepared.Copy()
        drafts.Remove(token)
        Dim tickets = TryCast(Session("SmartPlannerPreparedOrders"), Dictionary(Of String, DataTable))
        If tickets Is Nothing Then tickets = New Dictionary(Of String, DataTable)(StringComparer.Ordinal)
        ' Keep ticket count bounded in the current IIS session.
        If tickets.Count >= 15 Then tickets.Clear()
        Dim ticket As String = Guid.NewGuid().ToString("N")
        tickets.Add(ticket, snapshot)
        Session("SmartPlannerPreparedOrders") = tickets
        Response.Redirect("order.aspx?source=smartplanner&ticket=" & Server.UrlEncode(ticket), False)
        Context.ApplicationInstance.CompleteRequest()
    End Sub

    Private Sub StorePreparedDrafts(ByVal groups As List(Of Draft), ByVal day As DateTime)
        Dim snapshots As New Dictionary(Of String, DataTable)(StringComparer.Ordinal)
        For Each group As Draft In groups
            group.TransferToken = ""
            ' Existing order form supports exactly ten pickup slots.
            If group.Items.Count = 0 OrElse group.Items.Count > 10 Then Continue For
            Dim dt As New DataTable("SmartPlannerPreparedPickup")
            dt.Columns.Add("OrderDate", GetType(DateTime))
            dt.Columns.Add("CrewID", GetType(String))
            dt.Columns.Add("CrewName", GetType(String))
            dt.Columns.Add("Address", GetType(String))
            dt.Columns.Add("PickupTime", GetType(String))
            dt.Columns.Add("DraftRoute", GetType(String))
            dt.Columns.Add("DraftArea", GetType(Integer))
            Dim valid As Boolean = True
            For Each crew As Duty In group.Items
                If String.IsNullOrWhiteSpace(crew.CID) OrElse crew.PickupMinute < 0 OrElse
                   crew.PickupMinute >= 1440 Then
                    valid = False
                    Exit For
                End If
                ' Pickup order Arabic name is always FullRoster.CArName.
                ' Avoid preferring CEnName (which caused English names in the popup).
                Dim name As String = If(crew.ArabicName, String.Empty).Trim()
                If String.IsNullOrWhiteSpace(name) OrElse String.IsNullOrWhiteSpace(crew.Address) Then
                    valid = False
                    Exit For
                End If
                dt.Rows.Add(day.Date, crew.CID, name, crew.Address, ClockText(crew.PickupMinute), group.Route, group.Area)
            Next
            If Not valid Then Continue For
            Dim token As String = Guid.NewGuid().ToString("N")
            snapshots.Add(token, dt)
            group.TransferToken = token
        Next
        Session("SmartPlannerDraftTransfers") = snapshots
    End Sub

    Private Sub GeneratePlan()
        ' Any date/filter change invalidates older transfer links.
        Session.Remove("SmartPlannerDraftTransfers")
        pnlResults.Visible = False
        lblError.Text = ""
        lblDataWarning.Text = ""
        Dim selectedDate As DateTime
        If Not DateTime.TryParseExact(If(txtDate.Text, "").Trim(),
            New String() {"dd/MM/yyyy", "d/M/yyyy"}, CultureInfo.InvariantCulture,
            DateTimeStyles.None, selectedDate) Then
            lblError.Text = "Enter a valid date (dd/MM/yyyy)."
            Return
        End If
        txtDate.Text = selectedDate.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
        Dim windowMinutes As Integer
        If Not Integer.TryParse(ddlWindow.SelectedValue, windowMinutes) OrElse
           Not (windowMinutes = 10 OrElse windowMinutes = 15 OrElse windowMinutes = 20 OrElse
                windowMinutes = 30 OrElse windowMinutes = 45) Then
            lblError.Text = "Invalid pickup-time window."
            Return
        End If
        Dim areaFilter As Integer
        If Not Integer.TryParse(ddlBase.SelectedValue, areaFilter) OrElse
           (areaFilter <> 0 AndAlso areaFilter <> 1 AndAlso areaFilter <> 2) Then
            lblError.Text = "Invalid operating-area filter."
            Return
        End If
        Dim groundCapacity As Integer
        If Not Integer.TryParse(ddlGroundCapacity.SelectedValue, groundCapacity) OrElse
           Not (groundCapacity = 6 OrElse groundCapacity = 12 OrElse groundCapacity = 20 OrElse groundCapacity = 30) Then
            lblError.Text = "Invalid ground-duty bus capacity."
            Return
        End If

        Dim records As List(Of Duty) = Nothing
        Try
            records = ReadRoster(selectedDate)
        Catch ex As Exception
            System.Diagnostics.Trace.TraceError("SmartCrewPlanner FullRoster read failure: " & ex.ToString())
            lblError.Text = "Unable to read FullRoster. No drafts were generated."
            If IsPlannerAdmin() Then
                lblError.Text &= " SQL diagnostic: " & H(GetSafeDatabaseError(ex))
            End If
            Return
        End Try

        ' Home coordinates in dbo.mobile are the PRIMARY location source:
        ' mobile.xloc = longitude, mobile.yloc = latitude (as in the TMS crew map).
        ' A location lookup failure must not prevent reading FullRoster.
        Try
            LoadMobileLocations(records)
        Catch ex As Exception
            System.Diagnostics.Trace.TraceError("SmartCrewPlanner optional mobile location read failure: " & ex.ToString())
            lblDataWarning.Text = "Crew coordinates from mobile are unavailable; trying GeofencePoints."
            If IsPlannerAdmin() Then
                lblDataWarning.Text &= " SQL diagnostic: " & H(GetSafeDatabaseError(ex))
            End If
        End Try
        Try
            LoadGeofenceCoordinates(records)
        Catch ex As Exception
            System.Diagnostics.Trace.TraceError("SmartCrewPlanner optional GeofencePoints read failure: " & ex.ToString())
            lblDataWarning.Text &= " GeofencePoints fallback is unavailable; missing locations will require officer review."
            If IsPlannerAdmin() Then
                lblDataWarning.Text &= " SQL diagnostic: " & H(GetSafeDatabaseError(ex))
            End If
        End Try

        ' The latest RID wins for each employee on the selected date, BEFORE any exclusions.
        ' This prevents older duties resurfacing when the newer one is deleted / alone / switched.
        Dim latest As New Dictionary(Of String, Duty)(StringComparer.OrdinalIgnoreCase)
        Dim missingIds As New List(Of Duty)()
        Dim superseded As Integer = 0
        For Each item As Duty In records
            If item.CID.Length = 0 Then
                missingIds.Add(item)
            Else
                Dim existing As Duty = Nothing
                If Not latest.TryGetValue(item.CID, existing) Then
                    latest.Add(item.CID, item)
                ElseIf item.RID > existing.RID Then
                    latest(item.CID) = item
                    superseded += 1
                Else
                    superseded += 1
                End If
            End If
        Next

        Dim scoped As New List(Of Duty)()
        For Each item As Duty In latest.Values
            If areaFilter = 0 OrElse item.Area = areaFilter OrElse item.Area <> 1 AndAlso item.Area <> 2 Then
                scoped.Add(item)
            End If
        Next
        For Each item As Duty In missingIds
            If areaFilter = 0 OrElse item.Area = areaFilter OrElse item.Area <> 1 AndAlso item.Area <> 2 Then
                scoped.Add(item)
            End If
        Next
        scoped.Sort(Function(a, b) a.RID.CompareTo(b.RID))

        Dim eligible As New List(Of Duty)()
        Dim excluded As New List(Of Duty)()
        Dim review As New List(Of Duty)()
        For Each item As Duty In scoped
            item.ReviewReason = ""
            item.Advisory = ""
            item.Route = DutyRoute(item.Flight)
            Dim rosterCorridor As String = NamedCorridor(item.Address)
            Dim mobileCorridor As String = NamedCorridor(item.MobileAddress)
            item.Corridor = If(mobileCorridor <> "", mobileCorridor, rosterCorridor)
            If IsExcluded(item) Then
                item.ReviewReason = "Excluded: Alone / deleted / no-show / cancel-on-call"
                excluded.Add(item)
                Continue For
            End If
            If item.CID.Length = 0 Then
                item.ReviewReason = "Missing Crew ID"
            ElseIf item.PickupMinute < 0 Then
                item.ReviewReason = "Missing / invalid PickupTime"
            ElseIf item.Area <> 1 AndAlso item.Area <> 2 Then
                item.ReviewReason = "Unknown Area (must be 1 or 2)"
            ElseIf item.Address.Length = 0 AndAlso item.MobileAddress.Length = 0 Then
                item.ReviewReason = "Missing address in FullRoster and mobile"
            ElseIf rosterCorridor <> "" AndAlso mobileCorridor <> "" AndAlso
                   Not String.Equals(rosterCorridor, mobileCorridor, StringComparison.Ordinal) Then
                item.ReviewReason = "Location conflict: FullRoster and mobile indicate different corridors"
            ElseIf (Double.IsNaN(item.Latitude) OrElse Double.IsNaN(item.Longitude)) AndAlso
                   item.Corridor = "" Then
                item.ReviewReason = "No valid mobile/geofence coordinates and no recognized geographic corridor"
            ElseIf String.IsNullOrWhiteSpace(item.ArabicName) Then
                ' A movement order must use the Arabic name from FullRoster.CArName.
                ' Do not silently use CEnName. Leave this duty for officer review.
                item.ReviewReason = "Missing Arabic crew name (FullRoster.CArName); confirm roster data before transferring"
            ElseIf item.Route = "UNKNOWN" Then
                item.ReviewReason = "Missing / ambiguous Flight or duty destination"
            Else
                ValidateSchedule(item)
            End If
            If item.ReviewReason.Length > 0 Then
                review.Add(item)
            Else
                eligible.Add(item)
            End If
        Next

        Dim drafts As New List(Of Draft)()
        For area As Integer = 1 To 2
            ' Ground duties are retained here so a compatible ground-duty passenger
            ' can use a spare seat on an Area-1 QAIA flight pickup, without also
            ' being duplicated in a separate ground-duty draft.
            Dim groundWaiting As New List(Of Duty)()
            For Each d As Duty In eligible
                If d.Area = area AndAlso d.Route = "GROUND" Then groundWaiting.Add(d)
            Next
            groundWaiting.Sort(Function(a, b) If(a.PickupMinute <> b.PickupMinute,
                                                a.PickupMinute.CompareTo(b.PickupMinute), a.RID.CompareTo(b.RID)))

            For Each route As String In New String() {"QAIA", "ADJ", "GROUND"}
                Dim waiting As New List(Of Duty)()
                If route = "GROUND" Then
                    ' This is the set remaining after offering spare QAIA seats.
                    waiting = groundWaiting
                Else
                    For Each d As Duty In eligible
                        If d.Area = area AndAlso d.Route = route Then waiting.Add(d)
                    Next
                    waiting.Sort(Function(a, b) If(a.PickupMinute <> b.PickupMinute,
                                                 a.PickupMinute.CompareTo(b.PickupMinute), a.RID.CompareTo(b.RID)))
                End If

                Dim capacity As Integer = If(route = "GROUND", groundCapacity, FlightCrewCapacity)
                While waiting.Count > 0
                    Dim seed As Duty = waiting(0)
                    waiting.RemoveAt(0)
                    Dim group As New Draft()
                    group.Area = area
                    group.Route = route
                    group.Corridor = seed.Corridor
                    group.Capacity = capacity
                    group.FirstPickup = seed.PickupMinute
                    group.LastPickup = seed.PickupMinute
                    group.Items.Add(seed)
                    While group.Items.Count < capacity
                        Dim bestIndex As Integer = -1
                        Dim bestScore As Double = Double.NegativeInfinity
                        For i As Integer = 0 To waiting.Count - 1
                            Dim candidate As Duty = waiting(i)
                            If candidate.PickupMinute - group.FirstPickup > windowMinutes Then Exit For
                            Dim geographicallyCompatible As Boolean = If(route = "ADJ",
                                CanCombineAdjRoute(group.Items, candidate),
                                CompatibleWithAll(group.Items, candidate))
                            If Not geographicallyCompatible Then Continue For
                            ' The 40-minute City Terminal shuttle rule applies to QAIA
                            ' Area 2 only. ADJ travels directly to Marka Airport.
                            If area = 2 AndAlso route = "QAIA" AndAlso
                               seed.BriefingMinute >= 0 AndAlso candidate.BriefingMinute >= 0 AndAlso
                               ClockDistance(seed.BriefingMinute, candidate.BriefingMinute) > 40 Then Continue For
                            Dim score As Double = -Math.Abs(candidate.PickupMinute - seed.PickupMinute)
                            If seed.AddressKey.Length > 0 AndAlso
                               String.Equals(seed.AddressKey, candidate.AddressKey, StringComparison.OrdinalIgnoreCase) Then
                                score += 1000
                            End If
                            If seed.Flight.Length > 0 AndAlso
                               String.Equals(seed.Flight, candidate.Flight, StringComparison.OrdinalIgnoreCase) Then
                                score += 200
                            End If
                            If Not Double.IsNaN(seed.Latitude) AndAlso Not Double.IsNaN(candidate.Latitude) Then
                                score += Math.Max(-100.0, 40 - DirectDistanceKm(seed.Latitude, seed.Longitude,
                                                candidate.Latitude, candidate.Longitude) * 3)
                            End If
                            If route = "ADJ" Then
                                Dim projected As New List(Of Duty)(group.Items)
                                projected.Add(candidate)
                                score -= EstimatedAdjDetourKm(projected) * 5
                            End If
                            If score > bestScore Then
                                bestScore = score
                                bestIndex = i
                            End If
                        Next
                        If bestIndex < 0 Then Exit While
                        Dim chosen As Duty = waiting(bestIndex)
                        waiting.RemoveAt(bestIndex)
                        group.Items.Add(chosen)
                        group.LastPickup = Math.Max(group.LastPickup, chosen.PickupMinute)
                        If route = "ADJ" AndAlso Not String.Equals(group.Corridor, chosen.Corridor, StringComparison.OrdinalIgnoreCase) Then
                            group.Corridor = "ADJ SHARED APPROACH"
                        End If
                    End While

                    ' For Area 1, compatible ground duties can fill otherwise unused
                    ' seats on a QAIA pickup, keeping the standard SIX-crew limit.
                    ' Do not extend this to Area 2: a ground duty may not use the
                    ' City Terminal shuttle, and its endpoint is not established.
                    If route = "QAIA" AndAlso area = 1 Then
                        While group.Items.Count < FlightCrewCapacity
                            Dim bestGround As Integer = -1
                            Dim bestGroundScore As Double = Double.NegativeInfinity
                            For k As Integer = 0 To groundWaiting.Count - 1
                                Dim ground As Duty = groundWaiting(k)
                                Dim proposedFirst As Integer = Math.Min(group.FirstPickup, ground.PickupMinute)
                                Dim proposedLast As Integer = Math.Max(group.LastPickup, ground.PickupMinute)
                                If proposedLast - proposedFirst > windowMinutes Then Continue For
                                If Not CompatibleWithAll(group.Items, ground) Then Continue For
                                Dim score As Double = -Math.Abs(ground.PickupMinute - seed.PickupMinute)
                                If Not Double.IsNaN(seed.Latitude) AndAlso Not Double.IsNaN(ground.Latitude) Then
                                    score -= DirectDistanceKm(seed.Latitude, seed.Longitude, ground.Latitude, ground.Longitude) * 3
                                End If
                                If score > bestGroundScore Then
                                    bestGroundScore = score
                                    bestGround = k
                                End If
                            Next
                            If bestGround < 0 Then Exit While
                            Dim joined As Duty = groundWaiting(bestGround)
                            groundWaiting.RemoveAt(bestGround)
                            group.Items.Add(joined)
                            group.FirstPickup = Math.Min(group.FirstPickup, joined.PickupMinute)
                            group.LastPickup = Math.Max(group.LastPickup, joined.PickupMinute)
                            joined.Advisory = If(joined.Advisory.Length = 0,
                                "Ground duty combined with QAIA flight draft; confirm common destination and pickup timings.",
                                joined.Advisory & " Ground duty shares a QAIA pickup; confirm destination.")
                        End While
                    End If
                    If route = "ADJ" Then
                        ' Show geographic approach order, not claimed exact pickup time.
                        group.Items.Sort(Function(a, b) DistanceToAdj(b).CompareTo(DistanceToAdj(a)))
                    Else
                        group.Items.Sort(Function(a, b) a.PickupMinute.CompareTo(b.PickupMinute))
                    End If
                    drafts.Add(group)
                End While
            Next
        Next
        ' Reject a City Terminal group when the final pickup + handling allowance
        ' cannot precede ANY crew member's latest 40-minute-before-briefing cutoff.
        ' Road travel is NOT included; even passing groups are only provisional.
        Dim vetted As New List(Of Draft)()
        For Each group As Draft In drafts
            Dim unsafeGroup As Boolean = False
            If group.Area = 2 AndAlso group.Route <> "ADJ" Then
                Dim handlingMinutes As Integer = (group.Items.Count * (PickupStopSeconds + DropOffStopSeconds) + 59) \ 60
                For Each crew As Duty In group.Items
                    If crew.BriefingMinute < 0 Then
                        unsafeGroup = True
                        Exit For
                    End If
                    Dim shuttleCutoff As Integer = (crew.BriefingMinute - ShuttleConservativeMinutes + 1440) Mod 1440
                    Dim leftMinutes As Integer = (shuttleCutoff - group.LastPickup + 1440) Mod 1440
                    If leftMinutes > 360 OrElse leftMinutes <= handlingMinutes Then
                        unsafeGroup = True
                        Exit For
                    End If
                Next
            End If
            If unsafeGroup Then
                For Each crew As Duty In group.Items
                    crew.ReviewReason = "City Terminal draft fails 40-min shuttle cutoff after estimated pickup/drop-off handling; review grouping and timings"
                    review.Add(crew)
                Next
            Else
                vetted.Add(group)
            End If
        Next
        drafts = vetted
        drafts.Sort(Function(a, b) If(a.FirstPickup <> b.FirstPickup,
                                     a.FirstPickup.CompareTo(b.FirstPickup), a.Area.CompareTo(b.Area)))

        ' Phase 2: officer-style consolidation works ONLY on copies of the vetted drafts.
        ' The existing Bus/Driver fields are never used as matching criteria.
        Dim baselineDrafts As List(Of Draft) = CloneDrafts(drafts)
        Dim baselineNumberByRid As New Dictionary(Of Long, Integer)()
        For index As Integer = 0 To baselineDrafts.Count - 1
            For Each crew As Duty In baselineDrafts(index).Items
                baselineNumberByRid(crew.RID) = index + 1
            Next
        Next
        Dim consolidationMoves As Integer = 0
        If chkOfficerStyle.Checked Then
            drafts = ConsolidateOfficerStyle(drafts, consolidationMoves)
        End If
        For Each group As Draft In drafts
            Dim origins As New SortedSet(Of Integer)()
            For Each crew As Duty In group.Items
                Dim originalNumber As Integer = 0
                If baselineNumberByRid.TryGetValue(crew.RID, originalNumber) Then origins.Add(originalNumber)
            Next
            If origins.Count > 1 Then
                group.OptimizationNote = "Officer-style proposal combines crew originally in draft(s) " &
                    String.Join(", ", origins.Select(Function(n) n.ToString(CultureInfo.InvariantCulture)).ToArray()) &
                    ". Confirm route, pickup times and actual ground-duty destination."
            ElseIf origins.Count = 1 Then
                group.OptimizationNote = "Original draft " & origins.Min.ToString(CultureInfo.InvariantCulture) &
                    "; crew/timings may have changed during consolidation."
            End If
        Next
        litOfficerStyle.Text = RenderOfficerComparison(baselineDrafts, drafts, chkOfficerStyle.Checked, consolidationMoves)
        drafts.Sort(Function(a, b) If(a.FirstPickup <> b.FirstPickup,
                                     a.FirstPickup.CompareTo(b.FirstPickup), a.Area.CompareTo(b.Area)))

        Dim proposedCrewCount As Integer = 0
        For Each group As Draft In drafts
            proposedCrewCount += group.Items.Count
        Next
        StorePreparedDrafts(drafts, selectedDate)
        litRows.Text = records.Count.ToString(CultureInfo.InvariantCulture)
        litCrew.Text = proposedCrewCount.ToString(CultureInfo.InvariantCulture)
        litDrafts.Text = drafts.Count.ToString(CultureInfo.InvariantCulture)
        litReview.Text = (review.Count + excluded.Count).ToString(CultureInfo.InvariantCulture)
        litDepots.Text = RenderDepots(drafts)
        litSummary.Text = "Location source: mobile.xloc/yloc first, GeofencePoints fallback · QAIA and ground groups use the " &
                          MaxCrewSeparationKm.ToString("0", CultureInfo.InvariantCulture) & "-km same-corridor screen. ADJ groups use an approach-to-Marka detour screen (max " &
                          MaxAdjDetourKm.ToString("0", CultureInfo.InvariantCulture) & " km provisional extra straight-line distance). " &
                          "Date: " & H(selectedDate.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)) &
                          " · Pickup window: " & windowMinutes.ToString(CultureInfo.InvariantCulture) &
                          " min · Latest RID only (" & superseded.ToString(CultureInfo.InvariantCulture) &
                          " older records ignored) · Stage 2: " & If(chkOfficerStyle.Checked, "enabled", "baseline only") &
                          " · No verified road ETA; drafts require officer review · No database writes."
        litGroups.Text = RenderDrafts(drafts)
        litReviewRows.Text = RenderReview(review, excluded)
        pnlResults.Visible = True
    End Sub


    ' Phase 2: non-destructive consolidation. This is a provisional geographic and
    ' time feasibility SCREEN, NOT an actual routing engine or dispatch clearance.
    ' Do not use the existing Bus or Driver fields to choose which duties to combine.
    Private Shared Function CloneDrafts(ByVal original As List(Of Draft)) As List(Of Draft)
        Dim output As New List(Of Draft)()
        For Each source As Draft In original
            Dim copy As New Draft()
            copy.Area = source.Area
            copy.Route = source.Route
            copy.Corridor = source.Corridor
            copy.Capacity = source.Capacity
            copy.FirstPickup = source.FirstPickup
            copy.LastPickup = source.LastPickup
            copy.Items.AddRange(source.Items)
            output.Add(copy)
        Next
        Return output
    End Function

    Private Shared Sub RefreshDraft(ByVal group As Draft)
        If group.Items.Count = 0 Then Return
        group.Items.Sort(Function(a, b) If(a.PickupMinute <> b.PickupMinute,
                               a.PickupMinute.CompareTo(b.PickupMinute), a.RID.CompareTo(b.RID)))
        group.FirstPickup = group.Items(0).PickupMinute
        group.LastPickup = group.Items(group.Items.Count - 1).PickupMinute
        Dim containsFlight As Boolean = group.Items.Exists(Function(d) d.Route = "QAIA")
        group.Route = If(containsFlight, "QAIA", "GROUND")
        group.Capacity = If(containsFlight, FlightCrewCapacity, group.Capacity)
        group.Corridor = group.Items(0).Corridor
        For Each d As Duty In group.Items
            If Not String.Equals(group.Corridor, d.Corridor, StringComparison.OrdinalIgnoreCase) Then
                group.Corridor = "LOCAL / COORDINATES"
                Exit For
            End If
        Next
    End Sub

    ' Independent input: time, coordinates, corridors, destination and capacity.
    ' We deliberately do NOT inspect Duty.Bus, Duty.Driver, or existing assignments.
    Private Shared Function Stage2Feasible(ByVal items As List(Of Duty), ByVal groundCapacity As Integer) As Boolean
        If items Is Nothing OrElse items.Count = 0 OrElse items.Count > 10 Then Return False
        Dim containsFlight As Boolean = False
        For Each d As Duty In items
            If d.Area <> 1 OrElse (d.Route <> "QAIA" AndAlso d.Route <> "GROUND") Then Return False
            If Double.IsNaN(d.Latitude) OrElse Double.IsNaN(d.Longitude) Then Return False
            If d.PickupMinute < 0 OrElse d.PickupMinute >= 1440 Then Return False
            If d.Route = "QAIA" Then containsFlight = True
        Next
        Dim capacity As Integer = If(containsFlight, FlightCrewCapacity, groundCapacity)
        If items.Count > capacity Then Return False
        Dim ordered As New List(Of Duty)(items)
        ordered.Sort(Function(a, b) If(a.PickupMinute <> b.PickupMinute,
                           a.PickupMinute.CompareTo(b.PickupMinute), a.RID.CompareTo(b.RID)))
        Dim span As Integer = ordered(ordered.Count - 1).PickupMinute - ordered(0).PickupMinute
        ' A wider window is allowed for Area 1 ONLY when the travel screen passes.
        If span > 60 Then Return False
        For i As Integer = 0 To ordered.Count - 1
            For j As Integer = i + 1 To ordered.Count - 1
                If Not CanCombineLocations(ordered(i), ordered(j)) Then Return False
            Next
        Next
        ' Sequential optimistic straight-line travel lower bound at 55 km/h.
        ' One cumulative 10-minute pickup tolerance per named slot (NOT 10 extra
        ' minutes per leg). This prevents chained equal-time stops from appearing
        ' feasible merely because each pair separately fits a tolerance.
        Dim departure As Double = ordered(0).PickupMinute + PickupStopSeconds / 60.0
        For i As Integer = 0 To ordered.Count - 2
            Dim leg As Double = DirectDistanceKm(ordered(i).Latitude, ordered(i).Longitude,
                                                  ordered(i + 1).Latitude, ordered(i + 1).Longitude)
            Dim earliestNext As Double = departure + leg * 60.0 / 55.0
            Dim actualPickup As Double = Math.Max(CDbl(ordered(i + 1).PickupMinute), earliestNext)
            If actualPickup > ordered(i + 1).PickupMinute + 10.0 Then Return False
            departure = actualPickup + PickupStopSeconds / 60.0
        Next
        ' For QAIA flights, a minimum optimistic return-to-airport margin must exist
        ' for every flight crew member, including those collected early in the group.
        If containsFlight Then
            Dim last As Duty = ordered(ordered.Count - 1)
            Dim airportLeg As Double = DirectDistanceKm(last.Latitude, last.Longitude, AirportLat, AirportLon)
            Dim minimumArrival As Double = departure + airportLeg * 60.0 / 55.0 +
                (DropOffStopSeconds / 60.0) * ordered.Count + 10.0
            For Each d As Duty In ordered
                If d.Route = "QAIA" Then
                    If d.BriefingMinute < 0 Then Return False
                    Dim remaining As Integer = (d.BriefingMinute - ordered(0).PickupMinute + 1440) Mod 1440
                    If remaining > 360 Then Return False
                    Dim absoluteBriefing As Double = ordered(0).PickupMinute + remaining
                    If absoluteBriefing < minimumArrival Then Return False
                End If
            Next
        End If
        Return True
    End Function

    Private Shared Function Stage2GroupCost(ByVal group As Draft) As Double
        ' Operational proxy only: a fresh bus has a fixed penalty; route-length
        ' proxy is airport -> first home -> remaining pickups -> airport.
        ' NOT a road-distance or real fleet-allocation calculation.
        If group.Items.Count = 0 Then Return 0
        Dim ordered As New List(Of Duty)(group.Items)
        ordered.Sort(Function(a, b) If(a.PickupMinute <> b.PickupMinute,
                             a.PickupMinute.CompareTo(b.PickupMinute), a.RID.CompareTo(b.RID)))
        Dim first As Duty = ordered(0)
        Dim last As Duty = ordered(ordered.Count - 1)
        Dim km As Double = DirectDistanceKm(AirportLat, AirportLon, first.Latitude, first.Longitude)
        For i As Integer = 0 To ordered.Count - 2
            km += DirectDistanceKm(ordered(i).Latitude, ordered(i).Longitude,
                                    ordered(i + 1).Latitude, ordered(i + 1).Longitude)
        Next
        km += DirectDistanceKm(last.Latitude, last.Longitude, AirportLat, AirportLon)
        ' Slightly penalize extended time spans without disallowing the officer's
        ' cross-flight 50-minute example when route geometry makes sense.
        Return 35.0 + km + (last.PickupMinute - first.PickupMinute) * 0.06
    End Function

    Private Shared Function CandidateDraft(ByVal items As List(Of Duty), ByVal groundCapacity As Integer) As Draft
        Dim result As New Draft()
        result.Area = 1
        result.Capacity = groundCapacity
        result.Items.AddRange(items)
        RefreshDraft(result)
        Return result
    End Function

    Private Shared Function ConsolidateOfficerStyle(ByVal baseDrafts As List(Of Draft),
                                                     ByRef operationCount As Integer) As List(Of Draft)
        Dim result As List(Of Draft) = CloneDrafts(baseDrafts)
        operationCount = 0
        ' Reassess the single best improvement per iteration; never change a
        ' baseline draft when feasibility or expected benefit is uncertain.
        For pass As Integer = 1 To 100
            Dim bestGain As Double = 1.5
            Dim sourceIndex As Integer = -1
            Dim targetIndex As Integer = -1
            Dim movingRid As Long = -1
            Dim sourceReplacement As Draft = Nothing
            Dim targetReplacement As Draft = Nothing
            For s As Integer = 0 To result.Count - 1
                Dim source As Draft = result(s)
                If source.Area <> 1 OrElse source.Route = "ADJ" Then Continue For
                For t As Integer = 0 To result.Count - 1
                    If s = t Then Continue For
                    Dim target As Draft = result(t)
                    If target.Area <> 1 OrElse target.Route = "ADJ" Then Continue For
                    Dim oldCost As Double = Stage2GroupCost(source) + Stage2GroupCost(target)
                    For Each moving As Duty In source.Items
                        Dim targetItems As New List(Of Duty)(target.Items)
                        targetItems.Add(moving)
                        Dim groundCapacity As Integer = If(target.Route = "GROUND", target.Capacity, FlightCrewCapacity)
                        If Not Stage2Feasible(targetItems, groundCapacity) Then Continue For
                        Dim remaining As New List(Of Duty)(source.Items)
                        remaining.Remove(moving)
                        If remaining.Count > 0 AndAlso Not Stage2Feasible(remaining, source.Capacity) Then Continue For
                        Dim newTarget As Draft = CandidateDraft(targetItems, groundCapacity)
                        Dim newSource As Draft = If(remaining.Count = 0, Nothing,
                                                     CandidateDraft(remaining, source.Capacity))
                        Dim gain As Double = oldCost - Stage2GroupCost(newTarget)
                        If newSource IsNot Nothing Then gain -= Stage2GroupCost(newSource)
                        If gain > bestGain Then
                            bestGain = gain
                            sourceIndex = s
                            targetIndex = t
                            movingRid = moving.RID
                            sourceReplacement = newSource
                            targetReplacement = newTarget
                        End If
                    Next
                Next
            Next
            If sourceIndex < 0 OrElse targetIndex < 0 OrElse movingRid < 0 Then Exit For
            ' Do not mutate source objects until a complete viable proposal exists.
            result(targetIndex) = targetReplacement
            If sourceReplacement Is Nothing Then
                result.RemoveAt(sourceIndex)
            Else
                result(sourceIndex) = sourceReplacement
            End If
            operationCount += 1
        Next
        Return result
    End Function

    Private Shared Function ManualBusKey(ByVal rawBus As String) As String
        Dim normalized As String = Regex.Replace(If(rawBus, ""), "[^0-9]", "")
        If normalized.Length < 5 Then Return ""
        Return normalized.Substring(normalized.Length - 5)
    End Function

    Private Shared Function ManualPairComparison(ByVal groups As List(Of Draft),
                                                  ByRef sameDraft As Integer,
                                                  ByRef officerPairs As Integer) As Boolean
        ' Manual assignments are used for BENCHMARKING ONLY after planning.
        ' Compare only assigned crews in the selected roster date with same bus.
        sameDraft = 0
        officerPairs = 0
        Dim assigned As New Dictionary(Of String, List(Of Long))(StringComparer.Ordinal)
        Dim plannerGroups As New Dictionary(Of Long, Integer)()
        For index As Integer = 0 To groups.Count - 1
            For Each d As Duty In groups(index).Items
                plannerGroups(d.RID) = index
                Dim busKey As String = ManualBusKey(d.Bus)
                If busKey = "" Then Continue For
                If Not assigned.ContainsKey(busKey) Then assigned(busKey) = New List(Of Long)()
                assigned(busKey).Add(d.RID)
            Next
        Next
        For Each crewIds As List(Of Long) In assigned.Values
            For i As Integer = 0 To crewIds.Count - 2
                For j As Integer = i + 1 To crewIds.Count - 1
                    officerPairs += 1
                    If plannerGroups(crewIds(i)) = plannerGroups(crewIds(j)) Then sameDraft += 1
                Next
            Next
        Next
        Return officerPairs > 0
    End Function

    Private Shared Sub BuildManualBusSpreads(ByVal groups As List(Of Draft),
                                             ByRef spread As Dictionary(Of String, HashSet(Of Integer)),
                                             ByRef counts As Dictionary(Of String, Integer),
                                             ByRef labels As Dictionary(Of String, String))
        spread = New Dictionary(Of String, HashSet(Of Integer))(StringComparer.Ordinal)
        counts = New Dictionary(Of String, Integer)(StringComparer.Ordinal)
        labels = New Dictionary(Of String, String)(StringComparer.Ordinal)
        For groupIndex As Integer = 0 To groups.Count - 1
            For Each d As Duty In groups(groupIndex).Items
                Dim busKey As String = ManualBusKey(d.Bus)
                If busKey = "" Then Continue For
                If Not spread.ContainsKey(busKey) Then
                    spread(busKey) = New HashSet(Of Integer)()
                    counts(busKey) = 0
                    labels(busKey) = d.Bus
                End If
                spread(busKey).Add(groupIndex)
                counts(busKey) += 1
            Next
        Next
    End Sub

    Private Shared Function RenderOfficerComparison(ByVal baseline As List(Of Draft),
                                                     ByVal proposed As List(Of Draft),
                                                     ByVal enabled As Boolean,
                                                     ByVal movements As Integer) As String
        Dim beforePairs As Integer = 0
        Dim beforeMatched As Integer = 0
        Dim afterPairs As Integer = 0
        Dim afterMatched As Integer = 0
        Dim manualKnown As Boolean = ManualPairComparison(baseline, beforeMatched, beforePairs)
        ManualPairComparison(proposed, afterMatched, afterPairs)
        Dim sb As New StringBuilder()
        sb.Append("<div class='plannerCompare'><strong>Officer-style consolidation: ")
        sb.Append(If(enabled, "ON", "OFF (original plan)"))
        sb.Append("</strong><div>Original drafts: <b>").Append(baseline.Count.ToString(CultureInfo.InvariantCulture))
        sb.Append("</b> · Proposed drafts: <b>").Append(proposed.Count.ToString(CultureInfo.InvariantCulture))
        sb.Append("</b> · Reassignment / consolidation steps: <b>").Append(movements.ToString(CultureInfo.InvariantCulture))
        sb.Append("</b></div>")
        If manualKnown Then
            sb.Append("<div>Officer-assigned same-bus crew pairs grouped together: <b>")
            sb.Append(beforeMatched.ToString(CultureInfo.InvariantCulture)).Append(" / ")
            sb.Append(beforePairs.ToString(CultureInfo.InvariantCulture)).Append("</b> originally; <b>")
            sb.Append(afterMatched.ToString(CultureInfo.InvariantCulture)).Append(" / ")
            sb.Append(afterPairs.ToString(CultureInfo.InvariantCulture)).Append("</b> proposed. ")
            sb.Append("This measures similarity only: existing bus assignments did NOT influence the planner.</div>")
        Else
            sb.Append("<div>There are not enough known same-bus officer assignments to compare on this date.</div>")
        End If
        If manualKnown Then
            Dim beforeSpread As Dictionary(Of String, HashSet(Of Integer)) = Nothing
            Dim beforeCounts As Dictionary(Of String, Integer) = Nothing
            Dim beforeLabels As Dictionary(Of String, String) = Nothing
            Dim afterSpread As Dictionary(Of String, HashSet(Of Integer)) = Nothing
            Dim afterCounts As Dictionary(Of String, Integer) = Nothing
            Dim afterLabels As Dictionary(Of String, String) = Nothing
            BuildManualBusSpreads(baseline, beforeSpread, beforeCounts, beforeLabels)
            BuildManualBusSpreads(proposed, afterSpread, afterCounts, afterLabels)
            Dim keys As New List(Of String)(beforeSpread.Keys)
            keys.Sort(Function(a, b) If(beforeCounts(a) <> beforeCounts(b),
                           beforeCounts(b).CompareTo(beforeCounts(a)), String.CompareOrdinal(a, b)))
            Dim rowsShown As Integer = 0
            For Each busKey As String In keys
                If beforeCounts(busKey) < 2 Then Continue For
                If rowsShown = 0 Then
                    sb.Append("<div class='tableBox'><table class='busComparison'><thead><tr>")
                    sb.Append("<th>Officer's existing bus</th><th>Crew in sample</th>")
                    sb.Append("<th>Original planner drafts</th><th>Stage 2 drafts</th></tr></thead><tbody>")
                End If
                sb.Append("<tr><td>").Append(H(beforeLabels(busKey))).Append("</td><td>")
                sb.Append(beforeCounts(busKey).ToString(CultureInfo.InvariantCulture)).Append("</td><td>")
                sb.Append(beforeSpread(busKey).Count.ToString(CultureInfo.InvariantCulture)).Append("</td><td>")
                sb.Append(afterSpread(busKey).Count.ToString(CultureInfo.InvariantCulture)).Append("</td></tr>")
                rowsShown += 1
                If rowsShown >= 12 Then Exit For
            Next
            If rowsShown > 0 Then sb.Append("</tbody></table></div>")
        End If
        sb.Append("<div class='compareCaution'>Provisional geographic/time screen ONLY: ")
        sb.Append("actual road driving times, traffic, vehicle/driver availability, ground-duty destination and ")
        sb.Append("briefing compliance must be confirmed by the officer before preparing or saving an order. ")
        sb.Append("ADJ and City Terminal drafts retain their original grouping in this stage.</div></div>")
        Return sb.ToString()
    End Function

    Private Shared Function IsPlannerAdmin() As Boolean
        Dim role As Integer
        Return Integer.TryParse(Convert.ToString(HttpContext.Current.Session("per")), role) AndAlso role = 3
    End Function

    Private Shared Function GetSafeDatabaseError(ByVal ex As Exception) As String
        ' Display only to logged-in administrators. Never expose the connection string.
        Dim se As SqlException = TryCast(ex, SqlException)
        If se IsNot Nothing Then
            Return "SQL " & se.Number.ToString(CultureInfo.InvariantCulture) & ": " & se.Message
        End If
        Return ex.GetType().Name & ": " & ex.Message
    End Function

    Private Shared Function ReadRoster(ByVal rosterDate As DateTime) As List(Of Duty)
        Dim settings As ConnectionStringSettings = ConfigurationManager.ConnectionStrings("constr")
        If settings Is Nothing OrElse String.IsNullOrWhiteSpace(settings.ConnectionString) Then
            Throw New ApplicationException("Missing TMS connection string 'constr'.")
        End If
        Dim result As New List(Of Duty)()
        ' No join / SQL TRY_CONVERT here. Missing optional location tables
        ' must never prevent transportation duties from loading.
        Const sql As String = _
            "SELECT fr.RID, fr.PickupTime, fr.Flight, fr.CID, fr.CEnName, fr.CArName, " & _
            "fr.CAdd, fr.Area, fr.BrfTime, fr.Bus, fr.Driver, fr.GPSNote, fr.DMnote " & _
            "FROM dbo.FullRoster fr " & _
            "WHERE fr.DAtee>=@Start AND fr.DAtee<@Finish " & _
            "ORDER BY fr.RID ASC"
        Using con As New SqlConnection(settings.ConnectionString)
            Using cmd As New SqlCommand(sql, con)
                cmd.Parameters.Add("@Start", SqlDbType.DateTime).Value = rosterDate.Date
                cmd.Parameters.Add("@Finish", SqlDbType.DateTime).Value = rosterDate.Date.AddDays(1)
                cmd.CommandTimeout = 60
                con.Open()
                Using rdr As SqlDataReader = cmd.ExecuteReader()
                    While rdr.Read()
                        Dim item As New Duty()
                        Long.TryParse(ReadText(rdr, "RID"), item.RID)
                        item.CID = ReadText(rdr, "CID")
                        item.Name = ReadText(rdr, "CEnName")
                        item.ArabicName = ReadText(rdr, "CArName")
                        item.Address = ReadText(rdr, "CAdd")
                        item.AddressKey = AddressKey(item.Address)
                        item.Flight = ReadText(rdr, "Flight")
                        item.Bus = ReadText(rdr, "Bus")
                        item.Driver = ReadText(rdr, "Driver")
                        item.GpsNote = ReadText(rdr, "GPSNote")
                        item.DMnote = ReadText(rdr, "DMnote")
                        Integer.TryParse(ReadText(rdr, "Area"), item.Area)
                        Dim minutes As Integer
                        If ReadTime(rdr("PickupTime"), minutes) Then item.PickupMinute = minutes
                        If ReadTime(rdr("BrfTime"), minutes) Then item.BriefingMinute = minutes
                        item.DepartureMinute = FlightDepartureTime(item.Flight)
                        result.Add(item)
                    End While
                End Using
            End Using
        End Using
        Return result
    End Function

    Private Shared Sub LoadMobileLocations(ByVal records As List(Of Duty))
        If records Is Nothing OrElse records.Count = 0 Then Return
        Dim allIds As New HashSet(Of Integer)()
        For Each item As Duty In records
            Dim parsed As Integer
            If Integer.TryParse(item.CID, parsed) AndAlso parsed > 0 Then allIds.Add(parsed)
        Next
        If allIds.Count = 0 Then Return

        Dim mobileById As New Dictionary(Of Integer, Tuple(Of String, Double, Double))()
        Dim ids As New List(Of Integer)(allIds)
        Dim settings As ConnectionStringSettings = ConfigurationManager.ConnectionStrings("constr")
        If settings Is Nothing OrElse String.IsNullOrWhiteSpace(settings.ConnectionString) Then
            Throw New ApplicationException("Missing TMS connection string 'constr'.")
        End If
        Using con As New SqlConnection(settings.ConnectionString)
            con.Open()
            For first As Integer = 0 To ids.Count - 1 Step 200
                Dim count As Integer = Math.Min(200, ids.Count - first)
                Dim parameters As New List(Of String)()
                For i As Integer = 0 To count - 1
                    parameters.Add("@ID" & i.ToString(CultureInfo.InvariantCulture))
                Next
                Dim sql As String = "SELECT ID, HomeAddress, xloc, yloc FROM dbo.mobile " &
                                    "WHERE ID IN (" & String.Join(",", parameters.ToArray()) & ")"
                Using cmd As New SqlCommand(sql, con)
                    cmd.CommandTimeout = 60
                    For i As Integer = 0 To count - 1
                        cmd.Parameters.Add(parameters(i), SqlDbType.Int).Value = ids(first + i)
                    Next
                    Using rdr As SqlDataReader = cmd.ExecuteReader()
                        While rdr.Read()
                            Dim id As Integer
                            If Not Integer.TryParse(ReadText(rdr, "ID"), id) Then Continue While
                            Dim latitude As Double = Double.NaN
                            Dim longitude As Double = Double.NaN
                            Dim lat As Double
                            Dim lon As Double
                            If ReadCoordinate(rdr("yloc"), lat) AndAlso ReadCoordinate(rdr("xloc"), lon) AndAlso
                               ValidJordanCoordinates(lat, lon) Then
                                latitude = lat
                                longitude = lon
                            End If
                            ' Preserve the registered home address for named-corridor detection.
                            mobileById(id) = Tuple.Create(ReadText(rdr, "HomeAddress"), latitude, longitude)
                        End While
                    End Using
                End Using
            Next
        End Using
        For Each item As Duty In records
            Dim id As Integer
            Dim mobile As Tuple(Of String, Double, Double) = Nothing
            If Not Integer.TryParse(item.CID, id) OrElse Not mobileById.TryGetValue(id, mobile) Then Continue For
            item.MobileAddress = mobile.Item1
            If item.Address.Length = 0 Then
                item.Address = mobile.Item1
                item.AddressKey = AddressKey(item.Address)
            End If
            If Not Double.IsNaN(mobile.Item2) Then
                item.Latitude = mobile.Item2
                item.Longitude = mobile.Item3
                item.LocationSource = "mobile"
            End If
        Next
    End Sub

    Private Shared Function ValidJordanCoordinates(ByVal latitude As Double, ByVal longitude As Double) As Boolean
        ' Exclude zero, swapped lat/lon, and locations far outside Jordan.
        Return Not Double.IsNaN(latitude) AndAlso Not Double.IsNaN(longitude) AndAlso
               latitude >= 29.0 AndAlso latitude <= 33.5 AndAlso
               longitude >= 34.5 AndAlso longitude <= 39.5
    End Function

    Private Shared Function NamedCorridor(ByVal address As String) As String
        Dim normalized As String = If(address, "").ToLowerInvariant()
        normalized = normalized.Replace("أ", "ا").Replace("إ", "ا").Replace("آ", "ا") _
                               .Replace("ى", "ي").Replace("ـ", "")
        normalized = Regex.Replace(normalized, "[\u064b-\u065f]", "")
        normalized = Regex.Replace(normalized, "[^\p{L}\p{N}]+", " ").Trim()
        normalized = Regex.Replace(normalized, "\s+", " ")
        If normalized.Contains("الزرقاء") OrElse normalized.Contains("الزرقا") OrElse
           normalized.Contains("زرقاء") OrElse normalized.Contains("زرقا") OrElse
           Regex.IsMatch(normalized, "\bzarqa\b|\bzarqa[a]?\b") Then Return "ZARQA"
        If normalized.Contains("مادبا") OrElse normalized.Contains("مادبه") OrElse
           Regex.IsMatch(normalized, "\bmadaba\b|\bmadba\b") Then Return "MADABA"
        If normalized.Contains("مرج الحمام") OrElse normalized.Contains("مرجالحمام") OrElse
           Regex.IsMatch(normalized, "\bmarj\s+(al|el)\s+hamam\b|\bmarj\s+hamam\b") Then Return "MARJ_AL_HAMAM"
        Return ""
    End Function

    Private Shared Function CanCombineLocations(ByVal a As Duty, ByVal b As Duty) As Boolean
        ' Named distant corridors must never mix with one another or unclassified places.
        If a.Corridor <> b.Corridor Then Return False
        Dim aLocated As Boolean = Not Double.IsNaN(a.Latitude) AndAlso Not Double.IsNaN(a.Longitude)
        Dim bLocated As Boolean = Not Double.IsNaN(b.Latitude) AndAlso Not Double.IsNaN(b.Longitude)
        If aLocated AndAlso bLocated Then
            Return DirectDistanceKm(a.Latitude, a.Longitude, b.Latitude, b.Longitude) <= MaxCrewSeparationKm
        End If
        ' Without two coordinates, only an explicitly shared named corridor can
        ' form a provisional group. Generic address resemblance is not enough.
        Return a.Corridor <> "" AndAlso b.Corridor <> ""
    End Function

    Private Shared Function CompatibleWithAll(ByVal group As List(Of Duty), ByVal candidate As Duty) As Boolean
        For Each existingCrew As Duty In group
            If Not CanCombineLocations(existingCrew, candidate) Then Return False
        Next
        Return True
    End Function

    Private Shared Function DistanceToAdj(ByVal d As Duty) As Double
        If Double.IsNaN(d.Latitude) OrElse Double.IsNaN(d.Longitude) Then Return 0
        Return DirectDistanceKm(d.Latitude, d.Longitude, AdjLat, AdjLon)
    End Function

    Private Shared Function ForbiddenCrossCorridor(ByVal a As String, ByVal b As String) As Boolean
        Return (a = "ZARQA" AndAlso (b = "MADABA" OrElse b = "MARJ_AL_HAMAM")) OrElse
               (b = "ZARQA" AndAlso (a = "MADABA" OrElse a = "MARJ_AL_HAMAM"))
    End Function

    Private Shared Function EstimatedAdjDetourKm(ByVal duties As List(Of Duty)) As Double
        ' Straight-line path proxy: homes outward-to-inward, then directly to ADJ.
        ' Can be ZERO for two distant homes on the same approach to ADJ.
        ' NOT a routable road distance, travel time, or dispatch clearance.
        If duties Is Nothing OrElse duties.Count = 0 Then Return Double.MaxValue
        For Each d As Duty In duties
            If Double.IsNaN(d.Latitude) OrElse Double.IsNaN(d.Longitude) Then Return Double.MaxValue
        Next
        Dim ordered As New List(Of Duty)(duties)
        ordered.Sort(Function(a, b) DistanceToAdj(b).CompareTo(DistanceToAdj(a)))
        Dim baseline As Double = DistanceToAdj(ordered(0))
        Dim routeLength As Double = 0
        For i As Integer = 0 To ordered.Count - 2
            routeLength += DirectDistanceKm(ordered(i).Latitude, ordered(i).Longitude,
                                            ordered(i + 1).Latitude, ordered(i + 1).Longitude)
        Next
        routeLength += DistanceToAdj(ordered(ordered.Count - 1))
        Return Math.Max(0.0, routeLength - baseline)
    End Function

    Private Shared Function CanCombineAdjRoute(ByVal current As List(Of Duty), ByVal candidate As Duty) As Boolean
        ' ADJ direct pickups may share the same path towards Marka EVEN IF
        ' homes are >8km apart or addresses use different generic corridors.
        ' Opposite corridors specifically excluded by Transportation remain forbidden.
        For Each existing As Duty In current
            If ForbiddenCrossCorridor(existing.Corridor, candidate.Corridor) Then Return False
        Next
        Dim proposed As New List(Of Duty)(current)
        proposed.Add(candidate)
        Dim allLocated As Boolean = True
        For Each d As Duty In proposed
            If Double.IsNaN(d.Latitude) OrElse Double.IsNaN(d.Longitude) Then
                allLocated = False
                Exit For
            End If
        Next
        If Not allLocated Then Return CompatibleWithAll(current, candidate)
        Dim baseline As Double = 0
        For Each d As Duty In proposed
            baseline = Math.Max(baseline, DistanceToAdj(d))
        Next
        Dim detour As Double = EstimatedAdjDetourKm(proposed)
        Return detour <= MaxAdjDetourKm AndAlso detour <= Math.Max(3.0, baseline * MaxAdjDetourRatio)
    End Function

    Private NotInheritable Class GeoAverage
        Public LatitudeSum As Double
        Public LongitudeSum As Double
        Public Count As Integer
    End Class

    Private Shared Function ReadCoordinate(ByVal value As Object, ByRef result As Double) As Boolean
        result = 0
        If value Is Nothing OrElse Convert.IsDBNull(value) Then Return False
        Dim raw As String = Convert.ToString(value, CultureInfo.InvariantCulture).Trim()
        If raw = "" Then Return False
        If Double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, result) Then
            Return Not Double.IsNaN(result) AndAlso Not Double.IsInfinity(result)
        End If
        ' Older GPS tables may hold decimal comma text instead of numeric types.
        If raw.IndexOf(","c) >= 0 AndAlso raw.IndexOf("."c) < 0 Then
            Return Double.TryParse(raw.Replace(",", "."), NumberStyles.Float,
                                   CultureInfo.InvariantCulture, result) AndAlso
                   Not Double.IsNaN(result) AndAlso Not Double.IsInfinity(result)
        End If
        Return False
    End Function

    Private Shared Sub LoadGeofenceCoordinates(ByVal records As List(Of Duty))
        If records Is Nothing OrElse records.Count = 0 Then Return
        Dim allIds As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        For Each item As Duty In records
            If Not String.IsNullOrWhiteSpace(item.CID) Then allIds.Add(item.CID.Trim())
        Next
        If allIds.Count = 0 Then Return

        Dim ids As New List(Of String)(allIds)
        Dim totals As New Dictionary(Of String, GeoAverage)(StringComparer.OrdinalIgnoreCase)
        Dim settings As ConnectionStringSettings = ConfigurationManager.ConnectionStrings("constr")
        If settings Is Nothing OrElse String.IsNullOrWhiteSpace(settings.ConnectionString) Then
            Throw New ApplicationException("Missing TMS connection string 'constr'.")
        End If
        Using con As New SqlConnection(settings.ConnectionString)
            con.Open()
            ' Parameterize in small batches; works on SQL Server without TRY_CONVERT.
            For first As Integer = 0 To ids.Count - 1 Step 200
                Dim batchCount As Integer = Math.Min(200, ids.Count - first)
                Dim paramNames As New List(Of String)()
                For i As Integer = 0 To batchCount - 1
                    paramNames.Add("@Cid" & i.ToString(CultureInfo.InvariantCulture))
                Next
                Dim sql As String = _
                    "SELECT LTRIM(RTRIM(CONVERT(nvarchar(50),g.ID))) AS CrewKey, " & _
                    "g.Latitude, g.Longitude FROM dbo.GeofencePoints g " & _
                    "WHERE LTRIM(RTRIM(CONVERT(nvarchar(50),g.ID))) IN (" & _
                    String.Join(",", paramNames.ToArray()) & ")"
                Using cmd As New SqlCommand(sql, con)
                    cmd.CommandTimeout = 60
                    For i As Integer = 0 To batchCount - 1
                        cmd.Parameters.Add(paramNames(i), SqlDbType.NVarChar, 50).Value = ids(first + i)
                    Next
                    Using rdr As SqlDataReader = cmd.ExecuteReader()
                        While rdr.Read()
                            Dim key As String = ReadText(rdr, "CrewKey")
                            Dim lat As Double
                            Dim lon As Double
                            If Not allIds.Contains(key) OrElse
                               Not ReadCoordinate(rdr("Latitude"), lat) OrElse
                               Not ReadCoordinate(rdr("Longitude"), lon) Then Continue While
                            If Not ValidJordanCoordinates(lat, lon) Then Continue While
                            Dim agg As GeoAverage = Nothing
                            If Not totals.TryGetValue(key, agg) Then
                                agg = New GeoAverage()
                                totals.Add(key, agg)
                            End If
                            agg.LatitudeSum += lat
                            agg.LongitudeSum += lon
                            agg.Count += 1
                        End While
                    End Using
                End Using
            Next
        End Using
        For Each item As Duty In records
            Dim agg As GeoAverage = Nothing
            If (Double.IsNaN(item.Latitude) OrElse Double.IsNaN(item.Longitude)) AndAlso
               totals.TryGetValue(item.CID, agg) AndAlso agg.Count > 0 Then
                Dim avgLat As Double = agg.LatitudeSum / CDbl(agg.Count)
                Dim avgLon As Double = agg.LongitudeSum / CDbl(agg.Count)
                If ValidJordanCoordinates(avgLat, avgLon) Then
                    item.Latitude = avgLat
                    item.Longitude = avgLon
                    item.LocationSource = "GeofencePoints"
                End If
            End If
        Next
    End Sub

    Private Shared Function ReadText(ByVal rdr As SqlDataReader, ByVal field As String) As String
        If Convert.IsDBNull(rdr(field)) Then Return ""
        Return Convert.ToString(rdr(field), CultureInfo.InvariantCulture).Trim()
    End Function

    Private Shared Function ReadTime(ByVal data As Object, ByRef minute As Integer) As Boolean
        minute = -1
        If data Is Nothing OrElse Convert.IsDBNull(data) Then Return False
        If TypeOf data Is TimeSpan Then
            Dim ts As TimeSpan = DirectCast(data, TimeSpan)
            If ts.TotalMinutes >= 0 AndAlso ts.TotalMinutes < 1440 Then
                minute = CInt(Math.Floor(ts.TotalMinutes))
                Return True
            End If
        End If
        If TypeOf data Is DateTime Then
            Dim d As DateTime = DirectCast(data, DateTime)
            minute = d.Hour * 60 + d.Minute
            Return True
        End If
        Dim parsed As DateTime
        Dim input As String = Convert.ToString(data, CultureInfo.InvariantCulture).Trim()
        If DateTime.TryParseExact(input, New String() {"H:mm", "HH:mm", "H:mm:ss", "HH:mm:ss", "h:mm tt", "hh:mm tt", "h:mm:ss tt"},
            CultureInfo.InvariantCulture, DateTimeStyles.None, parsed) Then
            minute = parsed.Hour * 60 + parsed.Minute
            Return True
        End If
        Dim time As TimeSpan
        If TimeSpan.TryParse(input, CultureInfo.InvariantCulture, time) AndAlso time.TotalMinutes >= 0 AndAlso time.TotalMinutes < 1440 Then
            minute = CInt(Math.Floor(time.TotalMinutes))
            Return True
        End If
        Return False
    End Function

    Private Shared Function DutyRoute(ByVal flight As String) As String
        Dim s As String = If(flight, "").Trim()
        If s.Length = 0 Then Return "UNKNOWN"
        ' Destination ADJ takes precedence over the presence/absence of RJ.
        If Regex.IsMatch(s, "(^|[^A-Za-z])ADJ([^A-Za-z]|$)", RegexOptions.IgnoreCase Or RegexOptions.CultureInvariant) Then Return "ADJ"
        If Regex.IsMatch(s, "(^|[^A-Za-z])RJ\s*\d+", RegexOptions.IgnoreCase Or RegexOptions.CultureInvariant) Then Return "QAIA"
        If Regex.IsMatch(s, "\bRJ\b", RegexOptions.IgnoreCase Or RegexOptions.CultureInvariant) Then Return "QAIA"
        Return "GROUND"
    End Function

    Private Shared Function FlightDepartureTime(ByVal flight As String) As Integer
        Dim m As Match = Regex.Match(If(flight, ""), "\bdep(?:arture)?\s*[:\-]?\s*(\d{1,2}):(\d{2})\b",
                                     RegexOptions.IgnoreCase Or RegexOptions.CultureInvariant)
        If Not m.Success Then Return -1
        Dim hr As Integer = Integer.Parse(m.Groups(1).Value, CultureInfo.InvariantCulture)
        Dim mn As Integer = Integer.Parse(m.Groups(2).Value, CultureInfo.InvariantCulture)
        If hr > 23 OrElse mn > 59 Then Return -1
        Return 60 * hr + mn
    End Function

    Private Shared Function IsExcluded(ByVal item As Duty) As Boolean
        Dim gps As String = If(item.GpsNote, "").Trim()
        Dim dm As String = If(item.DMnote, "").Trim()
        ' Switched is NOT an exclusion: latest RID represents the reassigned flight.
        If Regex.IsMatch(gps, "\bALONE\b|\bDELET(?:E|ED)?\b|\bNO SHOW\b|\bCANCEL ON CALL\b",
                         RegexOptions.IgnoreCase Or RegexOptions.CultureInvariant) Then Return True
        If Regex.IsMatch(dm, "\bDELET(?:E|ED)?\b", RegexOptions.IgnoreCase Or RegexOptions.CultureInvariant) Then Return True
        Return False
    End Function

    Private Shared Sub ValidateSchedule(ByVal item As Duty)
        If item.Route = "ADJ" Then
            item.Advisory = "ADJ direct-airport duty. Do not use QAIA or City Terminal shuttle assumptions."
            Return
        End If
        If item.Route = "QAIA" Then
            If item.DepartureMinute >= 0 Then
                Dim dep As Integer = item.DepartureMinute
                Dim expected As Integer = If(dep >= 22 * 60 OrElse dep < 8 * 60, 180, 210)
                Dim actual As Integer = (dep - item.PickupMinute + 1440) Mod 1440
                If Math.Abs(actual - expected) > 5 Then
                    item.ReviewReason = "Pickup is " & actual.ToString(CultureInfo.InvariantCulture) &
                                        " min before departure; expected " & expected.ToString(CultureInfo.InvariantCulture) & " min"
                    Return
                End If
                If item.BriefingMinute >= 0 Then
                    Dim reportGap As Integer = (dep - item.BriefingMinute + 1440) Mod 1440
                    If Math.Abs(reportGap - 90) > 5 Then
                        item.ReviewReason = "Briefing is not 90 min before departure (actual: " &
                                            reportGap.ToString(CultureInfo.InvariantCulture) & " min)"
                        Return
                    End If
                End If
            Else
                item.Advisory = "Departure not parsed; verify briefing and pickup manually."
            End If
        End If
        ' No estimated home-to-terminal time available: this is a necessary, NOT sufficient,
        ' check for the 30–40 minute City Terminal => QAIA shuttle journey.
        If item.Area = 2 Then
            If item.BriefingMinute < 0 Then
                item.ReviewReason = "City Terminal: missing Briefing Time; cannot calculate shuttle cutoff"
                Return
            End If
            Dim latestTerminalLeave As Integer = (item.BriefingMinute - ShuttleConservativeMinutes + 1440) Mod 1440
            Dim remaining As Integer = (latestTerminalLeave - item.PickupMinute + 1440) Mod 1440
            If remaining > 360 OrElse remaining < 2 Then
                item.ReviewReason = "City Terminal pickup is too late/ambiguous for the 40-min shuttle allowance"
                Return
            End If
            item.Advisory = "City Terminal: shuttle must leave by " & ClockText(latestTerminalLeave) &
                            " (40 min before briefing); home-to-terminal driving time NOT yet verified."
        End If
    End Sub

    Private Shared Function ClockDistance(ByVal a As Integer, ByVal b As Integer) As Integer
        Dim v As Integer = Math.Abs(a - b)
        Return Math.Min(v, 1440 - v)
    End Function

    Private Shared Function DirectDistanceKm(ByVal lat1 As Double, ByVal lon1 As Double, ByVal lat2 As Double, ByVal lon2 As Double) As Double
        Const radius As Double = 6371.0088
        Dim dLat As Double = (lat2 - lat1) * Math.PI / 180
        Dim dLon As Double = (lon2 - lon1) * Math.PI / 180
        Dim a As Double = Math.Sin(dLat / 2) ^ 2 + Math.Cos(lat1 * Math.PI / 180) *
                           Math.Cos(lat2 * Math.PI / 180) * Math.Sin(dLon / 2) ^ 2
        Return radius * 2 * Math.Atan2(Math.Sqrt(a), Math.Sqrt(Math.Max(0, 1 - a)))
    End Function

    Private Shared Function AddressKey(ByVal address As String) As String
        Dim s As String = If(address, "").Trim().ToLowerInvariant()
        If s.Length = 0 Then Return ""
        s = s.Replace("أ", "ا").Replace("إ", "ا").Replace("آ", "ا").Replace("ى", "ي")
        s = Regex.Replace(s, "[0-9٠-٩]+", " ")
        s = Regex.Replace(s, "[^\p{L} ]+", " ")
        s = Regex.Replace(s, "\s+", " ").Trim()
        Dim words As String() = s.Split(New Char() {" "c}, StringSplitOptions.RemoveEmptyEntries)
        Dim chosen As New List(Of String)()
        For Each word As String In words
            If word = "حي" OrElse word = "شارع" OrElse word = "دوار" OrElse word = "بناية" OrElse
               word = "عمارة" OrElse word = "قرب" OrElse word = "خلف" OrElse word = "منزل" OrElse
               word = "في" OrElse word = "ال" OrElse word = "بجانب" Then Continue For
            chosen.Add(word)
            If chosen.Count >= 2 Then Exit For
        Next
        Return String.Join(" ", chosen.ToArray())
    End Function

    Private Shared Function ClockText(ByVal mins As Integer) As String
        If mins < 0 OrElse mins >= 1440 Then Return "--:--"
        Return (mins \ 60).ToString("00", CultureInfo.InvariantCulture) & ":" &
               (mins Mod 60).ToString("00", CultureInfo.InvariantCulture)
    End Function

    Private Shared Function H(ByVal value As String) As String
        Return HttpUtility.HtmlEncode(If(value, ""))
    End Function

    Private Shared Function AreaTitle(ByVal area As Integer) As String
        Return If(area = 1, "Area 1 · Airport Office", "Area 2 · City Terminal")
    End Function

    Private Shared Function RouteTitle(ByVal route As String) As String
        If route = "ADJ" Then Return "ADJ / Marka Airport — DIRECT (never QAIA)"
        If route = "QAIA" Then Return "QAIA flight pickups"
        Return "Ground duties — larger bus only if available"
    End Function

    Private Shared Function RenderDepots(ByVal groups As List(Of Draft)) As String
        Dim countAirport As Integer = 0
        Dim countCity As Integer = 0
        Dim adjCount As Integer = 0
        For Each group As Draft In groups
            If group.Route = "ADJ" Then adjCount += 1
            If group.Area = 1 Then countAirport += 1 Else countCity += 1
        Next
        Return "<div class='depotGrid'>" &
          "<div class='depot'><strong>Crew Center · QAIA</strong><span>" &
          AirportLat.ToString("F8", CultureInfo.InvariantCulture) & ", " & AirportLon.ToString("F8", CultureInfo.InvariantCulture) &
          " · 14 buses / 7 seats each (6 crew in flight drafts) · " & countAirport.ToString(CultureInfo.InvariantCulture) &
          " Area 1 draft(s)</span></div>" &
          "<div class='depot'><strong>City Terminal</strong><span>" &
          CityLat.ToString("F8", CultureInfo.InvariantCulture) & ", " & CityLon.ToString("F8", CultureInfo.InvariantCulture) &
          " · 8 buses / 7 seats each (6 crew in flight drafts) · " & countCity.ToString(CultureInfo.InvariantCulture) &
          " Area 2 draft(s) · allow 30–40 min shuttle to QAIA</span></div></div>" &
          "<div class='note'>ADJ direct-trip drafts: " & adjCount.ToString(CultureInfo.InvariantCulture) &
          ". ADJ-specific depot/vehicle allocation has NOT been configured. Vehicle counts are nominal fleet counts, not real-time availability; concurrent orders are not yet allocated.</div>"
    End Function

    Private Shared Function RenderDrafts(ByVal groups As List(Of Draft)) As String
        If groups.Count = 0 Then Return "<div class='empty'>No eligible duties. See the review and exclusions below.</div>"
        Dim html As New StringBuilder()
        For i As Integer = 0 To groups.Count - 1
            Dim g As Draft = groups(i)
            html.Append("<section class='draft'><div class='draftHead'><div><div class='draftTitle'>Draft ")
            html.Append((i + 1).ToString(CultureInfo.InvariantCulture)).Append(" · ")
            html.Append(H(AreaTitle(g.Area))).Append(" · ").Append(H(RouteTitle(g.Route)))
            html.Append("</div><div class='draftSub'>Geographic corridor: ").Append(H(If(g.Corridor = "", "LOCAL / COORDINATES", g.Corridor))).Append(" · Pickup span ").Append(ClockText(g.FirstPickup)).Append(" – ")
            html.Append(ClockText(g.LastPickup)).Append(" · Stops: 60s pickup + 60s drop-off per crew (handling only)")
            html.Append("</div></div><div class='draftCount'>").Append(g.Items.Count.ToString(CultureInfo.InvariantCulture))
            html.Append(" / ").Append(g.Capacity.ToString(CultureInfo.InvariantCulture)).Append(" crew</div>")
            If g.TransferToken <> "" Then
                html.Append("<a class='btn prepareDraft' href='SmartCrewPlanner.aspx?transfer=")
                html.Append(HttpUtility.UrlEncode(g.TransferToken))
                html.Append("' onclick='return openPlannerDraft(this.href);' title='Review and prepare a new pickup movement order'>")
                html.Append("Confirm Draft &#8594; Prepare Order</a>")
            Else
                html.Append("<span class='tinyFlag'>Review only: this draft exceeds 10 order-form pickup rows or has incomplete data.</span>")
            End If
            html.Append("</div>")
            If g.OptimizationNote.Length > 0 AndAlso g.OptimizationNote.IndexOf("combines crew", StringComparison.OrdinalIgnoreCase) >= 0 Then
                html.Append("<div class='note stage2Note'>").Append(H(g.OptimizationNote)).Append("</div>")
            End If
            If g.Route = "GROUND" AndAlso g.Capacity > 6 Then
                html.Append("<div class='note'>Large ground-duty bus capacity is officer-selected, NOT verified from fleet records. Verify a suitable vehicle before dispatch.</div>")
            End If
            If g.Route = "QAIA" Then
                Dim sharedGround As Integer = 0
                For Each duty As Duty In g.Items
                    If duty.Route = "GROUND" Then sharedGround += 1
                Next
                If sharedGround > 0 Then
                    html.Append("<div class='note'>Mixed Area 1 draft: ").Append(sharedGround.ToString(CultureInfo.InvariantCulture))
                    html.Append(" compatible ground-duty passenger(s) share a QAIA flight pickup; capacity remains 6. Officer MUST verify that ground duty is travelling to QAIA and the pickup timings remain workable.</div>")
                End If
            End If
            If g.Route = "ADJ" Then
                html.Append("<div class='note'>ADJ / Marka is the only destination. Geographic sequence runs from farther homes towards ADJ. ")
                If g.Items.Count > 1 Then
                    html.Append("Estimated additional straight-line detour: ")
                    html.Append(EstimatedAdjDetourKm(g.Items).ToString("0.0", CultureInfo.InvariantCulture)).Append(" km. ")
                    ' Even a perfect geographic approach may require changing
                    ' initially identical pickup times. Use an optimistic travel
                    ' lower-bound only as an advisory, never as a confirmed ETA.
                    Dim timesNeedReview As Boolean = False
                    For adjIndex As Integer = 0 To g.Items.Count - 2
                        Dim fromCrew As Duty = g.Items(adjIndex)
                        Dim toCrew As Duty = g.Items(adjIndex + 1)
                        Dim legKm As Double = DirectDistanceKm(fromCrew.Latitude, fromCrew.Longitude,
                                                              toCrew.Latitude, toCrew.Longitude)
                        Dim minutesBetween As Integer = (toCrew.PickupMinute - fromCrew.PickupMinute + 1440) Mod 1440
                        If minutesBetween > 360 OrElse
                           minutesBetween < (legKm * 60.0 / 70.0) + (PickupStopSeconds / 60.0) Then
                            timesNeedReview = True
                        End If
                    Next
                    If timesNeedReview Then
                        html.Append("<strong>Pickup-time adjustment required:</strong> the scheduled pickup times may not allow travel between the homes, even under an optimistic straight-line travel estimate. ")
                    End If
                End If
                html.Append("This is NOT road-routing or a validated travel time: confirm the actual ADJ route, traffic and crew pickup-time adjustments. No City Terminal-to-QAIA shuttle applies. Verify ADJ vehicle allocation.</div>")
            End If
            If g.Area = 2 AndAlso g.Route <> "ADJ" Then
                Dim latestCutoff As Integer = -1
                For Each crew As Duty In g.Items
                    If crew.BriefingMinute >= 0 Then
                        Dim cutoff As Integer = (crew.BriefingMinute - ShuttleConservativeMinutes + 1440) Mod 1440
                        Dim diff As Integer = (cutoff - g.FirstPickup + 1440) Mod 1440
                        If diff < 360 Then
                            If latestCutoff < 0 OrElse diff < ((latestCutoff - g.FirstPickup + 1440) Mod 1440) Then
                                latestCutoff = cutoff
                            End If
                        End If
                    End If
                Next
                html.Append("<div class='note'>City Terminal shuttle: reserve up to 40 minutes to QAIA. ")
                If latestCutoff >= 0 Then
                    html.Append("Latest suggested terminal departure across this group: <strong>").Append(ClockText(latestCutoff)).Append("</strong>. ")
                End If
                html.Append("Home-to-terminal driving times and shuttle timetable have NOT been validated. Draft is provisional.</div>")
            End If
            html.Append("<div class='tableBox'><table><thead><tr><th>#</th><th>Pickup</th><th>Flight / Duty</th><th>Crew ID</th><th>Name</th><th>Address</th><th>Corridor</th><th>Latitude</th><th>Longitude</th><th>Location source</th><th>GPS Note</th><th>Briefing</th><th>Existing assignment / advisory</th></tr></thead><tbody>")
            For j As Integer = 0 To g.Items.Count - 1
                Dim c As Duty = g.Items(j)
                html.Append("<tr><td>").Append((j + 1).ToString(CultureInfo.InvariantCulture)).Append("</td><td>")
                html.Append(ClockText(c.PickupMinute)).Append("</td><td>").Append(H(c.Flight)).Append("</td><td>")
                html.Append(H(c.CID)).Append("</td><td dir='auto'>").Append(H(If(c.ArabicName.Length > 0, c.ArabicName, c.Name)))
                html.Append("</td><td dir='auto'>").Append(H(c.Address)).Append("</td><td>")
                html.Append(H(If(c.Corridor = "", "LOCAL", c.Corridor))).Append("</td><td>")
                html.Append(If(Double.IsNaN(c.Latitude), "—", c.Latitude.ToString("F6", CultureInfo.InvariantCulture)))
                html.Append("</td><td>")
                html.Append(If(Double.IsNaN(c.Longitude), "—", c.Longitude.ToString("F6", CultureInfo.InvariantCulture)))
                html.Append("</td><td>").Append(H(If(c.LocationSource = "", "address only", c.LocationSource)))
                html.Append("</td><td>").Append(H(c.GpsNote)).Append("</td><td>")
                html.Append(If(c.BriefingMinute >= 0, ClockText(c.BriefingMinute), "—")).Append("</td><td>")
                If c.Bus.Length > 0 OrElse c.Driver.Length > 0 Then
                    html.Append("Existing bus/driver: ").Append(H(c.Bus)).Append(" / ").Append(H(c.Driver)).Append(". ")
                End If
                If c.Advisory.Length > 0 Then html.Append("<span class='tinyFlag'>").Append(H(c.Advisory)).Append("</span>")
                If c.GpsNote.IndexOf("switched", StringComparison.OrdinalIgnoreCase) >= 0 Then
                    html.Append(" <span class='tinyFlag'>Latest switched flight duty</span>")
                End If
                html.Append("</td></tr>")
            Next
            html.Append("</tbody></table></div></section>")
        Next
        Return html.ToString()
    End Function

    Private Shared Function RenderReview(ByVal review As List(Of Duty), ByVal excluded As List(Of Duty)) As String
        Dim html As New StringBuilder()
        If review.Count = 0 AndAlso excluded.Count = 0 Then Return "<div class='empty'>No items requiring review or excluded.</div>"
        html.Append("<div class='tableBox'><table><thead><tr><th>RID</th><th>Pickup</th><th>Crew ID</th><th>Name</th><th>Flight / Duty</th><th>Area</th><th>Status / reason</th></tr></thead><tbody>")
        For Each items As List(Of Duty) In New List(Of List(Of Duty)) From {review, excluded}
            For Each c As Duty In items
                html.Append("<tr><td>").Append(c.RID.ToString(CultureInfo.InvariantCulture))
                html.Append("</td><td>").Append(ClockText(c.PickupMinute)).Append("</td><td>").Append(H(c.CID))
                html.Append("</td><td dir='auto'>").Append(H(If(c.ArabicName.Length > 0, c.ArabicName, c.Name)))
                html.Append("</td><td>").Append(H(c.Flight)).Append("</td><td>")
                html.Append(c.Area.ToString(CultureInfo.InvariantCulture)).Append("</td><td>")
                html.Append(H(c.ReviewReason)).Append("</td></tr>")
            Next
        Next
        html.Append("</tbody></table></div>")
        Return html.ToString()
    End Function
End Class
