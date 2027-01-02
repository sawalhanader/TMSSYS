Imports System
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Configuration
Imports System.Globalization
Imports System.Web.UI
Imports System.Web.UI.WebControls
Imports System.IO
Imports System.Web.Script.Serialization
Imports System.Collections.Generic

Public Class TransportationSchedule
    Inherits System.Web.UI.Page

    Private Const PER_ADMIN As Integer = 3

    ' Uses the same database connection as TMS.
    Private ReadOnly Property conStr As String
        Get
            Dim setting As ConnectionStringSettings = ConfigurationManager.ConnectionStrings("constr")
            If setting Is Nothing Then
                setting = ConfigurationManager.ConnectionStrings("conStr")
            End If
            If setting Is Nothing Then
                Throw New ApplicationException("TMS database connection string was not found in Web.config.")
            End If
            Return setting.ConnectionString
        End Get
    End Property

    Private Function CurrentPermission() As Integer
        Dim value As Integer = 0
        If Session("per") IsNot Nothing Then
            Integer.TryParse(Convert.ToString(Session("per")), value)
        End If
        Return value
    End Function

    Private Function CurrentOffice() As Integer
        Dim value As Integer = 0
        If Session("Office") IsNot Nothing Then
            Integer.TryParse(Convert.ToString(Session("Office")), value)
        End If
        Return value
    End Function

    Private Function IsAdminUser() As Boolean
        Return CurrentPermission() = PER_ADMIN
    End Function

    ' The TMS login ID is matched to TransportationStaff.EmployeeID.
    ' No client-side staff ID, cookie or query-string value is trusted for self-service.
    ' Fail closed if the active employee mapping is missing or duplicated.
    Private _resolvedOwnStaffID As Integer = -1
    Private Function OwnStaffID() As Integer
        If _resolvedOwnStaffID >= 0 Then Return _resolvedOwnStaffID
        _resolvedOwnStaffID = 0
        Dim loginID As Integer = 0
        If Not Integer.TryParse(Convert.ToString(Session("UserID")), loginID) OrElse loginID <= 0 Then Return 0
        Using con As New SqlConnection(conStr)
            Using cmd As New SqlCommand("SELECT TOP (2) StaffID FROM dbo.TransportationStaff WHERE IsActive=1 AND LTRIM(RTRIM(CONVERT(NVARCHAR(50),EmployeeID)))=@EmployeeID ORDER BY StaffID", con)
                cmd.Parameters.Add("@EmployeeID", SqlDbType.NVarChar, 50).Value = loginID.ToString(CultureInfo.InvariantCulture)
                con.Open()
                Using reader As SqlDataReader = cmd.ExecuteReader()
                    If Not reader.Read() Then Return 0
                    Dim found As Integer = Convert.ToInt32(reader("StaffID"))
                    If reader.Read() Then Return 0
                    _resolvedOwnStaffID = found
                End Using
            End Using
        End Using
        Return _resolvedOwnStaffID
    End Function

    ' Published roster access is separate from amendment permissions.
    ' TMS officer roles: 2=Control Room, 4=Transportation Officer,
    ' 5=Super Control Room. Officers are limited to their assigned Office
    ' through BindSections and IsAllowedSection. Admin can see all sections.
    ' Other users need an explicit roster grant or see only their own balance.
    Private Function CanViewPublishedSchedule() As Boolean
        If IsAdminUser() Then Return True
        If CurrentOffice() <= 0 Then Return False

        Dim role As Integer = CurrentPermission()
        If role = 2 OrElse role = 4 OrElse role = 5 Then Return True

        Return HasRosterGrant("RosterViewAccess") OrElse CanAmend() OrElse CanApprove() OrElse CanViewAmendmentLog()
    End Function

    Private Function IsSelfServiceOnly() As Boolean
        Return Not CanViewPublishedSchedule()
    End Function

    Private Function CanViewSectionBalances() As Boolean
        Return IsAdminUser() OrElse (CurrentOffice() > 0 AndAlso (CanAmend() OrElse CanApprove()))
    End Function

    Private Function IsAllowedSection(ByVal sectionId As Integer) As Boolean
        If IsAdminUser() Then Return True
        If CurrentOffice() <= 0 OrElse sectionId <= 0 Then Return False
        Using con As New SqlConnection(conStr)
            Using cmd As New SqlCommand("SELECT SectionName FROM dbo.TransportationSections WHERE SectionID=@SectionID AND IsActive=1", con)
                cmd.Parameters.Add("@SectionID", SqlDbType.Int).Value = sectionId
                con.Open()
                Dim value As Object = cmd.ExecuteScalar()
                If value Is Nothing OrElse value Is DBNull.Value Then Return False
                Dim name As String = Convert.ToString(value).ToLowerInvariant().Replace(" ", "").Replace("-", "")
                Select Case CurrentOffice()
                    Case 1 : Return name.Contains("airport")
                    Case 2 : Return name.Contains("control")
                    Case 3 : Return name.Contains("cityterminal") OrElse name.Contains("7thcircle") OrElse name.Contains("7circle")
                End Select
            End Using
        End Using
        Return False
    End Function

    Private Sub BindMyLeaveYears()
        ddlMyLeaveYear.Items.Clear()
        Dim y As Integer = DateTime.Today.Year
        For n As Integer = y - 5 To y + 1
            ddlMyLeaveYear.Items.Add(New ListItem(n.ToString(CultureInfo.InvariantCulture), n.ToString(CultureInfo.InvariantCulture)))
        Next
        ddlMyLeaveYear.SelectedValue = y.ToString(CultureInfo.InvariantCulture)
    End Sub

    Private Function MySelectedYear() As Integer
        Dim yearNumber As Integer
        If Not Integer.TryParse(ddlMyLeaveYear.SelectedValue, yearNumber) OrElse yearNumber < 2000 OrElse yearNumber > 2100 Then
            Throw New ApplicationException("Invalid absence history year.")
        End If
        Return yearNumber
    End Function

    Protected Sub btnMyLeaveBalance_Click(ByVal sender As Object, ByVal e As EventArgs)
        OpenOwnLeaveBalance()
    End Sub

    Protected Sub ddlMyLeaveYear_SelectedIndexChanged(ByVal sender As Object, ByVal e As EventArgs)
        OpenOwnLeaveBalance()
    End Sub

    Private Sub OpenOwnLeaveBalance()
        Try
            Dim staffId As Integer = OwnStaffID()
            If staffId <= 0 Then Throw New UnauthorizedAccessException("No unique active Transportation employee is linked to your TMS login ID. Please contact Transportation Administration.")
            ShowLeaveBalance(staffId, MySelectedYear())
        Catch ex As Exception
            pnlLeaveSummary.Visible = True
            lblLeaveFeedback.Text = Server.HtmlEncode(ex.Message)
            lblLeaveFeedback.ForeColor = System.Drawing.Color.DarkRed
        End Try
    End Sub

    ' Uses the TMS login/session. Non-admin users are restricted to their Office section.
    Private Sub EnsureTmsAccess()
        If Session("UserID") Is Nothing OrElse Session("per") Is Nothing Then
            Response.Redirect("login.aspx", False)
            Context.ApplicationInstance.CompleteRequest()
            Return
        End If

        If Not CanViewPublishedSchedule() AndAlso OwnStaffID() <= 0 Then
            Response.StatusCode = 403
            Response.TrySkipIisCustomErrors = True
            Response.Write("<html><head><meta charset='utf-8' /><title>Access Denied</title></head>" & _
                           "<body style='font-family:Tahoma,Arial;padding:30px;'>" & _
                           "<h2 style='color:#7f0000;'>Access Denied</h2>" & _
                           "<p>Your TMS user is not assigned to a Transportation office.</p>" & _
                           "</body></html>")
            Response.End()
        End If
    End Sub

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        Response.Charset = "utf-8"
        Response.ContentEncoding = System.Text.Encoding.UTF8
        EnsureTmsAccess()
        If Session("UserID") Is Nothing OrElse Session("per") Is Nothing Then
            Return
        End If
        ' Certificate downloads must be handled before the normal schedule page renders.
        If Not String.IsNullOrEmpty(Request.QueryString("certificate")) Then
            SendScheduleCertificate()
            Return
        End If
        ' Web Forms restores a Panel's Visible state from ViewState on postback.
        ' Never carry an earlier employee's summary into section/month/year navigation.
        ' Explicit balance-opening and saving handlers run AFTER Page_Load and
        ' deliberately set Visible=True again when needed.
        If IsPostBack Then pnlLeaveSummary.Visible = False
        pnlRosterWorkspace.Visible = Not IsSelfServiceOnly()
        pnlMyLeaveTools.Visible = (OwnStaffID() > 0)
        If Not IsPostBack Then
            If Not IsSelfServiceOnly() Then BindSections()
            BindMonthYear()
            BindMyLeaveYears()
        End If
        If Not IsSelfServiceOnly() Then
            LoadAmendmentPermissions()
            BuildSchedule()
            If Not IsPostBack Then
                BindAmendmentFields()
                BindPendingApprovals()
                BindAmendmentLog()
            End If
        ElseIf Not IsPostBack Then
            ' Self-service users never receive the published team roster in the response.
            OpenOwnLeaveBalance()
        End If
    End Sub
    ' Streams an approved sick-leave certificate from database storage.
    Private Sub SendScheduleCertificate()
        ' This endpoint must terminate the WebForms response to avoid appending
        ' the schedule ASPX markup to PDF/image bytes or plain-text errors.
        If Not CanApprove() Then
            SendCertificateError(403, "You are not authorized to view medical certificates.")
            Return
        End If
        Dim amendmentId As Integer
        If Not Integer.TryParse(Request.QueryString("certificate"), amendmentId) OrElse amendmentId <= 0 Then
            SendCertificateError(400, "Invalid medical certificate request.")
            Return
        End If
        Dim storedName As String = Nothing
        Dim certificateBytes As Byte() = Nothing
        Using con As New SqlConnection(conStr)
            Using cmd As New SqlCommand("SELECT a.AttachmentStoredName, st.SectionID, f.FileContent FROM dbo.TransportationRosterAmendment a INNER JOIN dbo.TransportationStaff st ON st.StaffID=a.StaffID LEFT JOIN dbo.TransportationRosterAmendmentFiles f ON f.StoredName=a.AttachmentStoredName WHERE a.AmendmentID=@ID AND a.AmendmentType='SickLeave' AND a.Status='Approved'", con)
                cmd.Parameters.Add("@ID", SqlDbType.Int).Value = amendmentId
                con.Open()
                Using reader As SqlDataReader = cmd.ExecuteReader()
                    If reader.Read() Then
                        Dim certificateSectionID As Integer = Convert.ToInt32(reader("SectionID"))
                        If IsAllowedSection(certificateSectionID) AndAlso Not reader.IsDBNull(reader.GetOrdinal("AttachmentStoredName")) Then
                            storedName = Convert.ToString(reader("AttachmentStoredName"))
                            If Not reader.IsDBNull(reader.GetOrdinal("FileContent")) Then
                                certificateBytes = DirectCast(reader("FileContent"), Byte())
                            End If
                        End If
                    End If
                End Using
            End Using
        End Using
        If String.IsNullOrWhiteSpace(storedName) OrElse System.IO.Path.GetFileName(storedName) <> storedName Then
            SendCertificateError(404, "An approved certificate is not available for request #" & amendmentId.ToString(CultureInfo.InvariantCulture) & ".")
            Return
        End If
        If certificateBytes Is Nothing OrElse certificateBytes.Length = 0 Then
            SendCertificateError(404, "Medical certificate content is missing from the database for request #" & amendmentId.ToString(CultureInfo.InvariantCulture) & ". Please re-upload the certificate.")
            Return
        End If
        Dim ext As String = System.IO.Path.GetExtension(storedName).ToLowerInvariant()
        If ext <> ".pdf" AndAlso ext <> ".png" AndAlso ext <> ".jpg" AndAlso ext <> ".jpeg" Then
            SendCertificateError(415, "Unsupported medical certificate file type.")
            Return
        End If
        Response.Clear()
        Response.StatusCode = 200
        Response.BufferOutput = True
        Response.ContentType = If(ext = ".pdf", "application/pdf", If(ext = ".png", "image/png", "image/jpeg"))
        Response.AddHeader("Content-Disposition", "inline; filename=""medical-certificate" & ext & """")
        Response.AddHeader("Content-Length", certificateBytes.Length.ToString(CultureInfo.InvariantCulture))
        Response.BinaryWrite(certificateBytes)
        Response.End() ' Stops WebForms rendering after the certificate bytes.
    End Sub
    Private Sub SendCertificateError(ByVal httpStatus As Integer, ByVal errorMessage As String)
        Response.Clear()
        Response.StatusCode = httpStatus
        Response.TrySkipIisCustomErrors = True
        Response.ContentType = "text/html; charset=utf-8"
        Response.ContentEncoding = System.Text.Encoding.UTF8
        Response.Write("<!DOCTYPE html><html><head><meta charset=""utf-8"" /><title>Medical Certificate</title></head>" & _
                       "<body style=""font-family:Arial,Tahoma,sans-serif;padding:30px;background:#f8fafc;color:#1f2937"">" & _
                       "<div style=""max-width:680px;margin:40px auto;background:white;padding:25px;border:1px solid #ddd;border-radius:8px"">" & _
                       "<h2 style=""color:#8b0000"">Medical Certificate</h2><p>" & Server.HtmlEncode(errorMessage) & "</p></div></body></html>")
        Response.End() ' Prevents the complete schedule page from appearing as source.
    End Sub

    ' Loads active Transportation sections.
    Private Sub BindSections()

        Dim dt As New DataTable()

        Using con As New SqlConnection(conStr)

            Using cmd As New SqlCommand("SELECT SectionID, SectionName FROM TransportationSections WHERE IsActive = 1 ORDER BY DisplayOrder, SectionName", con)

                Using da As New SqlDataAdapter(cmd)

                    da.Fill(dt)

                End Using

            End Using

        End Using

        ddlSection.Items.Clear()

        For Each dr As DataRow In dt.Rows

            Dim sectionId As Integer = Convert.ToInt32(dr("SectionID"))

            ' userr.Office is an office code, NOT TransportationSections.SectionID.
            ' Office 1 = Airport Office; 2 = Control Room; 3 = City Terminal.
            Dim sectionName As String = Convert.ToString(dr("SectionName")).Trim()
            Dim normalizedName As String = sectionName.ToLowerInvariant().Replace(" ", "").Replace("-", "")
            Dim matchesOffice As Boolean = False
            Select Case CurrentOffice()
                Case 1
                    matchesOffice = normalizedName.Contains("airport")
                Case 2
                    matchesOffice = normalizedName.Contains("control")
                Case 3
                    matchesOffice = normalizedName.Contains("cityterminal") OrElse normalizedName.Contains("7thcircle") OrElse normalizedName.Contains("7circle")
            End Select
            If IsAdminUser() OrElse matchesOffice Then
                ddlSection.Items.Add(New ListItem(sectionName, sectionId.ToString()))
            End If

        Next

        ' Officers see only their own section, so the selector is locked.
        ddlSection.Enabled = IsAdminUser()

    End Sub

    ' Loads month and year selectors.
    Private Sub BindMonthYear()

        ddlMonth.Items.Clear()

        Dim monthNumber As Integer

        For monthNumber = 1 To 12

            ddlMonth.Items.Add(New ListItem(CultureInfo.InvariantCulture.DateTimeFormat.GetMonthName(monthNumber), monthNumber.ToString()))

        Next

        ddlYear.Items.Clear()

        Dim currentYear As Integer = DateTime.Today.Year
        Dim yearNumber As Integer

        For yearNumber = currentYear - 2 To currentYear + 3

            ddlYear.Items.Add(New ListItem(yearNumber.ToString(), yearNumber.ToString()))

        Next

        ddlMonth.SelectedValue = DateTime.Today.Month.ToString()
        ddlYear.SelectedValue = currentYear.ToString()

    End Sub

    ' Gets the selected section ID.
    Private Function GetSectionID() As Integer

        Dim sectionId As Integer = 0

        If ddlSection.Items.Count > 0 Then

            Integer.TryParse(ddlSection.SelectedValue, sectionId)

        End If

        Return sectionId

    End Function

    ' Gets the first date of the selected month.
    Private Function GetSelectedMonthStart() As DateTime

        Dim monthNumber As Integer = DateTime.Today.Month
        Dim yearNumber As Integer = DateTime.Today.Year

        If ddlMonth.Items.Count > 0 Then

            Integer.TryParse(ddlMonth.SelectedValue, monthNumber)

        End If

        If ddlYear.Items.Count > 0 Then

            Integer.TryParse(ddlYear.SelectedValue, yearNumber)

        End If

        If monthNumber < 1 OrElse monthNumber > 12 Then

            monthNumber = DateTime.Today.Month

        End If

        If yearNumber < 2000 OrElse yearNumber > 2100 Then

            yearNumber = DateTime.Today.Year

        End If

        Return New DateTime(yearNumber, monthNumber, 1)

    End Function

    ' Returns all active employees for the selected section.
    Private Function GetSectionStaff(ByVal sectionId As Integer) As DataTable

        Dim dt As New DataTable()

        Using con As New SqlConnection(conStr)

            Using cmd As New SqlCommand("SELECT StaffID, EmployeeID, EmployeeName, DisplayOrder FROM TransportationStaff WHERE SectionID = @SectionID AND IsActive = 1 ORDER BY DisplayOrder, EmployeeName, EmployeeID", con)

                cmd.Parameters.Add("@SectionID", SqlDbType.Int).Value = sectionId

                Using da As New SqlDataAdapter(cmd)

                    da.Fill(dt)

                End Using

            End Using

        End Using

        Return dt

    End Function

    ' Returns schedule assignments for the selected section/month.
    Private Function GetMonthlySchedule(ByVal sectionId As Integer, ByVal dateFrom As DateTime, ByVal dateTo As DateTime) As DataTable

        Dim dt As New DataTable()

        Using con As New SqlConnection(conStr)

            Using cmd As New SqlCommand("SELECT s.StaffID, s.WorkDate, st.ShiftCode FROM TransportationSchedule s INNER JOIN TransportationStaff ts ON ts.StaffID = s.StaffID INNER JOIN TransportationShiftTypes st ON st.ShiftTypeID = s.ShiftTypeID WHERE ts.SectionID = @SectionID AND ts.IsActive = 1 AND s.WorkDate >= @DateFrom AND s.WorkDate < @DateTo ORDER BY s.WorkDate, ts.DisplayOrder, ts.EmployeeID", con)

                cmd.Parameters.Add("@SectionID", SqlDbType.Int).Value = sectionId
                cmd.Parameters.Add("@DateFrom", SqlDbType.Date).Value = dateFrom.Date
                cmd.Parameters.Add("@DateTo", SqlDbType.Date).Value = dateTo.Date

                Using da As New SqlDataAdapter(cmd)

                    da.Fill(dt)

                End Using

            End Using

        End Using

        Return dt

    End Function

    ' Returns a compact unique display name: first name + last name.
    Private Function GetDisplayName(ByVal employeeName As String) As String

        If employeeName Is Nothing Then

            Return ""

        End If

        Dim cleanedName As String = employeeName.Trim()

        If cleanedName = "" Then

            Return ""

        End If

        Dim parts() As String = cleanedName.Split(New Char() {" "c}, StringSplitOptions.RemoveEmptyEntries)

        If parts.Length = 1 Then

            Return parts(0).ToUpperInvariant()

        End If

        Return (parts(0) & " " & parts(parts.Length - 1)).ToUpperInvariant()

    End Function

    ' Finds the saved A/B/OFF value for an employee/date.
    Private Function GetShiftCode(ByVal schedule As DataTable, ByVal staffId As Integer, ByVal workDate As DateTime) As String

        For Each dr As DataRow In schedule.Rows

            If Convert.ToInt32(dr("StaffID")) = staffId Then

                If Convert.ToDateTime(dr("WorkDate")).Date = workDate.Date Then

                    Return Convert.ToString(dr("ShiftCode")).Trim().ToUpperInvariant()

                End If

            End If

        Next

        Return ""

    End Function

    ' Metadata for authorized roster context actions. Revalidated in SQL on postback.
    Private Class RosterContextRequest
        Public Property id As Integer
        Public Property kind As String
        Public Property status As String
        Public Property requestedBy As Integer
        Public Property canWithdraw As Boolean
        Public Property canRecall As Boolean
    End Class

    ' Creates the read-only roster in the same orientation as the published Excel roster.
    Private Sub BuildSchedule()

        phSchedule.Controls.Clear()
        lblScheduleTitle.Text = ""
        lblScheduleMonth.Text = ""

        If ddlSection.Items.Count = 0 Then

            lblMessage.Text = "No active Transportation sections found."
            Return

        End If

        If ddlMonth.Items.Count = 0 OrElse ddlYear.Items.Count = 0 Then

            Return

        End If

        Dim sectionId As Integer = GetSectionID()

        If sectionId <= 0 Then

            lblMessage.Text = "Please select a section."
            Return

        End If

        Dim monthStart As DateTime = GetSelectedMonthStart()
        Dim monthEnd As DateTime = monthStart.AddMonths(1)
        Dim daysInMonth As Integer = DateTime.DaysInMonth(monthStart.Year, monthStart.Month)

        Dim staff As DataTable = GetSectionStaff(sectionId)
        Dim schedule As DataTable = GetMonthlySchedule(sectionId, monthStart, monthEnd)
        Dim approvedOT As New Dictionary(Of String,String)(StringComparer.OrdinalIgnoreCase)
        Dim pending As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        Dim amended As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        Dim approvedOldShifts As New Dictionary(Of String,String)(StringComparer.OrdinalIgnoreCase)
        Dim sickCertificates As New Dictionary(Of String,Integer)(StringComparer.OrdinalIgnoreCase)
        Dim trainingNotes As New Dictionary(Of String,String)(StringComparer.OrdinalIgnoreCase)
        Dim contextRequests As New Dictionary(Of String, List(Of RosterContextRequest))(StringComparer.OrdinalIgnoreCase)
        Dim canRecallApproved As Boolean = CanApprove()
        Dim canSubmitAmendment As Boolean = CanAmend()
        Dim userID As Integer = CurrentUserID()
        Dim serializer As New JavaScriptSerializer()
        Using con As New SqlConnection(conStr)
            Using cmd As New SqlCommand("SELECT a.StaffID,a.CoveringStaffID,a.WorkDate,a.Status,a.AmendmentType,a.CoverageStart,a.CoverageEnd,oldst.ShiftCode AS OriginalShift,a.AmendmentID,a.AttachmentStoredName,a.Reason,a.RequestedByUserID FROM TransportationRosterAmendment a LEFT JOIN TransportationShiftTypes oldst ON oldst.ShiftTypeID=a.OldShiftTypeID JOIN TransportationStaff st ON st.StaffID=a.StaffID WHERE st.SectionID=@Section AND a.WorkDate>=@From AND a.WorkDate<@To AND a.Status IN ('Pending','Approved')",con)
                cmd.Parameters.Add("@Section",SqlDbType.Int).Value=sectionId
                cmd.Parameters.Add("@From",SqlDbType.Date).Value=monthStart
                cmd.Parameters.Add("@To",SqlDbType.Date).Value=monthEnd
                con.Open()
                Using reader As SqlDataReader=cmd.ExecuteReader()
                    While reader.Read()
                        Dim dayKey As String=Convert.ToDateTime(reader("WorkDate")).ToString("yyyyMMdd",CultureInfo.InvariantCulture)
                        Dim status As String=Convert.ToString(reader("Status"))
                        ' All active amendments attached to the original staff/day.
                        Dim contextKey As String = Convert.ToString(reader("StaffID")) & "_" & dayKey
                        Dim req As New RosterContextRequest()
                        req.id = Convert.ToInt32(reader("AmendmentID"))
                        req.kind = Convert.ToString(reader("AmendmentType"))
                        req.status = Convert.ToString(reader("Status"))
                        req.requestedBy = If(reader.IsDBNull(reader.GetOrdinal("RequestedByUserID")), 0, Convert.ToInt32(reader("RequestedByUserID")))
                        req.canWithdraw = (req.status = "Pending" AndAlso req.requestedBy = userID AndAlso Not canRecallApproved)
                        req.canRecall = canRecallApproved
                        If Not contextRequests.ContainsKey(contextKey) Then contextRequests.Add(contextKey, New List(Of RosterContextRequest)())
                        contextRequests(contextKey).Add(req)

                        If status="Pending" Then
                            pending.Add(Convert.ToString(reader("StaffID")) & "_" & dayKey)
                        ElseIf status="Approved" AndAlso Convert.ToString(reader("AmendmentType"))<>"OvertimeCoverage" Then
                            Dim amendedKey As String = Convert.ToString(reader("StaffID")) & "_" & dayKey
                            amended.Add(amendedKey)
                            If Convert.ToString(reader("AmendmentType")) = "SickLeave" AndAlso Not reader.IsDBNull(reader.GetOrdinal("AttachmentStoredName")) Then sickCertificates(amendedKey) = Convert.ToInt32(reader("AmendmentID"))
                            If Convert.ToString(reader("AmendmentType")) = "Training" AndAlso Not reader.IsDBNull(reader.GetOrdinal("Reason")) Then
                                Dim noteText As String = Convert.ToString(reader("Reason"))
                                Const prefix As String = "Training Type: "
                                If noteText.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) Then
                                    Dim firstLine As String = noteText.Substring(prefix.Length).Split(New String() {vbCrLf, vbLf, vbCr}, StringSplitOptions.None)(0).Trim()
                                    If firstLine <> "" Then trainingNotes(amendedKey) = firstLine
                                End If
                            End If
                            If Not reader.IsDBNull(reader.GetOrdinal("OriginalShift")) AndAlso Not approvedOldShifts.ContainsKey(amendedKey) Then
                                approvedOldShifts.Add(amendedKey, Convert.ToString(reader("OriginalShift")).Trim())
                            End If
                        End If
                        If status="Approved" AndAlso (Convert.ToString(reader("AmendmentType"))="OvertimeCoverage" OrElse Convert.ToString(reader("AmendmentType"))="AnnualLeave" OrElse Convert.ToString(reader("AmendmentType"))="SickLeave" OrElse Convert.ToString(reader("AmendmentType"))="Compensatory Leave" OrElse Convert.ToString(reader("AmendmentType"))="Training") AndAlso Not reader.IsDBNull(reader.GetOrdinal("CoveringStaffID")) Then
                            Dim key As String=Convert.ToString(reader("CoveringStaffID")) & "_" & dayKey
                            Dim hours As String=Convert.ToDateTime(reader("CoverageStart")).ToString("HH:mm") & "-" & Convert.ToDateTime(reader("CoverageEnd")).ToString("HH:mm")
                            If approvedOT.ContainsKey(key) Then
                                approvedOT(key)=approvedOT(key) & ", " & hours
                            Else
                                approvedOT.Add(key,hours)
                            End If
                        End If
                    End While
                End Using
            End Using
        End Using

        lblScheduleTitle.Text = Server.HtmlEncode(ddlSection.SelectedItem.Text)
        lblScheduleMonth.Text = monthStart.ToString("MMMM yyyy", CultureInfo.InvariantCulture)

        If staff.Rows.Count = 0 Then

            lblMessage.Text = "No active employees found for this section."
            Return

        End If

        Dim table As New Table()

        table.ID = "tblPublishedSchedule"
        table.CssClass = "scheduleTable"

        Dim headerRow As New TableHeaderRow()

        Dim dateHeader As New TableHeaderCell()

        dateHeader.Text = "Date"
        dateHeader.CssClass = "dateHeader"

        headerRow.Cells.Add(dateHeader)

        For Each staffRow As DataRow In staff.Rows

            Dim employeeHeader As New TableHeaderCell()

            employeeHeader.Text = "<span class=""employeeName"">" & Server.HtmlEncode(GetDisplayName(Convert.ToString(staffRow("EmployeeName")))) & "</span>" & _
                                  "<span class=""employeeId"">" & Server.HtmlEncode(Convert.ToString(staffRow("EmployeeID"))) & "</span>"
            employeeHeader.Attributes("data-staff-id") = Convert.ToString(staffRow("StaffID"))
            employeeHeader.Attributes("onclick") = "return selectScheduleColumn(this);"
            If CanViewSectionBalances() Then
                employeeHeader.CssClass = "staffLeaveHeader"
                employeeHeader.Attributes("ondblclick") = "return openEmployeeLeaveBalance(this);"
                employeeHeader.Attributes("title") = "Double-click for annual leave balance and absence history"
            End If

            headerRow.Cells.Add(employeeHeader)

        Next

        table.Rows.Add(headerRow)

        Dim dayNumber As Integer

        For dayNumber = 1 To daysInMonth

            Dim workDate As New DateTime(monthStart.Year, monthStart.Month, dayNumber)

            Dim row As New TableRow()

            If workDate.DayOfWeek = DayOfWeek.Saturday Then

                row.CssClass = "weekEnd"

            End If

            Dim dateCell As New TableCell()

            dateCell.CssClass = "dateCell"
            dateCell.Text = Server.HtmlEncode(workDate.ToString("dddd, dd/MM/yyyy", CultureInfo.InvariantCulture))
            dateCell.Attributes("data-row-index") = dayNumber.ToString()
            dateCell.Attributes("onclick") = "return selectScheduleRow(this);"

            row.Cells.Add(dateCell)

            For Each staffRow As DataRow In staff.Rows

                Dim staffId As Integer = Convert.ToInt32(staffRow("StaffID"))
                Dim shiftCode As String = GetShiftCode(schedule, staffId, workDate)

                Dim shiftCell As New TableCell()

                shiftCell.CssClass = "shiftCell"
                shiftCell.Attributes("data-row-index") = dayNumber.ToString()
                shiftCell.Attributes("data-staff-id") = staffId.ToString()
                shiftCell.Attributes("onclick") = "return selectScheduleCell(this);"
                shiftCell.Attributes("data-work-date") = workDate.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
                Dim markerKey As String=staffId.ToString() & "_" & workDate.ToString("yyyyMMdd",CultureInfo.InvariantCulture)
                Dim requestsForDay As List(Of RosterContextRequest) = Nothing
                If contextRequests.ContainsKey(markerKey) Then requestsForDay = contextRequests(markerKey)
                Dim ownPending As Boolean = False
                If requestsForDay IsNot Nothing Then
                    For Each request As RosterContextRequest In requestsForDay
                        If request.status = "Pending" AndAlso request.requestedBy = userID Then ownPending = True
                    Next
                End If
                If canSubmitAmendment OrElse canRecallApproved OrElse ownPending Then
                    shiftCell.Attributes("oncontextmenu") = "return rosterContext(event);"
                    shiftCell.Attributes("data-can-amend") = If(canSubmitAmendment, "1", "0")
                    shiftCell.Attributes("data-amend-requests") = serializer.Serialize(If(requestsForDay, New List(Of RosterContextRequest)()))
                End If
                If amended.Contains(markerKey) AndAlso (shiftCode = "AL" OrElse shiftCode = "SL" OrElse shiftCode = "CL" OrElse shiftCode = "TR") Then
                    Dim leaveName As String = If(shiftCode = "AL", "Annual Leave", If(shiftCode = "SL", "Sick Leave", If(shiftCode = "CL", "Compensatory Leave", "Training")))
                    Dim originalShift As String = ""
                    If approvedOldShifts.ContainsKey(markerKey) Then originalShift = approvedOldShifts(markerKey)
                    shiftCell.Text = If(originalShift <> "", "<div style='text-decoration:line-through;color:#888;font-size:11px' title='Original shift'>" & Server.HtmlEncode(originalShift) & "</div>", "") & _
                                     "<div style='font-weight:bold'>" & leaveName & "</div>"
                Else
                    shiftCell.Text = Server.HtmlEncode(If(shiftCode = "CL", "Compensatory Leave", If(shiftCode = "TR", "Training", shiftCode)))
                End If
                If shiftCode = "TR" AndAlso trainingNotes.ContainsKey(markerKey) Then
                    shiftCell.Text &= "<div style='font-size:10px;color:#334155' title='Training type'>" & Server.HtmlEncode(trainingNotes(markerKey)) & "</div>"
                End If
                If shiftCode = "SL" AndAlso CanApprove() AndAlso sickCertificates.ContainsKey(markerKey) Then
                    Dim certificateUrl As String = ResolveUrl(Request.AppRelativeCurrentExecutionFilePath) &
                        "?certificate=" & sickCertificates(markerKey).ToString(CultureInfo.InvariantCulture)
                    shiftCell.Text &= "<div><a href='" & System.Web.HttpUtility.HtmlAttributeEncode(certificateUrl) &
                        "' target='_blank' rel='noopener noreferrer' onclick='event.stopPropagation();' " &
                        "style='font-size:10px;color:#0066aa;text-decoration:underline'>View / Download Certificate</a></div>"
                End If
                If approvedOT.ContainsKey(markerKey) Then
                    shiftCell.Text &= "<div style='font-size:11px;color:#075985;font-weight:bold;background:#dbeafe;border-radius:4px;padding:3px' title='Approved overtime coverage'>Overtime: " & Server.HtmlEncode(approvedOT(markerKey)) & "</div>"
                    shiftCell.Style("box-shadow") = "inset 0 0 0 3px #0284c7"
                End If
                If pending.Contains(markerKey) Then shiftCell.Text &= "<div class='amendPendingMarker' title='Pending manager approval'>Pending Approval</div>"
                If amended.Contains(markerKey) Then shiftCell.Text &= "<div class='amendApprovedMarker' title='Approved schedule amendment — see Amendment Log'>Amended</div>"

                If shiftCode = "A" Then

                    shiftCell.CssClass = shiftCell.CssClass & " shiftA"

                ElseIf shiftCode = "B" Then

                    shiftCell.CssClass = shiftCell.CssClass & " shiftB"

                ElseIf shiftCode = "OFF" Then

                    shiftCell.CssClass = shiftCell.CssClass & " shiftOFF"

                End If

                row.Cells.Add(shiftCell)

            Next

            table.Rows.Add(row)

        Next

        phSchedule.Controls.Add(table)

        If schedule.Rows.Count = 0 Then

            lblMessage.Text = "No schedule has been entered for this section and month."

        End If

    End Sub

    ' Close the employee popup and forget its ID whenever schedule filters change.
    ' The hidden ID remains intact on an explicit Save Balance postback.
    Private Sub ResetLeaveSummaryForScheduleNavigation()
        pnlLeaveSummary.Visible = False
        hfLeaveStaffID.Value = ""
        hfLeaveYear.Value = ""
        lblLeaveFeedback.Text = ""
    End Sub

    ' Reloads schedule after section change.
    Protected Sub ddlSection_SelectedIndexChanged(ByVal sender As Object, ByVal e As EventArgs)


        ResetLeaveSummaryForScheduleNavigation()
        BuildSchedule()
        BindAmendmentFields()
        BindPendingApprovals()

    End Sub

    ' Reloads schedule after month change.
    Protected Sub ddlMonth_SelectedIndexChanged(ByVal sender As Object, ByVal e As EventArgs)


        ResetLeaveSummaryForScheduleNavigation()
        BuildSchedule()

    End Sub

    ' Reloads schedule after year change.
    Protected Sub ddlYear_SelectedIndexChanged(ByVal sender As Object, ByVal e As EventArgs)


        ResetLeaveSummaryForScheduleNavigation()
        BuildSchedule()

    End Sub

    ' Reloads the selected schedule.
    Protected Sub btnLoad_Click(ByVal sender As Object, ByVal e As EventArgs)


        ResetLeaveSummaryForScheduleNavigation()
        BuildSchedule()

    End Sub


    Private Function CurrentUserID() As Integer
        Dim id As Integer = 0
        Integer.TryParse(Convert.ToString(Session("UserID")), id)
        Return id
    End Function

    Private Function HasRosterGrant(ByVal fieldName As String) As Boolean
        If IsAdminUser() Then Return True
        If CurrentUserID() <= 0 Then Return False
        If fieldName <> "RosterViewAccess" AndAlso fieldName <> "RosterAmendAccess" AndAlso fieldName <> "RosterApproveAccess" AndAlso fieldName <> "RosterLogAccess" Then Return False
        Using con As New SqlConnection(conStr)
            Using cmd As New SqlCommand("SELECT ISNULL(" & fieldName & ",0) FROM dbo.userr WHERE ID=@ID", con)
                cmd.Parameters.Add("@ID", SqlDbType.Int).Value = CurrentUserID()
                con.Open()
                Return Convert.ToBoolean(cmd.ExecuteScalar())
            End Using
        End Using
    End Function

    Protected Function CanAmend() As Boolean
        Return HasRosterGrant("RosterAmendAccess")
    End Function

    Protected Function CanApprove() As Boolean
        Return HasRosterGrant("RosterApproveAccess")
    End Function

    Protected Function CanViewAmendmentLog() As Boolean
        Return HasRosterGrant("RosterLogAccess")
    End Function
    ' Approving managers must see the amendment log to recall a request.
    Protected Function CanAccessAmendmentLog() As Boolean
        Return CanViewAmendmentLog() OrElse CanApprove()
    End Function
    Private _managerMayRecall As Boolean = False
    Protected Sub gvAmendmentLog_RowDataBound(ByVal sender As Object, ByVal e As GridViewRowEventArgs)
        If e.Row.RowType <> DataControlRowType.DataRow Then Return
        Dim action As LinkButton = TryCast(e.Row.FindControl("lnkRecallAmendment"), LinkButton)
        If action Is Nothing Then Return
        Dim data As DataRowView = TryCast(e.Row.DataItem, DataRowView)
        If data Is Nothing Then
            action.Visible = False
            Return
        End If
        Dim status As String = Convert.ToString(data("Status")).Trim()
        action.Visible = _managerMayRecall AndAlso (status = "Approved" OrElse status = "Pending")
    End Sub

    Private Sub LoadAmendmentPermissions()
        pnlAmend.Visible = CanAmend()
        pnlApprovals.Visible = CanApprove()
        pnlAmendmentLog.Visible = CanAccessAmendmentLog()
    End Sub

    Private Sub BindAmendmentFields()
        If Not CanAmend() Then Return
        Dim staff As DataTable = GetSectionStaff(GetSectionID())
        ddlAmendStaff.Items.Clear()
        ddlOtherStaff.Items.Clear()
        ddlOtherStaff.Items.Add(New ListItem("-- Select employee --", ""))
        For Each dr As DataRow In staff.Rows
            Dim id As String = Convert.ToString(dr("StaffID"))
            Dim label As String = Convert.ToString(dr("EmployeeID")) & " - " & Convert.ToString(dr("EmployeeName"))
            ddlAmendStaff.Items.Add(New ListItem(label, id))
            ddlOtherStaff.Items.Add(New ListItem(label, id))
        Next
        ddlNewShift.Items.Clear()
        Using con As New SqlConnection(conStr)
            Using cmd As New SqlCommand("SELECT ShiftTypeID,ShiftCode FROM TransportationShiftTypes WHERE IsActive=1 ORDER BY DisplayOrder,ShiftCode", con)
                con.Open()
                Using rd As SqlDataReader = cmd.ExecuteReader()
                    While rd.Read()
                        ddlNewShift.Items.Add(New ListItem(Convert.ToString(rd("ShiftCode")), Convert.ToString(rd("ShiftTypeID"))))
                    End While
                End Using
            End Using
        End Using
    End Sub

    Private Function ParseDate(ByVal value As String) As DateTime
        Dim result As DateTime
        If Not DateTime.TryParseExact(value.Trim(), "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, result) Then
            Throw New ApplicationException("Use date format dd/MM/yyyy.")
        End If
        Return result.Date
    End Function

    Private Function ParseDateTime(ByVal value As String) As DateTime
        Dim result As DateTime
        If Not DateTime.TryParseExact(value.Trim(), "dd/MM/yyyy HH:mm", CultureInfo.InvariantCulture, DateTimeStyles.None, result) Then
            Throw New ApplicationException("Use coverage format dd/MM/yyyy HH:mm.")
        End If
        Return result
    End Function

    Private Sub VerifyStaff(ByVal con As SqlConnection, ByVal tran As SqlTransaction, ByVal staffId As Integer)
        Using cmd As New SqlCommand("SELECT COUNT(*) FROM TransportationStaff WHERE StaffID=@ID AND SectionID=@Section AND IsActive=1", con, tran)
            cmd.Parameters.Add("@ID", SqlDbType.Int).Value = staffId
            cmd.Parameters.Add("@Section", SqlDbType.Int).Value = GetSectionID()
            If Convert.ToInt32(cmd.ExecuteScalar()) <> 1 Then Throw New ApplicationException("Employee does not belong to the selected section.")
        End Using
    End Sub

    Private Function ExistingShift(ByVal con As SqlConnection, ByVal tran As SqlTransaction, ByVal staffId As Integer, ByVal day As DateTime) As Object
        Using cmd As New SqlCommand("SELECT ShiftTypeID FROM TransportationSchedule WITH (UPDLOCK,HOLDLOCK) WHERE StaffID=@Staff AND WorkDate=@Day", con, tran)
            cmd.Parameters.Add("@Staff", SqlDbType.Int).Value = staffId
            cmd.Parameters.Add("@Day", SqlDbType.Date).Value = day.Date
            Dim value As Object = cmd.ExecuteScalar()
            Return If(value Is Nothing OrElse value Is DBNull.Value, CType(DBNull.Value,Object), value)
        End Using
    End Function

    Private Function ShiftIdForCode(ByVal con As SqlConnection, ByVal tran As SqlTransaction, ByVal code As String) As Integer
        Using cmd As New SqlCommand("SELECT TOP 1 ShiftTypeID FROM TransportationShiftTypes WHERE UPPER(LTRIM(RTRIM(ShiftCode)))=@Code AND IsActive=1", con, tran)
            cmd.Parameters.Add("@Code", SqlDbType.VarChar, 20).Value = code.ToUpperInvariant()
            Dim obj As Object = cmd.ExecuteScalar()
            If obj Is Nothing Then Throw New ApplicationException("Shift type '" & code & "' is missing. Run the setup SQL first.")
            Return Convert.ToInt32(obj)
        End Using
    End Function

    Private Class CoverageInput
        Public Property Day As String
        Public Property StaffID As Integer
        Public Property Start As String
        Public Property [End] As String
    End Class

    Private Function ReadCoverageInputs() As Dictionary(Of DateTime,CoverageInput)
        Dim entries As New Dictionary(Of DateTime,CoverageInput)()
        Dim raw As String=hfLeaveCoverage.Value
        If String.IsNullOrWhiteSpace(raw) Then Throw New ApplicationException("Daily overtime coverage is required. Complete the coverage table.")
        Dim parsed As List(Of CoverageInput)=New JavaScriptSerializer().Deserialize(Of List(Of CoverageInput))(raw)
        If parsed Is Nothing OrElse parsed.Count>61 Then Throw New ApplicationException("Invalid daily coverage data.")
        For Each item As CoverageInput In parsed
            Dim d As DateTime=ParseDate(item.Day)
            If entries.ContainsKey(d) Then Throw New ApplicationException("Duplicate coverage date.")
            entries.Add(d,item)
        Next
        Return entries
    End Function

    Protected Sub btnSubmitAmend_Click(ByVal sender As Object, ByVal e As EventArgs)
        hfActiveScheduleTab.Value = "amend"
        Try
            If Not CanAmend() Then Throw New UnauthorizedAccessException("Roster amendment permission required.")
            Dim staffId As Integer = Convert.ToInt32(ddlAmendStaff.SelectedValue)
            Dim day As DateTime = ParseDate(txtAmendDate.Text)
            Dim kind As String = ddlAmendType.SelectedValue
            Dim permittedTypes As String() = {"AnnualLeave", "Compensatory Leave", "SickLeave", "Training", "ShiftChange", "ShiftSwap", "OvertimeCoverage"}
            If Not permittedTypes.Contains(kind) Then Throw New ApplicationException("Invalid amendment type.")
            ' Keep the mandatory training note in the existing Reason field so managers
            ' can read it in Approvals / Amendment Log without a new SQL column.
            Dim amendmentReason As String = Convert.ToString(txtReason.Text).Trim()
            If kind = "Training" Then
                Dim trainingType As String = Convert.ToString(txtTrainingType.Text).Trim()
                If trainingType = "" Then Throw New ApplicationException("Training Type / Course Name is required.")
                If trainingType.Length > 200 Then Throw New ApplicationException("Training Type cannot exceed 200 characters.")
                If trainingType.Contains(vbCr) OrElse trainingType.Contains(vbLf) Then Throw New ApplicationException("Training Type must be entered on one line.")
                amendmentReason = "Training Type: " & trainingType & If(amendmentReason <> "", vbCrLf & "Remarks: " & amendmentReason, "")
            End If
            If amendmentReason.Length > 1000 Then Throw New ApplicationException("Reason / training note cannot exceed 1000 characters in total.")
            Dim endDay As DateTime = day
            If kind = "AnnualLeave" OrElse kind = "SickLeave" OrElse kind = "Compensatory Leave" OrElse kind = "Training" Then
                If txtAmendEnd.Text.Trim() <> "" Then endDay = ParseDate(txtAmendEnd.Text)
                If endDay < day OrElse (endDay-day).Days > 60 Then Throw New ApplicationException("Leave or Training period must be 1–61 days.")
            End If
            Dim other As Integer = 0
            If kind = "ShiftSwap" OrElse kind = "OvertimeCoverage" Then
                If Not Integer.TryParse(ddlOtherStaff.SelectedValue, other) OrElse other = staffId Then Throw New ApplicationException("Select a different covering/swap employee.")
            End If
            Dim coverageStart As DateTime = DateTime.MinValue, coverageEnd As DateTime = DateTime.MinValue
            If kind = "OvertimeCoverage" Then
                coverageStart = ParseDateTime(txtCoverageStart.Text)
                coverageEnd = ParseDateTime(txtCoverageEnd.Text)
                If coverageStart.Date <> day OrElse coverageEnd <= coverageStart OrElse (coverageEnd-coverageStart).TotalHours > 24 Then Throw New ApplicationException("Coverage must start on the selected date and last no more than 24 hours.")
            End If
            Dim certificateName As String = Nothing, storedName As String = Nothing, mime As String = Nothing, size As Integer = 0
            Dim certificateBytes As Byte() = Nothing
            If kind = "SickLeave" Then
                If Not fuCertificate.HasFile Then Throw New ApplicationException("Medical certificate is mandatory for sick leave.")
                size = fuCertificate.PostedFile.ContentLength
                If size <= 0 OrElse size > 5*1024*1024 Then Throw New ApplicationException("Medical certificate must be no larger than 5 MB.")
                certificateName = System.IO.Path.GetFileName(fuCertificate.FileName)
                Dim ext As String = System.IO.Path.GetExtension(certificateName).ToLowerInvariant()
                If ext <> ".pdf" AndAlso ext <> ".jpg" AndAlso ext <> ".jpeg" AndAlso ext <> ".png" Then Throw New ApplicationException("Only PDF, JPG or PNG certificates are accepted.")
                ' Read the validated upload once before storing it with the amendment.
                Using buffer As New MemoryStream()
                    Dim input As Stream = fuCertificate.PostedFile.InputStream
                    If input.CanSeek Then input.Position = 0
                    Dim chunk(8191) As Byte
                    Dim count As Integer = input.Read(chunk, 0, chunk.Length)
                    While count > 0
                        buffer.Write(chunk, 0, count)
                        If buffer.Length > 5L * 1024L * 1024L Then Throw New ApplicationException("Medical certificate must be no larger than 5 MB.")
                        count = input.Read(chunk, 0, chunk.Length)
                    End While
                    certificateBytes = buffer.ToArray()
                End Using
                If certificateBytes.Length < 4 Then Throw New ApplicationException("Invalid or empty medical certificate.")
                Dim valid As Boolean = (ext = ".pdf" AndAlso certificateBytes(0) = 37 AndAlso certificateBytes(1) = 80 AndAlso certificateBytes(2) = 68 AndAlso certificateBytes(3) = 70) OrElse ((ext = ".jpg" OrElse ext = ".jpeg") AndAlso certificateBytes(0) = 255 AndAlso certificateBytes(1) = 216 AndAlso certificateBytes(2) = 255) OrElse (ext = ".png" AndAlso certificateBytes.Length >= 8 AndAlso certificateBytes(0) = 137 AndAlso certificateBytes(1) = 80 AndAlso certificateBytes(2) = 78 AndAlso certificateBytes(3) = 71)
                If Not valid Then Throw New ApplicationException("Attachment content does not match its file type.")
                storedName = Guid.NewGuid().ToString("N") & ext
                mime = If(ext = ".pdf", "application/pdf", If(ext = ".png", "image/png", "image/jpeg"))
                size = certificateBytes.Length
            End If
            Dim dailyCoverage As Dictionary(Of DateTime,CoverageInput)=Nothing
            If kind="AnnualLeave" OrElse kind="SickLeave" OrElse kind="Compensatory Leave" OrElse kind="Training" Then dailyCoverage=ReadCoverageInputs()
            Dim groupId As Guid = Guid.NewGuid()
            Try
                Using con As New SqlConnection(conStr)
                    con.Open()
                    Using tran As SqlTransaction = con.BeginTransaction(IsolationLevel.Serializable)
                        Try
                            VerifyStaff(con,tran,staffId)
                            If other > 0 Then VerifyStaff(con,tran,other)
                            If storedName IsNot Nothing Then
                                Using attachmentCmd As New SqlCommand("INSERT INTO dbo.TransportationRosterAmendmentFiles (StoredName,OriginalName,ContentType,SizeBytes,FileContent) VALUES (@StoredName,@OriginalName,@ContentType,@SizeBytes,@FileContent)",con,tran)
                                    attachmentCmd.Parameters.Add("@StoredName",SqlDbType.NVarChar,260).Value=storedName
                                    attachmentCmd.Parameters.Add("@OriginalName",SqlDbType.NVarChar,260).Value=certificateName
                                    attachmentCmd.Parameters.Add("@ContentType",SqlDbType.VarChar,80).Value=mime
                                    attachmentCmd.Parameters.Add("@SizeBytes",SqlDbType.Int).Value=size
                                    attachmentCmd.Parameters.Add("@FileContent",SqlDbType.VarBinary,-1).Value=certificateBytes
                                    attachmentCmd.ExecuteNonQuery()
                                End Using
                            End If
                            Dim firstDay As DateTime = day
                            While firstDay <= endDay
                                Dim oldShift As Object = ExistingShift(con,tran,staffId,firstDay)
                                Using checkCmd As New SqlCommand("SELECT COUNT(*) FROM TransportationRosterAmendment WITH (UPDLOCK,HOLDLOCK) WHERE StaffID=@Staff AND WorkDate=@Day AND Status='Pending' AND AmendmentType<>'OvertimeCoverage'",con,tran)
                                    checkCmd.Parameters.Add("@Staff",SqlDbType.Int).Value=staffId
                                    checkCmd.Parameters.Add("@Day",SqlDbType.Date).Value=firstDay
                                    If kind<>"OvertimeCoverage" AndAlso Convert.ToInt32(checkCmd.ExecuteScalar())>0 Then Throw New ApplicationException("There is already a pending amendment for " & firstDay.ToString("dd/MM/yyyy") & ".")
                                End Using
                                Dim dayCover As Integer=0
                                Dim dayCoverStart As Object=DBNull.Value, dayCoverEnd As Object=DBNull.Value
                                If dailyCoverage IsNot Nothing Then
                                    If Not dailyCoverage.ContainsKey(firstDay) Then Throw New ApplicationException("Missing coverage entry for " & firstDay.ToString("dd/MM/yyyy") & ".")
                                    Dim entry As CoverageInput=dailyCoverage(firstDay)
                                    Dim shiftCode As String=""
                                    If oldShift IsNot DBNull.Value Then
                                        Using sc As New SqlCommand("SELECT UPPER(LTRIM(RTRIM(ShiftCode))) FROM TransportationShiftTypes WHERE ShiftTypeID=@Shift",con,tran)
                                            sc.Parameters.Add("@Shift",SqlDbType.Int).Value=Convert.ToInt32(oldShift)
                                            shiftCode=Convert.ToString(sc.ExecuteScalar())
                                        End Using
                                    End If
                                    If shiftCode="A" OrElse shiftCode="B" Then
                                        If entry.StaffID>0 Then
                                        If entry.StaffID=staffId Then Throw New ApplicationException("Covering employee must be different for " & firstDay.ToString("dd/MM/yyyy") & ".")
                                        VerifyStaff(con,tran,entry.StaffID)
                                        Dim fromTime As TimeSpan, toTime As TimeSpan
                                        If Not TimeSpan.TryParseExact(entry.Start,"hh\:mm",CultureInfo.InvariantCulture,fromTime) OrElse Not TimeSpan.TryParseExact(entry.End,"hh\:mm",CultureInfo.InvariantCulture,toTime) Then Throw New ApplicationException("Invalid overtime time on " & firstDay.ToString("dd/MM/yyyy") & ".")
                                        Dim fromDate As DateTime=firstDay.Add(fromTime),toDate As DateTime=firstDay.Add(toTime)
                                        If toDate<=fromDate Then toDate=toDate.AddDays(1)
                                        If (toDate-fromDate).TotalHours>24 Then Throw New ApplicationException("Overtime exceeds 24 hours.")
                                        dayCover=entry.StaffID : dayCoverStart=fromDate : dayCoverEnd=toDate
                                        ElseIf Not String.IsNullOrWhiteSpace(entry.Start) OrElse Not String.IsNullOrWhiteSpace(entry.End) Then
                                            Throw New ApplicationException("Select a covering employee when entering coverage hours for " & firstDay.ToString("dd/MM/yyyy") & ".")
                                        End If
                                    End If
                                End If
                                Dim newShift As Object = DBNull.Value
                                If kind="AnnualLeave" Then newShift = ShiftIdForCode(con,tran,"AL")
                                If kind="SickLeave" Then newShift = ShiftIdForCode(con,tran,"SL")
                                If kind="Compensatory Leave" Then newShift = ShiftIdForCode(con,tran,"CL")
                                If kind="Training" Then newShift = ShiftIdForCode(con,tran,"TR")
                                If kind="ShiftChange" Then newShift = Convert.ToInt32(ddlNewShift.SelectedValue)
                                If kind="ShiftSwap" Then
                                    If oldShift Is DBNull.Value Then Throw New ApplicationException("Both employees must have assigned shifts for a swap.")
                                    newShift = ExistingShift(con,tran,other,firstDay)
                                    If newShift Is DBNull.Value Then Throw New ApplicationException("Both employees must have assigned shifts for a swap.")
                                End If
                                Using cmd As New SqlCommand("INSERT INTO dbo.TransportationRosterAmendment (RequestGroup,StaffID,WorkDate,AmendmentType,Status,OldShiftTypeID,NewShiftTypeID,CoveringStaffID,CoverageStart,CoverageEnd,Reason,AttachmentOriginalName,AttachmentStoredName,AttachmentContentType,AttachmentSizeBytes,RequestedByUserID) VALUES (@Group,@Staff,@Day,@Type,'Pending',@Old,@New,@Other,@Start,@End,@Reason,@Original,@Stored,@Mime,@Size,@User)",con,tran)
                                    cmd.Parameters.Add("@Group",SqlDbType.UniqueIdentifier).Value=groupId
                                    cmd.Parameters.Add("@Staff",SqlDbType.Int).Value=staffId
                                    cmd.Parameters.Add("@Day",SqlDbType.Date).Value=firstDay
                                    cmd.Parameters.Add("@Type",SqlDbType.VarChar,24).Value=kind
                                    cmd.Parameters.Add("@Old",SqlDbType.Int).Value=oldShift
                                    cmd.Parameters.Add("@New",SqlDbType.Int).Value=newShift
                                    cmd.Parameters.Add("@Other",SqlDbType.Int).Value=If(dayCover>0,CType(dayCover,Object),If(other>0,CType(other,Object),DBNull.Value))
                                    cmd.Parameters.Add("@Start",SqlDbType.DateTime2).Value=If(dayCover>0,dayCoverStart,If(kind="OvertimeCoverage",CType(coverageStart,Object),DBNull.Value))
                                    cmd.Parameters.Add("@End",SqlDbType.DateTime2).Value=If(dayCover>0,dayCoverEnd,If(kind="OvertimeCoverage",CType(coverageEnd,Object),DBNull.Value))
                                    cmd.Parameters.Add("@Reason",SqlDbType.NVarChar,1000).Value=If(amendmentReason="",CType(DBNull.Value,Object),CType(amendmentReason,Object))
                                    cmd.Parameters.Add("@Original",SqlDbType.NVarChar,260).Value=If(certificateName Is Nothing,CType(DBNull.Value,Object),certificateName)
                                    cmd.Parameters.Add("@Stored",SqlDbType.NVarChar,260).Value=If(storedName Is Nothing,CType(DBNull.Value,Object),storedName)
                                    cmd.Parameters.Add("@Mime",SqlDbType.VarChar,80).Value=If(mime Is Nothing,CType(DBNull.Value,Object),mime)
                                    cmd.Parameters.Add("@Size",SqlDbType.Int).Value=If(size=0,CType(DBNull.Value,Object),size)
                                    cmd.Parameters.Add("@User",SqlDbType.Int).Value=CurrentUserID()
                                    cmd.ExecuteNonQuery()
                                End Using
                                firstDay=firstDay.AddDays(1)
                            End While
                            tran.Commit()
                        Catch
                            tran.Rollback()
                            Throw
                        End Try
                    End Using
                End Using
            Catch
                Throw
            End Try
            lblAmendMessage.Text=""
            hfActiveScheduleTab.Value="schedule"
            BuildSchedule()
            BindPendingApprovals()
        Catch ex As Exception
            lblAmendMessage.Text=Server.HtmlEncode(ex.Message)
        End Try
    End Sub

    Protected Sub btnFilterLog_Click(ByVal sender As Object, ByVal e As EventArgs)
        hfActiveScheduleTab.Value = "log"
        BindAmendmentLog()
    End Sub

    Protected Sub gvAmendmentLog_RowCommand(ByVal sender As Object, ByVal e As GridViewCommandEventArgs)
        If e.CommandName <> "RollbackAmendment" Then Return
        hfActiveScheduleTab.Value = "log"
        Try
            If Not CanApprove() Then Throw New UnauthorizedAccessException("Manager approval permission required.")
            Dim id As Integer
            If Not Integer.TryParse(Convert.ToString(e.CommandArgument), id) OrElse id <= 0 Then Throw New ApplicationException("Invalid amendment reference.")
            Dim reason As String = txtRollbackReason.Text.Trim()
            If reason.Length = 0 OrElse reason.Length > 1000 Then Throw New ApplicationException("Enter a rollback reason (up to 1000 characters).")
            RollbackAmendment(id, reason)
            lblLogMessage.Text = "Request #" & id.ToString() & " recalled successfully. The action is recorded in the Amendment Log."
            txtRollbackReason.Text = ""
            BuildSchedule()
            BindPendingApprovals()
        Catch ex As Exception
            lblLogMessage.Text = Server.HtmlEncode(ex.Message)
        End Try
        BindAmendmentLog()
    End Sub

    ' Right-click roster action. Client-side controls only collect the request ID;
    ' RollbackAmendment rechecks ownership, section, status and shift safety in SQL.
    Protected Sub lnkRosterRecall_Click(ByVal sender As Object, ByVal e As EventArgs)
        hfActiveScheduleTab.Value = "schedule"
        Try
            If IsSelfServiceOnly() Then Throw New UnauthorizedAccessException("Roster access is required.")
            Dim id As Integer
            If Not Integer.TryParse(hfRosterRecallId.Value, id) OrElse id <= 0 Then Throw New ApplicationException("Select a valid amendment request.")
            Dim reason As String = Convert.ToString(hfRosterRecallReason.Value).Trim()
            If reason.Length = 0 OrElse reason.Length > 1000 Then Throw New ApplicationException("Enter a recall reason (1-1000 characters).")
            RollbackAmendment(id, reason)
            lblRosterRecallMessage.Text = "Request #" & id.ToString(CultureInfo.InvariantCulture) & " withdrawn / recalled successfully. Amendment history has been retained."
            lblRosterRecallMessage.ForeColor = System.Drawing.Color.DarkGreen
            hfRosterRecallId.Value = ""
            hfRosterRecallReason.Value = ""
        Catch ex As Exception
            lblRosterRecallMessage.Text = Server.HtmlEncode(ex.Message)
            lblRosterRecallMessage.ForeColor = System.Drawing.Color.DarkRed
        End Try
        BuildSchedule()
        If CanApprove() Then BindPendingApprovals()
        If CanAccessAmendmentLog() Then BindAmendmentLog()
    End Sub

    Private Sub RollbackAmendment(ByVal id As Integer, ByVal reason As String)
        Using con As New SqlConnection(conStr)
            con.Open()
            Using tran As SqlTransaction = con.BeginTransaction(IsolationLevel.Serializable)
                Try
                    Dim dt As New DataTable()
                    Using cmd As New SqlCommand("SELECT a.* FROM dbo.TransportationRosterAmendment a WITH (UPDLOCK,HOLDLOCK) JOIN dbo.TransportationStaff st ON st.StaffID=a.StaffID WHERE a.AmendmentID=@ID AND st.SectionID=@Section AND a.Status IN ('Approved','Pending')", con, tran)
                        cmd.Parameters.Add("@ID", SqlDbType.Int).Value = id
                        cmd.Parameters.Add("@Section", SqlDbType.Int).Value = GetSectionID()
                        Using da As New SqlDataAdapter(cmd)
                            da.Fill(dt)
                        End Using
                    End Using
                    If dt.Rows.Count <> 1 Then Throw New ApplicationException("Only pending or approved requests from your section can be rolled back.")
                    Dim r As DataRow = dt.Rows(0)
                    Dim staffId As Integer = Convert.ToInt32(r("StaffID"))
                    Dim day As DateTime = Convert.ToDateTime(r("WorkDate"))
                    Dim kind As String = Convert.ToString(r("AmendmentType"))
                    Dim currentStatus As String = Convert.ToString(r("Status"))
                    Dim requestedBy As Integer = If(r("RequestedByUserID") Is DBNull.Value, 0, Convert.ToInt32(r("RequestedByUserID")))
                    If Not IsAllowedSection(GetSectionID()) Then Throw New UnauthorizedAccessException("You cannot recall an amendment outside your assigned section.")
                    If currentStatus = "Pending" Then
                        If Not CanApprove() AndAlso requestedBy <> CurrentUserID() Then Throw New UnauthorizedAccessException("Only the submitter or an authorized manager may withdraw this pending request.")
                    ElseIf currentStatus = "Approved" Then
                        If Not CanApprove() Then Throw New UnauthorizedAccessException("Only an authorized manager may recall an approved request.")
                    Else
                        Throw New ApplicationException("This request is no longer active.")
                    End If
                    If currentStatus="Approved" Then
                        ' Later approved amendments must not be overwritten.
                        Using cmd As New SqlCommand("SELECT COUNT(*) FROM dbo.TransportationRosterAmendment WHERE Status='Approved' AND AmendmentID<>@ID AND WorkDate=@Day AND (StaffID=@Staff OR (@Swap>0 AND StaffID=@Swap)) AND (ReviewedAt>@Reviewed OR (ReviewedAt=@Reviewed AND AmendmentID>@ID))", con, tran)
                            cmd.Parameters.Add("@ID", SqlDbType.Int).Value = id
                            cmd.Parameters.Add("@Day", SqlDbType.Date).Value = day
                            cmd.Parameters.Add("@Staff", SqlDbType.Int).Value = staffId
                            cmd.Parameters.Add("@Swap", SqlDbType.Int).Value = If(kind="ShiftSwap" AndAlso r("CoveringStaffID") IsNot DBNull.Value, Convert.ToInt32(r("CoveringStaffID")), 0)
                            cmd.Parameters.Add("@Reviewed", SqlDbType.DateTime2).Value = Convert.ToDateTime(r("ReviewedAt"))
                            If Convert.ToInt32(cmd.ExecuteScalar()) > 0 Then Throw New ApplicationException("A later approved amendment exists for this date. Roll back the newer amendment first.")
                        End Using
                        If kind <> "OvertimeCoverage" Then
                            Dim actual As Object = ExistingShift(con, tran, staffId, day)
                            If r("NewShiftTypeID") Is DBNull.Value OrElse actual Is DBNull.Value OrElse Convert.ToInt32(actual) <> Convert.ToInt32(r("NewShiftTypeID")) Then Throw New ApplicationException("The published shift no longer matches the approved amendment. Rollback stopped.")
                            If kind = "ShiftSwap" Then
                                Dim other As Integer = Convert.ToInt32(r("CoveringStaffID"))
                                Dim otherShift As Object = ExistingShift(con, tran, other, day)
                                If r("OldShiftTypeID") Is DBNull.Value OrElse otherShift Is DBNull.Value OrElse Convert.ToInt32(otherShift) <> Convert.ToInt32(r("OldShiftTypeID")) Then Throw New ApplicationException("The swap employee's shift has changed. Rollback stopped.")
                                ApplyOfficialShift(con, tran, other, day, Convert.ToInt32(r("NewShiftTypeID")))
                            End If
                            If r("OldShiftTypeID") Is DBNull.Value Then
                                Using cmd As New SqlCommand("DELETE FROM dbo.TransportationSchedule WHERE StaffID=@Staff AND WorkDate=@Day AND ShiftTypeID=@Shift", con, tran)
                                    cmd.Parameters.Add("@Staff", SqlDbType.Int).Value = staffId
                                    cmd.Parameters.Add("@Day", SqlDbType.Date).Value = day
                                    cmd.Parameters.Add("@Shift", SqlDbType.Int).Value = Convert.ToInt32(r("NewShiftTypeID"))
                                    If cmd.ExecuteNonQuery() <> 1 Then Throw New ApplicationException("Could not restore the original empty shift.")
                                End Using
                            Else
                                ApplyOfficialShift(con, tran, staffId, day, Convert.ToInt32(r("OldShiftTypeID")))
                            End If
                        End If
                    End If
                    If currentStatus = "Pending" Then
                        ' Withdrawing a multi-day pending leave/training request withdraws the
                        ' whole RequestGroup, not one day out of the submitted period.
                        Dim affected As Integer = 0
                        If r("RequestGroup") IsNot DBNull.Value Then
                            Dim groupID As Guid = CType(r("RequestGroup"), Guid)
                            Using check As New SqlCommand("SELECT COUNT(*) FROM dbo.TransportationRosterAmendment WITH (UPDLOCK,HOLDLOCK) WHERE RequestGroup=@Group AND StaffID=@Staff AND (Status<>'Pending' OR RequestedByUserID<>@Owner OR RequestedByUserID IS NULL)", con, tran)
                                check.Parameters.Add("@Group", SqlDbType.UniqueIdentifier).Value = groupID
                                check.Parameters.Add("@Staff", SqlDbType.Int).Value = staffId
                                check.Parameters.Add("@Owner", SqlDbType.Int).Value = requestedBy
                                If Convert.ToInt32(check.ExecuteScalar()) > 0 Then Throw New ApplicationException("Some days in this request have already been processed. Ask the manager to review the entire request.")
                            End Using
                            Using cmd As New SqlCommand("UPDATE dbo.TransportationRosterAmendment SET Status='RolledBack',RolledBackByUserID=@By,RolledBackAt=SYSUTCDATETIME(),RollbackReason=@Reason WHERE RequestGroup=@Group AND StaffID=@Staff AND Status='Pending'", con, tran)
                                cmd.Parameters.Add("@By", SqlDbType.Int).Value = CurrentUserID()
                                cmd.Parameters.Add("@Reason", SqlDbType.NVarChar, 1000).Value = reason
                                cmd.Parameters.Add("@Group", SqlDbType.UniqueIdentifier).Value = groupID
                                cmd.Parameters.Add("@Staff", SqlDbType.Int).Value = staffId
                                affected = cmd.ExecuteNonQuery()
                            End Using
                        Else
                            Using cmd As New SqlCommand("UPDATE dbo.TransportationRosterAmendment SET Status='RolledBack',RolledBackByUserID=@By,RolledBackAt=SYSUTCDATETIME(),RollbackReason=@Reason WHERE AmendmentID=@ID AND Status='Pending'", con, tran)
                                cmd.Parameters.Add("@By", SqlDbType.Int).Value = CurrentUserID()
                                cmd.Parameters.Add("@Reason", SqlDbType.NVarChar, 1000).Value = reason
                                cmd.Parameters.Add("@ID", SqlDbType.Int).Value = id
                                affected = cmd.ExecuteNonQuery()
                            End Using
                        End If
                        If affected < 1 Then Throw New ApplicationException("Pending request was not withdrawn.")
                    Else
                        Using cmd As New SqlCommand("UPDATE dbo.TransportationRosterAmendment SET Status='RolledBack',RolledBackByUserID=@By,RolledBackAt=SYSUTCDATETIME(),RollbackReason=@Reason WHERE AmendmentID=@ID AND Status='Approved'",con,tran)
                            cmd.Parameters.Add("@By",SqlDbType.Int).Value=CurrentUserID()
                            cmd.Parameters.Add("@Reason",SqlDbType.NVarChar,1000).Value=reason
                            cmd.Parameters.Add("@ID",SqlDbType.Int).Value=id
                            If cmd.ExecuteNonQuery()<>1 Then Throw New ApplicationException("Rollback status could not be saved.")
                        End Using
                    End If
                    tran.Commit()
                Catch
                    tran.Rollback()
                    Throw
                End Try
            End Using
        End Using
    End Sub

    Private Sub BindAmendmentLog()
        If Not CanAccessAmendmentLog() Then
            gvAmendmentLog.DataSource = Nothing
            gvAmendmentLog.DataBind()
            Return
        End If
        Try
            Dim fromDate As DateTime
            Dim toDate As DateTime
            Dim hasFrom As Boolean = Not String.IsNullOrWhiteSpace(txtLogFrom.Text)
            Dim hasTo As Boolean = Not String.IsNullOrWhiteSpace(txtLogTo.Text)
            If hasFrom AndAlso Not DateTime.TryParseExact(txtLogFrom.Text.Trim(), "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, fromDate) Then Throw New ApplicationException("Invalid From Date. Use dd/MM/yyyy.")
            If hasTo AndAlso Not DateTime.TryParseExact(txtLogTo.Text.Trim(), "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, toDate) Then Throw New ApplicationException("Invalid To Date. Use dd/MM/yyyy.")
            If hasFrom AndAlso hasTo AndAlso fromDate > toDate Then Throw New ApplicationException("From Date must not be after To Date.")
            Dim sql As String = "SELECT TOP (1000) a.AmendmentID, ts.EmployeeName, " & _
                "CONVERT(varchar(10),a.WorkDate,103) AS WorkDateText,a.AmendmentType," & _
                "CASE WHEN oldst.ShiftCode='CL' THEN 'Compensatory Leave' WHEN oldst.ShiftCode='TR' THEN 'Training' ELSE ISNULL(oldst.ShiftCode,'') END AS OldShift, CASE WHEN newst.ShiftCode='CL' THEN 'Compensatory Leave' WHEN newst.ShiftCode='TR' THEN 'Training' ELSE ISNULL(newst.ShiftCode,'') END AS NewShift," & _
                "ISNULL(cover.EmployeeName,'') AS CoveringName,a.Status,a.Reason,a.RequestedByUserID," & _
                "CONVERT(varchar(10),DATEADD(hour,3,a.RequestedAt),103)+' '+CONVERT(varchar(8),DATEADD(hour,3,a.RequestedAt),108) AS RequestedAtText," & _
                "ISNULL(CONVERT(varchar(12),a.ReviewedByUserID),'') AS ReviewedByText," & _
                "CASE WHEN a.ReviewedAt IS NULL THEN '' ELSE CONVERT(varchar(10),DATEADD(hour,3,a.ReviewedAt),103)+' '+CONVERT(varchar(8),DATEADD(hour,3,a.ReviewedAt),108) END AS ReviewedAtText,a.ManagerRemarks," & _
                "CASE WHEN a.RolledBackAt IS NULL THEN '' ELSE CONVERT(varchar(10),DATEADD(hour,3,a.RolledBackAt),103)+' '+CONVERT(varchar(8),DATEADD(hour,3,a.RolledBackAt),108) END AS RolledBackAtText,a.RollbackReason " & _
                "FROM dbo.TransportationRosterAmendment a " & _
                "INNER JOIN dbo.TransportationStaff ts ON ts.StaffID=a.StaffID " & _
                "LEFT JOIN dbo.TransportationStaff cover ON cover.StaffID=a.CoveringStaffID " & _
                "LEFT JOIN dbo.TransportationShiftTypes oldst ON oldst.ShiftTypeID=a.OldShiftTypeID " & _
                "LEFT JOIN dbo.TransportationShiftTypes newst ON newst.ShiftTypeID=a.NewShiftTypeID " & _
                "WHERE ts.SectionID=@Section AND (@From IS NULL OR a.WorkDate>=@From) " & _
                "AND (@To IS NULL OR a.WorkDate<=@To) AND (@Status='' OR a.Status=@Status) " & _
                "ORDER BY a.RequestedAt DESC,a.AmendmentID DESC"
            Dim dt As New DataTable()
            Using con As New SqlConnection(conStr)
                Using cmd As New SqlCommand(sql,con)
                    cmd.Parameters.Add("@Section",SqlDbType.Int).Value=GetSectionID()
                    cmd.Parameters.Add("@From",SqlDbType.Date).Value=If(hasFrom,CType(fromDate.Date,Object),DBNull.Value)
                    cmd.Parameters.Add("@To",SqlDbType.Date).Value=If(hasTo,CType(toDate.Date,Object),DBNull.Value)
                    cmd.Parameters.Add("@Status",SqlDbType.VarChar,12).Value=ddlLogStatus.SelectedValue
                    Using da As New SqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using
                End Using
            End Using
            _managerMayRecall = CanApprove()
            gvAmendmentLog.DataSource=dt
            gvAmendmentLog.DataBind()
        Catch ex As Exception
            lblLogMessage.Text=Server.HtmlEncode(ex.Message)
        End Try
    End Sub

    Private Sub BindPendingApprovals()
        If Not CanApprove() Then Return
        Dim dt As New DataTable()
        Using con As New SqlConnection(conStr)
            Using cmd As New SqlCommand("SELECT a.AmendmentID,ts.EmployeeName,CONVERT(varchar(10),a.WorkDate,103) AS WorkDateText,a.AmendmentType," & _
                "CASE WHEN oldst.ShiftCode='CL' THEN 'Compensatory Leave' WHEN oldst.ShiftCode='TR' THEN 'Training' ELSE ISNULL(oldst.ShiftCode,'') END AS OldShift,CASE WHEN newst.ShiftCode='CL' THEN 'Compensatory Leave' WHEN newst.ShiftCode='TR' THEN 'Training' ELSE ISNULL(newst.ShiftCode,'') END AS NewShift," & _
                "CASE WHEN a.CoverageStart IS NOT NULL AND a.CoverageEnd IS NOT NULL THEN CONVERT(varchar(16),a.CoverageStart,120)+' to '+CONVERT(varchar(16),a.CoverageEnd,120) ELSE '' END AS CoveragePeriod," & _
                "a.RequestedByUserID,CONVERT(varchar(10),DATEADD(hour,3,a.RequestedAt),103)+' '+CONVERT(varchar(8),DATEADD(hour,3,a.RequestedAt),108) AS RequestedAtText," & _
                "ISNULL(cover.EmployeeName,'') AS CoveringName,a.CoveringStaffID,CASE WHEN a.CoverageStart IS NULL THEN '' ELSE CONVERT(varchar(10),a.CoverageStart,103)+' '+CONVERT(varchar(5),a.CoverageStart,108) END AS CoverageStartText,CASE WHEN a.CoverageEnd IS NULL THEN '' ELSE CONVERT(varchar(10),a.CoverageEnd,103)+' '+CONVERT(varchar(5),a.CoverageEnd,108) END AS CoverageEndText,a.Reason,a.AttachmentStoredName " & _
                "FROM dbo.TransportationRosterAmendment a JOIN TransportationStaff ts ON ts.StaffID=a.StaffID " & _
                "LEFT JOIN TransportationStaff cover ON cover.StaffID=a.CoveringStaffID " & _
                "LEFT JOIN dbo.TransportationShiftTypes oldst ON oldst.ShiftTypeID=a.OldShiftTypeID " & _
                "LEFT JOIN dbo.TransportationShiftTypes newst ON newst.ShiftTypeID=a.NewShiftTypeID " & _
                "WHERE a.Status='Pending' AND ts.SectionID=@Section ORDER BY a.RequestedAt,a.AmendmentID",con)
                cmd.Parameters.Add("@Section",SqlDbType.Int).Value=GetSectionID()
                Using da As New SqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using
        gvApprovals.DataSource=dt
        gvApprovals.DataBind()
        lblPendingCount.Text = dt.Rows.Count.ToString(System.Globalization.CultureInfo.InvariantCulture)
    End Sub

    Private Sub ApplyOfficialShift(ByVal con As SqlConnection, ByVal tran As SqlTransaction, ByVal staffId As Integer, ByVal day As DateTime, ByVal newShift As Integer)
        Dim scheduleId As Integer=0
        Using cmd As New SqlCommand("SELECT ScheduleID FROM TransportationSchedule WITH (UPDLOCK,HOLDLOCK) WHERE StaffID=@Staff AND WorkDate=@Day",con,tran)
            cmd.Parameters.Add("@Staff",SqlDbType.Int).Value=staffId
            cmd.Parameters.Add("@Day",SqlDbType.Date).Value=day
            Dim obj As Object=cmd.ExecuteScalar()
            If obj IsNot Nothing Then scheduleId=Convert.ToInt32(obj)
        End Using
        If scheduleId=0 Then
            Using cmd As New SqlCommand("INSERT INTO TransportationSchedule(StaffID,WorkDate,ShiftTypeID,IsManualChange,CreatedBy,CreatedDate) VALUES (@Staff,@Day,@Shift,1,@By,GETDATE()); SELECT CAST(SCOPE_IDENTITY() AS int)",con,tran)
                cmd.Parameters.Add("@Staff",SqlDbType.Int).Value=staffId
                cmd.Parameters.Add("@Day",SqlDbType.Date).Value=day
                cmd.Parameters.Add("@Shift",SqlDbType.Int).Value=newShift
                cmd.Parameters.Add("@By",SqlDbType.NVarChar,100).Value=Convert.ToString(CurrentUserID())
                scheduleId=Convert.ToInt32(cmd.ExecuteScalar())
            End Using
        Else
            Using cmd As New SqlCommand("UPDATE TransportationSchedule SET ShiftTypeID=@Shift,IsManualChange=1,ModifiedBy=@By,ModifiedDate=GETDATE() WHERE ScheduleID=@ID",con,tran)
                cmd.Parameters.Add("@Shift",SqlDbType.Int).Value=newShift
                cmd.Parameters.Add("@By",SqlDbType.NVarChar,100).Value=Convert.ToString(CurrentUserID())
                cmd.Parameters.Add("@ID",SqlDbType.Int).Value=scheduleId
                cmd.ExecuteNonQuery()
            End Using
        End If
        Using cmd As New SqlCommand("INSERT INTO TransportationScheduleAudit(ScheduleID,StaffID,WorkDate,OldShiftTypeID,NewShiftTypeID,ActionType,ChangedBy,ChangedDate) VALUES (@ID,@Staff,@Day,NULL,@New,'APPROVED_AMENDMENT',@By,GETDATE())",con,tran)
            cmd.Parameters.Add("@ID",SqlDbType.Int).Value=scheduleId
            cmd.Parameters.Add("@Staff",SqlDbType.Int).Value=staffId
            cmd.Parameters.Add("@Day",SqlDbType.Date).Value=day
            cmd.Parameters.Add("@New",SqlDbType.Int).Value=newShift
            cmd.Parameters.Add("@By",SqlDbType.NVarChar,100).Value=Convert.ToString(CurrentUserID())
            cmd.ExecuteNonQuery()
        End Using
    End Sub

    Protected Sub gvApprovals_RowDataBound(ByVal sender As Object,ByVal e As GridViewRowEventArgs)
        If e.Row.RowType<>DataControlRowType.DataRow Then Return
        Dim list As DropDownList=TryCast(e.Row.FindControl("ddlManagerCover"),DropDownList)
        If list Is Nothing Then Return
        list.Items.Add(New ListItem("-- No coverage --",""))
        Dim staff As DataTable=GetSectionStaff(GetSectionID())
        For Each r As DataRow In staff.Rows
            list.Items.Add(New ListItem(Convert.ToString(r("EmployeeID")) & " - " & Convert.ToString(r("EmployeeName")),Convert.ToString(r("StaffID"))))
        Next
        Dim data As DataRowView=DirectCast(e.Row.DataItem,DataRowView)
        If data("CoveringStaffID") IsNot DBNull.Value Then
            Dim item As ListItem=list.Items.FindByValue(Convert.ToString(data("CoveringStaffID")))
            If item IsNot Nothing Then list.SelectedValue=item.Value
        End If
        Dim managerShift As DropDownList=TryCast(e.Row.FindControl("ddlManagerShift"),DropDownList)
        If managerShift IsNot Nothing Then
            Dim coverageText As String=Convert.ToString(data("CoverageStartText"))
            If coverageText.EndsWith("05:00",StringComparison.Ordinal) Then managerShift.SelectedValue="A"
            If coverageText.EndsWith("17:00",StringComparison.Ordinal) Then managerShift.SelectedValue="B"
        End If
    End Sub

    Private Sub ProcessDecision(ByVal id As Integer,ByVal approve As Boolean,ByVal coverText As String,ByVal startText As String,ByVal endText As String)
        Using con As New SqlConnection(conStr)
            con.Open()
            Using tran As SqlTransaction=con.BeginTransaction(IsolationLevel.Serializable)
                Try
                    Dim dt As New DataTable()
                    Using cmd As New SqlCommand("SELECT a.* FROM TransportationRosterAmendment a WITH (UPDLOCK,HOLDLOCK) JOIN TransportationStaff st ON st.StaffID=a.StaffID WHERE a.AmendmentID=@ID AND st.SectionID=@Section AND a.Status='Pending'",con,tran)
                        cmd.Parameters.Add("@ID",SqlDbType.Int).Value=id
                        cmd.Parameters.Add("@Section",SqlDbType.Int).Value=GetSectionID()
                        Using da As New SqlDataAdapter(cmd)
                            da.Fill(dt)
                        End Using
                    End Using
                    If dt.Rows.Count<>1 Then Throw New ApplicationException("Request " & id.ToString() & " is no longer pending.")
                    Dim r As DataRow=dt.Rows(0),kind As String=Convert.ToString(r("AmendmentType"))
                    Dim staffId As Integer=Convert.ToInt32(r("StaffID")),day As DateTime=Convert.ToDateTime(r("WorkDate"))
                    Dim coverId As Integer=0
                    Integer.TryParse(coverText,coverId)
                    Dim startValue As Object=DBNull.Value,endValue As Object=DBNull.Value
                    If approve Then
                        Dim oldShift As Object=ExistingShift(con,tran,staffId,day)
                        If Not Object.Equals(If(oldShift Is DBNull.Value,Nothing,Convert.ToInt32(oldShift)),If(r("OldShiftTypeID") Is DBNull.Value,Nothing,Convert.ToInt32(r("OldShiftTypeID")))) Then Throw New ApplicationException("Official shift changed for request " & id.ToString() & ".")
                        Dim originalCode As String=""
                        If oldShift IsNot DBNull.Value Then
                            Using sc As New SqlCommand("SELECT UPPER(LTRIM(RTRIM(ShiftCode))) FROM TransportationShiftTypes WHERE ShiftTypeID=@Shift",con,tran)
                                sc.Parameters.Add("@Shift",SqlDbType.Int).Value=Convert.ToInt32(oldShift)
                                originalCode=Convert.ToString(sc.ExecuteScalar())
                            End Using
                        End If
                        Dim hasOptionalCover As Boolean=(kind="AnnualLeave" OrElse kind="SickLeave" OrElse kind="Compensatory Leave" OrElse kind="Training") AndAlso coverId>0
                        If hasOptionalCover OrElse kind="OvertimeCoverage" Then
                            If coverId<=0 OrElse coverId=staffId Then Throw New ApplicationException("A valid covering employee is required when overtime coverage is assigned for request " & id.ToString() & ".")
                            VerifyStaff(con,tran,coverId)
                            Dim fromDate As DateTime=ParseDateTime(startText),toDate As DateTime=ParseDateTime(endText)
                            If fromDate.Date<>day.Date OrElse toDate<=fromDate OrElse (toDate-fromDate).TotalHours>24 Then Throw New ApplicationException("Invalid coverage hours for request " & id.ToString() & ".")
                            startValue=fromDate : endValue=toDate
                        ElseIf (kind="AnnualLeave" OrElse kind="SickLeave" OrElse kind="Compensatory Leave" OrElse kind="Training") AndAlso (Not String.IsNullOrWhiteSpace(startText) OrElse Not String.IsNullOrWhiteSpace(endText)) Then
                            Throw New ApplicationException("Select a covering employee when entering overtime hours for request " & id.ToString() & ".")
                        ElseIf kind="ShiftSwap" Then
                            If coverId<=0 OrElse coverId=staffId Then Throw New ApplicationException("Swap employee is required.")
                            VerifyStaff(con,tran,coverId)
                        Else
                            coverId=0
                        End If
                        If kind="ShiftSwap" Then
                            Dim otherOld As Object=ExistingShift(con,tran,coverId,day)
                            If otherOld Is DBNull.Value OrElse oldShift Is DBNull.Value OrElse Convert.ToInt32(otherOld)<>Convert.ToInt32(r("NewShiftTypeID")) Then Throw New ApplicationException("Swap shifts have changed. Resubmit.")
                            ApplyOfficialShift(con,tran,staffId,day,Convert.ToInt32(otherOld))
                            ApplyOfficialShift(con,tran,coverId,day,Convert.ToInt32(oldShift))
                        ElseIf kind<>"OvertimeCoverage" Then
                            ApplyOfficialShift(con,tran,staffId,day,Convert.ToInt32(r("NewShiftTypeID")))
                        End If
                    End If
                    Using cmd As New SqlCommand("UPDATE TransportationRosterAmendment SET Status=@Status,ReviewedByUserID=@By,ReviewedAt=SYSUTCDATETIME(),ManagerRemarks=@Remarks,CoveringStaffID=CASE WHEN @Approve=1 THEN @Cover ELSE CoveringStaffID END,CoverageStart=CASE WHEN @Approve=1 THEN @Start ELSE CoverageStart END,CoverageEnd=CASE WHEN @Approve=1 THEN @End ELSE CoverageEnd END WHERE AmendmentID=@ID AND Status='Pending'",con,tran)
                        cmd.Parameters.Add("@Status",SqlDbType.VarChar,12).Value=If(approve,"Approved","Rejected")
                        cmd.Parameters.Add("@By",SqlDbType.Int).Value=CurrentUserID()
                        cmd.Parameters.Add("@Remarks",SqlDbType.NVarChar,1000).Value=If(String.IsNullOrWhiteSpace(txtManagerRemarks.Text),CType(DBNull.Value,Object),CType(txtManagerRemarks.Text.Trim(),Object))
                        cmd.Parameters.Add("@Approve",SqlDbType.Bit).Value=approve
                        cmd.Parameters.Add("@Cover",SqlDbType.Int).Value=If(coverId>0,CType(coverId,Object),DBNull.Value)
                        cmd.Parameters.Add("@Start",SqlDbType.DateTime2).Value=startValue
                        cmd.Parameters.Add("@End",SqlDbType.DateTime2).Value=endValue
                        cmd.Parameters.Add("@ID",SqlDbType.Int).Value=id
                        If cmd.ExecuteNonQuery()<>1 Then Throw New ApplicationException("Could not save request " & id.ToString() & ".")
                    End Using
                    tran.Commit()
                Catch
                    tran.Rollback()
                    Throw
                End Try
            End Using
        End Using
    End Sub

    Private Sub DecideRows(ByVal selected As List(Of GridViewRow),ByVal approve As Boolean)
        If Not CanApprove() Then Throw New UnauthorizedAccessException("Approval permission required.")
        If txtManagerRemarks.Text.Trim().Length>1000 Then Throw New ApplicationException("Manager remarks cannot exceed 1000 characters.")
        If selected.Count=0 Then Throw New ApplicationException("Select at least one request.")
        Dim done As Integer=0,failed As New List(Of String)()
        For Each gridRow As GridViewRow In selected
            Dim id As Integer=Convert.ToInt32(gvApprovals.DataKeys(gridRow.RowIndex).Value)
            Try
                Dim cover As DropDownList=DirectCast(gridRow.FindControl("ddlManagerCover"),DropDownList)
                Dim startBox As TextBox=TryCast(gridRow.FindControl("txtManagerStart"),TextBox)
                Dim endBox As TextBox=TryCast(gridRow.FindControl("txtManagerEnd"),TextBox)
                If cover Is Nothing Then Throw New ApplicationException("Coverage selector is missing for request " & id.ToString() & ".")
                If startBox Is Nothing OrElse endBox Is Nothing Then Throw New ApplicationException("Coverage time controls are missing for request " & id.ToString() & ".")
                Dim fromText As String=startBox.Text.Trim()
                Dim toText As String=endBox.Text.Trim()
                If String.IsNullOrWhiteSpace(cover.SelectedValue) Then
                    fromText=""
                    toText=""
                End If
                ProcessDecision(id,approve,cover.SelectedValue,fromText,toText)
                done+=1
            Catch ex As Exception
                failed.Add("#" & id.ToString() & ": " & ex.Message)
            End Try
        Next
        hfActiveScheduleTab.Value="approvals"
        lblApprovalMessage.Text=done.ToString() & " request(s) " & If(approve,"approved.","rejected.") & If(failed.Count>0," Not processed: " & Server.HtmlEncode(String.Join("; ",failed.ToArray())),"")
        BuildSchedule()
        BindPendingApprovals()
        BindAmendmentLog()
    End Sub

    Protected Sub btnBulkDecision_Click(ByVal sender As Object,ByVal e As EventArgs)
        Try
            Dim selected As New List(Of GridViewRow)()
            For Each r As GridViewRow In gvApprovals.Rows
                Dim cb As CheckBox=TryCast(r.FindControl("chkBulk"),CheckBox)
                If cb IsNot Nothing AndAlso cb.Checked Then selected.Add(r)
            Next
            DecideRows(selected,DirectCast(sender,Button).ID="btnApproveSelected")
        Catch ex As Exception
            hfActiveScheduleTab.Value="approvals"
            lblApprovalMessage.Text=Server.HtmlEncode(ex.Message)
        End Try
    End Sub

    Protected Sub gvApprovals_RowCommand(ByVal sender As Object,ByVal e As GridViewCommandEventArgs)
        Try
            If Not CanApprove() Then Throw New UnauthorizedAccessException("Approval permission required.")
            Dim id As Integer
            If Not Integer.TryParse(Convert.ToString(e.CommandArgument),id) Then Return
            If e.CommandName="Certificate" Then
                Using con As New SqlConnection(conStr)
                    Using cmd As New SqlCommand("SELECT a.AttachmentStoredName,a.AttachmentContentType,f.FileContent FROM TransportationRosterAmendment a JOIN TransportationStaff st ON st.StaffID=a.StaffID LEFT JOIN dbo.TransportationRosterAmendmentFiles f ON f.StoredName=a.AttachmentStoredName WHERE a.AmendmentID=@ID AND st.SectionID=@Section",con)
                        cmd.Parameters.Add("@ID",SqlDbType.Int).Value=id
                        cmd.Parameters.Add("@Section",SqlDbType.Int).Value=GetSectionID()
                        con.Open()
                        Using rd As SqlDataReader=cmd.ExecuteReader()
                            If Not rd.Read() OrElse rd.IsDBNull(0) Then Throw New ApplicationException("Certificate not found.")
                            If rd.IsDBNull(2) Then Throw New ApplicationException("Certificate content is missing from the database. Request a new upload.")
                            Dim storedName As String = Convert.ToString(rd(0))
                            Dim certificateBytes As Byte() = DirectCast(rd(2), Byte())
                            If certificateBytes.Length = 0 Then Throw New ApplicationException("Stored certificate is empty. Please request a new upload.")
                            Dim ext As String = System.IO.Path.GetExtension(storedName).ToLowerInvariant()
                            Dim certificateType As String = Convert.ToString(rd(1))
                            Response.Clear()
                            Response.BufferOutput = True
                            Response.ContentType = certificateType
                            Response.AddHeader("Content-Disposition", "attachment; filename=""medical-certificate" & ext & """")
                            Response.AddHeader("Content-Length", certificateBytes.Length.ToString(System.Globalization.CultureInfo.InvariantCulture))
                            Response.BinaryWrite(certificateBytes)
                            Response.Flush()
                            Response.SuppressContent = True
                            Context.ApplicationInstance.CompleteRequest()
                            Return
                        End Using
                    End Using
                End Using
            End If
            If e.CommandName<>"ApproveRequest" AndAlso e.CommandName<>"RejectRequest" Then Return
            Dim selected As New List(Of GridViewRow)()
            For Each r As GridViewRow In gvApprovals.Rows
                If Convert.ToInt32(gvApprovals.DataKeys(r.RowIndex).Value)=id Then selected.Add(r) : Exit For
            Next
            DecideRows(selected,e.CommandName="ApproveRequest")
        Catch ex As Exception
            hfActiveScheduleTab.Value="approvals"
            lblApprovalMessage.Text=Server.HtmlEncode(ex.Message)
        End Try
    End Sub

    ' ==============================================================
    ' Annual leave balance / absence history (per staff member/year)
    ' Opening annual balances are entered by Manager/Admin and audited.
    ' No mutable "remaining" value: rolled-back leave restores itself.
    ' ==============================================================
    Protected Sub lnkOpenLeaveBalance_Click(ByVal sender As Object, ByVal e As EventArgs)
        Try
            Dim staffId As Integer = 0
            If Not CanViewSectionBalances() Then Throw New UnauthorizedAccessException("Only an authorized schedule amendment officer or manager can open another employee's balance.")
            If Not Integer.TryParse(hfLeaveStaffID.Value, staffId) OrElse staffId <= 0 Then Throw New ApplicationException("Select an employee name from the schedule.")
            hfLeaveYear.Value = GetSelectedMonthStart().Year.ToString(CultureInfo.InvariantCulture)
            ShowLeaveBalance(staffId, GetSelectedMonthStart().Year)
        Catch ex As Exception
            pnlLeaveSummary.Visible = True
            lblLeaveFeedback.Text = Server.HtmlEncode(ex.Message)
        End Try
    End Sub

    Private Function GetAuthorizedLeaveStaff(ByVal staffId As Integer) As DataRow
        If staffId <= 0 Then Throw New UnauthorizedAccessException("Invalid employee reference.")
        Dim dt As New DataTable()
        Using con As New SqlConnection(conStr)
            Using cmd As New SqlCommand("SELECT s.StaffID,s.EmployeeID,s.EmployeeName,s.SectionID,p.PatternName,p.HoursPerDay FROM dbo.TransportationStaff s LEFT JOIN dbo.TransportationWorkPatterns p ON p.PatternID=s.PatternID WHERE s.StaffID=@StaffID AND s.IsActive=1", con)
                cmd.Parameters.Add("@StaffID", SqlDbType.Int).Value = staffId
                Using da As New SqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using
        If dt.Rows.Count <> 1 Then Throw New UnauthorizedAccessException("Employee record not found or inactive.")

        ' An employee is always limited to the record matched from the server-side TMS login.
        If OwnStaffID() = staffId Then Return dt.Rows(0)

        ' To inspect colleagues, an officer must have amendment/approval rights AND belong
        ' to the selected section. An admin can inspect any section.
        If Not CanViewSectionBalances() Then
            Throw New UnauthorizedAccessException("You may view only your own absence balance.")
        End If
        Dim sectionId As Integer = Convert.ToInt32(dt.Rows(0)("SectionID"))
        If sectionId <> GetSectionID() OrElse Not IsAllowedSection(sectionId) Then
            Throw New UnauthorizedAccessException("You are not authorized to view this employee's section.")
        End If
        Return dt.Rows(0)
    End Function

    Private Function OpeningLeaveBalance(ByVal staffId As Integer, ByVal leaveYear As Integer, ByRef balanceAsOf As DateTime, ByRef isConfigured As Boolean, ByRef dayFactor As Decimal) As Decimal
        isConfigured = False
        dayFactor = 1.00D
        balanceAsOf = If(leaveYear = DateTime.Today.Year, DateTime.Today.Date, New DateTime(leaveYear, 1, 1))
        Using con As New SqlConnection(conStr)
            Using cmd As New SqlCommand("SELECT OpeningDays, BalanceAsOf, AnnualLeaveDayFactor FROM dbo.TransportationAnnualLeaveBalance WHERE StaffID=@Staff AND LeaveYear=@Year", con)
                cmd.Parameters.Add("@Staff", SqlDbType.Int).Value = staffId
                cmd.Parameters.Add("@Year", SqlDbType.Int).Value = leaveYear
                con.Open()
                Using rd As SqlDataReader = cmd.ExecuteReader()
                    If Not rd.Read() Then Return 0D
                    isConfigured = True
                    balanceAsOf = Convert.ToDateTime(rd("BalanceAsOf")).Date
                    dayFactor = Convert.ToDecimal(rd("AnnualLeaveDayFactor"))
                    If dayFactor <> 1.00D AndAlso dayFactor <> 1.33D Then
                        Throw New ApplicationException("Invalid annual leave day factor for this employee/year. Contact Transportation Administration.")
                    End If
                    Return Convert.ToDecimal(rd("OpeningDays"))
                End Using
            End Using
        End Using
    End Function

    Private Class LeaveDayEntry
        Public AmendmentId As Integer
        Public RequestGroup As String
        Public WorkDate As DateTime
        Public LeaveType As String
        Public Status As String
        Public OriginalShift As String
        Public Details As String
    End Class

    Private Sub ShowLeaveBalance(ByVal staffId As Integer, ByVal leaveYear As Integer)
        Dim employee As DataRow = GetAuthorizedLeaveStaff(staffId)
        If leaveYear < 2000 OrElse leaveYear > 2100 Then Throw New ApplicationException("Invalid leave year.")

        hfLeaveStaffID.Value = staffId.ToString(CultureInfo.InvariantCulture)
        hfLeaveYear.Value = leaveYear.ToString(CultureInfo.InvariantCulture)
        Dim yearFrom As New DateTime(leaveYear, 1, 1)
        Dim yearTo As DateTime = yearFrom.AddYears(1)
        Dim balanceAsOf As DateTime
        Dim isConfigured As Boolean = False
        Dim annualLeaveDayFactor As Decimal = 1.00D
        Dim startingDays As Decimal = OpeningLeaveBalance(staffId, leaveYear, balanceAsOf, isConfigured, annualLeaveDayFactor)
        ' Always derive the annual leave deduction factor from the employee's actual shift pattern:
        ' 12-hour shift pattern -> 1.33 days deducted per annual leave day; 9-hour/standard -> 1.00 day.
        Dim patternHours As Decimal = 0D
        If employee.Table.Columns.Contains("HoursPerDay") AndAlso Not Convert.IsDBNull(employee("HoursPerDay")) Then
            Decimal.TryParse(Convert.ToString(employee("HoursPerDay"), CultureInfo.InvariantCulture), NumberStyles.Number, CultureInfo.InvariantCulture, patternHours)
        End If
        Dim patternNameNorm As String = If(employee.Table.Columns.Contains("PatternName") AndAlso Not Convert.IsDBNull(employee("PatternName")), Convert.ToString(employee("PatternName")).ToLowerInvariant().Replace("-", "").Replace(" ", ""), "")
        If patternHours >= 12D OrElse (patternHours <= 0D AndAlso patternNameNorm.Contains("12")) Then
            annualLeaveDayFactor = 1.33D
        ElseIf patternHours > 0D AndAlso patternHours <= 9D OrElse patternNameNorm.Contains("9") Then
            annualLeaveDayFactor = 1.00D
        End If
        Dim leaveDays As New List(Of LeaveDayEntry)()
        Dim officialAnnualDays As New HashSet(Of DateTime)()
        Dim officialAbsenceDays As New Dictionary(Of DateTime, String)()

        Using con As New SqlConnection(conStr)
            con.Open()
            ' The official published AL shift is the source of truth for consumed leave.
            ' A manually imported AL day is included even without an amendment request.
            Using cmd As New SqlCommand("SELECT s.WorkDate, UPPER(LTRIM(RTRIM(t.ShiftCode))) AS Code FROM dbo.TransportationSchedule s INNER JOIN dbo.TransportationShiftTypes t ON t.ShiftTypeID=s.ShiftTypeID WHERE s.StaffID=@Staff AND s.WorkDate>=@From AND s.WorkDate<@To AND UPPER(LTRIM(RTRIM(t.ShiftCode))) IN ('AL','SL','CL','TR')", con)
                cmd.Parameters.Add("@Staff", SqlDbType.Int).Value = staffId
                cmd.Parameters.Add("@From", SqlDbType.Date).Value = yearFrom
                cmd.Parameters.Add("@To", SqlDbType.Date).Value = yearTo
                Using rd As SqlDataReader = cmd.ExecuteReader()
                    While rd.Read()
                        Dim officialDay As DateTime = Convert.ToDateTime(rd("WorkDate")).Date
                        Dim officialCode As String = Convert.ToString(rd("Code"))
                        If officialCode = "AL" Then officialAnnualDays.Add(officialDay)
                        officialAbsenceDays(officialDay) = officialCode
                    End While
                End Using
            End Using
            Using cmd As New SqlCommand("SELECT a.AmendmentID,a.RequestGroup,a.WorkDate,a.AmendmentType,a.Status,ISNULL(oldType.ShiftCode,'') AS OriginalShift,ISNULL(a.Reason,'') AS Details FROM dbo.TransportationRosterAmendment a LEFT JOIN dbo.TransportationShiftTypes oldType ON oldType.ShiftTypeID=a.OldShiftTypeID WHERE a.StaffID=@Staff AND a.WorkDate>=@From AND a.WorkDate<@To AND a.AmendmentType IN ('AnnualLeave','SickLeave','Compensatory Leave','Training') ORDER BY a.WorkDate,a.AmendmentID", con)
                cmd.Parameters.Add("@Staff", SqlDbType.Int).Value = staffId
                cmd.Parameters.Add("@From", SqlDbType.Date).Value = yearFrom
                cmd.Parameters.Add("@To", SqlDbType.Date).Value = yearTo
                Using rd As SqlDataReader = cmd.ExecuteReader()
                    While rd.Read()
                        Dim item As New LeaveDayEntry()
                        item.AmendmentId = Convert.ToInt32(rd("AmendmentID"))
                        item.RequestGroup = Convert.ToString(rd("RequestGroup"))
                        item.WorkDate = Convert.ToDateTime(rd("WorkDate")).Date
                        item.LeaveType = Convert.ToString(rd("AmendmentType"))
                        item.Status = Convert.ToString(rd("Status"))
                        item.OriginalShift = Convert.ToString(rd("OriginalShift")).Trim().ToUpperInvariant()
                        item.Details = Convert.ToString(rd("Details"))
                        leaveDays.Add(item)
                    End While
                End Using
            End Using
        End Using

        ' One annual leave day is charged only once. OFF is not charged.
        ' Approved leave charge is checked against the current official schedule so
        ' rollback or a later roster correction is reflected automatically.
        Dim chargedAnnual As New HashSet(Of DateTime)()
        Dim approvedRequestAnnual As New HashSet(Of DateTime)()
        Dim pendingAnnual As New HashSet(Of DateTime)()
        Dim annualByDate As New Dictionary(Of DateTime, Boolean)()
        Dim approvedSick As New HashSet(Of DateTime)()
        Dim approvedCompensatory As New HashSet(Of DateTime)()
        Dim approvedTraining As New HashSet(Of DateTime)()
        For Each item As LeaveDayEntry In leaveDays
            If item.LeaveType = "AnnualLeave" Then
                If item.Status = "Approved" Then
                    approvedRequestAnnual.Add(item.WorkDate)
                    Dim charge As Boolean = officialAnnualDays.Contains(item.WorkDate) AndAlso (item.OriginalShift = "A" OrElse item.OriginalShift = "B")
                    If charge Then chargedAnnual.Add(item.WorkDate)
                    If Not annualByDate.ContainsKey(item.WorkDate) Then annualByDate.Add(item.WorkDate, charge)
                ElseIf item.Status = "Pending" Then
                    If item.OriginalShift = "A" OrElse item.OriginalShift = "B" Then pendingAnnual.Add(item.WorkDate)
                End If
            ElseIf item.Status = "Approved" AndAlso (item.OriginalShift = "A" OrElse item.OriginalShift = "B") Then
                Select Case item.LeaveType
                    Case "SickLeave" : approvedSick.Add(item.WorkDate)
                    Case "Compensatory Leave" : approvedCompensatory.Add(item.WorkDate)
                    Case "Training" : approvedTraining.Add(item.WorkDate)
                End Select
            End If
        Next
        ' Manually published annual leave without an amendment record also costs a day.
        For Each day As DateTime In officialAnnualDays
            If Not approvedRequestAnnual.Contains(day) Then chargedAnnual.Add(day)
        Next

        Dim chargedSinceBalance As Integer = 0
        For Each leaveDay As DateTime In chargedAnnual
            If leaveDay >= balanceAsOf.Date Then chargedSinceBalance += 1
        Next
        ' One approved annual leave duty day costs 1.33 days for a 12-hour shift employee.
        ' Rates are configured per employee and leave year by a manager; do not infer
        ' the shift pattern from the A/B shift code because both patterns may use A/B.
        Dim takenDays As Decimal = chargedSinceBalance * annualLeaveDayFactor
        Dim remaining As Decimal = startingDays - takenDays
        lblLeaveEmployee.Text = Server.HtmlEncode(Convert.ToString(employee("EmployeeID")) & " - " & Convert.ToString(employee("EmployeeName")) & " | Year " & leaveYear.ToString(CultureInfo.InvariantCulture))
        lblLeaveFactor.Text = If(annualLeaveDayFactor = 1.33D,
                                 "12-hour shift pattern - 1.33 annual leave balance days deducted per approved duty day",
                                 "Standard shift pattern - 1.00 annual leave balance day deducted per approved duty day")
        If Not isConfigured Then lblLeaveFactor.Text &= " (pattern not yet configured for this year)"
        lblLeaveOpening.Text = If(isConfigured, startingDays.ToString("0.##", CultureInfo.InvariantCulture), "Not entered")
        lblLeaveUsed.Text = takenDays.ToString("0.##", CultureInfo.InvariantCulture)
        lblLeaveRemaining.Text = If(isConfigured, remaining.ToString("0.##", CultureInfo.InvariantCulture), "Not entered")
        lblLeaveRemaining.ForeColor = If(remaining < 0D, System.Drawing.Color.DarkRed, System.Drawing.Color.DarkGreen)
        Dim pendingSinceBalance As Integer = 0
        For Each pendingDay As DateTime In pendingAnnual
            If pendingDay >= balanceAsOf.Date Then pendingSinceBalance += 1
        Next
        lblLeavePending.Text = (CDec(pendingSinceBalance) * annualLeaveDayFactor).ToString("0.##", CultureInfo.InvariantCulture)
        ' Employees and amendment officers can view but cannot change balances.
        pnlLeaveBalanceEditor.Visible = CanApprove() AndAlso CanViewSectionBalances() AndAlso Not IsSelfServiceOnly()
        pnlLeaveSummary.CssClass = If(IsSelfServiceOnly(), "leaveModal leaveSelfPage", "leaveModal")
        If pnlLeaveBalanceEditor.Visible Then
            txtLeaveOpening.Text = startingDays.ToString("0.##", CultureInfo.InvariantCulture)
            txtLeaveAsOf.Text = balanceAsOf.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
            ddlLeavePattern.SelectedValue = annualLeaveDayFactor.ToString("0.00", CultureInfo.InvariantCulture)
        End If

        ' Group one-day records belonging to the same multi-day request into a concise history.
        Dim history As New DataTable()
        history.Columns.Add("RequestNumber", GetType(String))
        history.Columns.Add("LeaveType", GetType(String))
        history.Columns.Add("SortDate", GetType(DateTime))
        history.Columns.Add("FromDate", GetType(String))
        history.Columns.Add("ToDate", GetType(String))
        history.Columns.Add("Days", GetType(Integer))
        history.Columns.Add("ChargedDays", GetType(Decimal))
        history.Columns.Add("Status", GetType(String))
        history.Columns.Add("Details", GetType(String))
        Dim groups As New Dictionary(Of String, List(Of LeaveDayEntry))(StringComparer.OrdinalIgnoreCase)
        For Each item As LeaveDayEntry In leaveDays
            Dim requestKey As String = If(String.IsNullOrWhiteSpace(item.RequestGroup), "Single" & item.AmendmentId.ToString(CultureInfo.InvariantCulture), item.RequestGroup)
            Dim key As String = requestKey & "|" & item.LeaveType & "|" & item.Status
            If Not groups.ContainsKey(key) Then groups.Add(key, New List(Of LeaveDayEntry)())
            groups(key).Add(item)
        Next
        For Each group As KeyValuePair(Of String, List(Of LeaveDayEntry)) In groups
            Dim rows As List(Of LeaveDayEntry) = group.Value
            rows.Sort(Function(x As LeaveDayEntry, y As LeaveDayEntry) x.WorkDate.CompareTo(y.WorkDate))
            Dim countCharged As Decimal = 0D
            If rows(0).LeaveType = "AnnualLeave" AndAlso rows(0).Status = "Approved" Then
                For Each item As LeaveDayEntry In rows
                    If annualByDate.ContainsKey(item.WorkDate) AndAlso annualByDate(item.WorkDate) AndAlso item.WorkDate >= balanceAsOf.Date Then countCharged += annualLeaveDayFactor
                Next
            End If
            Dim friendlyType As String = rows(0).LeaveType
            If friendlyType = "AnnualLeave" Then friendlyType = "Annual Leave"
            If friendlyType = "SickLeave" Then friendlyType = "Sick Leave"
            If friendlyType = "Compensatory Leave" Then friendlyType = "Compensatory Leave"
            Dim details As String = rows(0).Details
            If details.Length > 300 Then details = details.Substring(0, 300) & "..."
            history.Rows.Add("#" & rows(0).AmendmentId.ToString(CultureInfo.InvariantCulture), friendlyType, rows(0).WorkDate, rows(0).WorkDate.ToString("dd/MM/yyyy"), rows(rows.Count - 1).WorkDate.ToString("dd/MM/yyyy"), rows.Count, countCharged, rows(0).Status, details)
        Next
        ' If the imported/published schedule had AL without an amendment, show it in history.
        For Each day As DateTime In officialAnnualDays
            If Not approvedRequestAnnual.Contains(day) Then
                history.Rows.Add("Manual", "Annual Leave", day, day.ToString("dd/MM/yyyy"), day.ToString("dd/MM/yyyy"), 1, If(day >= balanceAsOf.Date, annualLeaveDayFactor, 0D), "Published", "Entered directly in the published roster")
            End If
        Next
        ' Include Sick Leave / Compensatory Leave / Training entered directly in the roster.
        For Each published As KeyValuePair(Of DateTime, String) In officialAbsenceDays
            If published.Value = "AL" Then Continue For
            Dim knownApproved As Boolean = False
            For Each request As LeaveDayEntry In leaveDays
                If request.WorkDate = published.Key AndAlso request.Status = "Approved" Then
                    If (published.Value = "SL" AndAlso request.LeaveType = "SickLeave") OrElse _
                       (published.Value = "CL" AndAlso request.LeaveType = "Compensatory Leave") OrElse _
                       (published.Value = "TR" AndAlso request.LeaveType = "Training") Then
                        knownApproved = True
                        Exit For
                    End If
                End If
            Next
            If Not knownApproved Then
                Dim typeName As String = If(published.Value = "SL", "Sick Leave", If(published.Value = "CL", "Compensatory Leave", "Training"))
                history.Rows.Add("Manual", typeName, published.Key, published.Key.ToString("dd/MM/yyyy"), published.Key.ToString("dd/MM/yyyy"), 1, 0, "Published", "Entered directly in the published roster")
                Select Case published.Value
                    Case "SL" : approvedSick.Add(published.Key)
                    Case "CL" : approvedCompensatory.Add(published.Key)
                    Case "TR" : approvedTraining.Add(published.Key)
                End Select
            End If
        Next
        lblLeaveTypeSummary.Text = "<b>Annual leave this year:</b> " & chargedAnnual.Count.ToString(CultureInfo.InvariantCulture) & " duty day(s) at " & annualLeaveDayFactor.ToString("0.00", CultureInfo.InvariantCulture) & " per day; <b>charged since " & balanceAsOf.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) & ":</b> " & takenDays.ToString("0.##") & " &nbsp;|&nbsp; " & _
            "<b>Sick leave:</b> " & approvedSick.Count.ToString(CultureInfo.InvariantCulture) & " day(s) &nbsp;|&nbsp; " & _
            "<b>Compensatory leave:</b> " & approvedCompensatory.Count.ToString(CultureInfo.InvariantCulture) & " day(s) &nbsp;|&nbsp; " & _
            "<b>Training:</b> " & approvedTraining.Count.ToString(CultureInfo.InvariantCulture) & " day(s)"
        history.DefaultView.Sort = "SortDate DESC"
        gvLeaveHistory.DataSource = history.DefaultView
        gvLeaveHistory.DataBind()
        pnlLeaveSummary.Visible = True
        lblLeaveFeedback.Text = ""
    End Sub

    Protected Sub btnSaveLeaveOpening_Click(ByVal sender As Object, ByVal e As EventArgs)
        Try
            If Not CanApprove() OrElse Not CanViewSectionBalances() OrElse IsSelfServiceOnly() Then Throw New UnauthorizedAccessException("Only an administrator or manager with approval permission can change balances.")
            Dim staffId As Integer, yearNumber As Integer
            If Not Integer.TryParse(hfLeaveStaffID.Value, staffId) OrElse staffId <= 0 OrElse Not Integer.TryParse(hfLeaveYear.Value, yearNumber) OrElse yearNumber < 2000 OrElse yearNumber > 2100 Then Throw New ApplicationException("Invalid employee or balance year.")
            GetAuthorizedLeaveStaff(staffId)
            Dim balanceAsOfDate As DateTime = ParseDate(txtLeaveAsOf.Text)
            If balanceAsOfDate.Year <> yearNumber Then Throw New ApplicationException("Balance as-of date must fall within the selected leave year.")
            Dim newOpening As Decimal
            If Not Decimal.TryParse(txtLeaveOpening.Text.Trim(), NumberStyles.Number, CultureInfo.InvariantCulture, newOpening) OrElse newOpening < 0D OrElse newOpening > 366D Then Throw New ApplicationException("Enter a valid opening balance between 0 and 366 days (use '.' for decimals).")
            Dim newDayFactor As Decimal
            If Not Decimal.TryParse(ddlLeavePattern.SelectedValue, NumberStyles.Number, CultureInfo.InvariantCulture, newDayFactor) OrElse
               (newDayFactor <> 1.00D AndAlso newDayFactor <> 1.33D) Then
                Throw New ApplicationException("Select a valid shift pattern: Standard (1.00) or 12-hour (1.33).")
            End If
            Using con As New SqlConnection(conStr)
                con.Open()
                Using tran As SqlTransaction = con.BeginTransaction(IsolationLevel.Serializable)
                    Try
                        Dim previous As Decimal = 0D
                        Dim previousDayFactor As Decimal = 1.00D
                        Dim previousAsOf As DateTime = DateTime.MinValue
                        Dim existed As Boolean = False
                        Using getOld As New SqlCommand("SELECT OpeningDays,BalanceAsOf,AnnualLeaveDayFactor FROM dbo.TransportationAnnualLeaveBalance WITH (UPDLOCK,HOLDLOCK) WHERE StaffID=@Staff AND LeaveYear=@Year", con, tran)
                            getOld.Parameters.Add("@Staff", SqlDbType.Int).Value = staffId
                            getOld.Parameters.Add("@Year", SqlDbType.Int).Value = yearNumber
                            Using rdr As SqlDataReader = getOld.ExecuteReader()
                                If rdr.Read() Then
                                    previous = Convert.ToDecimal(rdr("OpeningDays"))
                                    previousDayFactor = Convert.ToDecimal(rdr("AnnualLeaveDayFactor"))
                                    previousAsOf = Convert.ToDateTime(rdr("BalanceAsOf")).Date
                                    existed = True
                                End If
                            End Using
                        End Using
                        If existed Then
                            Using updateCmd As New SqlCommand("UPDATE dbo.TransportationAnnualLeaveBalance SET OpeningDays=@Opening,BalanceAsOf=@AsOf,AnnualLeaveDayFactor=@Factor,UpdatedByUserID=@User,UpdatedAt=SYSUTCDATETIME() WHERE StaffID=@Staff AND LeaveYear=@Year", con, tran)
                                updateCmd.Parameters.Add("@Opening", SqlDbType.Decimal).Value = newOpening
                                updateCmd.Parameters("@Opening").Precision = 7 : updateCmd.Parameters("@Opening").Scale = 2
                                updateCmd.Parameters.Add("@AsOf", SqlDbType.Date).Value = balanceAsOfDate.Date
                                updateCmd.Parameters.Add("@Factor", SqlDbType.Decimal).Value = newDayFactor
                                updateCmd.Parameters("@Factor").Precision = 4 : updateCmd.Parameters("@Factor").Scale = 2
                                updateCmd.Parameters.Add("@User", SqlDbType.Int).Value = CurrentUserID()
                                updateCmd.Parameters.Add("@Staff", SqlDbType.Int).Value = staffId
                                updateCmd.Parameters.Add("@Year", SqlDbType.Int).Value = yearNumber
                                updateCmd.ExecuteNonQuery()
                            End Using
                        Else
                            Using insertCmd As New SqlCommand("INSERT INTO dbo.TransportationAnnualLeaveBalance (StaffID,LeaveYear,OpeningDays,BalanceAsOf,AnnualLeaveDayFactor,UpdatedByUserID) VALUES (@Staff,@Year,@Opening,@AsOf,@Factor,@User)", con, tran)
                                insertCmd.Parameters.Add("@Staff", SqlDbType.Int).Value = staffId
                                insertCmd.Parameters.Add("@Year", SqlDbType.Int).Value = yearNumber
                                insertCmd.Parameters.Add("@Opening", SqlDbType.Decimal).Value = newOpening
                                insertCmd.Parameters("@Opening").Precision = 7 : insertCmd.Parameters("@Opening").Scale = 2
                                insertCmd.Parameters.Add("@AsOf", SqlDbType.Date).Value = balanceAsOfDate.Date
                                insertCmd.Parameters.Add("@Factor", SqlDbType.Decimal).Value = newDayFactor
                                insertCmd.Parameters("@Factor").Precision = 4 : insertCmd.Parameters("@Factor").Scale = 2
                                insertCmd.Parameters.Add("@User", SqlDbType.Int).Value = CurrentUserID()
                                insertCmd.ExecuteNonQuery()
                            End Using
                        End If
                        Using auditCmd As New SqlCommand("INSERT INTO dbo.TransportationAnnualLeaveBalanceAudit (StaffID,LeaveYear,PreviousOpeningDays,NewOpeningDays,PreviousBalanceAsOf,NewBalanceAsOf,PreviousAnnualLeaveDayFactor,NewAnnualLeaveDayFactor,ChangedByUserID) VALUES (@Staff,@Year,@Previous,@New,@PreviousAsOf,@NewAsOf,@PreviousFactor,@NewFactor,@User)", con, tran)
                            auditCmd.Parameters.Add("@Staff", SqlDbType.Int).Value = staffId
                            auditCmd.Parameters.Add("@Year", SqlDbType.Int).Value = yearNumber
                            auditCmd.Parameters.Add("@Previous", SqlDbType.Decimal).Value = If(existed, CType(previous, Object), DBNull.Value)
                            auditCmd.Parameters("@Previous").Precision = 7 : auditCmd.Parameters("@Previous").Scale = 2
                            auditCmd.Parameters.Add("@New", SqlDbType.Decimal).Value = newOpening
                            auditCmd.Parameters("@New").Precision = 7 : auditCmd.Parameters("@New").Scale = 2
                            auditCmd.Parameters.Add("@PreviousAsOf", SqlDbType.Date).Value = If(existed, CType(previousAsOf, Object), DBNull.Value)
                            auditCmd.Parameters.Add("@NewAsOf", SqlDbType.Date).Value = balanceAsOfDate.Date
                            auditCmd.Parameters.Add("@PreviousFactor", SqlDbType.Decimal).Value = If(existed, CType(previousDayFactor, Object), DBNull.Value)
                            auditCmd.Parameters("@PreviousFactor").Precision = 4 : auditCmd.Parameters("@PreviousFactor").Scale = 2
                            auditCmd.Parameters.Add("@NewFactor", SqlDbType.Decimal).Value = newDayFactor
                            auditCmd.Parameters("@NewFactor").Precision = 4 : auditCmd.Parameters("@NewFactor").Scale = 2
                            auditCmd.Parameters.Add("@User", SqlDbType.Int).Value = CurrentUserID()
                            auditCmd.ExecuteNonQuery()
                        End Using
                        tran.Commit()
                    Catch
                        tran.Rollback()
                        Throw
                    End Try
                End Using
            End Using
            ShowLeaveBalance(staffId, yearNumber)
            lblLeaveFeedback.Text = "Annual leave balance saved successfully."
            lblLeaveFeedback.ForeColor = System.Drawing.Color.DarkGreen
        Catch ex As Exception
            pnlLeaveSummary.Visible = True
            lblLeaveFeedback.Text = Server.HtmlEncode(ex.Message)
            lblLeaveFeedback.ForeColor = System.Drawing.Color.DarkRed
        End Try
    End Sub

    ' ============================================================
    ' Overtime approval email draft with original sick-leave copies.
    ' Read-only export: the existing approval status is NOT changed.
    ' ============================================================
    Private Class ApprovalEmailCertificate
        Public FileName As String
        Public ContentType As String
        Public Content As Byte()
    End Class

    Protected Sub btnApprovalEmailDraftDownload_Click(ByVal sender As Object, ByVal e As EventArgs)
        hfActiveScheduleTab.Value = "approvals"
        lblApprovalMessage.Text = ""
        Dim draftBytes As Byte() = Nothing

        Try
            If Session("UserID") Is Nothing OrElse Session("per") Is Nothing OrElse CurrentUserID() <= 0 OrElse Not CanApprove() Then
                Throw New UnauthorizedAccessException("Manager approval permission is required.")
            End If

            Dim sectionId As Integer = GetSectionID()
            If sectionId <= 0 OrElse Not IsAllowedSection(sectionId) Then
                Throw New UnauthorizedAccessException("You cannot export sick leave certificates outside your assigned section.")
            End If

            ' Re-read checked rows on the server. Do not accept a posted list of
            ' arbitrary certificate filenames or IDs from JavaScript.
            Dim ids As New System.Collections.Generic.HashSet(Of Integer)()
            Dim selectedIds As New System.Collections.Generic.List(Of Integer)()
            For Each gridRow As GridViewRow In gvApprovals.Rows
                Dim check As CheckBox = TryCast(gridRow.FindControl("chkBulk"), CheckBox)
                If check Is Nothing OrElse Not check.Checked Then Continue For
                Dim key As DataKey = gvApprovals.DataKeys(gridRow.RowIndex)
                Dim requestID As Integer = 0
                If key Is Nothing OrElse Not Integer.TryParse(Convert.ToString(key.Value), requestID) OrElse requestID <= 0 Then
                    Throw New ApplicationException("Invalid selected request. Refresh the schedule and try again.")
                End If
                If ids.Add(requestID) Then selectedIds.Add(requestID)
            Next
            If selectedIds.Count = 0 Then Throw New ApplicationException("Select at least one pending request.")
            If selectedIds.Count > 250 Then Throw New ApplicationException("Select 250 requests or fewer at a time.")

            Dim encodedBody As String = Convert.ToString(hfApprovalEmailDraftBody.Value)
            hfApprovalEmailDraftBody.Value = ""
            If String.IsNullOrWhiteSpace(encodedBody) OrElse encodedBody.Length > 350000 Then
                Throw New ApplicationException("The email text is empty or too long.")
            End If

            Dim emailBody As String
            Try
                ' Reject malformed UTF-8; only plain text will be included in MIME.
                emailBody = New System.Text.UTF8Encoding(False, True).GetString(Convert.FromBase64String(encodedBody))
            Catch ex As FormatException
                Throw New ApplicationException("The email text could not be decoded.")
            Catch ex As System.Text.DecoderFallbackException
                Throw New ApplicationException("The email text has invalid characters.")
            End Try
            If String.IsNullOrWhiteSpace(emailBody) OrElse emailBody.Length > 100000 Then
                Throw New ApplicationException("The email text is empty or too long.")
            End If

            Dim attachments As New System.Collections.Generic.List(Of ApprovalEmailCertificate)()
            Dim seenFiles As New System.Collections.Generic.HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
            Dim totalBytes As Long = 0L
            Const MAX_ONE_FILE_BYTES As Long = 5L * 1024L * 1024L
            ' Base64 MIME increases the wire size; use a conservative raw limit.
            Const MAX_TOTAL_FILE_BYTES As Long = 15L * 1024L * 1024L

            Using con As New SqlConnection(conStr)
                con.Open()
                Using cmd As New SqlCommand("SELECT a.AmendmentType,a.AttachmentStoredName,f.FileContent " & _
                    "FROM dbo.TransportationRosterAmendment a " & _
                    "INNER JOIN dbo.TransportationStaff st ON st.StaffID=a.StaffID " & _
                    "LEFT JOIN dbo.TransportationRosterAmendmentFiles f ON f.StoredName=a.AttachmentStoredName " & _
                    "WHERE a.AmendmentID=@ID AND st.SectionID=@Section AND a.Status='Pending'", con)

                    cmd.Parameters.Add("@ID", SqlDbType.Int)
                    cmd.Parameters.Add("@Section", SqlDbType.Int).Value = sectionId

                    For Each requestID As Integer In selectedIds
                        cmd.Parameters("@ID").Value = requestID
                        Dim amendmentType As String
                        Dim storedName As String
                        Dim data As Byte() = Nothing

                        Using rd As SqlDataReader = cmd.ExecuteReader()
                            If Not rd.Read() Then
                                Throw New ApplicationException("Request #" & requestID.ToString(CultureInfo.InvariantCulture) & " is no longer pending or is outside your section. Refresh and select it again.")
                            End If
                            amendmentType = Convert.ToString(rd("AmendmentType")).Trim()
                            storedName = Convert.ToString(rd("AttachmentStoredName")).Trim()
                            If Not rd.IsDBNull(rd.GetOrdinal("FileContent")) Then
                                data = DirectCast(rd("FileContent"), Byte())
                            End If
                        End Using

                        If Not String.Equals(amendmentType, "SickLeave", StringComparison.OrdinalIgnoreCase) Then Continue For

                        If String.IsNullOrWhiteSpace(storedName) OrElse Not String.Equals(System.IO.Path.GetFileName(storedName), storedName, StringComparison.Ordinal) Then
                            Throw New ApplicationException("A valid sick leave certificate is missing for request #" & requestID.ToString(CultureInfo.InvariantCulture) & ".")
                        End If

                        Dim ext As String = System.IO.Path.GetExtension(storedName).ToLowerInvariant()
                        Dim fileGuid As Guid
                        If Not Guid.TryParseExact(System.IO.Path.GetFileNameWithoutExtension(storedName), "N", fileGuid) Then
                            Throw New ApplicationException("The stored certificate name is invalid for request #" & requestID.ToString(CultureInfo.InvariantCulture) & ".")
                        End If
                        If ext <> ".pdf" AndAlso ext <> ".jpg" AndAlso ext <> ".jpeg" AndAlso ext <> ".png" Then
                            Throw New ApplicationException("Unsupported certificate format for request #" & requestID.ToString(CultureInfo.InvariantCulture) & ".")
                        End If

                        ' One certificate can be referenced by several days of one
                        ' sick leave request. Include the same stored file only once.
                        If Not seenFiles.Add(storedName) Then Continue For

                        If data Is Nothing OrElse data.LongLength <= 0 OrElse data.LongLength > MAX_ONE_FILE_BYTES Then
                            Throw New ApplicationException("The sick leave certificate is missing, empty, or exceeds 5 MB for request #" & requestID.ToString(CultureInfo.InvariantCulture) & ".")
                        End If
                        If totalBytes + data.LongLength > MAX_TOTAL_FILE_BYTES Then
                            Throw New ApplicationException("The selected certificates exceed 15 MB in total. Prepare the approval email in smaller groups.")
                        End If

                        Dim item As New ApprovalEmailCertificate()
                        item.FileName = "SickLeave_Request_" & requestID.ToString(CultureInfo.InvariantCulture) & ext
                        item.ContentType = If(ext = ".pdf", "application/pdf", If(ext = ".png", "image/png", "image/jpeg"))
                        item.Content = data
                        attachments.Add(item)
                        totalBytes += data.LongLength
                    Next
                End Using
            End Using

            If attachments.Count = 0 Then Throw New ApplicationException("No sick leave certificates were found in the selected pending requests.")
            draftBytes = BuildApprovalEmailMime(emailBody, attachments)

        Catch ex As UnauthorizedAccessException
            hfApprovalEmailDraftBody.Value = ""
            lblApprovalMessage.Text = Server.HtmlEncode(ex.Message)
            Return
        Catch ex As ApplicationException
            hfApprovalEmailDraftBody.Value = ""
            lblApprovalMessage.Text = Server.HtmlEncode(ex.Message)
            Return
        Catch ex As Exception
            hfApprovalEmailDraftBody.Value = ""
            lblApprovalMessage.Text = "Unable to create the approval email. Please check the stored certificates or contact TMS Administration."
            Return
        End Try

        ' A download is not a send or an approval. End the response so the
        ' HTML page is never appended to the .eml file.
        Response.Clear()
        Response.BufferOutput = True
        Response.ContentType = "message/rfc822"
        Response.Cache.SetCacheability(System.Web.HttpCacheability.NoCache)
        Response.Cache.SetNoStore()
        Response.AddHeader("Content-Disposition", "attachment; filename=""Overtime_Approval.eml""")
        Response.AddHeader("X-Content-Type-Options", "nosniff")
        Response.BinaryWrite(draftBytes)
        Response.End()
    End Sub

    Private Function BuildApprovalEmailMime(ByVal body As String, _
        ByVal attachments As System.Collections.Generic.List(Of ApprovalEmailCertificate)) As Byte()

        Dim boundary As String = "TMS_" & Guid.NewGuid().ToString("N")
        Dim mime As New System.Text.StringBuilder()

        ' X-Unsent is intentionally the FIRST header. Outlook versions that
        ' honor it open the .eml as an editable unsent message.
        mime.Append("X-Unsent: 1" & vbCrLf)
        mime.Append("Subject: Overtime Approval" & vbCrLf)
        mime.Append("MIME-Version: 1.0" & vbCrLf)
        mime.Append("Content-Type: multipart/mixed; boundary=""" & boundary & """" & vbCrLf & vbCrLf)

        mime.Append("--" & boundary & vbCrLf)
        mime.Append("Content-Type: text/plain; charset=UTF-8" & vbCrLf)
        mime.Append("Content-Transfer-Encoding: base64" & vbCrLf & vbCrLf)
        mime.Append(Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(body), Base64FormattingOptions.InsertLineBreaks) & vbCrLf)

        For Each item As ApprovalEmailCertificate In attachments
            mime.Append("--" & boundary & vbCrLf)
            mime.Append("Content-Type: " & item.ContentType & "; name=""" & item.FileName & """" & vbCrLf)
            mime.Append("Content-Transfer-Encoding: base64" & vbCrLf)
            mime.Append("Content-Disposition: attachment; filename=""" & item.FileName & """" & vbCrLf & vbCrLf)
            mime.Append(Convert.ToBase64String(item.Content, Base64FormattingOptions.InsertLineBreaks) & vbCrLf)
        Next

        mime.Append("--" & boundary & "--" & vbCrLf)

        ' All MIME headers are ASCII and the UTF-8 body/files are base64 encoded.
        ' No BOM or ASPX page markup is added to the downloadable draft.
        Return System.Text.Encoding.ASCII.GetBytes(mime.ToString())
    End Function

End Class
