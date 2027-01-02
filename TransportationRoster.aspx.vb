Imports System
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Configuration
Imports System.Globalization
Imports System.Web.UI
Imports System.Web.UI.WebControls
Imports System.IO
Imports System.Collections.Generic
Imports System.Linq
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Public Class TransportationRoster
    Inherits System.Web.UI.Page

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

    ' Transportation roster maintenance is an Admin function inside TMS.
    Private Sub EnsureAdminAccess()
        If Session("UserID") Is Nothing OrElse Session("per") Is Nothing Then
            Response.Redirect("login.aspx", False)
            Context.ApplicationInstance.CompleteRequest()
            Return
        End If

        Dim permissionValue As Integer = 0
        Integer.TryParse(Convert.ToString(Session("per")), permissionValue)

        If permissionValue <> 3 Then
            Response.StatusCode = 403
            Response.TrySkipIisCustomErrors = True
            Response.Write("<html><head><meta charset='utf-8' /><title>Access Denied</title></head>" & _
                           "<body style='font-family:Tahoma,Arial;padding:30px;'>" & _
                           "<h2 style='color:#7f0000;'>Access Denied</h2>" & _
                           "<p>Transportation Roster maintenance is available to TMS administrators only.</p>" & _
                           "</body></html>")
            Response.End()
        End If
    End Sub

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load

        Response.Charset = "utf-8"
        Response.ContentEncoding = System.Text.Encoding.UTF8

        EnsureAdminAccess()

        If Session("UserID") Is Nothing OrElse Session("per") Is Nothing Then
            Return
        End If

        If Not IsPostBack Then

            BindMasterLists()
            BindMonthYear()
            BindStaff()
            BindSectionGrid()

        End If

        ' Dynamic controls must be recreated on every request.
        BuildRosterGrid()

    End Sub

    ' Admin-only section management. Uses the existing TransportationSections table.
    Private Sub BindSectionGrid()
        Using con As New SqlConnection(conStr)
            Using cmd As New SqlCommand("SELECT SectionID, SectionName, DisplayOrder, IsActive FROM dbo.TransportationSections ORDER BY DisplayOrder, SectionName", con)
                Using da As New SqlDataAdapter(cmd)
                    Dim dt As New DataTable()
                    da.Fill(dt)
                    gvSections.DataSource = dt
                    gvSections.DataBind()
                End Using
            End Using
        End Using
    End Sub

    Protected Sub btnAddSection_Click(ByVal sender As Object, ByVal e As EventArgs)
        EnsureAdminAccess()
        hidActiveTab.Value = "sectionsPanel"
        lblSectionMessage.Text = ""

        Dim sectionName As String = txtNewSectionName.Text.Trim()
        Dim displayOrder As Integer
        If sectionName.Length = 0 OrElse sectionName.Length > 150 Then
            lblSectionMessage.Text = "Enter a section name (maximum 150 characters)."
            Return
        End If
        If Not Integer.TryParse(txtNewSectionOrder.Text.Trim(), displayOrder) OrElse displayOrder < 0 Then
            lblSectionMessage.Text = "Display Order must be a non-negative whole number."
            Return
        End If

        Try
            Using con As New SqlConnection(conStr)
                con.Open()
                Using tx As SqlTransaction = con.BeginTransaction(IsolationLevel.Serializable)
                    Using cmd As New SqlCommand("IF EXISTS (SELECT 1 FROM dbo.TransportationSections WITH (UPDLOCK, HOLDLOCK) WHERE LTRIM(RTRIM(SectionName)) = @SectionName) SELECT CAST(0 AS int) ELSE BEGIN INSERT INTO dbo.TransportationSections (SectionName, DisplayOrder, IsActive) VALUES (@SectionName, @DisplayOrder, 1); SELECT CAST(1 AS int) END", con, tx)
                        cmd.Parameters.Add("@SectionName", SqlDbType.NVarChar, 150).Value = sectionName
                        cmd.Parameters.Add("@DisplayOrder", SqlDbType.Int).Value = displayOrder
                        Dim inserted As Integer = Convert.ToInt32(cmd.ExecuteScalar())
                        If inserted = 0 Then
                            tx.Rollback()
                            lblSectionMessage.Text = "This section already exists."
                            Return
                        End If
                    End Using
                    tx.Commit()
                End Using
            End Using
            txtNewSectionName.Text = ""
            lblSectionMessage.Text = "Section added successfully."
            BindMasterLists()
            BindStaff()
            BindSectionGrid()
            BuildRosterGrid()
        Catch ex As Exception
            lblSectionMessage.Text = "Could not add section: " & Server.HtmlEncode(ex.Message)
        End Try
    End Sub

    ' Edits a section or deletes an unused section. Related employee records are never deleted.
    Protected Sub gvSections_RowCommand(ByVal sender As Object, ByVal e As GridViewCommandEventArgs)
        If e.CommandName <> "SaveSection" AndAlso e.CommandName <> "DeleteSection" Then Return
        EnsureAdminAccess()
        hidActiveTab.Value = "sectionsPanel"
        lblSectionMessage.Text = ""

        Dim sectionId As Integer
        If Not Integer.TryParse(Convert.ToString(e.CommandArgument), sectionId) OrElse sectionId <= 0 Then
            lblSectionMessage.Text = "Invalid section ID."
            Return
        End If
        Dim source As System.Web.UI.Control = TryCast(e.CommandSource, System.Web.UI.Control)
        Dim row As GridViewRow = Nothing
        If source IsNot Nothing Then row = TryCast(source.NamingContainer, GridViewRow)
        If row Is Nothing Then
            lblSectionMessage.Text = "Unable to locate the selected section."
            Return
        End If

        Try
            Using con As New SqlConnection(conStr)
                con.Open()
                Using tx As SqlTransaction = con.BeginTransaction(IsolationLevel.Serializable)
                    If e.CommandName = "DeleteSection" Then
                        Using countCmd As New SqlCommand("SELECT COUNT(*) FROM dbo.TransportationStaff WITH (UPDLOCK, HOLDLOCK) WHERE SectionID = @SectionID", con, tx)
                            countCmd.Parameters.Add("@SectionID", SqlDbType.Int).Value = sectionId
                            If Convert.ToInt32(countCmd.ExecuteScalar()) > 0 Then
                                tx.Rollback()
                                lblSectionMessage.Text = "Cannot delete this section because employees are assigned to it. Move the employees to another section first."
                                Return
                            End If
                        End Using
                        Using cmd As New SqlCommand("DELETE FROM dbo.TransportationSections WHERE SectionID = @SectionID", con, tx)
                            cmd.Parameters.Add("@SectionID", SqlDbType.Int).Value = sectionId
                            If cmd.ExecuteNonQuery() <> 1 Then
                                tx.Rollback()
                                lblSectionMessage.Text = "Section not found."
                                Return
                            End If
                        End Using
                        tx.Commit()
                        lblSectionMessage.Text = "Section deleted successfully."
                    Else
                        Dim txtName As TextBox = TryCast(row.FindControl("txtSectionNameRow"), TextBox)
                        Dim txtOrder As TextBox = TryCast(row.FindControl("txtSectionOrderRow"), TextBox)
                        Dim chkActive As CheckBox = TryCast(row.FindControl("chkSectionActiveRow"), CheckBox)
                        If txtName Is Nothing OrElse txtOrder Is Nothing OrElse chkActive Is Nothing Then
                            tx.Rollback()
                            lblSectionMessage.Text = "Unable to read section values."
                            Return
                        End If
                        Dim sectionName As String = txtName.Text.Trim()
                        Dim displayOrder As Integer
                        If sectionName.Length = 0 OrElse sectionName.Length > 150 OrElse
                           Not Integer.TryParse(txtOrder.Text.Trim(), displayOrder) OrElse displayOrder < 0 Then
                            tx.Rollback()
                            lblSectionMessage.Text = "Enter a section name (maximum 150 characters) and a non-negative display order."
                            Return
                        End If
                        Using checkCmd As New SqlCommand("SELECT COUNT(*) FROM dbo.TransportationSections WITH (UPDLOCK, HOLDLOCK) WHERE LTRIM(RTRIM(SectionName)) = @SectionName AND SectionID <> @SectionID", con, tx)
                            checkCmd.Parameters.Add("@SectionName", SqlDbType.NVarChar, 150).Value = sectionName
                            checkCmd.Parameters.Add("@SectionID", SqlDbType.Int).Value = sectionId
                            If Convert.ToInt32(checkCmd.ExecuteScalar()) > 0 Then
                                tx.Rollback()
                                lblSectionMessage.Text = "Another section already has this name."
                                Return
                            End If
                        End Using
                        Using cmd As New SqlCommand("UPDATE dbo.TransportationSections SET SectionName = @SectionName, DisplayOrder = @DisplayOrder, IsActive = @IsActive WHERE SectionID = @SectionID", con, tx)
                            cmd.Parameters.Add("@SectionName", SqlDbType.NVarChar, 150).Value = sectionName
                            cmd.Parameters.Add("@DisplayOrder", SqlDbType.Int).Value = displayOrder
                            cmd.Parameters.Add("@IsActive", SqlDbType.Bit).Value = chkActive.Checked
                            cmd.Parameters.Add("@SectionID", SqlDbType.Int).Value = sectionId
                            If cmd.ExecuteNonQuery() <> 1 Then
                                tx.Rollback()
                                lblSectionMessage.Text = "Section not found."
                                Return
                            End If
                        End Using
                        tx.Commit()
                        lblSectionMessage.Text = "Section updated successfully."
                    End If
                End Using
            End Using
            BindMasterLists()
            BindStaff()
            BindSectionGrid()
            BuildRosterGrid()
        Catch ex As SqlException
            If ex.Number = 547 Then
                lblSectionMessage.Text = "This section is referenced by other records and cannot be deleted. Deactivate it instead."
            ElseIf ex.Number = 2601 OrElse ex.Number = 2627 Then
                lblSectionMessage.Text = "Another section already has this name."
            Else
                lblSectionMessage.Text = "Section operation failed: " & Server.HtmlEncode(ex.Message)
            End If
        Catch ex As Exception
            lblSectionMessage.Text = "Section operation failed: " & Server.HtmlEncode(ex.Message)
        End Try
    End Sub

    ' Loads section and working-pattern dropdowns.
    Private Sub BindMasterLists()

        BindSections(ddlRosterSection, True)
        BindSections(ddlStaffSection, False)
        BindSections(ddlStaffFilterSection, True)

        BindPatterns(ddlStaffPattern)

    End Sub

    ' Loads active Transportation sections.
    Private Sub BindSections(ByVal ddl As DropDownList, ByVal includeAll As Boolean)

        Dim dt As New DataTable()

        Using con As New SqlConnection(conStr)

            Using cmd As New SqlCommand("SELECT SectionID, SectionName FROM TransportationSections WHERE IsActive = 1 ORDER BY DisplayOrder, SectionName", con)

                Using da As New SqlDataAdapter(cmd)

                    da.Fill(dt)

                End Using

            End Using

        End Using

        ddl.Items.Clear()

        If includeAll Then

            ddl.Items.Add(New ListItem("All Sections", "0"))

        End If

        For Each dr As DataRow In dt.Rows

            ddl.Items.Add(New ListItem(Convert.ToString(dr("SectionName")), Convert.ToString(dr("SectionID"))))

        Next

    End Sub

    ' Loads active Transportation work patterns.
    Private Sub BindPatterns(ByVal ddl As DropDownList)

        Dim dt As New DataTable()

        Using con As New SqlConnection(conStr)

            Using cmd As New SqlCommand("SELECT PatternID, PatternName FROM TransportationWorkPatterns WHERE IsActive = 1 ORDER BY DisplayOrder, PatternName", con)

                Using da As New SqlDataAdapter(cmd)

                    da.Fill(dt)

                End Using

            End Using

        End Using

        ddl.Items.Clear()

        For Each dr As DataRow In dt.Rows

            ddl.Items.Add(New ListItem(Convert.ToString(dr("PatternName")), Convert.ToString(dr("PatternID"))))

        Next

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

    ' Gets the selected roster section.
    Private Function GetRosterSectionID() As Integer

        Dim sectionId As Integer = 0

        Integer.TryParse(ddlRosterSection.SelectedValue, sectionId)

        Return sectionId

    End Function

    ' Gets the first day of the selected month.
    Private Function GetSelectedMonthStart() As DateTime

        Dim monthNumber As Integer = DateTime.Today.Month
        Dim yearNumber As Integer = DateTime.Today.Year

        Integer.TryParse(ddlMonth.SelectedValue, monthNumber)
        Integer.TryParse(ddlYear.SelectedValue, yearNumber)

        If monthNumber < 1 OrElse monthNumber > 12 Then

            monthNumber = DateTime.Today.Month

        End If

        If yearNumber < 2000 OrElse yearNumber > 2100 Then

            yearNumber = DateTime.Today.Year

        End If

        Return New DateTime(yearNumber, monthNumber, 1)

    End Function

    ' Returns active staff for one section, or all active sections when sectionId = 0.
    Private Function GetActiveStaff(ByVal sectionId As Integer) As DataTable

        Dim dt As New DataTable()

        Using con As New SqlConnection(conStr)

            Dim sql As String = "SELECT st.StaffID, st.EmployeeID, st.EmployeeName, st.SectionID, st.PatternID, ts.SectionName " & _
                                "FROM TransportationStaff st " & _
                                "INNER JOIN TransportationSections ts ON ts.SectionID = st.SectionID " & _
                                "WHERE st.IsActive = 1 AND ts.IsActive = 1 "

            If sectionId > 0 Then
                sql &= "AND st.SectionID = @SectionID "
            End If

            sql &= "ORDER BY ts.DisplayOrder, ts.SectionName, st.DisplayOrder, st.EmployeeName, st.EmployeeID"

            Using cmd As New SqlCommand(sql, con)

                If sectionId > 0 Then
                    cmd.Parameters.Add("@SectionID", SqlDbType.Int).Value = sectionId
                End If

                Using da As New SqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using

            End Using

        End Using

        Return dt

    End Function

    ' Returns schedule records for one section, or all active sections when sectionId = 0.
    Private Function GetSchedule(ByVal sectionId As Integer, ByVal dateFrom As DateTime, ByVal dateTo As DateTime) As DataTable

        Dim dt As New DataTable()

        Using con As New SqlConnection(conStr)

            Dim sql As String = "SELECT s.StaffID, s.WorkDate, s.ShiftTypeID " & _
                                "FROM TransportationSchedule s " & _
                                "INNER JOIN TransportationStaff st ON st.StaffID = s.StaffID " & _
                                "INNER JOIN TransportationSections ts ON ts.SectionID = st.SectionID " & _
                                "WHERE st.IsActive = 1 AND ts.IsActive = 1 " & _
                                "AND s.WorkDate >= @DateFrom AND s.WorkDate < @DateTo "

            If sectionId > 0 Then
                sql &= "AND st.SectionID = @SectionID "
            End If

            Using cmd As New SqlCommand(sql, con)

                If sectionId > 0 Then
                    cmd.Parameters.Add("@SectionID", SqlDbType.Int).Value = sectionId
                End If

                cmd.Parameters.Add("@DateFrom", SqlDbType.Date).Value = dateFrom.Date
                cmd.Parameters.Add("@DateTo", SqlDbType.Date).Value = dateTo.Date

                Using da As New SqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using

            End Using

        End Using

        Return dt

    End Function

    ' Returns active shift types.
    Private Function GetShiftTypes() As DataTable

        Dim dt As New DataTable()

        Using con As New SqlConnection(conStr)

            Using cmd As New SqlCommand("SELECT ShiftTypeID, ShiftCode, ShiftName FROM TransportationShiftTypes WHERE IsActive = 1 ORDER BY DisplayOrder, ShiftCode", con)

                Using da As New SqlDataAdapter(cmd)

                    da.Fill(dt)

                End Using

            End Using

        End Using

        Return dt

    End Function

    ' Finds the saved shift type for an employee/date.
    Private Function FindScheduledShift(ByVal schedule As DataTable, ByVal staffId As Integer, ByVal workDate As DateTime) As String

        For Each dr As DataRow In schedule.Rows

            If Convert.ToInt32(dr("StaffID")) = staffId Then

                If Convert.ToDateTime(dr("WorkDate")).Date = workDate.Date Then

                    Return Convert.ToString(dr("ShiftTypeID"))

                End If

            End If

        Next

        Return ""

    End Function

    ' Builds the monthly horizontal roster.
    Private Sub BuildRosterGrid()

        phRoster.Controls.Clear()

        If ddlRosterSection.Items.Count = 0 Then

            lblRosterSummary.Text = "No active Transportation sections found."
            Return

        End If

        If ddlMonth.Items.Count = 0 Then

            Return

        End If

        If ddlYear.Items.Count = 0 Then

            Return

        End If

        Dim sectionId As Integer = GetRosterSectionID()


        Dim monthStart As DateTime = GetSelectedMonthStart()
        Dim monthEnd As DateTime = monthStart.AddMonths(1)

        Dim daysInMonth As Integer = DateTime.DaysInMonth(monthStart.Year, monthStart.Month)

        Dim staff As DataTable = GetActiveStaff(sectionId)
        Dim schedule As DataTable = GetSchedule(sectionId, monthStart, monthEnd)
        Dim shiftTypes As DataTable = GetShiftTypes()

        lblRosterSummary.Text = Server.HtmlEncode(ddlRosterSection.SelectedItem.Text) & " - " & monthStart.ToString("MMMM yyyy", CultureInfo.InvariantCulture) & " | Employees: " & staff.Rows.Count.ToString()

        Dim rosterTable As New System.Web.UI.WebControls.Table()

        rosterTable.ID = "tblMonthlyRoster"
        rosterTable.CssClass = "rosterTable"

        Dim headerRow As New TableHeaderRow()

        Dim employeeHeader As New TableHeaderCell()

        employeeHeader.Text = "<input type=""checkbox"" id=""rosterAllStaff"" class=""rosterStaffMaster"" title=""Select all employees for weekday assignment"" aria-label=""Select all employees"" /> Employee"
        employeeHeader.CssClass = "staffHead"

        headerRow.Cells.Add(employeeHeader)

        Dim dayNumber As Integer

        For dayNumber = 1 To daysInMonth

            Dim currentDate As New DateTime(monthStart.Year, monthStart.Month, dayNumber)

            Dim headerCell As New TableHeaderCell()

            headerCell.CssClass = "dayHead rosterColumnHeader"
            headerCell.Attributes("data-roster-date") = currentDate.ToString("yyyyMMdd", CultureInfo.InvariantCulture)
            headerCell.Attributes("title") = "Click to select or deselect this date for all employees."
            headerCell.Text = dayNumber.ToString("00") & "<span class=""dayName"">" & currentDate.ToString("ddd", CultureInfo.InvariantCulture) & "</span>"

            headerRow.Cells.Add(headerCell)

        Next

        rosterTable.Rows.Add(headerRow)

        For Each staffRow As DataRow In staff.Rows

            Dim staffId As Integer = Convert.ToInt32(staffRow("StaffID"))

            Dim rosterRow As New TableRow()

            Dim employeeCell As New TableCell()

            employeeCell.CssClass = "staffCell rosterRowHeader"
            employeeCell.Attributes("data-roster-row") = staffId.ToString(CultureInfo.InvariantCulture)
            employeeCell.Attributes("title") = "Check the box for weekday assignment, or click the name to select the entire employee row."
            employeeCell.Text = "<input type=""checkbox"" class=""rosterStaffCheck"" value=""" & staffId.ToString(CultureInfo.InvariantCulture) & """ title=""Select employee for weekday assignment"" aria-label=""Select employee"" /> " & _
                                Server.HtmlEncode(Convert.ToString(staffRow("EmployeeID"))) & " - " & Server.HtmlEncode(Convert.ToString(staffRow("EmployeeName")))
            If sectionId = 0 Then
                employeeCell.Text &= "<br/><span style=""font-size:11px;color:#667085;"">" & Server.HtmlEncode(Convert.ToString(staffRow("SectionName"))) & "</span>"
            End If

            rosterRow.Cells.Add(employeeCell)

            For dayNumber = 1 To daysInMonth

                Dim currentDate As New DateTime(monthStart.Year, monthStart.Month, dayNumber)

                Dim rosterCell As New TableCell()
                rosterCell.CssClass = "rosterSelectableCell"
                If currentDate.DayOfWeek = DayOfWeek.Friday Then
                    rosterCell.CssClass &= " weekend"
                End If
                rosterCell.Attributes("data-roster-cell") = "1"
                rosterCell.Attributes("data-roster-row") = staffId.ToString(CultureInfo.InvariantCulture)
                rosterCell.Attributes("data-roster-day") = CInt(currentDate.DayOfWeek).ToString(CultureInfo.InvariantCulture)
                rosterCell.Attributes("data-roster-date") = currentDate.ToString("yyyyMMdd", CultureInfo.InvariantCulture)

                Dim ddlShift As New DropDownList()

                ddlShift.ID = "sh_" & staffId.ToString() & "_" & currentDate.ToString("yyyyMMdd")
                ddlShift.CssClass = "shiftSelect"

                ddlShift.Items.Add(New ListItem("", ""))

                For Each shiftRow As DataRow In shiftTypes.Rows

                    ddlShift.Items.Add(New ListItem(Convert.ToString(shiftRow("ShiftCode")), Convert.ToString(shiftRow("ShiftTypeID"))))

                Next

                Dim selectedShift As String = FindScheduledShift(schedule, staffId, currentDate)

                If selectedShift <> "" Then

                    If ddlShift.Items.FindByValue(selectedShift) IsNot Nothing Then

                        ddlShift.SelectedValue = selectedShift

                    End If

                End If

                rosterCell.Controls.Add(New LiteralControl("<input type=""checkbox"" class=""rosterCellCheck"" title=""Select this cell for bulk assignment"" aria-label=""Select shift cell"" />"))
                rosterCell.Controls.Add(ddlShift)

                rosterRow.Cells.Add(rosterCell)

            Next

            rosterTable.Rows.Add(rosterRow)

        Next

        phRoster.Controls.Add(rosterTable)

    End Sub

    ' Adds a Transportation employee.
    Protected Sub btnAddStaff_Click(ByVal sender As Object, ByVal e As EventArgs)

        hidActiveTab.Value = "staffPanel"
        lblStaffMessage.Text = ""

        Dim employeeId As Integer

        If Not Integer.TryParse(txtEmployeeID.Text.Trim(), employeeId) Then

            lblStaffMessage.Text = "Employee ID must be numeric."
            Return

        End If

        If txtEmployeeName.Text.Trim() = "" Then

            lblStaffMessage.Text = "Employee name is required."
            Return

        End If

        Dim sectionId As Integer = 0
        Dim patternId As Integer = 0

        Integer.TryParse(ddlStaffSection.SelectedValue, sectionId)
        Integer.TryParse(ddlStaffPattern.SelectedValue, patternId)

        If sectionId <= 0 Then

            lblStaffMessage.Text = "Please select a section."
            Return

        End If

        If patternId <= 0 Then

            lblStaffMessage.Text = "Please select a working pattern."
            Return

        End If

        Try

            Using con As New SqlConnection(conStr)

                Using cmd As New SqlCommand("INSERT INTO TransportationStaff (EmployeeID, EmployeeName, SectionID, PatternID, IsActive, CreatedDate) VALUES (@EmployeeID, @EmployeeName, @SectionID, @PatternID, 1, GETDATE())", con)

                    cmd.Parameters.Add("@EmployeeID", SqlDbType.Int).Value = employeeId
                    cmd.Parameters.Add("@EmployeeName", SqlDbType.NVarChar, 150).Value = txtEmployeeName.Text.Trim()
                    cmd.Parameters.Add("@SectionID", SqlDbType.Int).Value = sectionId
                    cmd.Parameters.Add("@PatternID", SqlDbType.Int).Value = patternId

                    con.Open()

                    cmd.ExecuteNonQuery()

                End Using

            End Using

            txtEmployeeID.Text = ""
            txtEmployeeName.Text = ""

            lblStaffMessage.Text = "Employee added successfully."

            BindStaff()
            BuildRosterGrid()

        Catch ex As SqlException

            If ex.Number = 2627 OrElse ex.Number = 2601 Then

                lblStaffMessage.Text = "This Employee ID already exists."

            Else

                lblStaffMessage.Text = "Unable to add employee: " & Server.HtmlEncode(ex.Message)

            End If

        Catch ex As Exception

            lblStaffMessage.Text = "Unable to add employee: " & Server.HtmlEncode(ex.Message)

        End Try

    End Sub

    ' Loads Transportation staff into the maintenance grid.
    Private Sub BindStaff()

        Dim sectionId As Integer = 0

        If ddlStaffFilterSection.Items.Count > 0 Then

            Integer.TryParse(ddlStaffFilterSection.SelectedValue, sectionId)

        End If

        Dim dt As New DataTable()

        Using con As New SqlConnection(conStr)

            Using cmd As New SqlCommand()

                cmd.Connection = con

                Dim sql As String = "SELECT st.StaffID, st.EmployeeID, st.EmployeeName, st.SectionID, st.PatternID, st.IsActive, " & _
                    "CASE WHEN lb.StaffID IS NULL THEN '' ELSE CONVERT(varchar(30),CAST(lb.OpeningDays AS decimal(7,2))) END AS LeaveOpeningText, " & _
                    "CASE WHEN lb.StaffID IS NULL THEN '' ELSE CONVERT(varchar(10),lb.BalanceAsOf,103) END AS LeaveAsOfText " & _
                    "FROM dbo.TransportationStaff st LEFT JOIN dbo.TransportationAnnualLeaveBalance lb ON lb.StaffID=st.StaffID AND lb.LeaveYear=YEAR(GETDATE()) WHERE 1 = 1 "

                If sectionId > 0 Then

                    sql = sql & "AND st.SectionID = @SectionID "

                    cmd.Parameters.Add("@SectionID", SqlDbType.Int).Value = sectionId

                End If

                sql = sql & "ORDER BY st.DisplayOrder, st.EmployeeName, st.EmployeeID"

                cmd.CommandText = sql

                Using da As New SqlDataAdapter(cmd)

                    da.Fill(dt)

                End Using

            End Using

        End Using

        gvStaff.DataSource = dt
        gvStaff.DataBind()

    End Sub

    ' Populates section and work-pattern dropdowns in each staff row.
    Protected Sub gvStaff_RowDataBound(ByVal sender As Object, ByVal e As GridViewRowEventArgs)

        If e.Row.RowType <> DataControlRowType.DataRow Then

            Return

        End If

        Dim drv As DataRowView = TryCast(e.Row.DataItem, DataRowView)

        If drv Is Nothing Then

            Return

        End If

        Dim ddlSection As DropDownList = TryCast(e.Row.FindControl("ddlGridSection"), DropDownList)
        Dim ddlPattern As DropDownList = TryCast(e.Row.FindControl("ddlGridPattern"), DropDownList)

        If ddlSection IsNot Nothing Then

            BindSections(ddlSection, False)

            Dim sectionValue As String = Convert.ToString(drv("SectionID"))

            If ddlSection.Items.FindByValue(sectionValue) IsNot Nothing Then

                ddlSection.SelectedValue = sectionValue

            End If

        End If

        If ddlPattern IsNot Nothing Then

            BindPatterns(ddlPattern)

            Dim patternValue As String = Convert.ToString(drv("PatternID"))

            If ddlPattern.Items.FindByValue(patternValue) IsNot Nothing Then

                ddlPattern.SelectedValue = patternValue

            End If

        End If

    End Sub

    ' Saves one Transportation employee row.
    Protected Sub gvStaff_RowCommand(ByVal sender As Object, ByVal e As GridViewCommandEventArgs)

        If e.CommandName <> "SaveStaff" Then

            Return

        End If

        hidActiveTab.Value = "staffPanel"
        lblStaffMessage.Text = ""

        Dim staffId As Integer = 0

        If Not Integer.TryParse(Convert.ToString(e.CommandArgument), staffId) Then

            lblStaffMessage.Text = "Unable to identify the employee."
            Return

        End If

        Dim sourceControl As System.Web.UI.Control = TryCast(e.CommandSource, System.Web.UI.Control)

        If sourceControl Is Nothing Then

            lblStaffMessage.Text = "Unable to identify the employee row."
            Return

        End If

        Dim row As GridViewRow = TryCast(sourceControl.NamingContainer, GridViewRow)

        If row Is Nothing Then

            lblStaffMessage.Text = "Unable to identify the employee row."
            Return

        End If

        Dim txtName As TextBox = TryCast(row.FindControl("txtGridEmployeeName"), TextBox)
        Dim ddlSection As DropDownList = TryCast(row.FindControl("ddlGridSection"), DropDownList)
        Dim ddlPattern As DropDownList = TryCast(row.FindControl("ddlGridPattern"), DropDownList)
        Dim chkActive As CheckBox = TryCast(row.FindControl("chkGridActive"), CheckBox)
        Dim txtLeaveBalance As TextBox = TryCast(row.FindControl("txtGridLeaveBalance"), TextBox)
        Dim txtLeaveAsOf As TextBox = TryCast(row.FindControl("txtGridLeaveAsOf"), TextBox)

        If txtName Is Nothing OrElse ddlSection Is Nothing OrElse ddlPattern Is Nothing OrElse chkActive Is Nothing OrElse txtLeaveBalance Is Nothing OrElse txtLeaveAsOf Is Nothing Then

            lblStaffMessage.Text = "Unable to read employee values."
            Return

        End If

        If txtName.Text.Trim() = "" Then

            lblStaffMessage.Text = "Employee name is required."
            Return

        End If

        Dim sectionId As Integer = 0
        Dim patternId As Integer = 0

        Integer.TryParse(ddlSection.SelectedValue, sectionId)
        Integer.TryParse(ddlPattern.SelectedValue, patternId)

        If sectionId <= 0 OrElse patternId <= 0 Then

            lblStaffMessage.Text = "Section and Working Pattern are required."
            Return

        End If

        Try
            Dim saveLeave As Boolean = Not String.IsNullOrWhiteSpace(txtLeaveBalance.Text) OrElse Not String.IsNullOrWhiteSpace(txtLeaveAsOf.Text)
            Dim opening As Decimal = 0D
            Dim asOf As DateTime = DateTime.MinValue
            If saveLeave Then
                If Not Decimal.TryParse(txtLeaveBalance.Text.Trim(), NumberStyles.Number, CultureInfo.InvariantCulture, opening) OrElse opening < 0D OrElse opening > 366D Then Throw New ApplicationException("Annual leave balance must be between 0 and 366 days. Use '.' for decimals.")
                If Not DateTime.TryParseExact(txtLeaveAsOf.Text.Trim(), "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, asOf) Then Throw New ApplicationException("Balance As Of must use dd/MM/yyyy.")
                If asOf.Year <> DateTime.Today.Year Then Throw New ApplicationException("Balance As Of must be within the current year. Existing balances for other years are retained.")
            End If
            Using con As New SqlConnection(conStr)
                con.Open()
                Using tran As SqlTransaction = con.BeginTransaction(IsolationLevel.Serializable)
                    Try
                        Dim factor As Decimal = 1D
                        Using patternCmd As New SqlCommand("SELECT PatternName, HoursPerDay FROM dbo.TransportationWorkPatterns WHERE PatternID=@Pattern AND IsActive=1", con, tran)
                            patternCmd.Parameters.Add("@Pattern", SqlDbType.Int).Value = patternId
                            Using pr As SqlDataReader = patternCmd.ExecuteReader()
                                If Not pr.Read() Then Throw New ApplicationException("Invalid working pattern.")
                                Dim hoursPerDay As Decimal = 0D
                                If Not Convert.IsDBNull(pr("HoursPerDay")) Then
                                    Decimal.TryParse(Convert.ToString(pr("HoursPerDay"), CultureInfo.InvariantCulture), NumberStyles.Number, CultureInfo.InvariantCulture, hoursPerDay)
                                End If
                                Dim normalized As String = Convert.ToString(pr("PatternName")).ToLowerInvariant().Replace("-", "").Replace(" ", "")
                                If hoursPerDay >= 12D OrElse (hoursPerDay <= 0D AndAlso normalized.Contains("12")) Then
                                    factor = 1.33D
                                Else
                                    factor = 1.00D
                                End If
                            End Using
                        End Using
                        Using cmd As New SqlCommand("UPDATE dbo.TransportationStaff SET EmployeeName=@EmployeeName,SectionID=@SectionID,PatternID=@PatternID,IsActive=@IsActive,ModifiedDate=GETDATE() WHERE StaffID=@StaffID", con, tran)
                            cmd.Parameters.Add("@EmployeeName", SqlDbType.NVarChar, 150).Value = txtName.Text.Trim()
                            cmd.Parameters.Add("@SectionID", SqlDbType.Int).Value = sectionId
                            cmd.Parameters.Add("@PatternID", SqlDbType.Int).Value = patternId
                            cmd.Parameters.Add("@IsActive", SqlDbType.Bit).Value = chkActive.Checked
                            cmd.Parameters.Add("@StaffID", SqlDbType.Int).Value = staffId
                            If cmd.ExecuteNonQuery() <> 1 Then Throw New ApplicationException("Employee was not found.")
                        End Using
                        Dim previous As Decimal = 0D, previousFactor As Decimal = 1D, previousDate As DateTime = DateTime.MinValue
                        Dim existed As Boolean = False
                        Using oldCmd As New SqlCommand("SELECT OpeningDays,BalanceAsOf,AnnualLeaveDayFactor FROM dbo.TransportationAnnualLeaveBalance WITH (UPDLOCK,HOLDLOCK) WHERE StaffID=@Staff AND LeaveYear=@Year", con, tran)
                            oldCmd.Parameters.Add("@Staff", SqlDbType.Int).Value = staffId
                            oldCmd.Parameters.Add("@Year", SqlDbType.Int).Value = DateTime.Today.Year
                            Using rd As SqlDataReader = oldCmd.ExecuteReader()
                                If rd.Read() Then
                                    existed = True
                                    previous = Convert.ToDecimal(rd("OpeningDays"))
                                    previousDate = Convert.ToDateTime(rd("BalanceAsOf")).Date
                                    previousFactor = Convert.ToDecimal(rd("AnnualLeaveDayFactor"))
                                End If
                            End Using
                        End Using
                        ' Blank fields mean no new balance. Existing balances are never erased by a blank input.
                        If existed OrElse saveLeave Then
                            If Not saveLeave Then
                                opening = previous
                                asOf = previousDate
                            End If
                            If Not existed OrElse opening <> previous OrElse asOf <> previousDate OrElse factor <> previousFactor Then
                                Using cmd As New SqlCommand(If(existed, "UPDATE dbo.TransportationAnnualLeaveBalance SET OpeningDays=@Opening,BalanceAsOf=@AsOf,AnnualLeaveDayFactor=@Factor,UpdatedByUserID=@User,UpdatedAt=SYSUTCDATETIME() WHERE StaffID=@Staff AND LeaveYear=@Year", "INSERT INTO dbo.TransportationAnnualLeaveBalance(StaffID,LeaveYear,OpeningDays,BalanceAsOf,AnnualLeaveDayFactor,UpdatedByUserID) VALUES(@Staff,@Year,@Opening,@AsOf,@Factor,@User)"), con, tran)
                                    cmd.Parameters.Add("@Staff", SqlDbType.Int).Value = staffId
                                    cmd.Parameters.Add("@Year", SqlDbType.Int).Value = DateTime.Today.Year
                                    cmd.Parameters.Add("@Opening", SqlDbType.Decimal).Value = opening
                                    cmd.Parameters("@Opening").Precision = 7 : cmd.Parameters("@Opening").Scale = 2
                                    cmd.Parameters.Add("@AsOf", SqlDbType.Date).Value = asOf.Date
                                    cmd.Parameters.Add("@Factor", SqlDbType.Decimal).Value = factor
                                    cmd.Parameters("@Factor").Precision = 4 : cmd.Parameters("@Factor").Scale = 2
                                    cmd.Parameters.Add("@User", SqlDbType.Int).Value = Convert.ToInt32(Session("UserID"))
                                    cmd.ExecuteNonQuery()
                                End Using
                                Using auditCmd As New SqlCommand("INSERT INTO dbo.TransportationAnnualLeaveBalanceAudit(StaffID,LeaveYear,PreviousOpeningDays,NewOpeningDays,PreviousBalanceAsOf,NewBalanceAsOf,PreviousAnnualLeaveDayFactor,NewAnnualLeaveDayFactor,ChangedByUserID) VALUES(@Staff,@Year,@Previous,@New,@PreviousAsOf,@NewAsOf,@PreviousFactor,@NewFactor,@User)", con, tran)
                                    auditCmd.Parameters.Add("@Staff", SqlDbType.Int).Value = staffId
                                    auditCmd.Parameters.Add("@Year", SqlDbType.Int).Value = DateTime.Today.Year
                                    auditCmd.Parameters.Add("@Previous", SqlDbType.Decimal).Value = If(existed, CType(previous, Object), DBNull.Value)
                                    auditCmd.Parameters("@Previous").Precision = 7 : auditCmd.Parameters("@Previous").Scale = 2
                                    auditCmd.Parameters.Add("@New", SqlDbType.Decimal).Value = opening
                                    auditCmd.Parameters("@New").Precision = 7 : auditCmd.Parameters("@New").Scale = 2
                                    auditCmd.Parameters.Add("@PreviousAsOf", SqlDbType.Date).Value = If(existed, CType(previousDate, Object), DBNull.Value)
                                    auditCmd.Parameters.Add("@NewAsOf", SqlDbType.Date).Value = asOf.Date
                                    auditCmd.Parameters.Add("@PreviousFactor", SqlDbType.Decimal).Value = If(existed, CType(previousFactor, Object), DBNull.Value)
                                    auditCmd.Parameters("@PreviousFactor").Precision = 4 : auditCmd.Parameters("@PreviousFactor").Scale = 2
                                    auditCmd.Parameters.Add("@NewFactor", SqlDbType.Decimal).Value = factor
                                    auditCmd.Parameters("@NewFactor").Precision = 4 : auditCmd.Parameters("@NewFactor").Scale = 2
                                    auditCmd.Parameters.Add("@User", SqlDbType.Int).Value = Convert.ToInt32(Session("UserID"))
                                    auditCmd.ExecuteNonQuery()
                                End Using
                            End If
                        End If
                        tran.Commit()
                    Catch
                        tran.Rollback()
                        Throw
                    End Try
                End Using
            End Using

            lblStaffMessage.Text = "Employee updated successfully."

            BindStaff()
            BuildRosterGrid()

        Catch ex As Exception

            lblStaffMessage.Text = "Unable to update employee: " & Server.HtmlEncode(ex.Message)

        End Try

    End Sub

    ' Reloads the staff grid when its section filter changes.
    Protected Sub ddlStaffFilterSection_SelectedIndexChanged(ByVal sender As Object, ByVal e As EventArgs)

        hidActiveTab.Value = "staffPanel"

        BindStaff()

    End Sub

    ' Reloads roster after section selection changes.
    Protected Sub ddlRosterSection_SelectedIndexChanged(ByVal sender As Object, ByVal e As EventArgs)

        hidActiveTab.Value = "rosterPanel"
        lblRosterMessage.Text = ""

        BuildRosterGrid()

    End Sub

    ' Reloads roster after month selection changes.
    Protected Sub ddlMonth_SelectedIndexChanged(ByVal sender As Object, ByVal e As EventArgs)

        hidActiveTab.Value = "rosterPanel"
        lblRosterMessage.Text = ""

        BuildRosterGrid()

    End Sub

    ' Reloads roster after year selection changes.
    Protected Sub ddlYear_SelectedIndexChanged(ByVal sender As Object, ByVal e As EventArgs)

        hidActiveTab.Value = "rosterPanel"
        lblRosterMessage.Text = ""

        BuildRosterGrid()

    End Sub

    ' Explicit roster reload button.
    Protected Sub btnLoadRoster_Click(ByVal sender As Object, ByVal e As EventArgs)

        hidActiveTab.Value = "rosterPanel"
        lblRosterMessage.Text = ""

        BuildRosterGrid()

    End Sub

    ' Saves all roster cells for the selected section/month.
    Protected Sub btnSaveRoster_Click(ByVal sender As Object, ByVal e As EventArgs)

        hidActiveTab.Value = "rosterPanel"
        lblRosterMessage.Text = ""

        Dim sectionId As Integer = GetRosterSectionID()


        Dim monthStart As DateTime = GetSelectedMonthStart()
        Dim daysInMonth As Integer = DateTime.DaysInMonth(monthStart.Year, monthStart.Month)

        Dim staff As DataTable = GetActiveStaff(sectionId)

        Dim changedBy As String = Convert.ToString(Session("UserName")).Trim()

        If changedBy = "" Then
            changedBy = Convert.ToString(Session("UserID")).Trim()
        End If

        If changedBy = "" AndAlso Context IsNot Nothing Then

            If Context.User IsNot Nothing Then

                If Context.User.Identity IsNot Nothing Then

                    If Context.User.Identity.Name IsNot Nothing Then

                        If Context.User.Identity.Name.Trim() <> "" Then

                            changedBy = Context.User.Identity.Name.Trim()

                        End If

                    End If

                End If

            End If

        End If

        Using con As New SqlConnection(conStr)

            con.Open()

            Using tran As SqlTransaction = con.BeginTransaction()

                Try

                    For Each staffRow As DataRow In staff.Rows

                        Dim staffId As Integer = Convert.ToInt32(staffRow("StaffID"))

                        Dim dayNumber As Integer

                        For dayNumber = 1 To daysInMonth

                            Dim workDate As New DateTime(monthStart.Year, monthStart.Month, dayNumber)

                            Dim controlId As String = "sh_" & staffId.ToString() & "_" & workDate.ToString("yyyyMMdd")

                            Dim ddlShift As DropDownList = FindControlRecursive(phRoster, controlId)

                            If ddlShift IsNot Nothing Then

                                Dim newShiftTypeId As Integer = 0

                                Integer.TryParse(ddlShift.SelectedValue, newShiftTypeId)

                                SaveScheduleCell(con, tran, staffId, workDate, newShiftTypeId, changedBy)

                            End If

                        Next

                    Next

                    tran.Commit()

                    lblRosterMessage.Text = "Roster saved successfully."

                Catch ex As Exception

                    Try

                        tran.Rollback()

                    Catch

                    End Try

                    lblRosterMessage.Text = "Unable to save roster: " & Server.HtmlEncode(ex.Message)

                End Try

            End Using

        End Using

        BuildRosterGrid()

    End Sub

    ' Inserts, updates or removes one employee/date schedule record.
    Private Sub SaveScheduleCell(ByVal con As SqlConnection, ByVal tran As SqlTransaction, ByVal staffId As Integer, ByVal workDate As DateTime, ByVal newShiftTypeId As Integer, ByVal changedBy As String)

        Dim scheduleId As Integer = 0
        Dim oldShiftTypeId As Integer = 0

        Using cmd As New SqlCommand("SELECT ScheduleID, ShiftTypeID FROM TransportationSchedule WHERE StaffID = @StaffID AND WorkDate = @WorkDate", con, tran)

            cmd.Parameters.Add("@StaffID", SqlDbType.Int).Value = staffId
            cmd.Parameters.Add("@WorkDate", SqlDbType.Date).Value = workDate.Date

            Using reader As SqlDataReader = cmd.ExecuteReader()

                If reader.Read() Then

                    scheduleId = Convert.ToInt32(reader("ScheduleID"))
                    oldShiftTypeId = Convert.ToInt32(reader("ShiftTypeID"))

                End If

            End Using

        End Using

        If newShiftTypeId <= 0 Then

            If scheduleId > 0 Then

                Using cmd As New SqlCommand("DELETE FROM TransportationSchedule WHERE ScheduleID = @ScheduleID", con, tran)

                    cmd.Parameters.Add("@ScheduleID", SqlDbType.Int).Value = scheduleId

                    cmd.ExecuteNonQuery()

                End Using

                InsertAudit(con, tran, scheduleId, staffId, workDate, oldShiftTypeId, 0, "DELETE", changedBy)

            End If

            Return

        End If

        If scheduleId = 0 Then

            Using cmd As New SqlCommand("INSERT INTO TransportationSchedule (StaffID, WorkDate, ShiftTypeID, IsManualChange, CreatedBy, CreatedDate) VALUES (@StaffID, @WorkDate, @ShiftTypeID, 1, @CreatedBy, GETDATE()); SELECT CAST(SCOPE_IDENTITY() AS INT);", con, tran)

                cmd.Parameters.Add("@StaffID", SqlDbType.Int).Value = staffId
                cmd.Parameters.Add("@WorkDate", SqlDbType.Date).Value = workDate.Date
                cmd.Parameters.Add("@ShiftTypeID", SqlDbType.Int).Value = newShiftTypeId
                cmd.Parameters.Add("@CreatedBy", SqlDbType.NVarChar, 100).Value = changedBy

                scheduleId = Convert.ToInt32(cmd.ExecuteScalar())

            End Using

            InsertAudit(con, tran, scheduleId, staffId, workDate, 0, newShiftTypeId, "INSERT", changedBy)

        Else

            If oldShiftTypeId <> newShiftTypeId Then

                Using cmd As New SqlCommand("UPDATE TransportationSchedule SET ShiftTypeID = @ShiftTypeID, IsManualChange = 1, ModifiedBy = @ModifiedBy, ModifiedDate = GETDATE() WHERE ScheduleID = @ScheduleID", con, tran)

                    cmd.Parameters.Add("@ShiftTypeID", SqlDbType.Int).Value = newShiftTypeId
                    cmd.Parameters.Add("@ModifiedBy", SqlDbType.NVarChar, 100).Value = changedBy
                    cmd.Parameters.Add("@ScheduleID", SqlDbType.Int).Value = scheduleId

                    cmd.ExecuteNonQuery()

                End Using

                InsertAudit(con, tran, scheduleId, staffId, workDate, oldShiftTypeId, newShiftTypeId, "UPDATE", changedBy)

            End If

        End If

    End Sub

    ' Writes one schedule change to the audit table.
    Private Sub InsertAudit(ByVal con As SqlConnection, ByVal tran As SqlTransaction, ByVal scheduleId As Integer, ByVal staffId As Integer, ByVal workDate As DateTime, ByVal oldShiftTypeId As Integer, ByVal newShiftTypeId As Integer, ByVal actionType As String, ByVal changedBy As String)

        Using cmd As New SqlCommand("INSERT INTO TransportationScheduleAudit (ScheduleID, StaffID, WorkDate, OldShiftTypeID, NewShiftTypeID, ActionType, ChangedBy, ChangedDate) VALUES (@ScheduleID, @StaffID, @WorkDate, @OldShiftTypeID, @NewShiftTypeID, @ActionType, @ChangedBy, GETDATE())", con, tran)

            If scheduleId > 0 Then

                cmd.Parameters.Add("@ScheduleID", SqlDbType.Int).Value = scheduleId

            Else

                cmd.Parameters.Add("@ScheduleID", SqlDbType.Int).Value = DBNull.Value

            End If

            cmd.Parameters.Add("@StaffID", SqlDbType.Int).Value = staffId
            cmd.Parameters.Add("@WorkDate", SqlDbType.Date).Value = workDate.Date

            If oldShiftTypeId > 0 Then

                cmd.Parameters.Add("@OldShiftTypeID", SqlDbType.Int).Value = oldShiftTypeId

            Else

                cmd.Parameters.Add("@OldShiftTypeID", SqlDbType.Int).Value = DBNull.Value

            End If

            If newShiftTypeId > 0 Then

                cmd.Parameters.Add("@NewShiftTypeID", SqlDbType.Int).Value = newShiftTypeId

            Else

                cmd.Parameters.Add("@NewShiftTypeID", SqlDbType.Int).Value = DBNull.Value

            End If

            cmd.Parameters.Add("@ActionType", SqlDbType.NVarChar, 50).Value = actionType
            cmd.Parameters.Add("@ChangedBy", SqlDbType.NVarChar, 100).Value = changedBy

            cmd.ExecuteNonQuery()

        End Using

    End Sub

    ' Finds one dynamic roster dropdown.
    Private Function FindControlRecursive(ByVal parent As System.Web.UI.Control, ByVal controlId As String) As DropDownList

        For Each child As System.Web.UI.Control In parent.Controls

            If String.Equals(child.ID, controlId, StringComparison.OrdinalIgnoreCase) Then

                Return TryCast(child, DropDownList)

            End If

            If child.HasControls() Then

                Dim found As DropDownList = FindControlRecursive(child, controlId)

                If found IsNot Nothing Then

                    Return found

                End If

            End If

        Next

        Return Nothing

    End Function


    ' =========================================================
    ' TRANSPORTATION STAFF ROSTER - EXCEL IMPORT / EXPORT
    ' Matrix format:
    ' Row 1: ID | Name | Day 1 | Day 2 | ...
    ' Row 2:          actual Excel dates
    ' Row 3+: EmployeeID | EmployeeName | duty value per day
    ' =========================================================

    Protected Sub btnExportRoster_Click(ByVal sender As Object, ByVal e As EventArgs)

        hidActiveTab.Value = "rosterPanel"
        lblRosterMessage.Text = ""

        Dim sectionId As Integer = GetRosterSectionID()

        Dim monthStart As DateTime = GetSelectedMonthStart()
        Dim monthEnd As DateTime = monthStart.AddMonths(1)
        Dim daysInMonth As Integer = DateTime.DaysInMonth(monthStart.Year, monthStart.Month)
        Dim staff As DataTable = GetActiveStaff(sectionId)
        Dim schedule As DataTable = GetSchedule(sectionId, monthStart, monthEnd)
        Dim shiftTypes As DataTable = GetShiftTypes()

        Using ms As New MemoryStream()
            Using document As SpreadsheetDocument = SpreadsheetDocument.Create(ms, SpreadsheetDocumentType.Workbook, True)
                Dim workbookPart As WorkbookPart = document.AddWorkbookPart()
                workbookPart.Workbook = New Workbook()

                Dim stylesPart As WorkbookStylesPart = workbookPart.AddNewPart(Of WorkbookStylesPart)()
                stylesPart.Stylesheet = BuildRosterExcelStyles()
                stylesPart.Stylesheet.Save()

                Dim worksheetPart As WorksheetPart = workbookPart.AddNewPart(Of WorksheetPart)()
                Dim sheetData As New SheetData()
                Dim columns As New Columns()
                columns.Append(New Column() With {.Min = 1UI, .Max = 1UI, .Width = 11.0, .CustomWidth = True})
                columns.Append(New Column() With {.Min = 2UI, .Max = 2UI, .Width = 38.0, .CustomWidth = True})
                columns.Append(New Column() With {.Min = 3UI, .Max = CUInt(daysInMonth + 2), .Width = 23.0, .CustomWidth = True})
                worksheetPart.Worksheet = New Worksheet(columns, sheetData)

                Dim row1 As New Row() With {.RowIndex = 1UI, .Height = 22.0, .CustomHeight = True}
                row1.Append(CreateTextCell("A1", "ID", 1UI))
                row1.Append(CreateTextCell("B1", "Name", 1UI))

                Dim dayNumber As Integer
                For dayNumber = 1 To daysInMonth
                    Dim col As String = ExcelColumnName(dayNumber + 2)
                    row1.Append(CreateTextCell(col & "1", "Day " & dayNumber.ToString(), 1UI))
                Next
                sheetData.Append(row1)

                Dim row2 As New Row() With {.RowIndex = 2UI, .Height = 22.0, .CustomHeight = True}
                row2.Append(CreateTextCell("A2", "", 1UI))
                row2.Append(CreateTextCell("B2", "", 1UI))
                For dayNumber = 1 To daysInMonth
                    Dim currentDate As New DateTime(monthStart.Year, monthStart.Month, dayNumber)
                    Dim col As String = ExcelColumnName(dayNumber + 2)
                    row2.Append(CreateDateCell(col & "2", currentDate, 2UI))
                Next
                sheetData.Append(row2)

                Dim excelRow As UInteger = 3UI
                For Each staffRow As DataRow In staff.Rows
                    Dim staffId As Integer = Convert.ToInt32(staffRow("StaffID"))
                    Dim dataRow As New Row() With {.RowIndex = excelRow}
                    dataRow.Append(CreateTextCell("A" & excelRow.ToString(), Convert.ToString(staffRow("EmployeeID")), 3UI))
                    dataRow.Append(CreateTextCell("B" & excelRow.ToString(), Convert.ToString(staffRow("EmployeeName")), 3UI))

                    For dayNumber = 1 To daysInMonth
                        Dim currentDate As New DateTime(monthStart.Year, monthStart.Month, dayNumber)
                        Dim shiftTypeIdText As String = FindScheduledShift(schedule, staffId, currentDate)
                        Dim dutyText As String = GetExcelDutyText(shiftTypes, shiftTypeIdText)
                        Dim col As String = ExcelColumnName(dayNumber + 2)
                        dataRow.Append(CreateTextCell(col & excelRow.ToString(), dutyText, 3UI))
                    Next

                    sheetData.Append(dataRow)
                    excelRow += 1UI
                Next

                Dim mergeCells As New MergeCells()
                mergeCells.Append(New MergeCell() With {.Reference = New StringValue("A1:A2")})
                mergeCells.Append(New MergeCell() With {.Reference = New StringValue("B1:B2")})
                worksheetPart.Worksheet.Append(mergeCells)

                Dim sheets As Sheets = workbookPart.Workbook.AppendChild(New Sheets())
                Dim sheet As New Sheet() With {
                    .Id = workbookPart.GetIdOfPart(worksheetPart),
                    .SheetId = 1UI,
                    .Name = "Transportation Roster"
                }
                sheets.Append(sheet)
                workbookPart.Workbook.Save()
            End Using

            Dim sectionName As String = "Transportation"
            If ddlRosterSection.SelectedItem IsNot Nothing Then
                sectionName = CleanExcelFileName(ddlRosterSection.SelectedItem.Text)
            End If

            Dim fileName As String = sectionName & "_Roster_" & monthStart.ToString("yyyy_MM", CultureInfo.InvariantCulture) & ".xlsx"
            Response.Clear()
            Response.ClearContent()
            Response.ClearHeaders()
            Response.Buffer = True
            Response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            Response.AddHeader("Content-Disposition", "attachment; filename=""" & fileName & """")

            Dim fileBytes As Byte() = ms.ToArray()
            Response.AddHeader("Content-Length", fileBytes.Length.ToString(CultureInfo.InvariantCulture))
            Response.BinaryWrite(fileBytes)
            Response.Flush()
            Response.SuppressContent = True
            Context.ApplicationInstance.CompleteRequest()
            Return
        End Using

    End Sub

    Protected Sub btnImportRoster_Click(ByVal sender As Object, ByVal e As EventArgs)

        hidActiveTab.Value = "rosterPanel"
        lblRosterMessage.Text = ""

        Dim sectionId As Integer = GetRosterSectionID()

        If Not fuRosterExcel.HasFile Then
            lblRosterMessage.Text = "Please select an Excel roster file first."
            Return
        End If

        If Not String.Equals(Path.GetExtension(fuRosterExcel.FileName), ".xlsx", StringComparison.OrdinalIgnoreCase) Then
            lblRosterMessage.Text = "Only .xlsx files are supported."
            Return
        End If

        Dim monthStart As DateTime = GetSelectedMonthStart()
        Dim monthEnd As DateTime = monthStart.AddMonths(1)
        Dim staff As DataTable = GetActiveStaff(sectionId)
        Dim shiftTypes As DataTable = GetShiftTypes()
        Dim existingSchedule As DataTable = GetSchedule(sectionId, monthStart, monthEnd)

        Dim staffByEmployeeId As New Dictionary(Of Integer, Integer)()
        For Each staffRow As DataRow In staff.Rows
            staffByEmployeeId(Convert.ToInt32(staffRow("EmployeeID"))) = Convert.ToInt32(staffRow("StaffID"))
        Next

        Dim changedBy As String = Convert.ToString(Session("UserName")).Trim()
        If changedBy = "" Then changedBy = Convert.ToString(Session("UserID")).Trim()
        If changedBy = "" Then changedBy = "TMS"

        Dim importedCells As Integer = 0
        Dim preservedWorkCells As Integer = 0

        Try
            Using input As Stream = fuRosterExcel.PostedFile.InputStream
                Using document As SpreadsheetDocument = SpreadsheetDocument.Open(input, False)
                    Dim workbookPart As WorkbookPart = document.WorkbookPart
                    Dim firstSheet As Sheet = workbookPart.Workbook.Sheets.Elements(Of Sheet)().FirstOrDefault()
                    If firstSheet Is Nothing Then Throw New ApplicationException("The workbook does not contain a worksheet.")

                    Dim worksheetPart As WorksheetPart = CType(workbookPart.GetPartById(firstSheet.Id.Value), WorksheetPart)
                    Dim sheetData As SheetData = worksheetPart.Worksheet.GetFirstChild(Of SheetData)()
                    If sheetData Is Nothing Then Throw New ApplicationException("The worksheet is empty.")

                    Dim sharedStrings As SharedStringTable = Nothing
                    If workbookPart.SharedStringTablePart IsNot Nothing Then sharedStrings = workbookPart.SharedStringTablePart.SharedStringTable

                    Dim dateColumns As New Dictionary(Of Integer, DateTime)()
                    Dim dateRow As Row = sheetData.Elements(Of Row)().FirstOrDefault(Function(r) r.RowIndex IsNot Nothing AndAlso r.RowIndex.Value = 2UI)
                    If dateRow Is Nothing Then Throw New ApplicationException("Row 2 must contain the actual roster dates.")

                    For Each cell As Cell In dateRow.Elements(Of Cell)()
                        Dim columnIndex As Integer = ExcelColumnIndex(GetCellColumnName(cell.CellReference.Value))
                        If columnIndex >= 3 Then
                            Dim workDate As DateTime
                            If TryReadExcelDate(cell, sharedStrings, workDate) Then
                                If workDate < monthStart OrElse workDate >= monthEnd Then
                                    Throw New ApplicationException("The Excel dates do not match the selected month " & monthStart.ToString("MMMM yyyy", CultureInfo.InvariantCulture) & ".")
                                End If
                                dateColumns(columnIndex) = workDate.Date
                            End If
                        End If
                    Next

                    If dateColumns.Count = 0 Then Throw New ApplicationException("No valid dates were found in row 2 from column C onward.")

                    ' Validate all employee IDs and all duty values before changing SQL.
                    For Each dataRow As Row In sheetData.Elements(Of Row)()
                        If dataRow.RowIndex Is Nothing OrElse dataRow.RowIndex.Value < 3UI Then Continue For

                        Dim employeeText As String = GetRowCellText(dataRow, 1, sharedStrings).Trim()
                        If employeeText = "" Then Continue For

                        Dim employeeId As Integer
                        If Not Integer.TryParse(employeeText, employeeId) Then
                            Throw New ApplicationException("Invalid Employee ID '" & employeeText & "' on Excel row " & dataRow.RowIndex.Value.ToString() & ".")
                        End If
                        If Not staffByEmployeeId.ContainsKey(employeeId) Then
                            Throw New ApplicationException("Employee ID " & employeeId.ToString() & " is not an active employee in the selected Transportation section(s).")
                        End If

                        For Each item As KeyValuePair(Of Integer, DateTime) In dateColumns
                            Dim dutyText As String = GetRowCellText(dataRow, item.Key, sharedStrings).Trim()
                            If dutyText <> "" AndAlso Not IsFlexibleWorkText(dutyText) Then
                                Dim testShift As Integer = FindShiftTypeIdForExcelText(shiftTypes, dutyText)
                                If testShift <= 0 Then
                                    Throw New ApplicationException("Unknown roster value '" & dutyText & "' for Employee ID " & employeeId.ToString() & " on " & item.Value.ToString("dd/MM/yyyy") & ".")
                                End If
                            End If
                        Next
                    Next

                    Using con As New SqlConnection(conStr)
                        con.Open()
                        Using tran As SqlTransaction = con.BeginTransaction()
                            Try
                                For Each dataRow As Row In sheetData.Elements(Of Row)()
                                    If dataRow.RowIndex Is Nothing OrElse dataRow.RowIndex.Value < 3UI Then Continue For

                                    Dim employeeText As String = GetRowCellText(dataRow, 1, sharedStrings).Trim()
                                    If employeeText = "" Then Continue For

                                    Dim employeeId As Integer = Convert.ToInt32(employeeText)
                                    Dim staffId As Integer = staffByEmployeeId(employeeId)

                                    For Each item As KeyValuePair(Of Integer, DateTime) In dateColumns
                                        Dim dutyText As String = GetRowCellText(dataRow, item.Key, sharedStrings).Trim()
                                        Dim newShiftTypeId As Integer = 0

                                        If IsFlexibleWorkText(dutyText) Then
                                            ' HR's "RJ Flexible 12 Hours" does not identify A or B.
                                            ' Preserve an existing A/B working shift so the import never guesses the wrong shift.
                                            Dim currentShift As String = FindScheduledShift(existingSchedule, staffId, item.Value)
                                            Integer.TryParse(currentShift, newShiftTypeId)

                                            If newShiftTypeId <= 0 OrElse IsOffShift(shiftTypes, newShiftTypeId) Then
                                                ' No A/B exists to preserve: leave this cell unchanged rather than guessing.
                                                preservedWorkCells += 1
                                                Continue For
                                            End If
                                        ElseIf dutyText = "" Then
                                            newShiftTypeId = 0
                                        Else
                                            newShiftTypeId = FindShiftTypeIdForExcelText(shiftTypes, dutyText)
                                        End If

                                        SaveScheduleCell(con, tran, staffId, item.Value, newShiftTypeId, changedBy)
                                        importedCells += 1
                                    Next
                                Next

                                tran.Commit()
                            Catch
                                Try
                                    tran.Rollback()
                                Catch
                                End Try
                                Throw
                            End Try
                        End Using
                    End Using
                End Using
            End Using

            lblRosterMessage.Text = "Excel roster imported successfully. Updated cells: " & importedCells.ToString() & "."
            If preservedWorkCells > 0 Then
                lblRosterMessage.Text &= " " & preservedWorkCells.ToString() & " 'RJ Flexible 12 Hours' cells had no existing A/B shift, so they were left unchanged instead of guessing a shift."
            End If

        Catch ex As Exception
            lblRosterMessage.Text = "Unable to import roster: " & Server.HtmlEncode(ex.Message)
        End Try

        BuildRosterGrid()

    End Sub

    Private Function GetExcelDutyText(ByVal shiftTypes As DataTable, ByVal shiftTypeIdText As String) As String
        Dim shiftTypeId As Integer = 0
        If Not Integer.TryParse(shiftTypeIdText, shiftTypeId) OrElse shiftTypeId <= 0 Then Return ""

        For Each row As DataRow In shiftTypes.Rows
            If Convert.ToInt32(row("ShiftTypeID")) = shiftTypeId Then
                Dim code As String = Convert.ToString(row("ShiftCode")).Trim()
                Dim name As String = Convert.ToString(row("ShiftName")).Trim()
                If IsOffText(code) OrElse IsOffText(name) Then Return "Off Day"
                ' The supplied HR Excel format identifies a working 12-hour day,
                ' not the internal A/B assignment. Export the HR wording.
                Return "RJ Flexible 12 Hours"
            End If
        Next
        Return ""
    End Function

    Private Function FindShiftTypeIdForExcelText(ByVal shiftTypes As DataTable, ByVal dutyText As String) As Integer
        Dim value As String = dutyText.Trim()
        If value = "" Then Return 0

        For Each row As DataRow In shiftTypes.Rows
            Dim code As String = Convert.ToString(row("ShiftCode")).Trim()
            Dim name As String = Convert.ToString(row("ShiftName")).Trim()
            If String.Equals(value, code, StringComparison.OrdinalIgnoreCase) OrElse
               String.Equals(value, name, StringComparison.OrdinalIgnoreCase) Then
                Return Convert.ToInt32(row("ShiftTypeID"))
            End If
        Next

        If IsOffText(value) Then
            For Each row As DataRow In shiftTypes.Rows
                If IsOffText(Convert.ToString(row("ShiftCode"))) OrElse IsOffText(Convert.ToString(row("ShiftName"))) Then
                    Return Convert.ToInt32(row("ShiftTypeID"))
                End If
            Next
        End If

        Return 0
    End Function

    Private Function IsOffShift(ByVal shiftTypes As DataTable, ByVal shiftTypeId As Integer) As Boolean
        For Each row As DataRow In shiftTypes.Rows
            If Convert.ToInt32(row("ShiftTypeID")) = shiftTypeId Then
                Return IsOffText(Convert.ToString(row("ShiftCode"))) OrElse IsOffText(Convert.ToString(row("ShiftName")))
            End If
        Next
        Return False
    End Function

    Private Function IsOffText(ByVal value As String) As Boolean
        Dim v As String = If(value, "").Trim().ToUpperInvariant()
        Return v = "OFF" OrElse v = "OFF DAY" OrElse v = "DAY OFF"
    End Function

    Private Function IsFlexibleWorkText(ByVal value As String) As Boolean
        Dim v As String = If(value, "").Trim().ToUpperInvariant()
        Return v = "RJ FLEXIBLE 12 HOURS" OrElse v = "RJ FLEXIBLE 12 HOUR" OrElse v = "FLEXIBLE 12 HOURS"
    End Function

    Private Function GetRowCellText(ByVal row As Row, ByVal columnIndex As Integer, ByVal sharedStrings As SharedStringTable) As String
        For Each cell As Cell In row.Elements(Of Cell)()
            If cell.CellReference IsNot Nothing Then
                Dim idx As Integer = ExcelColumnIndex(GetCellColumnName(cell.CellReference.Value))
                If idx = columnIndex Then Return GetExcelCellText(cell, sharedStrings)
            End If
        Next
        Return ""
    End Function

    Private Function GetExcelCellText(ByVal cell As Cell, ByVal sharedStrings As SharedStringTable) As String
        If cell Is Nothing Then Return ""
        If cell.DataType IsNot Nothing AndAlso cell.DataType.Value = CellValues.InlineString Then
            If cell.InlineString Is Nothing Then Return ""
            Return cell.InlineString.InnerText
        End If
        If cell.CellValue Is Nothing Then Return ""
        Dim raw As String = cell.CellValue.InnerText
        If cell.DataType IsNot Nothing AndAlso cell.DataType.Value = CellValues.SharedString Then
            Dim index As Integer
            If Integer.TryParse(raw, index) AndAlso sharedStrings IsNot Nothing AndAlso index >= 0 AndAlso index < sharedStrings.ChildElements.Count Then
                Return sharedStrings.ElementAt(index).InnerText
            End If
        End If
        Return raw
    End Function

    Private Function TryReadExcelDate(ByVal cell As Cell, ByVal sharedStrings As SharedStringTable, ByRef result As DateTime) As Boolean
        result = DateTime.MinValue
        Dim textValue As String = GetExcelCellText(cell, sharedStrings).Trim()
        If textValue = "" Then Return False

        Dim serial As Double
        If Double.TryParse(textValue, NumberStyles.Any, CultureInfo.InvariantCulture, serial) Then
            Try
                result = DateTime.FromOADate(serial).Date
                Return True
            Catch
            End Try
        End If

        Dim formats() As String = {
            "dd/MM/yyyy", "d/M/yyyy", "yyyy-MM-dd",
            "dddd, MMMM d, yyyy", "dddd, MMMM dd, yyyy",
            "MMMM d, yyyy", "MMMM dd, yyyy"
        }
        If DateTime.TryParseExact(textValue, formats, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, result) Then
            result = result.Date
            Return True
        End If
        If DateTime.TryParse(textValue, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, result) Then
            result = result.Date
            Return True
        End If
        Return False
    End Function

    Private Function GetCellColumnName(ByVal cellReference As String) As String
        Dim result As String = ""
        For Each ch As Char In cellReference
            If Char.IsLetter(ch) Then result &= ch Else Exit For
        Next
        Return result.ToUpperInvariant()
    End Function

    Private Function ExcelColumnIndex(ByVal columnName As String) As Integer
        Dim result As Integer = 0
        For Each ch As Char In columnName.ToUpperInvariant()
            result = result * 26 + (AscW(ch) - AscW("A"c) + 1)
        Next
        Return result
    End Function

    Private Function ExcelColumnName(ByVal columnIndex As Integer) As String
        Dim result As String = ""
        Dim n As Integer = columnIndex
        While n > 0
            n -= 1
            result = ChrW(AscW("A"c) + (n Mod 26)) & result
            n \= 26
        End While
        Return result
    End Function

    Private Function CreateTextCell(ByVal reference As String, ByVal value As String, ByVal styleIndex As UInteger) As Cell
        Return New Cell() With {
            .CellReference = reference,
            .DataType = CellValues.InlineString,
            .InlineString = New InlineString(New Text(If(value, ""))),
            .StyleIndex = styleIndex
        }
    End Function

    Private Function CreateDateCell(ByVal reference As String, ByVal value As DateTime, ByVal styleIndex As UInteger) As Cell
        Return New Cell() With {
            .CellReference = reference,
            .CellValue = New CellValue(value.ToOADate().ToString(CultureInfo.InvariantCulture)),
            .DataType = CellValues.Number,
            .StyleIndex = styleIndex
        }
    End Function

    Private Function BuildRosterExcelStyles() As Stylesheet
        Dim fonts As New Fonts(
            New Font(New DocumentFormat.OpenXml.Spreadsheet.FontSize() With {.Val = 11.0}),
            New Font(New Bold(), New Color() With {.Rgb = New HexBinaryValue("FFFFFFFF")}, New DocumentFormat.OpenXml.Spreadsheet.FontSize() With {.Val = 11.0})
        ) With {.Count = 2UI}

        Dim fills As New Fills(
            New Fill(New PatternFill() With {.PatternType = PatternValues.None}),
            New Fill(New PatternFill() With {.PatternType = PatternValues.Gray125}),
            New Fill(New PatternFill(New ForegroundColor() With {.Rgb = New HexBinaryValue("FF000000")}) With {.PatternType = PatternValues.Solid})
        ) With {.Count = 3UI}

        Dim borders As New Borders(
            New Border(),
            New Border(
                New LeftBorder() With {.Style = BorderStyleValues.Thin},
                New RightBorder() With {.Style = BorderStyleValues.Thin},
                New TopBorder() With {.Style = BorderStyleValues.Thin},
                New BottomBorder() With {.Style = BorderStyleValues.Thin}
            )
        ) With {.Count = 2UI}

        Dim numberFormats As New NumberingFormats(
            New NumberingFormat() With {.NumberFormatId = 164UI, .FormatCode = New StringValue("dddd, mmmm d, yyyy")}
        ) With {.Count = 1UI}

        Dim cellFormats As New CellFormats(
            New CellFormat(),
            New CellFormat() With {.FontId = 1UI, .FillId = 2UI, .BorderId = 1UI, .ApplyFont = True, .ApplyFill = True, .ApplyBorder = True, .Alignment = New Alignment() With {.Horizontal = HorizontalAlignmentValues.Center, .Vertical = VerticalAlignmentValues.Center}},
            New CellFormat() With {.FontId = 1UI, .FillId = 2UI, .BorderId = 1UI, .NumberFormatId = 164UI, .ApplyNumberFormat = True, .ApplyFont = True, .ApplyFill = True, .ApplyBorder = True, .Alignment = New Alignment() With {.Horizontal = HorizontalAlignmentValues.Center, .Vertical = VerticalAlignmentValues.Center}},
            New CellFormat() With {.FontId = 0UI, .FillId = 0UI, .BorderId = 1UI, .ApplyBorder = True, .Alignment = New Alignment() With {.Horizontal = HorizontalAlignmentValues.Center, .Vertical = VerticalAlignmentValues.Center}}
        ) With {.Count = 4UI}

        Return New Stylesheet(numberFormats, fonts, fills, borders, cellFormats)
    End Function

    Private Function CleanExcelFileName(ByVal value As String) As String
        Dim result As String = If(value, "Transportation").Trim()
        For Each bad As Char In Path.GetInvalidFileNameChars()
            result = result.Replace(bad, "_"c)
        Next
        result = result.Replace(" ", "_")
        Return result
    End Function

End Class
