

Imports System
Imports System.Collections.Generic
Imports System.Configuration
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Globalization
Imports System.Text
Imports System.Web
Imports System.Web.UI
Imports System.Web.UI.WebControls

Partial Class _Default2
    Inherits System.Web.UI.Page

    Private ReadOnly Property ConnectionString As String
        Get
            Return ConfigurationManager.ConnectionStrings("constr").ConnectionString
        End Get
    End Property

    Private Property MyDates As DataTable
        Get
            Return TryCast(ViewState("_MyDates"), DataTable)
        End Get
        Set(ByVal value As DataTable)
            ViewState("_MyDates") = value
        End Set
    End Property
    Private _calendarEventsByDate As Dictionary(Of DateTime, List(Of DataRow))

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        If Not Page.IsPostBack Then
            LoadMonths()
            LoadYears()
            LoadMyImportantDates(Convert.ToInt32(ddl_year.SelectedValue), Convert.ToInt32(ddl_month.SelectedValue))
            LoadCalendar()
        End If
    End Sub

    Protected Sub LoadMonths()
        ddl_month.Items.Clear()

        For i As Integer = 1 To 12
            Dim item As New ListItem()
            item.Text = MonthName(i)
            item.Value = i.ToString()
            ddl_month.Items.Add(item)

            If item.Value = DateTime.Now.Month.ToString() Then
                item.Selected = True
            End If
        Next
    End Sub

    Protected Sub LoadYears()
        ddl_year.Items.Clear()

        Dim yearsBack As Integer = 3
        Dim yearsForward As Integer = 3

        For i As Integer = DateTime.Now.AddYears(-yearsBack).Year To DateTime.Now.AddYears(yearsForward).Year
            Dim item As New ListItem()
            item.Text = i.ToString()
            item.Value = i.ToString()
            ddl_year.Items.Add(item)

            If item.Value = DateTime.Now.Year.ToString() Then
                item.Selected = True
            End If
        Next
    End Sub

    Protected Sub LoadMyImportantDates(ByVal yearValue As Integer, ByVal monthValue As Integer)
        Dim datesTable As New DataTable()
        datesTable.Columns.Add(New DataColumn("EventID", GetType(Integer)))
        datesTable.Columns.Add(New DataColumn("MyDate", GetType(DateTime)))
        datesTable.Columns.Add(New DataColumn("MyEvent", GetType(String)))
        datesTable.Columns.Add(New DataColumn("Important", GetType(Boolean)))

        Using connection As New SqlConnection(ConnectionString)
            Using command As New SqlCommand(
                "SELECT [id], [y], [m], [d], [MyEvent], [Important] " &
                "FROM [event] WHERE [y] = @Year AND [m] = @Month ORDER BY [id]",
                connection)
                command.Parameters.Add("@Year", SqlDbType.Int).Value = yearValue
                command.Parameters.Add("@Month", SqlDbType.Int).Value = monthValue
                connection.Open()

                Using reader As SqlDataReader = command.ExecuteReader()
                    While reader.Read()
                        Dim row As DataRow = datesTable.NewRow()
                        row("EventID") = Convert.ToInt32(reader.GetValue(0))
                        row("MyDate") = New DateTime(
                            Convert.ToInt32(reader.GetValue(1)),
                            Convert.ToInt32(reader.GetValue(2)),
                            Convert.ToInt32(reader.GetValue(3)))
                        row("MyEvent") = Convert.ToString(reader.GetValue(4))
                        row("Important") = Convert.ToBoolean(reader.GetValue(5))
                        datesTable.Rows.Add(row)
                    End While
                End Using
            End Using
        End Using

        MyDates = datesTable
    End Sub

    Protected Sub lnk_loadCalendar_Click(ByVal sender As Object,
                                         ByVal e As EventArgs) Handles lnk_loadCalendar.Click
        LoadMyImportantDates(Convert.ToInt32(ddl_year.SelectedValue), Convert.ToInt32(ddl_month.SelectedValue))
        LoadCalendar()
    End Sub

    Protected Sub LoadCalendar()
        Dim monthValue As Integer = Convert.ToInt32(ddl_month.SelectedValue)
        Dim yearValue As Integer = Convert.ToInt32(ddl_year.SelectedValue)
        Dim dates As New List(Of DateTime)()
        _calendarEventsByDate = New Dictionary(Of DateTime, List(Of DataRow))()

        If MyDates IsNot Nothing Then
            For Each row As DataRow In MyDates.Rows
                Dim eventDate As DateTime = DirectCast(row("MyDate"), DateTime).Date
                Dim rowsForDate As List(Of DataRow) = Nothing
                If Not _calendarEventsByDate.TryGetValue(eventDate, rowsForDate) Then
                    rowsForDate = New List(Of DataRow)()
                    _calendarEventsByDate.Add(eventDate, rowsForDate)
                End If
                rowsForDate.Add(row)
            Next
        End If

        For i As Integer = 1 To DateTime.DaysInMonth(yearValue, monthValue)
            dates.Add(New DateTime(yearValue, monthValue, i))
        Next

        rpt_calendar.DataSource = dates
        rpt_calendar.DataBind()
    End Sub

    Protected Sub rpt_calendar_ItemCreated(ByVal sender As Object,
                                           ByVal e As RepeaterItemEventArgs) Handles rpt_calendar.ItemCreated
        If e.Item.ItemType = ListItemType.Item OrElse
           e.Item.ItemType = ListItemType.AlternatingItem Then

            Dim dayLink As LinkButton =
                TryCast(e.Item.FindControl("lnk_dayLink"), LinkButton)

            If dayLink IsNot Nothing Then
                AddHandler dayLink.Command, AddressOf DayLinkClicked
            End If
        End If
    End Sub

    Protected Sub rpt_calendar_ItemDataBound(ByVal sender As Object,
                                             ByVal e As RepeaterItemEventArgs) Handles rpt_calendar.ItemDataBound
        If e.Item.ItemType <> ListItemType.Item AndAlso
           e.Item.ItemType <> ListItemType.AlternatingItem Then
            Return
        End If

        Dim dayLink As LinkButton =
            TryCast(e.Item.FindControl("lnk_dayLink"), LinkButton)
        Dim dayEvents As Literal =
            TryCast(e.Item.FindControl("ltl_dayEvents"), Literal)
        Dim dayPanel As Panel =
            TryCast(e.Item.FindControl("pnl_calendarDay"), Panel)

        If dayLink Is Nothing OrElse dayEvents Is Nothing OrElse dayPanel Is Nothing Then
            Return
        End If

        Dim currentDate As DateTime = DirectCast(e.Item.DataItem, DateTime)
        Dim dayTitle As New StringBuilder()
        dayTitle.Append(currentDate.Day.ToString())
        dayTitle.Append(" ")
        dayTitle.Append(currentDate.ToString("dddd"))

        dayLink.Text = dayTitle.ToString()
        dayLink.CssClass = "dayLink"
        dayLink.Attributes("aria-label") = currentDate.ToString("dddd, MMMM d, yyyy", CultureInfo.CurrentCulture)
        dayLink.CommandArgument = currentDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
        dayPanel.Style("grid-column-start") =
            (CInt(currentDate.DayOfWeek) + 1).ToString(CultureInfo.InvariantCulture)
        If currentDate.Date = DateTime.Today Then
            dayPanel.CssClass &= " today"
        End If

        If _calendarEventsByDate Is Nothing Then
            Return
        End If

        Dim matchingRows As List(Of DataRow) = Nothing
        If Not _calendarEventsByDate.TryGetValue(currentDate.Date, matchingRows) Then
            Return
        End If

        Dim output As New StringBuilder()

        For Each row As DataRow In matchingRows
            output.Append("<label class=""event")

            If Convert.ToBoolean(row("Important")) Then
                output.Append(" important")
            End If

            output.Append(""">")
            output.Append("<input type=""checkbox"" class=""eventDeleteCheck""")
            output.Append(" name=""deleteEventID"" value=""")
            output.Append(Convert.ToInt32(row("EventID")).ToString(CultureInfo.InvariantCulture))
            output.Append(""" title=""Select this note for deletion"" />")
            output.Append("<span class=""eventText"">")
            output.Append(HttpUtility.HtmlEncode(Convert.ToString(row("MyEvent"))))
            output.Append("</span></label>")
        Next

        dayEvents.Text = output.ToString()
    End Sub

    Protected Sub DayLinkClicked(ByVal sender As Object, ByVal e As CommandEventArgs)
        Dim selectedDate As DateTime =
            DateTime.ParseExact(
                Convert.ToString(e.CommandArgument),
                "yyyy-MM-dd",
                CultureInfo.InvariantCulture)

        TextBox1.Text = selectedDate.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)

        ScriptManager.RegisterStartupScript(
            Me,
            Me.GetType(),
            "myFunction",
            "myFunction();",
            True)
    End Sub

    Protected Sub LinkButton1_Click(ByVal sender As Object,
                                    ByVal e As EventArgs) Handles LinkButton1.Click
        Dim eventDate As DateTime

        If Not DateTime.TryParseExact(
            TextBox1.Text.Trim(),
            "dd/MM/yyyy",
            CultureInfo.InvariantCulture,
            DateTimeStyles.None,
            eventDate) Then

            ltl_output.Text = "<span class=""error-message"">Invalid date. Please use DD/MM/YYYY.</span>"
            ScriptManager.RegisterStartupScript(
                Me,
                Me.GetType(),
                "ReopenNoteModal",
                "myFunction();",
                True)
            Return
        End If

        Const insertSql As String =
            "INSERT INTO [event] VALUES (@Year, @Month, @Day, @EventText, @Important)"

        Using connection As New SqlConnection(ConnectionString)
            Using command As New SqlCommand(insertSql, connection)
                command.Parameters.Add("@Year", SqlDbType.Int).Value = eventDate.Year
                command.Parameters.Add("@Month", SqlDbType.Int).Value = eventDate.Month
                command.Parameters.Add("@Day", SqlDbType.Int).Value = eventDate.Day
                command.Parameters.Add("@EventText", SqlDbType.NVarChar, -1).Value = TextBox2.Text
                command.Parameters.Add("@Important", SqlDbType.NVarChar, 5).Value =
                    DropDownList1.SelectedValue

                connection.Open()
                command.ExecuteNonQuery()
            End Using
        End Using

        Response.Redirect(Request.RawUrl, True)
    End Sub

    Protected Sub LinkButton2_Click(ByVal sender As Object,
                                    ByVal e As EventArgs) Handles LinkButton2.Click
    End Sub

    Protected Sub btnDeleteSelected_Click(ByVal sender As Object,
                                          ByVal e As EventArgs) Handles btnDeleteSelected.Click
        Dim selectedValues() As String = Request.Form.GetValues("deleteEventID")

        If selectedValues Is Nothing OrElse selectedValues.Length = 0 Then
            ltl_output.Text =
                "<span style=""color:#990000;font-weight:bold;"">" &
                "Please select at least one note to delete." &
                "</span>"
            Return
        End If

        Dim eventIDs As New List(Of Integer)()

        For Each selectedValue As String In selectedValues
            Dim eventID As Integer

            If Integer.TryParse(selectedValue, eventID) AndAlso
               eventID > 0 AndAlso
               Not eventIDs.Contains(eventID) Then
                eventIDs.Add(eventID)
            End If
        Next

        If eventIDs.Count = 0 Then
            ltl_output.Text =
                "<span style=""color:#990000;font-weight:bold;"">" &
                "No valid notes were selected." &
                "</span>"
            Return
        End If

        Using connection As New SqlConnection(ConnectionString)
            connection.Open()

            Dim idColumnName As String = GetEventIdColumnName(connection)
            Dim parameterNames As New List(Of String)()

            For i As Integer = 0 To eventIDs.Count - 1
                parameterNames.Add("@EventID" & i.ToString(CultureInfo.InvariantCulture))
            Next

            Dim deleteSql As String =
                "DELETE FROM [event] WHERE [" &
                idColumnName.Replace("]", "]]") &
                "] IN (" &
                String.Join(",", parameterNames.ToArray()) &
                ")"

            Using command As New SqlCommand(deleteSql, connection)
                For i As Integer = 0 To eventIDs.Count - 1
                    command.Parameters.Add(
                        parameterNames(i),
                        SqlDbType.Int).Value = eventIDs(i)
                Next

                command.ExecuteNonQuery()
            End Using
        End Using

        LoadMyImportantDates(Convert.ToInt32(ddl_year.SelectedValue), Convert.ToInt32(ddl_month.SelectedValue))
        LoadCalendar()

        ltl_output.Text =
            "<span style=""color:green;font-weight:bold;"">" &
            "Selected note(s) deleted successfully." &
            "</span>"
    End Sub

    Private Function GetEventIdColumnName(ByVal connection As SqlConnection) As String
        Using command As New SqlCommand("SELECT TOP (0) * FROM [event]", connection)
            Using reader As SqlDataReader = command.ExecuteReader(CommandBehavior.SchemaOnly)
                If reader.FieldCount = 0 Then
                    Throw New InvalidOperationException("The event table has no columns.")
                End If

                Return reader.GetName(0)
            End Using
        End Using
    End Function

    Protected Sub rpt_calendar_ItemCommand(ByVal source As Object,
                                           ByVal e As RepeaterCommandEventArgs) Handles rpt_calendar.ItemCommand
    End Sub
End Class
