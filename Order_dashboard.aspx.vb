Imports System
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Configuration
Imports System.Web.Services
Imports System.Web.Script.Serialization

Partial Class Order_dashboard
    Inherits System.Web.UI.Page

    Protected totalTrips As Integer = 0
    Protected totalKM As Decimal = 0
    Protected totalDrivers As Integer = 0
    Protected totalBuses As Integer = 0
    Protected topDriver As String = "-"
    Protected topDriverKM As Decimal = 0
    Protected growthTrips As Decimal = 0
    Protected growthKM As Decimal = 0

    Private ReadOnly conStr As String = ConfigurationManager.ConnectionStrings("constr").ConnectionString

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        If Not IsPostBack Then
            txtDate.Text = DateTime.Now.ToString("yyyy-MM")
            LoadInitialDashboard()
        End If
    End Sub

    Private Sub LoadInitialDashboard()
        Dim selectedYear As Integer = DateTime.Now.Year
        Dim selectedMonth As Integer = DateTime.Now.Month

        If Not String.IsNullOrWhiteSpace(txtDate.Text) AndAlso txtDate.Text.Contains("-") Then
            Dim parts() As String = txtDate.Text.Split("-"c)
            If parts.Length = 2 Then
                Integer.TryParse(parts(0), selectedYear)
                Integer.TryParse(parts(1), selectedMonth)
            End If
        End If

        Dim dto As DashboardDto = BuildDashboard(selectedMonth, selectedYear)

        totalTrips = dto.totalTrips
        totalKM = dto.totalKM
        totalDrivers = dto.totalDrivers
        totalBuses = dto.totalBuses
        topDriver = dto.topDriver
        topDriverKM = dto.topDriverKM
        growthTrips = dto.growthTrips
        growthKM = dto.growthKM
    End Sub

    <WebMethod()>
    Public Shared Function GetFullDashboard(ByVal month As Integer, ByVal year As Integer) As Object
        Dim page As New Order_dashboard()
        Dim dto As DashboardDto = page.BuildDashboard(month, year)
        Return dto
    End Function

Private Function BuildDashboard(ByVal selectedMonth As Integer, ByVal selectedYear As Integer) As DashboardDto

        Dim dto As New DashboardDto()

        Dim firstDay As New DateTime(selectedYear, selectedMonth, 1)
        Dim nextMonth As DateTime = firstDay.AddMonths(1)
        Dim prevMonth As DateTime = firstDay.AddMonths(-1)

        Using con As New SqlConnection(conStr)
            con.Open()

            ' ================= KPI CURRENT =================
            Using cmd As New SqlCommand("SELECT COUNT(*) AS Trips, ISNULL(SUM(endkm - startkm),0) AS KM, COUNT(DISTINCT DriverName) AS Drivers, COUNT(DISTINCT Bus) AS Buses FROM ORDERinfo WHERE [DATE]>=@F AND [DATE]<@T", con)
                cmd.Parameters.AddWithValue("@F", firstDay)
                cmd.Parameters.AddWithValue("@T", nextMonth)
                Using dr = cmd.ExecuteReader()
                    If dr.Read() Then
                        dto.totalTrips = SafeInt(dr("Trips"))
                        dto.totalKM = SafeDec(dr("KM"))
                        dto.totalDrivers = SafeInt(dr("Drivers"))
                        dto.totalBuses = SafeInt(dr("Buses"))
                    End If
                End Using
            End Using

            ' ================= KPI PREVIOUS =================
            Dim prevTrips As Integer = 0
            Dim prevKM As Decimal = 0

            Using cmd As New SqlCommand("SELECT COUNT(*) AS Trips, ISNULL(SUM(endkm - startkm),0) AS KM FROM ORDERinfo WHERE [DATE]>=@F AND [DATE]<@T", con)
                cmd.Parameters.AddWithValue("@F", prevMonth)
                cmd.Parameters.AddWithValue("@T", firstDay)
                Using dr = cmd.ExecuteReader()
                    If dr.Read() Then
                        prevTrips = SafeInt(dr("Trips"))
                        prevKM = SafeDec(dr("KM"))
                    End If
                End Using
            End Using

            dto.growthTrips = GrowthPercent(prevTrips, dto.totalTrips)
            dto.growthKM = GrowthPercent(prevKM, dto.totalKM)

            ' ================= TOP DRIVER =================
            Using cmd As New SqlCommand("SELECT TOP 1 DriverName, ISNULL(SUM(endkm-startkm),0) AS KM FROM ORDERinfo WHERE [DATE]>=@F AND [DATE]<@T GROUP BY DriverName ORDER BY KM DESC", con)
                cmd.Parameters.AddWithValue("@F", firstDay)
                cmd.Parameters.AddWithValue("@T", nextMonth)
                Using dr = cmd.ExecuteReader()
                    If dr.Read() Then
                        dto.topDriver = dr("DriverName").ToString().Trim()
                        dto.topDriverKM = SafeDec(dr("KM"))
                    End If
                End Using
            End Using

            ' ================= DAILY TRIPS =================
            dto.daily = GetChartData(con, "SELECT DAY([DATE]) XLabel, COUNT(*) YValue FROM ORDERinfo WHERE MONTH([DATE])=@M AND YEAR([DATE])=@Y GROUP BY DAY([DATE]) ORDER BY DAY([DATE])", selectedMonth, selectedYear)

            ' ================= MONTHLY TRIPS =================
            dto.monthly = GetChartData(con, "SELECT MONTH([DATE]) XLabel, COUNT(*) YValue FROM ORDERinfo WHERE YEAR([DATE])=@Y GROUP BY MONTH([DATE]) ORDER BY MONTH([DATE])", Nothing, selectedYear)

            ' ================= YEARLY =================
            dto.yearly = GetChartData(con, "SELECT YEAR([DATE]) XLabel, COUNT(*) YValue FROM ORDERinfo GROUP BY YEAR([DATE]) ORDER BY YEAR([DATE])", Nothing, Nothing)

            ' ================= DAILY KM =================
            dto.dailyKM = GetChartData(con, "SELECT DAY([DATE]) XLabel, ISNULL(SUM(endkm-startkm),0) YValue FROM ORDERinfo WHERE MONTH([DATE])=@M AND YEAR([DATE])=@Y GROUP BY DAY([DATE]) ORDER BY DAY([DATE])", selectedMonth, selectedYear)

            ' ================= MONTHLY KM =================
            dto.monthlyKM = GetChartData(con, "SELECT MONTH([DATE]) XLabel, ISNULL(SUM(endkm-startkm),0) YValue FROM ORDERinfo WHERE YEAR([DATE])=@Y GROUP BY MONTH([DATE]) ORDER BY MONTH([DATE])", Nothing, selectedYear)

            ' ================= DRIVER PERFORMANCE =================
            dto.driver = GetChartData(con, "SELECT TOP 10 DriverName XLabel, ISNULL(SUM(endkm-startkm),0) YValue FROM ORDERinfo WHERE MONTH([DATE])=@M AND YEAR([DATE])=@Y GROUP BY DriverName ORDER BY YValue DESC", selectedMonth, selectedYear)

            ' ================= BUS UTILIZATION =================
            dto.bus = GetChartData(con, "SELECT TOP 10 Bus XLabel, ISNULL(SUM(endkm-startkm),0) YValue FROM ORDERinfo WHERE MONTH([DATE])=@M AND YEAR([DATE])=@Y GROUP BY Bus ORDER BY YValue DESC", selectedMonth, selectedYear)

            ' ================= LIVE =================
            dto.live = GetLiveTrips(con, "SELECT TOP 50 orderID, CONVERT(varchar(10),[DATE],120) TripDate, DriverName, Bus, (endkm-startkm) KM, CASE WHEN DATEDIFF(MINUTE,StartTime,EndTime)>90 THEN 'Delayed' ELSE 'OK' END Status, DATEDIFF(MINUTE,StartTime,EndTime) DelayMinutes FROM ORDERinfo WHERE MONTH([DATE])=@M AND YEAR([DATE])=@Y ORDER BY [DATE] DESC", selectedMonth, selectedYear)

            ' ================= ALERTS =================
            dto.alerts = GetAlerts(con, "SELECT TOP 20 orderID, DriverName, Bus, DATEDIFF(MINUTE,StartTime,EndTime) DelayMinutes FROM ORDERinfo WHERE MONTH([DATE])=@M AND YEAR([DATE])=@Y AND DATEDIFF(MINUTE,StartTime,EndTime)>90 ORDER BY DelayMinutes DESC", selectedMonth, selectedYear)

        End Using

        Return dto

    End Function
    Private Function GetChartData(ByVal con As SqlConnection, ByVal sql As String, ByVal month As Nullable(Of Integer), ByVal year As Nullable(Of Integer)) As ChartDto
        Dim dto As New ChartDto()

        Using cmd As New SqlCommand(sql, con)
            If month.HasValue Then cmd.Parameters.AddWithValue("@M", month.Value)
            If year.HasValue Then cmd.Parameters.AddWithValue("@Y", year.Value)

            Using dr As SqlDataReader = cmd.ExecuteReader()
                While dr.Read()
                    dto.labels.Add(Convert.ToString(dr("XLabel")))
                    dto.values.Add(SafeDec(dr("YValue")))
                End While
            End Using
        End Using

        Return dto
    End Function

    Private Function GetLiveTrips(ByVal con As SqlConnection, ByVal sql As String, ByVal month As Integer, ByVal year As Integer) As List(Of LiveTripDto)
        Dim list As New List(Of LiveTripDto)()

        Using cmd As New SqlCommand(sql, con)
            cmd.Parameters.AddWithValue("@M", month)
            cmd.Parameters.AddWithValue("@Y", year)

            Using dr As SqlDataReader = cmd.ExecuteReader()
                While dr.Read()
                    Dim x As New LiveTripDto()
                    x.OrderID = SafeInt(dr("OrderID"))
                    x.TripDate = Convert.ToString(dr("TripDate"))
                    x.DriverName = Convert.ToString(dr("DriverName"))
                    x.BusNo = Convert.ToString(dr("Bus"))
                    x.KM = SafeDec(dr("KM"))
                    x.Status = Convert.ToString(dr("Status"))
                    x.DelayMinutes = SafeInt(dr("DelayMinutes"))
                    list.Add(x)
                End While
            End Using
        End Using

        Return list
    End Function

    Private Function GetAlerts(ByVal con As SqlConnection, ByVal sql As String, ByVal month As Integer, ByVal year As Integer) As List(Of AlertDto)
        Dim list As New List(Of AlertDto)()

        Using cmd As New SqlCommand(sql, con)
            cmd.Parameters.AddWithValue("@M", month)
            cmd.Parameters.AddWithValue("@Y", year)

            Using dr As SqlDataReader = cmd.ExecuteReader()
                While dr.Read()
                    Dim x As New AlertDto()
                    x.OrderID = SafeInt(dr("OrderID"))
                    x.DriverName = Convert.ToString(dr("DriverName"))
                    x.BusNo = Convert.ToString(dr("Bus"))
                    x.DelayMinutes = SafeInt(dr("DelayMinutes"))
                    list.Add(x)
                End While
            End Using
        End Using

        Return list
    End Function

    Private Shared Function SafeInt(ByVal obj As Object) As Integer
        If obj Is DBNull.Value OrElse obj Is Nothing Then Return 0
        Return Convert.ToInt32(obj)
    End Function

    Private Shared Function SafeDec(ByVal obj As Object) As Decimal
        If obj Is DBNull.Value OrElse obj Is Nothing Then Return 0D
        Return Convert.ToDecimal(obj)
    End Function

    Private Shared Function GrowthPercent(ByVal oldValue As Decimal, ByVal newValue As Decimal) As Decimal
        If oldValue = 0 AndAlso newValue = 0 Then Return 0D
        If oldValue = 0 AndAlso newValue > 0 Then Return 100D
        Return ((newValue - oldValue) / oldValue) * 100D
    End Function

    Public Class DashboardDto
        Public Property totalTrips As Integer
        Public Property totalKM As Decimal
        Public Property totalDrivers As Integer
        Public Property totalBuses As Integer
        Public Property topDriver As String
        Public Property topDriverKM As Decimal
        Public Property growthTrips As Decimal
        Public Property growthKM As Decimal

        Public Property daily As ChartDto
        Public Property monthly As ChartDto
        Public Property yearly As ChartDto
        Public Property dailyKM As ChartDto
        Public Property monthlyKM As ChartDto
        Public Property driver As ChartDto
        Public Property bus As ChartDto

        Public Property live As List(Of LiveTripDto)
        Public Property alerts As List(Of AlertDto)

        Public Sub New()
            daily = New ChartDto()
            monthly = New ChartDto()
            yearly = New ChartDto()
            dailyKM = New ChartDto()
            monthlyKM = New ChartDto()
            driver = New ChartDto()
            bus = New ChartDto()
            live = New List(Of LiveTripDto)()
            alerts = New List(Of AlertDto)()
        End Sub
    End Class

    Public Class ChartDto
        Public Property labels As List(Of String)
        Public Property values As List(Of Decimal)

        Public Sub New()
            labels = New List(Of String)()
            values = New List(Of Decimal)()
        End Sub
    End Class

    Public Class LiveTripDto
        Public Property OrderID As Integer
        Public Property TripDate As String
        Public Property DriverName As String
        Public Property BusNo As String
        Public Property KM As Decimal
        Public Property Status As String
        Public Property DelayMinutes As Integer
    End Class

    Public Class AlertDto
        Public Property OrderID As Integer
        Public Property DriverName As String
        Public Property BusNo As String
        Public Property DelayMinutes As Integer
    End Class
End Class