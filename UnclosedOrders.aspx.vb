Imports System
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Configuration
Imports System.IO
Imports System.Web.UI
Imports System.Web.UI.WebControls

Partial Class UnclosedOrders
    Inherits System.Web.UI.Page

    Private ReadOnly conStr As String = ConfigurationManager.ConnectionStrings("constr").ConnectionString

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        Response.Charset = "utf-8"
        Response.ContentEncoding = System.Text.Encoding.UTF8

        If Not IsPostBack Then
            txtFrom.Text = Date.Today.AddDays(-7).ToString("yyyy-MM-dd")
            txtTo.Text = Date.Today.ToString("yyyy-MM-dd")
            LoadData()
        End If
    End Sub

    Protected Sub btnSearch_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnSearch.Click
        LoadData()
    End Sub

    Private Sub LoadData()
        Dim dt As New DataTable()

        Using con As New SqlConnection(conStr)
            Using cmd As New SqlCommand(
                "SELECT orderID, " &
                "CONVERT(varchar(10),[DATE],120) AS OrderDate, " &
                "LTRIM(RTRIM(DriverName)) AS DriverName, " &
                "LTRIM(RTRIM(Bus)) AS Bus, " &
                "CONVERT(varchar(5),StartTime,108) AS StartHHMM, " &
                "CONVERT(varchar(5),EndTime,108) AS EndHHMM, " &
                "startkm,endkm,(endkm-startkm) AS KM, " &
                "CASE " &
                " WHEN EndTime IS NULL THEN N'لا يوجد وقت نهاية' " &
                " WHEN startkm IS NULL OR endkm IS NULL THEN N'كم غير مُدخل' " &
                " WHEN (endkm-startkm)<0 THEN N'كم سالب ❌' " &
                " WHEN (endkm-startkm)>180 THEN N'كم مرتفع ⚠' " &
                " ELSE N'سليم' END AS NotClosedReason, " &
                "CASE " &
                " WHEN EndTime IS NULL OR startkm IS NULL OR endkm IS NULL OR (endkm-startkm)<0 THEN 'CRITICAL' " &
                " WHEN (endkm-startkm)>180 THEN 'WARNING' " &
                " ELSE 'OK' END AS Severity,CreatorID " &
                "FROM ORDERinfo " &
                "WHERE [DATE] BETWEEN @F AND @T " &
                "AND (@Driver='' OR DriverName LIKE N'%'+@Driver+'%') " &
                "AND (@Bus='' OR Bus LIKE N'%'+@Bus+'%') " &
                "AND (EndTime IS NULL OR startkm IS NULL OR endkm IS NULL " &
                "OR (endkm-startkm)<0 OR (endkm-startkm)>180) " &
                "ORDER BY [DATE] DESC,orderID DESC", con)

                cmd.Parameters.Add("@F", SqlDbType.Date).Value = Date.Parse(txtFrom.Text)
                cmd.Parameters.Add("@T", SqlDbType.Date).Value = Date.Parse(txtTo.Text)
                cmd.Parameters.Add("@Driver", SqlDbType.NVarChar, 100).Value = txtDriver.Text.Trim()
                cmd.Parameters.Add("@Bus", SqlDbType.NVarChar, 50).Value = txtBus.Text.Trim()

                Using da As New SqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using

        Dim dv As New DataView(dt)
        If SelectedFilter = "CRITICAL" Then
            dv.RowFilter = "Severity = 'CRITICAL'"
        ElseIf SelectedFilter = "WARNING" Then
            dv.RowFilter = "Severity = 'WARNING'"
        End If

        gvOpen.DataSource = dv
        gvOpen.DataBind()

        FillKpi(dt)
        btnAll.Text = "الكل (" & lblAll.Text & ")"
        btnCritical.Text = "حرج (" & lblCritical.Text & ")"
        btnWarning.Text = "تحذير (" & lblWarning.Text & ")"

        btnAll.CssClass = "mini-chip blue"
        btnCritical.CssClass = "mini-chip red"
        btnWarning.CssClass = "mini-chip orange"

        btnAll.Style.Remove("box-shadow")
        btnCritical.Style.Remove("box-shadow")
        btnWarning.Style.Remove("box-shadow")

        If SelectedFilter = "CRITICAL" Then
            btnCritical.Style("box-shadow") = "0 0 0 2px #dc2626"
        ElseIf SelectedFilter = "WARNING" Then
            btnWarning.Style("box-shadow") = "0 0 0 2px #f59e0b"
        Else
            btnAll.Style("box-shadow") = "0 0 0 2px #2563eb"
        End If

        lblLastRefresh.Text = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss")
    End Sub

    Private Sub FillKpi(ByVal dt As DataTable)
        Dim total As Integer = dt.Rows.Count
        Dim critical As Integer = 0
        Dim warning As Integer = 0

        For Each r As DataRow In dt.Rows
            Dim sev As String = If(r("Severity"), "").ToString().Trim().ToUpper()
            If sev = "CRITICAL" Then
                critical += 1
            ElseIf sev = "WARNING" Then
                warning += 1
            End If
        Next

        Dim invalid As Integer = critical + warning
        lblAll.Text = total.ToString()
        lblInvalid.Text = invalid.ToString()
        lblCritical.Text = critical.ToString()
        lblWarning.Text = warning.ToString()

        If total > 0 Then
            lblPercent.Text = Math.Round((invalid / total) * 100D, 1).ToString() & "%"
        Else
            lblPercent.Text = "0%"
        End If
    End Sub

    Protected Sub gvOpen_RowDataBound(ByVal sender As Object, ByVal e As GridViewRowEventArgs)
        If e.Row.RowType <> DataControlRowType.DataRow Then Exit Sub

        Dim severity As String = DataBinder.Eval(e.Row.DataItem, "Severity").ToString().Trim().ToUpper()
        Dim reason As String = DataBinder.Eval(e.Row.DataItem, "NotClosedReason").ToString()

        If severity = "CRITICAL" Then
            e.Row.CssClass = "row-critical"
        ElseIf severity = "WARNING" Then
            e.Row.CssClass = "row-warning"
        End If

        Dim lblSeverity As Label = CType(e.Row.FindControl("lblSeverity"), Label)
        Dim lblReason As Label = CType(e.Row.FindControl("lblReason"), Label)

        If lblSeverity IsNot Nothing Then
            If severity = "CRITICAL" Then
                lblSeverity.Text = "<span class='badge badge-critical'>CRITICAL</span>"
            ElseIf severity = "WARNING" Then
                lblSeverity.Text = "<span class='badge badge-warning'>WARNING</span>"
            Else
                lblSeverity.Text = severity
            End If
        End If

        If lblReason IsNot Nothing Then
            If severity = "CRITICAL" Then
                lblReason.Text = "<span class='reason-critical'>" & Server.HtmlEncode(reason) & "</span>"
            ElseIf severity = "WARNING" Then
                lblReason.Text = "<span class='reason-warning'>" & Server.HtmlEncode(reason) & "</span>"
            Else
                lblReason.Text = Server.HtmlEncode(reason)
            End If
        End If
    End Sub

    Protected Sub btnExportExcel_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnExportExcel.Click
        LoadData()

        Response.Clear()
        Response.Buffer = True
        Response.AddHeader("content-disposition", "attachment;filename=DataQualityMonitoring.xls")
        Response.Charset = "UTF-8"
        Response.ContentEncoding = System.Text.Encoding.UTF8
        Response.ContentType = "application/vnd.ms-excel"

        Using sw As New StringWriter()
            Using hw As New HtmlTextWriter(sw)
                gvOpen.RenderControl(hw)
                Response.Output.Write(sw.ToString())
                Response.Flush()
                Response.End()
            End Using
        End Using
    End Sub

    Public Overrides Sub VerifyRenderingInServerForm(ByVal control As Control)
    End Sub

    Private Property SelectedFilter As String
        Get
            If ViewState("Filter") Is Nothing Then Return "ALL"
            Return ViewState("Filter").ToString()
        End Get
        Set(ByVal value As String)
            ViewState("Filter") = value
        End Set
    End Property

    Protected Sub Filter_Click(ByVal sender As Object, ByVal e As EventArgs)
        Dim btn As LinkButton = CType(sender, LinkButton)
        SelectedFilter = btn.CommandArgument
        LoadData()
    End Sub

    Protected Sub txtBus_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtBus.TextChanged
        Try
            Using con1 As New SqlConnection(conStr)
                con1.Open()

                If Not txtBus.Text.Contains("-") Then
                    Dim stt As String = "SELECT Bus,drname FROM bus WHERE Buss=@buss"
                    Using cmd As New SqlCommand(stt, con1)
                        cmd.Parameters.Add("@buss", SqlDbType.NVarChar, 100).Value = txtBus.Text.Trim()
                        Using rdr As SqlDataReader = cmd.ExecuteReader()
                            If rdr.Read() Then txtBus.Text = rdr("Bus").ToString()
                        End Using
                    End Using
                End If
            End Using
        Catch ex As Exception
        End Try
    End Sub

    Protected Sub gvOpen_SelectedIndexChanged(ByVal sender As Object, ByVal e As EventArgs) Handles gvOpen.SelectedIndexChanged
    End Sub
End Class
