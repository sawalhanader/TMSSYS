Imports System
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Globalization
Imports System.Text
Imports System.Web
Imports System.Web.UI
Imports System.Web.UI.WebControls
Partial Class announcements
    Inherits Page
    Protected Overrides Sub OnInit(ByVal e As EventArgs)
        If TmsAnnouncementStore.UserID() = 0 Then Response.Redirect("login.aspx", True)
        ViewStateUserKey = Session.SessionID & ":" & TmsAnnouncementStore.UserID().ToString()
        Response.Cache.SetNoStore()
        MyBase.OnInit(e)
    End Sub
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        pnlAdminTools.Visible = TmsAnnouncementStore.Admin()
        If Not TmsAnnouncementStore.Admin() Then
            pnlTicker.Visible = False
            pnlAdd.Visible = False
            pnlReport.Visible = False
            pnlList.Visible = True
        End If
        If Not IsPostBack Then
            If Request.QueryString("view") = "report" AndAlso TmsAnnouncementStore.Admin() Then
                OpenReport(0)
            Else
                LoadAnnouncements()
            End If
        End If
    End Sub
    Protected Sub ManageTickerClick(ByVal sender As Object, ByVal e As EventArgs) Handles btnManageTicker.Click
        RequireAdmin()
        pnlAdd.Visible = False : pnlReport.Visible = False : pnlList.Visible = False
        pnlTicker.Visible = True
        LoadTickerSelection()
    End Sub
    Private Sub LoadTickerSelection()
        RequireAdmin()
        cblTicker.Items.Clear()
        Dim baseline As New System.Collections.Generic.List(Of String)()
        Using c As SqlConnection = TmsAnnouncementStore.Connection(), cmd As New SqlCommand("SELECT AnnouncementID,Title,CreatedDate,ShowOnTicker FROM dbo.MovementAnnouncements WHERE IsActive=1 ORDER BY CreatedDate DESC,AnnouncementID DESC", c)
            c.Open()
            Using r As SqlDataReader = cmd.ExecuteReader()
                While r.Read()
                    Dim id As String = Convert.ToString(r("AnnouncementID"), CultureInfo.InvariantCulture)
                    Dim title As String = Convert.ToString(r("Title"))
                    If title.Trim() = "" Then title = "تعميم"
                    Dim selected As Boolean = Convert.ToBoolean(r("ShowOnTicker"))
                    Dim item As New ListItem(HttpUtility.HtmlEncode("#" & id & " | " & title & " | " & String.Format(CultureInfo.InvariantCulture, "{0:dd/MM/yyyy}", r("CreatedDate"))), id)
                    item.Selected = selected
                    cblTicker.Items.Add(item)
                    If selected Then baseline.Add(id)
                End While
            End Using
        End Using
        ViewState("TickerBaseline") = baseline.ToArray()
    End Sub
    Protected Sub SaveTickerClick(ByVal sender As Object, ByVal e As EventArgs) Handles btnSaveTicker.Click
        RequireAdmin()
        Dim baseline As String() = TryCast(ViewState("TickerBaseline"), String())
        If Not pnlTicker.Visible OrElse baseline Is Nothing Then Return
        Try
            Using c As SqlConnection = TmsAnnouncementStore.Connection()
                c.Open()
                Using tr As SqlTransaction = c.BeginTransaction(IsolationLevel.Serializable)
                    Using auth As New SqlCommand("SELECT COUNT(*) FROM dbo.userr WHERE ID=@u AND per=3", c, tr)
                        auth.Parameters.Add("@u", SqlDbType.Int).Value = TmsAnnouncementStore.UserID()
                        If Convert.ToInt32(auth.ExecuteScalar()) <> 1 Then Throw New UnauthorizedAccessException()
                    End Using
                    For Each item As ListItem In cblTicker.Items
                        Dim before As Boolean = Array.IndexOf(baseline, item.Value) >= 0
                        If before = item.Selected Then Continue For
                        Dim id As Integer = Integer.Parse(item.Value, CultureInfo.InvariantCulture)
                        Using cmd As New SqlCommand("UPDATE dbo.MovementAnnouncements SET ShowOnTicker=@show WHERE AnnouncementID=@id AND IsActive=1 AND ShowOnTicker=@before", c, tr)
                            cmd.Parameters.Add("@show", SqlDbType.Bit).Value = item.Selected
                            cmd.Parameters.Add("@before", SqlDbType.Bit).Value = before
                            cmd.Parameters.Add("@id", SqlDbType.Int).Value = id
                            If cmd.ExecuteNonQuery() <> 1 Then Throw New InvalidOperationException("Ticker selection changed. Reload required.")
                        End Using
                    Next
                    tr.Commit()
                End Using
            End Using
        Catch ex As InvalidOperationException
            LoadTickerSelection()
            lblMsg.Text = "تغيرت قائمة التعاميم. يرجى مراجعة الاختيارات والمحاولة مجدداً."
            Return
        End Try
        pnlTicker.Visible = False : pnlList.Visible = True
        ViewState.Remove("TickerBaseline")
        LoadAnnouncements()
        lblMsg.Text = "تم حفظ إعدادات الشريط المتحرك بنجاح."
    End Sub
    Protected Sub CancelTickerClick(ByVal sender As Object, ByVal e As EventArgs) Handles btnCancelTicker.Click
        RequireAdmin()
        pnlTicker.Visible = False : pnlList.Visible = True
        ViewState.Remove("TickerBaseline")
        LoadAnnouncements()
    End Sub
    Private Sub RequireAdmin()
        If Not TmsAnnouncementStore.Admin() Then Throw New UnauthorizedAccessException()
    End Sub
    Private Sub LoadAnnouncements()
        Dim dt As New DataTable()
        Dim sql As String = "SELECT A.*, CASE WHEN A.IsActive=0 THEN N'مؤرشف' WHEN EXISTS(SELECT 1 FROM dbo.MovementAnnouncementReads R WHERE R.AnnouncementID=A.AnnouncementID AND R.UserID=@u) THEN N'تم الاطلاع' ELSE N'لم يتم الاطلاع' END AS ReadStatus FROM dbo.MovementAnnouncements A WHERE 1=1"
        Select Case ddlFilter.SelectedValue
            Case "active" : sql &= " AND A.IsActive=1"
            Case "archive" : sql &= " AND A.IsActive=0"
            Case "unread" : sql &= " AND A.IsActive=1 AND NOT EXISTS(SELECT 1 FROM dbo.MovementAnnouncementReads R WHERE R.AnnouncementID=A.AnnouncementID AND R.UserID=@u)"
        End Select
        Using c As SqlConnection = TmsAnnouncementStore.Connection(), cmd As New SqlCommand(sql & " ORDER BY A.CreatedDate DESC,A.AnnouncementID DESC", c)
            cmd.Parameters.Add("@u", SqlDbType.NVarChar, 100).Value = TmsAnnouncementStore.UserID().ToString(CultureInfo.InvariantCulture)
            c.Open()
            Using r As SqlDataReader = cmd.ExecuteReader()
                dt.Load(r)
            End Using
        End Using
        rptAnnouncements.DataSource = dt
        rptAnnouncements.DataBind()
        litEmpty.Text = If(dt.Rows.Count = 0, "لا توجد تعاميم.", "")
    End Sub
    Protected Sub NoticeItemDataBound(ByVal sender As Object, ByVal e As RepeaterItemEventArgs) Handles rptAnnouncements.ItemDataBound
        If e.Item.ItemType <> ListItemType.Item AndAlso e.Item.ItemType <> ListItemType.AlternatingItem Then Return
        Dim r As DataRowView = DirectCast(e.Item.DataItem, DataRowView)
        Dim id As String = Convert.ToString(r("AnnouncementID"), CultureInfo.InvariantCulture)
        Dim active As Boolean = Convert.ToBoolean(r("IsActive"))
        Dim isAdmin As Boolean = TmsAnnouncementStore.Admin()
        DirectCast(e.Item.FindControl("litNoticeMeta"), Literal).Text = "#" & id & " | " & String.Format(CultureInfo.InvariantCulture, "{0:dd/MM/yyyy HH:mm}", r("CreatedDate")) & " | " & Convert.ToString(r("CreatedBy"))
        DirectCast(e.Item.FindControl("litNoticeTitle"), Literal).Text = Convert.ToString(r("Title"))
        DirectCast(e.Item.FindControl("litNoticeStatus"), Literal).Text = Convert.ToString(r("ReadStatus"))
        DirectCast(e.Item.FindControl("litNoticeMessage"), Literal).Text = Convert.ToString(r("Message"))
        For Each name As String In New String() {"EmailNotice", "EditNotice", "ArchiveNotice", "ReportNotice", "DeleteNotice"}
            Dim link As LinkButton = DirectCast(e.Item.FindControl("lnk" & name), LinkButton)
            link.CommandArgument = id
            link.Visible = isAdmin AndAlso (active OrElse (name <> "EditNotice" AndAlso name <> "ArchiveNotice"))
        Next
    End Sub
    Protected Sub FilterChanged(ByVal sender As Object, ByVal e As EventArgs) Handles ddlFilter.SelectedIndexChanged
        LoadAnnouncements()
    End Sub
    Protected Sub NewNotice(ByVal sender As Object, ByVal e As EventArgs) Handles btnNew.Click
        RequireAdmin()
        pnlTicker.Visible = False
        ViewState("EditID") = 0
        txtTitle.Text = "" : txtMessage.Text = ""
        chkShowOnTicker.Checked = True
        litFormTitle.Text = "إضافة تعميم جديد"
        pnlAdd.Visible = True : pnlReport.Visible = False : pnlList.Visible = True
    End Sub
    Protected Sub CancelEdit(ByVal sender As Object, ByVal e As EventArgs) Handles btnCancel.Click
        RequireAdmin()
        pnlAdd.Visible = False
        ViewState("EditID") = 0
    End Sub
    Protected Sub SaveNotice(ByVal sender As Object, ByVal e As EventArgs) Handles btnSave.Click
        RequireAdmin()
        Dim title As String = txtTitle.Text.Trim(), message As String = txtMessage.Text.Trim()
        If title.Length > 200 OrElse message = "" Then
            lblMsg.Text = "يرجى إدخال نص التعميم وعنوان لا يتجاوز 200 حرف."
            Return
        End If
        Dim id As Integer = Convert.ToInt32(ViewState("EditID"))
        Using c As SqlConnection = TmsAnnouncementStore.Connection()
            c.Open()
            Using tr As SqlTransaction = c.BeginTransaction()
                If id > 0 Then
                    Using old As New SqlCommand("UPDATE dbo.MovementAnnouncements SET IsActive=0 WHERE AnnouncementID=@id AND IsActive=1", c, tr)
                        old.Parameters.Add("@id", SqlDbType.Int).Value = id
                        If old.ExecuteNonQuery() <> 1 Then Throw New InvalidOperationException("Announcement was already archived.")
                    End Using
                End If
                Using cmd As New SqlCommand("INSERT INTO dbo.MovementAnnouncements(Title,Message,IsActive,CreatedBy,CreatedDate,ShowOnTicker) VALUES(@t,@m,1,@n,GETDATE(),@ticker)", c, tr)
                    cmd.Parameters.Add("@ticker", SqlDbType.Bit).Value = chkShowOnTicker.Checked
                    cmd.Parameters.Add("@t", SqlDbType.NVarChar, 200).Value = title
                    cmd.Parameters.Add("@m", SqlDbType.NVarChar, -1).Value = message
                    Dim n As String = TmsAnnouncementStore.UserName()
                    cmd.Parameters.Add("@n", SqlDbType.NVarChar, 100).Value = n.Substring(0, Math.Min(100,n.Length))
                    cmd.ExecuteNonQuery()
                End Using
                tr.Commit()
            End Using
        End Using
        pnlAdd.Visible = False : ViewState("EditID") = 0
        ddlFilter.SelectedValue = "active"
        LoadAnnouncements()
        lblMsg.Text = "تم نشر التعميم بنجاح."
    End Sub
    Private Function GetNotice(ByVal id As Integer) As DataRow
        Dim dt As New DataTable()
        Using c As SqlConnection = TmsAnnouncementStore.Connection(), cmd As New SqlCommand("SELECT * FROM dbo.MovementAnnouncements WHERE AnnouncementID=@id", c)
            cmd.Parameters.Add("@id", SqlDbType.Int).Value = id
            c.Open()
            Using r As SqlDataReader = cmd.ExecuteReader()
                dt.Load(r)
            End Using
        End Using
        If dt.Rows.Count = 0 Then Throw New InvalidOperationException("Announcement not found.")
        Return dt.Rows(0)
    End Function
    Protected Sub NoticeCommand(ByVal sender As Object, ByVal e As RepeaterCommandEventArgs) Handles rptAnnouncements.ItemCommand
        RequireAdmin()
        Dim id As Integer = Convert.ToInt32(e.CommandArgument)
        Select Case e.CommandName
            Case "EditNotice"
                Dim r As DataRow = GetNotice(id)
                If Not Convert.ToBoolean(r("IsActive")) Then Return
                ViewState("EditID") = id
                txtTitle.Text = Convert.ToString(r("Title"))
                txtMessage.Text = Convert.ToString(r("Message"))
                chkShowOnTicker.Checked = Convert.ToBoolean(r("ShowOnTicker"))
                litFormTitle.Text = "تعديل وإعادة نشر التعميم (يتطلب تأكيد الاطلاع مجدداً)"
                pnlAdd.Visible = True
            Case "ArchiveNotice"
                Using c As SqlConnection = TmsAnnouncementStore.Connection(), cmd As New SqlCommand("UPDATE dbo.MovementAnnouncements SET IsActive=0 WHERE AnnouncementID=@id", c)
                    cmd.Parameters.Add("@id", SqlDbType.Int).Value = id
                    c.Open() : cmd.ExecuteNonQuery()
                End Using
                LoadAnnouncements()
            Case "DeleteNotice"
                Using c As SqlConnection = TmsAnnouncementStore.Connection()
                    c.Open()
                    Using tr As SqlTransaction = c.BeginTransaction(IsolationLevel.Serializable)
                        Using auth As New SqlCommand("SELECT COUNT(*) FROM dbo.userr WHERE ID=@u AND per=3", c, tr)
                            auth.Parameters.Add("@u", SqlDbType.Int).Value = TmsAnnouncementStore.UserID()
                            If Convert.ToInt32(auth.ExecuteScalar()) <> 1 Then Throw New UnauthorizedAccessException()
                        End Using
                        Using lockNotice As New SqlCommand("SELECT AnnouncementID FROM dbo.MovementAnnouncements WITH (UPDLOCK,HOLDLOCK) WHERE AnnouncementID=@id", c, tr)
                            lockNotice.Parameters.Add("@id", SqlDbType.Int).Value = id
                            If lockNotice.ExecuteScalar() Is Nothing Then Throw New InvalidOperationException("Announcement not found.")
                        End Using
                        Using cmd As New SqlCommand("DELETE FROM dbo.MovementAnnouncementReads WHERE AnnouncementID=@id; DELETE FROM dbo.MovementAnnouncements WHERE AnnouncementID=@id;", c, tr)
                            cmd.Parameters.Add("@id", SqlDbType.Int).Value = id
                            cmd.ExecuteNonQuery()
                        End Using
                        tr.Commit()
                    End Using
                End Using
                LoadAnnouncements()
                lblMsg.Text = "تم حذف التعميم نهائياً."
            Case "EmailNotice"
                ExportEmail(id)
            Case "ReportNotice"
                OpenReport(id)
        End Select
    End Sub
    Private Sub OpenReport(ByVal id As Integer)
        RequireAdmin()
        Dim dt As New DataTable()
        Using c As SqlConnection = TmsAnnouncementStore.Connection(), cmd As New SqlCommand("SELECT AnnouncementID,CONVERT(nvarchar(20),AnnouncementID)+N' | '+ISNULL(Title,N'تعميم') AS Label FROM dbo.MovementAnnouncements ORDER BY CreatedDate DESC,AnnouncementID DESC", c)
            c.Open()
            Using r As SqlDataReader = cmd.ExecuteReader()
                dt.Load(r)
            End Using
        End Using
        ddlReportNotice.DataSource = dt : ddlReportNotice.DataTextField = "Label" : ddlReportNotice.DataValueField = "AnnouncementID" : ddlReportNotice.DataBind()
        If id > 0 AndAlso ddlReportNotice.Items.FindByValue(id.ToString()) IsNot Nothing Then ddlReportNotice.SelectedValue = id.ToString()
        pnlTicker.Visible = False
        pnlList.Visible = False : pnlAdd.Visible = False : pnlReport.Visible = True
        BindReport()
    End Sub
    Private Function ReportData() As DataTable
        RequireAdmin()
        Dim dt As New DataTable(), id As Integer
        If Not Integer.TryParse(ddlReportNotice.SelectedValue,id) Then Return dt
        Dim sql As String = "SELECT * FROM (SELECT A.AnnouncementID,A.Title,A.CreatedDate AS AnnouncementDate,R.UserID,R.UserName,R.ReadDate,N'تم الاطلاع' AS Status FROM dbo.MovementAnnouncements A INNER JOIN dbo.MovementAnnouncementReads R ON R.AnnouncementID=A.AnnouncementID WHERE A.AnnouncementID=@id UNION ALL SELECT A.AnnouncementID,A.Title,A.CreatedDate,CONVERT(nvarchar(100),U.ID),U.[Name],CAST(NULL AS datetime),N'لم يتم الاطلاع' FROM dbo.MovementAnnouncements A CROSS JOIN dbo.userr U WHERE A.AnnouncementID=@id AND A.IsActive=1 AND U.per IN (2,3,4,5) AND NOT EXISTS(SELECT 1 FROM dbo.MovementAnnouncementReads R WHERE R.AnnouncementID=A.AnnouncementID AND R.UserID=CONVERT(nvarchar(100),U.ID))) Q WHERE (@q=N'' OR Q.UserID LIKE N'%'+@q+N'%' OR Q.UserName LIKE N'%'+@q+N'%') ORDER BY ReadDate DESC,UserName"
        Using c As SqlConnection = TmsAnnouncementStore.Connection(), cmd As New SqlCommand(sql,c)
            cmd.Parameters.Add("@id",SqlDbType.Int).Value = id
            cmd.Parameters.Add("@q",SqlDbType.NVarChar,150).Value = Left(txtUserSearch.Text.Trim(),150)
            c.Open()
            Using r As SqlDataReader = cmd.ExecuteReader()
                dt.Load(r)
            End Using
        End Using
        Return dt
    End Function
    Private Sub BindReport()
        Dim dt As DataTable = ReportData()
        gvReport.DataSource = dt : gvReport.DataBind()
        Dim confirmed As Integer = 0
        For Each r As DataRow In dt.Rows
            If Not r.IsNull("ReadDate") Then confirmed += 1
        Next
        btnRemindAll.Visible = TmsAnnouncementStore.Admin() AndAlso ddlReportNotice.Items.Count > 0
        litReportSummary.Text = "تم الاطلاع: " & confirmed.ToString() & " | لم يتم الاطلاع: " & (dt.Rows.Count-confirmed).ToString()
    End Sub
    Protected Sub ReminderRowBound(ByVal sender As Object, ByVal e As GridViewRowEventArgs) Handles gvReport.RowDataBound
        If e.Row.RowType <> DataControlRowType.DataRow Then Return
        Dim r As DataRowView = DirectCast(e.Row.DataItem, DataRowView)
        Dim b As LinkButton = DirectCast(e.Row.FindControl("lnkRemind"), LinkButton)
        b.Visible = TmsAnnouncementStore.Admin() AndAlso Convert.ToString(r("Status")) = "لم يتم الاطلاع"
        b.CommandArgument = Convert.ToString(r("AnnouncementID"), CultureInfo.InvariantCulture) & ":" & Convert.ToString(r("UserID"), CultureInfo.InvariantCulture)
    End Sub
    Protected Sub ReminderCommand(ByVal sender As Object, ByVal e As GridViewCommandEventArgs) Handles gvReport.RowCommand
        If e.CommandName <> "RemindUser" Then Return
        RequireAdmin()
        Dim parts As String() = Convert.ToString(e.CommandArgument).Split(":"c)
        Dim id As Integer, uid As Integer
        If parts.Length <> 2 OrElse Not Integer.TryParse(parts(0), id) OrElse Not Integer.TryParse(parts(1), uid) OrElse uid <= 0 Then Throw New ArgumentException("Invalid reminder request.")
        ExportReminder(id, uid)
    End Sub
    Protected Sub RemindAllClick(ByVal sender As Object, ByVal e As EventArgs) Handles btnRemindAll.Click
        RequireAdmin()
        Dim id As Integer
        If Integer.TryParse(ddlReportNotice.SelectedValue, id) Then ExportReminder(id, 0)
    End Sub
    Private Sub ExportReminder(ByVal id As Integer, ByVal uid As Integer)
        RequireAdmin()
        Dim dt As New DataTable()
        Dim sql As String = "SELECT A.Title,A.CreatedDate,U.ID,U.[Name] AS UserName FROM dbo.MovementAnnouncements A CROSS JOIN dbo.userr U WHERE A.AnnouncementID=@id AND A.IsActive=1 AND U.per IN (2,3,4,5) AND (@uid=0 OR U.ID=@uid) AND NOT EXISTS (SELECT 1 FROM dbo.MovementAnnouncementReads R WHERE R.AnnouncementID=A.AnnouncementID AND R.UserID=CONVERT(nvarchar(100),U.ID)) ORDER BY U.[Name]"
        Using c As SqlConnection = TmsAnnouncementStore.Connection(), cmd As New SqlCommand(sql,c)
            cmd.Parameters.Add("@id",SqlDbType.Int).Value = id
            cmd.Parameters.Add("@uid",SqlDbType.Int).Value = uid
            c.Open()
            Using reader As SqlDataReader = cmd.ExecuteReader()
                dt.Load(reader)
            End Using
        End Using
        If dt.Rows.Count = 0 Then
            BindReport()
            lblMsg.Text = "لا يوجد مستخدمون بحاجة إلى التذكير بهذا التعميم."
            Return
        End If
        Dim title As String = Convert.ToString(dt.Rows(0)("Title"))
        Dim subject As String = "تذكير بالاطلاع على التعميم رقم " & id.ToString() & " - " & title
        Dim b As New StringBuilder()
        b.Append("<html><head><meta charset='utf-8'></head><body dir='rtl' style='font:15px Tahoma'><h2 style='color:#800000'>تذكير بالاطلاع على التعميم</h2><p>الزملاء الأعزاء،</p><p>يرجى التكرم بالدخول إلى نظام النقليات (TMS) والاطلاع على التعميم التالي وتأكيد الاطلاع عليه، حيث لم يتم تسجيل تأكيد الاطلاع حتى الآن.</p><p><b>رقم التعميم: </b>" & id.ToString() & "<br><b>العنوان: </b>" & HttpUtility.HtmlEncode(title) & "<br><b>تاريخ التعميم: </b>" & String.Format(CultureInfo.InvariantCulture,"{0:dd/MM/yyyy HH:mm}",dt.Rows(0)("CreatedDate")) & "</p><p>شاكرين تعاونكم.<br>قسم النقليات</p><hr><p>المستخدمون المطلوب تذكيرهم (للمرسل: يرجى إضافة عناوينهم وحذف هذه القائمة قبل الإرسال):</p><ul>")
        For Each r As DataRow In dt.Rows
            b.Append("<li>" & HttpUtility.HtmlEncode(Convert.ToString(r("UserName"))) & " (" & HttpUtility.HtmlEncode(Convert.ToString(r("ID"))) & ")</li>")
        Next
        b.Append("</ul></body></html>")
        Dim eml As String = "X-Unsent: 1" & vbCrLf & "MIME-Version: 1.0" & vbCrLf & "To: " & vbCrLf & "Subject: =?UTF-8?B?" & Convert.ToBase64String(Encoding.UTF8.GetBytes(subject)) & "?=" & vbCrLf & "Content-Type: text/html; charset=utf-8" & vbCrLf & "Content-Transfer-Encoding: base64" & vbCrLf & vbCrLf & Convert.ToBase64String(Encoding.UTF8.GetBytes(b.ToString()), Base64FormattingOptions.InsertLineBreaks) & vbCrLf
        Response.Clear()
        Response.ContentType = "message/rfc822"
        Response.AddHeader("Content-Disposition","attachment; filename=Announcement_Reminder_" & id.ToString() & ".eml")
        Response.BinaryWrite(Encoding.UTF8.GetBytes(eml))
        Response.End()
    End Sub
    Protected Sub ReportClick(ByVal sender As Object, ByVal e As EventArgs) Handles btnReport.Click
        OpenReport(0)
    End Sub
    Protected Sub SearchReport(ByVal sender As Object, ByVal e As EventArgs) Handles btnSearch.Click
        BindReport()
    End Sub
    Protected Sub BackClick(ByVal sender As Object, ByVal e As EventArgs) Handles btnBack.Click
        RequireAdmin()
        pnlReport.Visible = False : pnlList.Visible = True
        LoadAnnouncements()
    End Sub
    Protected Sub ExcelClick(ByVal sender As Object, ByVal e As EventArgs) Handles btnExcel.Click
        Dim dt As DataTable = ReportData()
        Dim b As New StringBuilder()
        b.Append("<html><head><meta charset='utf-8'></head><body><table border='1'><tr>")
        For Each col As DataColumn In dt.Columns
            b.Append("<th>" & HttpUtility.HtmlEncode(col.ColumnName) & "</th>")
        Next
        b.Append("</tr>")
        For Each r As DataRow In dt.Rows
            b.Append("<tr>")
            For Each col As DataColumn In dt.Columns
                Dim v As String = If(r.IsNull(col), "", If(col.DataType Is GetType(DateTime), String.Format(CultureInfo.InvariantCulture,"{0:dd/MM/yyyy HH:mm}",r(col)),Convert.ToString(r(col))))
                If v.Length > 0 AndAlso "=+-@".IndexOf(v(0)) >= 0 Then v = "'" & v
                b.Append("<td>" & HttpUtility.HtmlEncode(v) & "</td>")
            Next
            b.Append("</tr>")
        Next
        b.Append("</table></body></html>")
        Response.Clear() : Response.ContentType = "application/vnd.ms-excel"
        Response.ContentEncoding = Encoding.UTF8
        Response.AddHeader("Content-Disposition","attachment; filename=AnnouncementReadReport.xls")
        Response.BinaryWrite(Encoding.UTF8.GetPreamble()) : Response.Write(b.ToString()) : Response.End()
    End Sub
    Private Sub ExportEmail(ByVal id As Integer)
        Dim r As DataRow = GetNotice(id)
        Dim title As String = Convert.ToString(r("Title"))
        If title = "" Then title = "إعلان / تعميم"
        Dim body As String = "<html><meta charset='utf-8'><body dir='rtl' style='font:15px Tahoma'><table width='700' style='border:1px solid #ccc'><tr><td style='background:#7f0000;color:white;padding:20px'>الإعلانات والتعاميم</td></tr><tr><td style='padding:20px'><h2>" & HttpUtility.HtmlEncode(title) & "</h2><p>" & HttpUtility.HtmlEncode(Convert.ToDateTime(r("CreatedDate")).ToString("dd/MM/yyyy HH:mm") & " | " & Convert.ToString(r("CreatedBy"))) & "</p><div style='white-space:pre-wrap'>" & HttpUtility.HtmlEncode(Convert.ToString(r("Message"))).Replace(vbCrLf,"<br>").Replace(vbLf,"<br>") & "</div></td></tr></table></body></html>"
        Dim encoded As String = Convert.ToBase64String(Encoding.UTF8.GetBytes(body), Base64FormattingOptions.InsertLineBreaks)
        Dim eml As String = "X-Unsent: 1" & vbCrLf & "MIME-Version: 1.0" & vbCrLf & "To: " & vbCrLf & "Subject: =?UTF-8?B?" & Convert.ToBase64String(Encoding.UTF8.GetBytes(title)) & "?=" & vbCrLf & "Content-Type: text/html; charset=utf-8" & vbCrLf & "Content-Transfer-Encoding: base64" & vbCrLf & vbCrLf & encoded & vbCrLf
        Response.Clear() : Response.ContentType = "message/rfc822"
        Response.AddHeader("Content-Disposition","attachment; filename=Announcement_" & id.ToString() & ".eml")
        Response.BinaryWrite(Encoding.UTF8.GetBytes(eml)) : Response.End()
    End Sub
End Class
