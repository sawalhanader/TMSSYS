Imports System
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Globalization
Imports System.Web.UI
Imports System.Web.UI.WebControls

Partial Class DailyReport
    Inherits System.Web.UI.Page

    Private ReadOnly conStr As String = System.Configuration.ConfigurationManager.ConnectionStrings("constr").ConnectionString

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        Response.Charset = "utf-8"
        Response.ContentEncoding = System.Text.Encoding.UTF8
        txtDate.Attributes("type") = "date"

        If Not IsPostBack Then
            Dim linkedDate As DateTime
            Dim linkedDateText As String = Request.QueryString("date")
            If linkedDateText Is Nothing Then linkedDateText = String.Empty
            linkedDateText = linkedDateText.Trim()

            If DateTime.TryParseExact(linkedDateText, "yyyy-MM-dd", CultureInfo.InvariantCulture,
                                      DateTimeStyles.None, linkedDate) Then
                txtDate.Text = linkedDate.ToString("yyyy-MM-dd")
            Else
                txtDate.Text = DateTime.Now.ToString("yyyy-MM-dd")
            End If

            ' This remains empty when DailyReport.aspx is opened directly.
            Dim linkedBus As String = Request.QueryString("bus")
            If linkedBus Is Nothing Then linkedBus = String.Empty
            txtBus.Text = linkedBus.Trim()
            BindGrid()
        End If
    End Sub

    Protected Sub btnToday_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnToday.Click
        lblKmMessage.Text = ""
        txtDate.Text = DateTime.Now.ToString("yyyy-MM-dd")
        txtDriver.Text = ""
        txtBus.Text = ""
        txtOrderID.Text = ""
        BindGrid()
        gvDetails.DataSource = Nothing
        gvDetails.DataBind()
    End Sub

    Protected Sub btnSearch_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnSearch.Click
        lblKmMessage.Text = ""
        BindGrid()
        gvDetails.DataSource = Nothing
        gvDetails.DataBind()
    End Sub

    Private Sub BindGrid()
        Dim chosenDate As DateTime
        If Not DateTime.TryParse(txtDate.Text, chosenDate) Then
            chosenDate = DateTime.Now.Date
            txtDate.Text = chosenDate.ToString("yyyy-MM-dd")
        End If

        lblDate.Text = TmsSmartKmValidator.Arabic("\u0627\u0644\u062A\u0627\u0631\u064A\u062E: ") & chosenDate.ToString("dd/MM/yyyy")
        Dim dt As New DataTable()

        Using con As New SqlConnection(conStr)
            Using cmd As New SqlCommand()
                cmd.Connection = con

                Dim sql As String =
                    "SELECT oi.orderID, CreatorID, " &
                    "CONVERT(varchar(10),oi.[DATE],103) AS OrderDate, " &
                    "RTRIM(oi.DriverName) AS DriverName, RTRIM(oi.Bus) AS Bus, " &
                    "LEFT(CONVERT(varchar(8),CAST(oi.StartTime AS time(0)),108),5) AS StartTimeHHMM, " &
                    "LEFT(CONVERT(varchar(8),CAST(oi.EndTime AS time(0)),108),5) AS EndTimeHHMM, " &
                    "oi.startkm, oi.endkm, " &
                    "(SELECT COUNT(*) FROM ORDERPICKUP op WHERE op.orderID=oi.orderID) AS PickupCount, " &
                    "(SELECT COUNT(*) FROM ORDERARRIVAL oa WHERE oa.orderID=oi.orderID) AS ArrivalCount, " &
                    "(SELECT TOP 1 LEFT(CONVERT(varchar(8),CAST(op.PICKUPTIME AS time(0)),108),5) " &
                    " FROM ORDERPICKUP op WHERE op.orderID=oi.orderID AND op.PICKUPTIME IS NOT NULL " &
                    " ORDER BY op.PICKUPTIME ASC) AS FirstPickupHHMM, " &
                    "(SELECT TOP 1 LEFT(CONVERT(varchar(8),CAST(oa.[TIME] AS time(0)),108),5) " &
                    " FROM ORDERARRIVAL oa WHERE oa.orderID=oi.orderID AND oa.[TIME] IS NOT NULL " &
                    " ORDER BY oa.[TIME] DESC) AS LastArrivalHHMM " &
                    "FROM ORDERinfo oi WHERE oi.[DATE]=@d"

                cmd.Parameters.Add("@d", SqlDbType.Date).Value = chosenDate.Date

                If Not String.IsNullOrWhiteSpace(txtOrderID.Text) Then
                    sql &= " AND oi.orderID=@oid"
                    Dim oid As Integer
                    If Integer.TryParse(txtOrderID.Text.Trim(), oid) Then
                        cmd.Parameters.Add("@oid", SqlDbType.Int).Value = oid
                    Else
                        cmd.Parameters.Add("@oid", SqlDbType.Int).Value = -1
                    End If
                End If

                If Not String.IsNullOrWhiteSpace(txtDriver.Text) Then
                    sql &= " AND oi.DriverName LIKE @driver"
                    cmd.Parameters.Add("@driver", SqlDbType.NVarChar, 100).Value = "%" & txtDriver.Text.Trim() & "%"
                End If

                If Not String.IsNullOrWhiteSpace(txtBus.Text) Then
                    sql &= " AND oi.Bus LIKE @bus"
                    cmd.Parameters.Add("@bus", SqlDbType.NVarChar, 100).Value = "%" & txtBus.Text.Trim() & "%"
                End If

                sql &= " ORDER BY oi.orderID DESC"
                cmd.CommandText = sql

                Using da As New SqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using

        gvDaily.DataSource = dt
        gvDaily.DataBind()
        lblTotal.Text = TmsSmartKmValidator.Arabic("\u0639\u062F\u062F \u0627\u0644\u0623\u0648\u0627\u0645\u0631: ") & dt.Rows.Count.ToString()
    End Sub

    ' Officers can correct BOTH readings before saving. There is one SQL transaction,
    ' preventing a partial Start KM update when the End KM is also wrong.
    Private Sub SaveDailyKmPairFromRow(ByVal orderID As Integer, ByVal row As GridViewRow)
        pnlSmartDailyKm.Visible = False
        ViewState("DailySmartPending") = Nothing
        If row Is Nothing Then
            BindGrid()
            ShowDailyKmValidationError(TmsSmartKmValidator.Arabic("\u062A\u0639\u0630\u0631 \u062A\u062D\u062F\u064A\u062F \u0635\u0641 \u0623\u0645\u0631 \u0627\u0644\u062D\u0631\u0643\u0629."), orderID, False)
            Return
        End If
        Dim txtStart As TextBox = TryCast(row.FindControl("txtStartKmGrid"), TextBox)
        Dim txtEnd As TextBox = TryCast(row.FindControl("txtEndKmGrid"), TextBox)
        If txtStart Is Nothing OrElse txtEnd Is Nothing Then
            BindGrid()
            ShowDailyKmValidationError(TmsSmartKmValidator.Arabic("\u062A\u0639\u0630\u0631 \u0642\u0631\u0627\u0621\u0629 \u062D\u0642\u0648\u0644 \u0627\u0644\u0643\u064A\u0644\u0648\u0645\u062A\u0631\u0627\u062A."), orderID, False)
            Return
        End If
        Dim startKm As Nullable(Of Integer) = Nothing
        Dim endKm As Nullable(Of Integer) = Nothing
        If Not TryParseDailyKm(txtStart.Text, startKm) Then
            BindGrid()
            RestoreDailyKmProposedValues(orderID, txtStart.Text, txtEnd.Text)
            ShowDailyKmValidationError(TmsSmartKmValidator.Arabic("\u0643\u0645 \u0627\u0644\u0628\u062F\u0627\u064A\u0629 \u064A\u062C\u0628 \u0623\u0646 \u064A\u0643\u0648\u0646 \u0631\u0642\u0645\u0627\u064B \u0635\u062D\u064A\u062D\u0627\u064B \u063A\u064A\u0631 \u0633\u0627\u0644\u0628."), orderID, False, True)
            Return
        End If
        If Not TryParseDailyKm(txtEnd.Text, endKm) Then
            BindGrid()
            RestoreDailyKmProposedValues(orderID, txtStart.Text, txtEnd.Text)
            ShowDailyKmValidationError(TmsSmartKmValidator.Arabic("\u0643\u0645 \u0627\u0644\u0646\u0647\u0627\u064A\u0629 \u064A\u062C\u0628 \u0623\u0646 \u064A\u0643\u0648\u0646 \u0631\u0642\u0645\u0627\u064B \u0635\u062D\u064A\u062D\u0627\u064B \u063A\u064A\u0631 \u0633\u0627\u0644\u0628."), orderID, False)
            Return
        End If
        SaveDailySmartKm(orderID, startKm, endKm, False)
    End Sub

    ' Rebinding must NOT erase the officer's proposed KM pair when validation fails.
    Private Sub RestoreDailyKmProposedValues(ByVal orderID As Integer,
                                             ByVal startValue As String,
                                             ByVal endValue As String)
        If orderID <= 0 Then Return
        For i As Integer = 0 To gvDaily.Rows.Count - 1
            Dim id As Integer
            If i < gvDaily.DataKeys.Count AndAlso
               Integer.TryParse(Convert.ToString(gvDaily.DataKeys(i).Value), id) AndAlso id = orderID Then
                Dim startEditor As TextBox = TryCast(gvDaily.Rows(i).FindControl("txtStartKmGrid"), TextBox)
                Dim endEditor As TextBox = TryCast(gvDaily.Rows(i).FindControl("txtEndKmGrid"), TextBox)
                If startEditor IsNot Nothing Then startEditor.Text = startValue
                If endEditor IsNot Nothing Then endEditor.Text = endValue
                Return
            End If
        Next
    End Sub

    Private Function TryParseDailyKm(ByVal textValue As String,
                                     ByRef result As Nullable(Of Integer)) As Boolean
        Dim value As String = If(textValue, "").Trim()
        result = Nothing
        If value = "" Then Return True
        Dim number As Integer
        If Not Integer.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, number) Then Return False
        If number < 0 Then Return False
        result = number
        Return True
    End Function

    Private Function DailyKmDbSignature(ByVal dr As SqlDataReader) As String
        Return Convert.ToString(dr("Bus")).Trim() & "|" &
               Convert.ToDateTime(dr("WorkDate")).ToString("yyyyMMdd", CultureInfo.InvariantCulture) & "|" &
               Convert.ToString(dr("startkm")) & "|" & Convert.ToString(dr("endkm")) & "|" &
               Convert.ToString(dr("EndTimeText"))
    End Function

    Private Function SmartDailyUserID() As Integer
        Dim value As Integer
        If Integer.TryParse(Convert.ToString(Session("UserID")), value) AndAlso value > 0 Then Return value
        If Integer.TryParse(Convert.ToString(Session("ID")), value) AndAlso value > 0 Then Return value
        Return 0
    End Function

    Private Sub SaveDailySmartKm(ByVal orderID As Integer,
                                 ByVal proposedStart As Nullable(Of Integer),
                                 ByVal proposedEnd As Nullable(Of Integer),
                                 ByVal confirming As Boolean)
        Dim saved As Boolean = False
        Dim validation As String = ""
        Dim missingTime As Boolean = False
        Dim focusStart As Boolean = False
        Dim warning As TmsSmartKmValidator.Assessment = Nothing
        Dim pending() As String = TryCast(ViewState("DailySmartPending"), String())
        Dim oldStart As Object = DBNull.Value, oldEnd As Object = DBNull.Value
        Dim snapshot As String = ""
        Dim currentBus As String = ""
        Dim currentDate As DateTime = DateTime.MinValue
        Try
            Using con As New SqlConnection(conStr)
                con.Open()
                Using tr As SqlTransaction = con.BeginTransaction(IsolationLevel.ReadCommitted)
                    Dim endTime As String = ""
                    Dim found As Boolean = False
                    Using cmd As New SqlCommand("SELECT startkm,endkm,LTRIM(RTRIM(Bus)) AS Bus,[DATE] AS WorkDate," &
                                                "CONVERT(nvarchar(60),EndTime) AS EndTimeText " &
                                                "FROM dbo.ORDERinfo WITH (UPDLOCK,ROWLOCK) WHERE orderID=@ID", con, tr)
                        cmd.Parameters.Add("@ID", SqlDbType.Int).Value = orderID
                        Using dr As SqlDataReader = cmd.ExecuteReader()
                            If dr.Read() Then
                                found = True
                                oldStart = dr("startkm")
                                oldEnd = dr("endkm")
                                currentBus = Convert.ToString(dr("Bus")).Trim()
                                currentDate = Convert.ToDateTime(dr("WorkDate"))
                                endTime = Convert.ToString(dr("EndTimeText")).Trim()
                                snapshot = DailyKmDbSignature(dr)
                            End If
                        End Using
                    End Using
                    If Not found Then
                        validation = TmsSmartKmValidator.Arabic("\u0623\u0645\u0631 \u0627\u0644\u062D\u0631\u0643\u0629 \u063A\u064A\u0631 \u0645\u0648\u062C\u0648\u062F. \u064A\u0631\u062C\u0649 \u062A\u062D\u062F\u064A\u062B \u0627\u0644\u062A\u0642\u0631\u064A\u0631.")
                    ElseIf proposedEnd.HasValue AndAlso Not proposedStart.HasValue Then
                        validation = TmsSmartKmValidator.Arabic("\u064A\u062C\u0628 \u0625\u062F\u062E\u0627\u0644 \u0643\u0645 \u0627\u0644\u0628\u062F\u0627\u064A\u0629 \u0642\u0628\u0644 \u0643\u0645 \u0627\u0644\u0646\u0647\u0627\u064A\u0629.")
                        focusStart = True
                    ElseIf proposedEnd.HasValue AndAlso proposedEnd.Value <= proposedStart.Value Then
                        validation = TmsSmartKmValidator.Arabic("\u0643\u0645 \u0627\u0644\u0646\u0647\u0627\u064A\u0629 \u064A\u062C\u0628 \u0623\u0646 \u064A\u0643\u0648\u0646 \u0623\u0643\u0628\u0631 \u0645\u0646 \u0643\u0645 \u0627\u0644\u0628\u062F\u0627\u064A\u0629.")
                    ElseIf proposedEnd.HasValue AndAlso endTime = "" Then
                        validation = TmsSmartKmValidator.Arabic("\u0623\u062F\u062E\u0644 \u0648\u0642\u062A \u0646\u0647\u0627\u064A\u0629 \u0627\u0644\u062D\u0631\u0643\u0629 \u0645\u0646 \u0635\u0641\u062D\u0629 \u062A\u0639\u062F\u064A\u0644 \u0627\u0644\u0623\u0645\u0631 \u0642\u0628\u0644 \u062D\u0641\u0638 \u0643\u0645 \u0627\u0644\u0646\u0647\u0627\u064A\u0629.")
                        missingTime = True
                    ElseIf proposedStart.HasValue AndAlso proposedEnd.HasValue Then
                        warning = TmsSmartKmValidator.Evaluate(con, tr, orderID, currentDate, currentBus,
                                    CDec(proposedStart.Value), CDec(proposedEnd.Value))
                        focusStart = (warning.FocusField = "startkm")
                    End If

                    If validation = "" AndAlso warning IsNot Nothing AndAlso warning.Level = "HARD" Then
                        validation = warning.Message
                    ElseIf validation = "" AndAlso warning IsNot Nothing AndAlso warning.Level <> "OK" Then
                        Dim expected As String = snapshot & "|" &
                            If(proposedStart.HasValue, proposedStart.Value.ToString(CultureInfo.InvariantCulture), "NULL") & "|" &
                            If(proposedEnd.HasValue, proposedEnd.Value.ToString(CultureInfo.InvariantCulture), "NULL") & "|" &
                            warning.Signature()
                        If Not confirming Then
                            ViewState("DailySmartPending") = New String() {orderID.ToString(),
                                If(proposedStart.HasValue, proposedStart.Value.ToString(CultureInfo.InvariantCulture), "NULL"),
                                If(proposedEnd.HasValue, proposedEnd.Value.ToString(CultureInfo.InvariantCulture), "NULL"),
                                expected, DateTime.UtcNow.Ticks.ToString(CultureInfo.InvariantCulture)}
                        Else
                            Dim ticks As Long
                            If pending Is Nothing OrElse pending.Length <> 5 OrElse
                               pending(3) <> expected OrElse pending(0) <> orderID.ToString() OrElse
                               Not Long.TryParse(pending(4), ticks) OrElse
                               DateTime.UtcNow.Subtract(New DateTime(ticks, DateTimeKind.Utc)).TotalMinutes > 5D Then
                                validation = TmsSmartKmValidator.Arabic("\u062A\u063A\u064A\u0631\u062A \u0628\u064A\u0627\u0646\u0627\u062A \u0627\u0644\u0623\u0645\u0631 \u0623\u0648 \u0627\u0646\u062A\u0647\u062A \u0635\u0644\u0627\u062D\u064A\u0629 \u0627\u0644\u062A\u0623\u0643\u064A\u062F. \u0623\u0639\u062F \u0625\u062F\u062E\u0627\u0644 \u0627\u0644\u0642\u0631\u0627\u0621\u062A\u064A\u0646.")
                            ElseIf warning.Level = "SEVERE" AndAlso Not TmsSmartKmValidator.IsManager(Session("per")) Then
                                validation = TmsSmartKmValidator.Arabic("\u0647\u0630\u0647 \u0627\u0644\u0642\u0631\u0627\u0621\u0629 \u062A\u062A\u0637\u0644\u0628 \u0645\u0648\u0627\u0641\u0642\u0629 \u0627\u0644\u0645\u062F\u064A\u0631. \u0644\u0627 \u064A\u0645\u0643\u0646\u0643 \u062A\u062C\u0627\u0648\u0632 \u0627\u0644\u062A\u062D\u0630\u064A\u0631.")
                            ElseIf warning.Level = "SEVERE" AndAlso txtDailyKmReason.Text.Trim().Length < 10 Then
                                validation = TmsSmartKmValidator.Arabic("\u064A\u062C\u0628 \u0623\u0646 \u064A\u0630\u0643\u0631 \u0627\u0644\u0645\u062F\u064A\u0631 \u0633\u0628\u0628 \u0627\u0644\u0627\u0633\u062A\u062B\u0646\u0627\u0621 (10 \u0623\u062D\u0631\u0641 \u0639\u0644\u0649 \u0627\u0644\u0623\u0642\u0644).")
                            ElseIf SmartDailyUserID() <= 0 Then
                                validation = TmsSmartKmValidator.Arabic("\u0627\u0646\u062A\u0647\u062A \u062C\u0644\u0633\u0629 \u0627\u0644\u0645\u0633\u062A\u062E\u062F\u0645. \u0633\u062C\u0644 \u0627\u0644\u062F\u062E\u0648\u0644 \u0645\u0631\u0629 \u0623\u062E\u0631\u0649.")
                            End If
                        End If
                    End If

                    If validation = "" AndAlso (warning Is Nothing OrElse warning.Level = "OK" OrElse confirming) Then
                        If warning IsNot Nothing AndAlso warning.Level <> "OK" Then
                            TmsSmartKmValidator.WriteOverride(con, tr, orderID, "DailyReport", currentBus,
                                oldStart, oldEnd, CDec(proposedStart.Value), CDec(proposedEnd.Value), warning,
                                SmartDailyUserID(), If(warning.Level = "SEVERE", txtDailyKmReason.Text.Trim(),
                                                           "Confirmed unusual distance by officer"))
                        End If
                        Using cmd As New SqlCommand("UPDATE dbo.ORDERinfo SET startkm=@StartKm, endkm=@EndKm WHERE orderID=@ID", con, tr)
                            cmd.Parameters.Add("@ID", SqlDbType.Int).Value = orderID
                            cmd.Parameters.Add("@StartKm", SqlDbType.Int).Value = If(proposedStart.HasValue, CType(proposedStart.Value, Object), DBNull.Value)
                            cmd.Parameters.Add("@EndKm", SqlDbType.Int).Value = If(proposedEnd.HasValue, CType(proposedEnd.Value, Object), DBNull.Value)
                            If cmd.ExecuteNonQuery() <> 1 Then Throw New ApplicationException("Order not found during update")
                        End Using
                        tr.Commit()
                        saved = True
                    Else
                        tr.Rollback()
                    End If
                End Using
            End Using
        Catch ex As Exception
            System.Diagnostics.Trace.TraceError("DailyReport SmartKM pair " & orderID.ToString() & ": " & ex.ToString())
            validation = TmsSmartKmValidator.Arabic("\u062A\u0639\u0630\u0631 \u0627\u0644\u062D\u0641\u0638. \u062A\u062D\u0642\u0642 \u0645\u0646 \u0642\u0627\u0639\u062F\u0629 \u0627\u0644\u0628\u064A\u0627\u0646\u0627\u062A \u0623\u0648 \u0633\u062C\u0644 \u0627\u0644\u0627\u0633\u062A\u062B\u0646\u0627\u0621\u0627\u062A.")
        End Try

        BindGrid()
        If Not saved Then
            RestoreDailyKmProposedValues(orderID,
                If(proposedStart.HasValue, proposedStart.Value.ToString(CultureInfo.InvariantCulture), ""),
                If(proposedEnd.HasValue, proposedEnd.Value.ToString(CultureInfo.InvariantCulture), ""))
        End If
        If saved Then
            ViewState("DailySmartPending") = Nothing
            pnlSmartDailyKm.Visible = False
            txtDailyKmReason.Text = ""
            RegisterDailyKmEndFocus(orderID)
            lblKmMessage.Text = TmsSmartKmValidator.Arabic("\u062A\u0645 \u062D\u0641\u0638 \u0642\u0631\u0627\u0621\u062A\u064A \u0627\u0644\u0639\u062F\u0627\u062F \u0644\u0623\u0645\u0631 \u0627\u0644\u062D\u0631\u0643\u0629 \u0631\u0642\u0645 ") & orderID.ToString() & "."
        ElseIf validation <> "" AndAlso confirming AndAlso warning IsNot Nothing AndAlso
               warning.Level = "SEVERE" AndAlso TmsSmartKmValidator.IsManager(Session("per")) AndAlso
               txtDailyKmReason.Text.Trim().Length < 10 AndAlso
               validation.StartsWith(TmsSmartKmValidator.Arabic("\u064A\u062C\u0628 \u0623\u0646 \u064A\u0630\u0643\u0631 \u0627\u0644\u0645\u062F\u064A\u0631"), StringComparison.Ordinal) Then
            lblSmartDailyKm.Text = Server.HtmlEncode(warning.Message & vbLf & validation)
            btnSmartDailyConfirm.Visible = True
            pnlDailyKmReason.Visible = True
            pnlSmartDailyKm.Visible = True
            RegisterDailyKmFocusDeferred(orderID, focusStart)
        ElseIf validation <> "" Then
            ViewState("DailySmartPending") = Nothing
            pnlSmartDailyKm.Visible = False
            ShowDailyKmValidationError(validation, orderID, missingTime, focusStart)
        ElseIf warning IsNot Nothing Then
            Dim isSevere As Boolean = (warning.Level = "SEVERE")
            Dim manager As Boolean = TmsSmartKmValidator.IsManager(Session("per"))
            lblSmartDailyKm.Text = Server.HtmlEncode(TmsSmartKmValidator.Arabic("\u0623\u0645\u0631 \u0627\u0644\u062D\u0631\u0643\u0629 ") & orderID.ToString() & vbLf & warning.Message & vbLf &
                    If(isSevere AndAlso Not manager, TmsSmartKmValidator.Arabic("\u0647\u0630\u0647 \u0627\u0644\u0642\u0631\u0627\u0621\u0629 \u0644\u0627 \u064A\u0645\u0643\u0646 \u062A\u0623\u0643\u064A\u062F\u0647\u0627 \u0645\u0646 \u062D\u0633\u0627\u0628\u0643. \u0627\u0637\u0644\u0628 \u0645\u0646 \u0627\u0644\u0645\u062F\u064A\u0631 \u0645\u0631\u0627\u062C\u0639\u062A\u0647\u0627."), TmsSmartKmValidator.Arabic("\u064A\u0631\u062C\u0649 \u0645\u0631\u0627\u062C\u0639\u0629 \u0627\u0644\u0642\u0631\u0627\u0621\u062A\u064A\u0646 \u0642\u0628\u0644 \u0627\u0644\u062D\u0641\u0638.")))
            btnSmartDailyConfirm.Visible = (Not isSevere OrElse manager)
            pnlDailyKmReason.Visible = isSevere AndAlso manager
            pnlSmartDailyKm.Visible = True
            RegisterDailyKmFocusDeferred(orderID, focusStart)
        End If
    End Sub

    Private Sub RegisterDailyKmFocusDeferred(ByVal orderID As Integer, ByVal focusStart As Boolean)
        Dim target As String = FindDailyReportKmClientID(orderID, focusStart)
        If target = "" Then Return
        ClientScript.RegisterStartupScript(Me.GetType(), "dailyKmWarnFocus_" & Guid.NewGuid().ToString("N"),
             "restoreDailyReportKmRow(" & System.Web.HttpUtility.JavaScriptStringEncode(target, True) & ",true);", True)
    End Sub

    Protected Sub btnSmartDailyConfirm_Click(ByVal sender As Object, ByVal e As EventArgs)
        Dim pending() As String = TryCast(ViewState("DailySmartPending"), String())
        Dim orderID As Integer
        If pending Is Nothing OrElse pending.Length <> 5 OrElse Not Integer.TryParse(pending(0), orderID) Then
            pnlSmartDailyKm.Visible = False
            BindGrid()
            ShowDailyKmValidationError(TmsSmartKmValidator.Arabic("\u0627\u0646\u062A\u0647\u062A \u0635\u0644\u0627\u062D\u064A\u0629 \u0627\u0644\u062A\u0623\u0643\u064A\u062F\u060C \u0623\u0639\u062F \u0625\u062F\u062E\u0627\u0644 \u0627\u0644\u0642\u0631\u0627\u0621\u062A\u064A\u0646."), 0, False)
            Return
        End If
        Dim startKm As Nullable(Of Integer) = Nothing
        Dim endKm As Nullable(Of Integer) = Nothing
        If Not TryParseDailyKm(If(pending(1) = "NULL", "", pending(1)), startKm) OrElse
           Not TryParseDailyKm(If(pending(2) = "NULL", "", pending(2)), endKm) Then
            ShowDailyKmValidationError(TmsSmartKmValidator.Arabic("\u0627\u0644\u0642\u0631\u0627\u0621\u0629 \u0627\u0644\u0645\u062D\u0641\u0648\u0638\u0629 \u0644\u0644\u062A\u0623\u0643\u064A\u062F \u063A\u064A\u0631 \u0635\u0627\u0644\u062D\u0629."), orderID, False)
            Return
        End If
        SaveDailySmartKm(orderID, startKm, endKm, True)
    End Sub

    Protected Sub btnSmartDailyCancel_Click(ByVal sender As Object, ByVal e As EventArgs)
        Dim pending() As String = TryCast(ViewState("DailySmartPending"), String())
        Dim orderID As Integer = 0
        If pending IsNot Nothing AndAlso pending.Length > 0 Then Integer.TryParse(pending(0), orderID)
        ViewState("DailySmartPending") = Nothing
        pnlSmartDailyKm.Visible = False
        txtDailyKmReason.Text = ""
        BindGrid()
        RegisterDailyKmEndFocus(orderID)
    End Sub

    Private Sub ShowDailyKmValidationError(ByVal message As String,
                                          ByVal orderId As Integer,
                                          ByVal missingEndTime As Boolean,
                                          Optional ByVal focusStart As Boolean = False)
        Dim safeMessage As String = TmsKmJsLiteral(message)
        Dim focusID As String = FindDailyReportKmClientID(orderId, focusStart)
        Dim js As String = ""
        If focusID <> "" Then
            js = "restoreDailyReportKmRow(" & System.Web.HttpUtility.JavaScriptStringEncode(focusID, True) & ",true);"
        End If
        js &= "showDailyKmError(" & safeMessage & "," &
              orderId.ToString(CultureInfo.InvariantCulture) & "," &
              If(missingEndTime, "true", "false") & ");"
        ClientScript.RegisterStartupScript(Me.GetType(), "dailyKmError_" & Guid.NewGuid().ToString("N"), js, True)
    End Sub

    ' ScriptManager sometimes emits raw Arabic literals through a different encoding
    ' on legacy Web Forms installations. ASCII-only Unicode escapes remain correct.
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

    ' Resolve the input by SQL order ID after rebinding: grid position may have changed.
    Private Function FindDailyReportKmClientID(ByVal orderId As Integer,
                                               ByVal focusStart As Boolean) As String
        If orderId <= 0 Then Return ""
        For i As Integer = 0 To gvDaily.Rows.Count - 1
            If i >= gvDaily.DataKeys.Count Then Exit For
            Dim keyID As Integer
            If Integer.TryParse(Convert.ToString(gvDaily.DataKeys(i).Value), keyID) AndAlso keyID = orderId Then
                Dim kmEditor As TextBox = TryCast(gvDaily.Rows(i).FindControl(If(focusStart, "txtStartKmGrid", "txtEndKmGrid")), TextBox)
                If kmEditor IsNot Nothing Then Return kmEditor.ClientID
            End If
        Next
        Return ""
    End Function

    Private Sub RegisterDailyKmEndFocus(ByVal orderId As Integer)
        Dim focusID As String = FindDailyReportKmClientID(orderId, False)
        If focusID = "" Then Return
        Dim js As String = "restoreDailyReportKmRow(" & System.Web.HttpUtility.JavaScriptStringEncode(focusID, True) & ",false);"
        ClientScript.RegisterStartupScript(Me.GetType(), "dailyKmFocus_" & Guid.NewGuid().ToString("N"), js, True)
    End Sub

    ' Makes the complete GridView data row selectable by mouse without a postback.
    ' JavaScript enables Start KM and End KM only on the clicked row.
    Protected Sub gvDaily_RowDataBound(ByVal sender As Object,
                                       ByVal e As GridViewRowEventArgs)
        If e.Row.RowType <> DataControlRowType.DataRow Then
            Return
        End If

        e.Row.Attributes("onclick") =
            "var e=event||window.event;var t=e.target||e.srcElement;" &
            "if(t && (t.tagName=='A' || t.tagName=='INPUT' || t.tagName=='BUTTON')) return;" &
            "selectDailyReportRow(this);"
        e.Row.Attributes("style") =
            Convert.ToString(e.Row.Attributes("style")) & ";cursor:pointer;"
    End Sub

Protected Sub gvDaily_SelectedIndexChanged(ByVal sender As Object, ByVal e As EventArgs)
        Dim orderId As Integer = Convert.ToInt32(gvDaily.SelectedDataKey.Value)
        BindDetails(orderId)
    End Sub

    Protected Sub gvDaily_RowCommand(ByVal sender As Object, ByVal e As GridViewCommandEventArgs)
        If String.Equals(e.CommandName, "SaveKmPair", StringComparison.OrdinalIgnoreCase) Then
            Dim selectedOrderId As Integer
            If Not Integer.TryParse(Convert.ToString(e.CommandArgument), selectedOrderId) Then Return
            For i As Integer = 0 To gvDaily.DataKeys.Count - 1
                Dim rowId As Integer
                If Integer.TryParse(Convert.ToString(gvDaily.DataKeys(i).Value), rowId) AndAlso rowId = selectedOrderId Then
                    SaveDailyKmPairFromRow(selectedOrderId, gvDaily.Rows(i))
                    Return
                End If
            Next
            BindGrid()
            ShowDailyKmValidationError(TmsSmartKmValidator.Arabic("\u062A\u0639\u0630\u0631 \u0627\u0644\u0639\u062B\u0648\u0631 \u0639\u0644\u0649 \u0623\u0645\u0631 \u0627\u0644\u062D\u0631\u0643\u0629 \u0627\u0644\u0645\u062D\u062F\u062F."), selectedOrderId, False)
            Return
        End If
        If Not String.Equals(e.CommandName, "DeleteOrder", StringComparison.OrdinalIgnoreCase) Then Exit Sub

        Dim orderId As Integer
        If Not Integer.TryParse(Convert.ToString(e.CommandArgument), orderId) OrElse orderId <= 0 Then
            lblDetailsTitle.Text = "تعذر تحديد أمر الحركة المطلوب حذفه."
            Exit Sub
        End If

        ' Keep deletion errors separate from grid refresh errors; the transaction
        ' may have committed successfully even if BindGrid subsequently fails.
        Try
            DeleteOrder(orderId)
        Catch ex As SqlException
            System.Diagnostics.Trace.TraceError("DailyReport DeleteOrder #" & orderId.ToString() & ": " & ex.ToString())
            lblDetailsTitle.Text = "تعذر حذف أمر الحركة رقم " & orderId.ToString() & _
                ". SQL " & ex.Number.ToString() & ": " & Server.HtmlEncode(ex.Message)
            Exit Sub
        Catch ex As Exception
            System.Diagnostics.Trace.TraceError("DailyReport DeleteOrder #" & orderId.ToString() & ": " & ex.ToString())
            lblDetailsTitle.Text = "تعذر حذف أمر الحركة رقم " & orderId.ToString() & ": " & Server.HtmlEncode(ex.Message)
            Exit Sub
        End Try

        Try
            gvDetails.DataSource = Nothing
            gvDetails.DataBind()
            BindGrid()
            lblDetailsTitle.Text = "تم حذف أمر الحركة رقم " & orderId.ToString() & " بنجاح."
        Catch ex As Exception
            System.Diagnostics.Trace.TraceError("DailyReport refresh after deletion #" & orderId.ToString() & ": " & ex.ToString())
            lblDetailsTitle.Text = "تم حذف أمر الحركة رقم " & orderId.ToString() & _
                "، لكن تعذر تحديث القائمة. قم بتحديث الصفحة."
        End Try
    End Sub

    Private Sub DeleteOrder(ByVal orderId As Integer)
        If orderId <= 0 Then Throw New ApplicationException("Invalid movement order number.")

        Using con As New SqlConnection(conStr)
            con.Open()
            Using tran As SqlTransaction = con.BeginTransaction(IsolationLevel.ReadCommitted)
                Dim stepName As String = "Checking movement order"
                Try
                    ' Lock the selected order until the transaction commits/rolls back.
                    Using cmd As New SqlCommand("SELECT COUNT(*) FROM dbo.ORDERinfo WITH (UPDLOCK,HOLDLOCK) WHERE orderID=@oid", con, tran)
                        cmd.Parameters.Add("@oid", SqlDbType.Int).Value = orderId
                        If Convert.ToInt32(cmd.ExecuteScalar()) <> 1 Then
                            Throw New ApplicationException("Movement order does not exist or was already deleted.")
                        End If
                    End Using

                    stepName = "Deleting ORDERPICKUP"
                    ExecuteDelete(con, tran, "DELETE FROM dbo.ORDERPICKUP WHERE orderID=@oid", orderId)

                    stepName = "Deleting ORDERARRIVAL"
                    ExecuteDelete(con, tran, "DELETE FROM dbo.ORDERARRIVAL WHERE orderID=@oid", orderId)

                    ' Preserve the original three-table deletion.
                    stepName = "Deleting ORDERinfo"
                    ExecuteDelete(con, tran, "DELETE FROM dbo.ORDERinfo WHERE orderID=@oid", orderId)

                    stepName = "Committing transaction"
                    tran.Commit()
                Catch ex As Exception
                    Try
                        tran.Rollback()
                    Catch rollbackEx As Exception
                        System.Diagnostics.Trace.TraceError("DailyReport rollback failed for order " & orderId.ToString() & ": " & rollbackEx.ToString())
                    End Try
                    Dim detail As String = ex.Message
                    If TypeOf ex Is SqlException Then
                        detail = "SQL " & DirectCast(ex, SqlException).Number.ToString() & ": " & detail
                    End If
                    Throw New ApplicationException("[Step: " & stepName & "] " & detail, ex)
                End Try
            End Using
        End Using
    End Sub

    Private Sub ExecuteDelete(ByVal con As SqlConnection,
                              ByVal tran As SqlTransaction,
                              ByVal sql As String,
                              ByVal orderId As Integer)
        Using cmd As New SqlCommand(sql, con, tran)
            cmd.Parameters.Add("@oid", SqlDbType.Int).Value = orderId
            cmd.ExecuteNonQuery()
        End Using
    End Sub

    Private Sub BindDetails(ByVal orderId As Integer)
        Dim dt As New DataTable()

        Using con As New SqlConnection(conStr)
            Using cmd As New SqlCommand()
                cmd.Connection = con
                cmd.CommandText =
                    "SELECT Type,ID,NAME,ADDR,TimeHHMM FROM (" &
                    "SELECT 'PICKUP' AS Type,op.ID,RTRIM(op.NAME) AS NAME,RTRIM(op.[ADD]) AS ADDR, " &
                    "op.PICKUPTIME AS TimeValue,LEFT(CONVERT(varchar(8),CAST(op.PICKUPTIME AS time(0)),108),5) AS TimeHHMM " &
                    "FROM ORDERPICKUP op WHERE op.orderID=@oid " &
                    "UNION ALL " &
                    "SELECT 'ARRIVAL' AS Type,oa.ID,RTRIM(oa.NAME) AS NAME,RTRIM(oa.[ADD]) AS ADDR, " &
                    "oa.[TIME] AS TimeValue,LEFT(CONVERT(varchar(8),CAST(oa.[TIME] AS time(0)),108),5) AS TimeHHMM " &
                    "FROM ORDERARRIVAL oa WHERE oa.orderID=@oid) X " &
                    "ORDER BY CASE WHEN Type='PICKUP' THEN 0 ELSE 1 END,TimeValue"
                cmd.Parameters.Add("@oid", SqlDbType.Int).Value = orderId

                Using da As New SqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using

        lblDetailsTitle.Text = TmsSmartKmValidator.Arabic("\u062A\u0641\u0627\u0635\u064A\u0644 \u0627\u0644\u0623\u0645\u0631 \u0631\u0642\u0645: ") & orderId.ToString()
        gvDetails.DataSource = dt
        gvDetails.DataBind()
    End Sub

    Protected Sub btnExportExcel_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnExportExcel.Click
        BindGrid()

        Dim d As String = txtDate.Text.Trim()
        If String.IsNullOrWhiteSpace(d) Then d = DateTime.Now.ToString("yyyy-MM-dd")

        Dim detailsIndex As Integer = 0
        Dim deleteIndex As Integer = gvDaily.Columns.Count - 1
        Dim oldVisible As Boolean = gvDaily.Columns(detailsIndex).Visible
        Dim oldDeleteVisible As Boolean = gvDaily.Columns(deleteIndex).Visible
        gvDaily.Columns(detailsIndex).Visible = False
        gvDaily.Columns(deleteIndex).Visible = False

        Response.Clear()
        Response.Buffer = True
        Response.Charset = "UTF-8"
        Response.ContentEncoding = System.Text.Encoding.UTF8
        Response.ContentType = "application/vnd.ms-excel"
        Response.AddHeader("Content-Disposition", "attachment;filename=DailyReport_" & d & ".xls")

        Dim sb As New System.Text.StringBuilder()
        sb.Append("<html><head>")
        sb.Append("<meta http-equiv='Content-Type' content='text/html; charset=utf-8'/>")
        sb.Append("<style>")
        sb.Append("body{font-family:Tahoma,Arial;font-size:12pt;direction:rtl;}")
        sb.Append(".title{font-size:18pt;font-weight:bold;color:#7f0000;text-align:center;padding:10px 0;}")
        sb.Append(".sub{font-size:12pt;text-align:center;color:#333;margin-bottom:10px;}")
        sb.Append("table{border-collapse:collapse;width:100%;}")
        sb.Append("th{background:#fff2f2;color:#7f0000;border:1px solid #999;padding:8px;text-align:right;font-weight:bold;}")
        sb.Append("td{border:1px solid #999;padding:8px;text-align:right;}")
        sb.Append(".ltr{direction:ltr;unicode-bidi:plaintext;text-align:left;}")
        sb.Append("</style></head><body>")
        sb.Append(TmsSmartKmValidator.Arabic("<div class='title'>\u0627\u0644\u062A\u0642\u0631\u064A\u0631 \u0627\u0644\u064A\u0648\u0645\u064A</div>"))
        sb.Append(TmsSmartKmValidator.Arabic("<div class='sub'>\u0627\u0644\u062A\u0627\u0631\u064A\u062E: <span class='ltr'>") & Server.HtmlEncode(ToDisplayDate(d)) & "</span></div>")

        Dim sw As New System.IO.StringWriter()
        Dim hw As New HtmlTextWriter(sw)
        gvDaily.HeaderStyle.HorizontalAlign = HorizontalAlign.Right
        gvDaily.RowStyle.HorizontalAlign = HorizontalAlign.Right
        ReplaceTextBoxesWithLiterals(gvDaily)
        gvDaily.RenderControl(hw)

        sb.Append(sw.ToString())
        sb.Append("</body></html>")
        Response.Write(sb.ToString())
        Response.Flush()
        gvDaily.Columns(detailsIndex).Visible = oldVisible
        gvDaily.Columns(deleteIndex).Visible = oldDeleteVisible
        Response.End()
    End Sub

    ' Converts editable kilometer TextBoxes to plain text before Excel rendering.
    Private Sub ReplaceTextBoxesWithLiterals(ByVal parent As Control)
        Dim i As Integer
        For i = parent.Controls.Count - 1 To 0 Step -1
            Dim child As Control = parent.Controls(i)
            Dim textBox As TextBox = TryCast(child, TextBox)

            If textBox IsNot Nothing Then
                Dim literal As New Literal()
                literal.Text = Server.HtmlEncode(textBox.Text)
                parent.Controls.RemoveAt(i)
                parent.Controls.AddAt(i, literal)
            ElseIf child.HasControls() Then
                ReplaceTextBoxesWithLiterals(child)
            End If
        Next
    End Sub

    Private Function ToDisplayDate(ByVal value As String) As String
        Dim parsedDate As DateTime
        If DateTime.TryParseExact(value, "yyyy-MM-dd", CultureInfo.InvariantCulture,
                                  DateTimeStyles.None, parsedDate) Then
            Return parsedDate.ToString("dd/MM/yyyy")
        End If
        Return value
    End Function

    Public Overrides Sub VerifyRenderingInServerForm(ByVal control As Control)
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
End Class

