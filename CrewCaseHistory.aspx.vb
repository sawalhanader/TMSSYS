Imports System
Imports System.Configuration
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Globalization
Imports System.Text
Imports System.Web
Imports System.Web.Security

Partial Class CrewCaseHistory
    Inherits System.Web.UI.Page

    Private Const ResolvedCrewNameSql As String = "COALESCE(NULLIF(LTRIM(RTRIM(CASE WHEN ISNULL(fr.CEnName,N'') COLLATE Latin1_General_BIN LIKE N'%[A-Za-z]%' THEN fr.CEnName ELSE (SELECT TOP 1 frn.CEnName FROM FullRoster frn WHERE frn.CID=fr.CID AND ISNULL(frn.CEnName,N'') COLLATE Latin1_General_BIN LIKE N'%[A-Za-z]%' ORDER BY frn.DAtee DESC) END)), N''), NULLIF(LTRIM(RTRIM(fr.CArName)), N''), (SELECT TOP 1 NULLIF(LTRIM(RTRIM(m.Name)), N'') FROM dbo.mobile m WHERE LTRIM(RTRIM(CONVERT(NVARCHAR(50), m.id)))=LTRIM(RTRIM(CONVERT(NVARCHAR(50), fr.CID)))), N'')"

    Private ReadOnly Property CurrentConnectionString As String
        Get
            Dim configured As ConnectionStringSettings = ConfigurationManager.ConnectionStrings("constr")
            If configured Is Nothing OrElse String.IsNullOrWhiteSpace(configured.ConnectionString) Then
                Throw New ApplicationException("Connection string 'constr' is missing or empty.")
            End If
            Return configured.ConnectionString
        End Get
    End Property

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        Response.ContentEncoding = Encoding.UTF8
        Response.Charset = "utf-8"

        pnlPeriodSelector.Visible = CanSelectHistoryPeriod()

        If IsPostBack Then Return

        LoadHistory()
    End Sub

    ' Admin (3) and Super Control Room (5) can select a custom history period.
    Private Function CanSelectHistoryPeriod() As Boolean
        Dim permission As Integer = 0

        If Session("per") IsNot Nothing Then
            Integer.TryParse(
                Convert.ToString(Session("per")),
                permission
            )
        ElseIf Session("PER") IsNot Nothing Then
            Integer.TryParse(
                Convert.ToString(Session("PER")),
                permission
            )
        End If

        Return permission = 3 OrElse permission = 5
    End Function

    ' Reads and validates the encrypted crew-history context from the URL.
    Private Function TryGetHistoryContext(
        ByRef cid As String,
        ByRef beforeDate As DateTime
    ) As Boolean

        cid = ""
        beforeDate = DateTime.MinValue

        Dim encryptedToken As String =
            Convert.ToString(Request.QueryString("t")).Trim()

        Dim ticket As FormsAuthenticationTicket = Nothing

        Try
            If encryptedToken.Length > 0 Then
                ticket = FormsAuthentication.Decrypt(encryptedToken)
            End If
        Catch
            ticket = Nothing
        End Try

        If ticket Is Nothing OrElse ticket.Expired Then
            ShowError("This history link is invalid or has expired.")
            Return False
        End If

        cid = ticket.Name.Trim()

        If cid.Length = 0 OrElse cid.Length > 50 Then
            ShowError("A valid crew ID was not supplied.")
            Return False
        End If

        Dim tokenParts() As String =
            ticket.UserData.Split("|"c)

        If String.IsNullOrWhiteSpace(ticket.UserData) OrElse
           Not DateTime.TryParseExact(
               tokenParts(0),
               "dd/MM/yyyy",
               CultureInfo.InvariantCulture,
               DateTimeStyles.None,
               beforeDate
           ) Then

            ShowError("A valid report period was not supplied.")
            Return False
        End If

        Return True
    End Function

    ' Loads the default rolling 24-month period ending before the report period.
    Private Sub LoadHistory()

        Dim cid As String = ""
        Dim beforeDate As DateTime

        If Not TryGetHistoryContext(cid, beforeDate) Then
            Return
        End If

        Dim historyStart As DateTime =
            beforeDate.Date.AddMonths(-24)

        Dim historyEnd As DateTime =
            beforeDate.Date.AddDays(-1)

        If CanSelectHistoryPeriod() Then
            txtHistoryFrom.Text =
                historyStart.ToString(
                    "dd/MM/yyyy",
                    CultureInfo.InvariantCulture
                )

            txtHistoryTo.Text =
                historyEnd.ToString(
                    "dd/MM/yyyy",
                    CultureInfo.InvariantCulture
                )
        End If

        BindHistory(
            cid,
            historyStart,
            historyEnd,
            beforeDate
        )
    End Sub

    ' Applies a user-selected history period for Admin and Super Control Room.
    Protected Sub btnApplyHistoryPeriod_Click(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles btnApplyHistoryPeriod.Click

        If Not CanSelectHistoryPeriod() Then
            ShowError(
                "You do not have permission to change the history period."
            )
            Return
        End If

        Dim cid As String = ""
        Dim beforeDate As DateTime

        If Not TryGetHistoryContext(cid, beforeDate) Then
            Return
        End If

        Dim historyStart As DateTime
        Dim historyEnd As DateTime

        If Not DateTime.TryParseExact(
            txtHistoryFrom.Text.Trim(),
            "dd/MM/yyyy",
            CultureInfo.InvariantCulture,
            DateTimeStyles.None,
            historyStart
        ) Then

            ShowError(
                "Enter a valid History From date in dd/MM/yyyy format."
            )
            Return
        End If

        If Not DateTime.TryParseExact(
            txtHistoryTo.Text.Trim(),
            "dd/MM/yyyy",
            CultureInfo.InvariantCulture,
            DateTimeStyles.None,
            historyEnd
        ) Then

            ShowError(
                "Enter a valid History To date in dd/MM/yyyy format."
            )
            Return
        End If

        If historyEnd.Date < historyStart.Date Then
            ShowError(
                "History To date must be on or after History From date."
            )
            Return
        End If

        If historyEnd.Date >= beforeDate.Date Then
            ShowError(
                "History To date must be before the selected report period."
            )
            Return
        End If

        BindHistory(
            cid,
            historyStart.Date,
            historyEnd.Date,
            beforeDate
        )
    End Sub

    ' Binds history records and recalculates all movement analysis statistics.
    Private Sub BindHistory(
        ByVal cid As String,
        ByVal historyStart As DateTime,
        ByVal historyEnd As DateTime,
        ByVal beforeDate As DateTime
    )

        Try
            lblError.Visible = False

            Dim table As DataTable =
                GetHistory(
                    cid,
                    historyStart.Date,
                    historyEnd.Date.AddDays(1)
                )

            gvHistory.DataSource = table
            gvHistory.DataBind()

            lblCrewId.Text =
                Server.HtmlEncode(cid)

            Dim resolvedName As String = If(table.Rows.Count > 0, Convert.ToString(table.Rows(0)("CEnName")).Trim(), "")
            If resolvedName = "" Then
                resolvedName = LookupCrewName(cid)
            End If
            lblCrewName.Text = If(resolvedName <> "", Server.HtmlEncode(resolvedName), "-")

            lblPeriod.Text =
                historyStart.ToString(
                    "dd/MM/yyyy",
                    CultureInfo.InvariantCulture
                ) &
                " to " &
                historyEnd.ToString(
                    "dd/MM/yyyy",
                    CultureInfo.InvariantCulture
                )

            lblCaseCount.Text =
                table.Rows.Count.ToString(
                    CultureInfo.InvariantCulture
                )

            BindMovementAnalysis(table)

            pnlContent.Visible = True

        Catch ex As Exception
            ShowError(
                "The previous cases could not be loaded. " &
                ex.Message
            )
        End Try

    End Sub

    Private Function LookupCrewName(ByVal cid As String) As String
        Const sql As String =
            "SELECT COALESCE(" &
            "(SELECT TOP 1 NULLIF(LTRIM(RTRIM(CEnName)), N'') FROM FullRoster WHERE LTRIM(RTRIM(CONVERT(NVARCHAR(50), CID)))=@CID AND ISNULL(CEnName,N'') COLLATE Latin1_General_BIN LIKE N'%[A-Za-z]%' ORDER BY DAtee DESC)," &
            "(SELECT TOP 1 NULLIF(LTRIM(RTRIM(CArName)), N'') FROM FullRoster WHERE LTRIM(RTRIM(CONVERT(NVARCHAR(50), CID)))=@CID AND NULLIF(LTRIM(RTRIM(ISNULL(CArName,N''))),N'') IS NOT NULL ORDER BY DAtee DESC)," &
            "(SELECT TOP 1 NULLIF(LTRIM(RTRIM(Name)), N'') FROM dbo.mobile WHERE LTRIM(RTRIM(CONVERT(NVARCHAR(50), id)))=@CID AND NULLIF(LTRIM(RTRIM(ISNULL(Name,N''))),N'') IS NOT NULL)," &
            "N'')"
        Using connection As New SqlConnection(CurrentConnectionString)
            Using command As New SqlCommand(sql, connection)
                command.Parameters.Add("@CID", SqlDbType.NVarChar, 50).Value = cid.Trim()
                connection.Open()
                Return Convert.ToString(command.ExecuteScalar()).Trim()
            End Using
        End Using
    End Function

    Private Function GetHistory(ByVal cid As String, ByVal historyStart As DateTime, ByVal historyEndExclusive As DateTime) As DataTable
        Dim sql As String = "SELECT fr.DAtee AS CaseDate,LTRIM(RTRIM(fr.GPSNote)) AS GPSNote,fr.Flight,fr.PickupTime,fr.GPSCallTime,fr.CAdd,fr.DMnote," & ResolvedCrewNameSql & " AS CEnName,ISNULL(m.OtherCrewCount,0) AS OtherCrewCount,CASE WHEN ISNULL(m.OtherCrewCount,0)=0 THEN 'Alone' ELSE 'With '+CONVERT(varchar(10),m.OtherCrewCount)+' other crew' END AS MovementStatus FROM FullRoster fr OUTER APPLY (SELECT COUNT(DISTINCT CONVERT(nvarchar(50),frx.CID)) AS OtherCrewCount FROM FullRoster frx WHERE frx.CID<>fr.CID AND frx.DAtee>=DATEADD(day,DATEDIFF(day,0,fr.DAtee),0) AND frx.DAtee<DATEADD(day,DATEDIFF(day,0,fr.DAtee)+1,0) AND ((frx.PickupTime=fr.PickupTime) OR (frx.PickupTime IS NULL AND fr.PickupTime IS NULL))) m WHERE LTRIM(RTRIM(CONVERT(NVARCHAR(50), fr.CID)))=@CID AND fr.DAtee>=@HistoryStart AND fr.DAtee<@BeforeDate AND (LTRIM(RTRIM(ISNULL(fr.GPSNote,N'')))=N'NO SHOW' OR LTRIM(RTRIM(ISNULL(fr.GPSNote,N'')))=N'CANCEL ON CALL') ORDER BY fr.DAtee DESC,fr.PickupTime DESC"
        Dim table As New DataTable()
        Using connection As New SqlConnection(CurrentConnectionString)
            Using command As New SqlCommand(sql, connection)
                command.Parameters.Add("@CID", SqlDbType.NVarChar, 50).Value = cid
                command.Parameters.Add("@HistoryStart", SqlDbType.DateTime).Value = historyStart
                command.Parameters.Add("@BeforeDate", SqlDbType.DateTime).Value = historyEndExclusive
                Using adapter As New SqlDataAdapter(command)
                    adapter.Fill(table)
                End Using
            End Using
        End Using
        Return table
    End Function

    Private Sub BindMovementAnalysis(ByVal table As DataTable)
        Dim noShows As Integer = 0
        Dim cancellations As Integer = 0
        Dim alone As Integer = 0
        For Each row As DataRow In table.Rows
            Dim note As String = Convert.ToString(row("GPSNote")).Trim()
            If String.Equals(note, "NO SHOW", StringComparison.OrdinalIgnoreCase) Then noShows += 1
            If String.Equals(note, "CANCEL ON CALL", StringComparison.OrdinalIgnoreCase) Then cancellations += 1
            If Convert.ToInt32(row("OtherCrewCount"), CultureInfo.InvariantCulture) = 0 Then alone += 1
        Next
        Dim accompanied As Integer = table.Rows.Count - alone
        Dim aloneRate As Decimal = 0D
        If table.Rows.Count > 0 Then aloneRate = (CDec(alone) / CDec(table.Rows.Count)) * 100D
        lblNoShow.Text = noShows.ToString(CultureInfo.InvariantCulture)
        lblCancelOnCall.Text = cancellations.ToString(CultureInfo.InvariantCulture)
        lblAlone.Text = alone.ToString(CultureInfo.InvariantCulture)
        lblAccompanied.Text = accompanied.ToString(CultureInfo.InvariantCulture)
        lblAloneRate.Text = aloneRate.ToString("0.0", CultureInfo.InvariantCulture) & "%"
    End Sub

    Private Sub ShowError(ByVal message As String)
        lblError.Text = Server.HtmlEncode(message)
        lblError.Visible = True
        pnlContent.Visible = False
    End Sub
End Class
