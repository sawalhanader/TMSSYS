Imports System
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Configuration
Imports System.Globalization
Imports System.Web.UI
Imports System.Web.UI.WebControls
Imports System.Collections.Generic
Imports System.IO
Imports System.Text
Imports System.Xml
Partial Class report_monthly
    Inherits System.Web.UI.Page
    Private exportRows As DataTable
    Private ReadOnly Property conStr As String
        Get
            Dim setting As ConnectionStringSettings = ConfigurationManager.ConnectionStrings("constr")
            If setting Is Nothing Then Throw New ConfigurationErrorsException("Missing TMS connection string: constr")
            Return setting.ConnectionString
        End Get
    End Property
    Public Overrides Sub VerifyRenderingInServerForm(ByVal control As Control)
    End Sub
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        Response.Charset = "utf-8"
        Response.ContentEncoding = System.Text.Encoding.UTF8
        If Not IsPostBack Then
            txtDate.Text = DateTime.Now.ToString("yyyy-MM", CultureInfo.InvariantCulture)
            LoadBusOptions()
            LoadData()
        End If
    End Sub
    ' Load the fleet once on the initial page request, without reloading the report on every keystroke.
    Private Sub LoadBusOptions()
        Dim buses As New List(Of String)()
        Try
            Using con As New SqlConnection(conStr)
                Using cmd As New SqlCommand("SELECT DISTINCT LTRIM(RTRIM(CONVERT(nvarchar(200),Bus))) AS Bus FROM dbo.bus WHERE Bus IS NOT NULL AND LTRIM(RTRIM(CONVERT(nvarchar(200),Bus)))<>'' ORDER BY Bus;", con)
                    con.Open()
                    Using rd As SqlDataReader = cmd.ExecuteReader()
                        While rd.Read()
                            buses.Add(Convert.ToString(rd("Bus")))
                        End While
                    End Using
                End Using
            End Using
        Catch ex As Exception
            System.Diagnostics.Trace.TraceError("Monthly report bus list: " & ex.ToString())
        End Try
        hfBusOptions.Value = New System.Web.Script.Serialization.JavaScriptSerializer().Serialize(buses)
    End Sub
    Private Function LoadData(Optional ByVal exportOnly As Boolean = False) As Boolean
        lblMessage.Text = ""
        Dim monthStart As DateTime
        If Not DateTime.TryParseExact(txtDate.Text.Trim(), "yyyy-MM", CultureInfo.InvariantCulture, DateTimeStyles.None, monthStart) Then
            lblMessage.Text = (ChrW(1610) & ChrW(1585) & ChrW(1580) & ChrW(1609) & " " & ChrW(1575) & ChrW(1582) & ChrW(1578) & ChrW(1610) & ChrW(1575) & ChrW(1585) & " " & ChrW(1588) & ChrW(1607) & ChrW(1585) & " " & ChrW(1589) & ChrW(1581) & ChrW(1610) & ChrW(1581) & ".")
            gvReport.DataSource = Nothing
            gvReport.DataBind()
            lblTotalOrders.Text = "0"
            lblTotalKM.Text = "0"
            lblTotalPickups.Text = "0"
            lblTotalArrivals.Text = "0"
            Return False
        End If
        Dim dt As New DataTable()
        Using con As New SqlConnection(conStr)
            ' Materialize the filtered order set once, then count matching child records only.
            Dim sql As String = _
                "SET NOCOUNT ON; " & _
                "SELECT I.orderID,I.CreatorID,I.[DATE] AS OrderDate,I.DriverName,I.Bus, " & _
                "I.StartTime,I.EndTime,I.startkm AS StartKM,I.endkm AS EndKM, " & _
                "CASE WHEN I.startkm IS NOT NULL AND I.endkm IS NOT NULL " & _
                "AND I.startkm>=0 AND I.endkm>=I.startkm THEN " & _
                "CAST(I.endkm AS decimal(19,2))-CAST(I.startkm AS decimal(19,2)) ELSE NULL END AS TotalKM, " & _
                "ISNULL(I.Notes,'') AS Notes INTO #MonthlyOrders FROM ORDERinfo I " & _
                "WHERE I.[DATE]>=@FromDate AND I.[DATE]<@ToDate "
            If txtDriver.Text.Trim() <> "" Then sql &= "AND I.DriverName LIKE @Driver "
            If txtBus.Text.Trim() <> "" Then sql &= "AND I.Bus LIKE @Bus "
            If txtCrewName.Text.Trim() <> "" Then
                sql &= "AND (EXISTS (SELECT 1 FROM ORDERPICKUP C WHERE C.orderID=I.orderID AND (C.NAME LIKE @CrewSearch OR CAST(C.ID AS nvarchar(50)) LIKE @CrewSearch)) " & _
                       "OR EXISTS (SELECT 1 FROM ORDERARRIVAL C WHERE C.orderID=I.orderID AND (C.NAME LIKE @CrewSearch OR CAST(C.ID AS nvarchar(50)) LIKE @CrewSearch))) "
            End If
            sql &= "; CREATE INDEX IX_MonthlyOrders_ID ON #MonthlyOrders(orderID); " & _
                "SELECT I.orderID,I.CreatorID,CAST(I.OrderDate AS date) AS [DATE],I.DriverName,I.Bus, " & _
                "I.StartTime,I.EndTime,I.StartKM,I.EndKM,I.TotalKM, " & _
                "ISNULL(P.Pickups,0) AS Pickups,ISNULL(A.Arrivals,0) AS Arrivals,I.Notes " & _
                "FROM #MonthlyOrders I " & _
                "LEFT JOIN (SELECT C.orderID,COUNT(*) AS Pickups FROM ORDERPICKUP C " & _
                "WHERE EXISTS (SELECT 1 FROM #MonthlyOrders F WHERE F.orderID=C.orderID) GROUP BY C.orderID) P ON P.orderID=I.orderID " & _
                "LEFT JOIN (SELECT C.orderID,COUNT(*) AS Arrivals FROM ORDERARRIVAL C " & _
                "WHERE EXISTS (SELECT 1 FROM #MonthlyOrders F WHERE F.orderID=C.orderID) GROUP BY C.orderID) A ON A.orderID=I.orderID " & _
                "ORDER BY I.OrderDate DESC,I.orderID DESC; DROP TABLE #MonthlyOrders;"
            Using cmd As New SqlCommand(sql, con)
                cmd.Parameters.Add("@FromDate", SqlDbType.DateTime).Value = monthStart.Date
                cmd.Parameters.Add("@ToDate", SqlDbType.DateTime).Value = monthStart.AddMonths(1).Date
                If txtDriver.Text.Trim() <> "" Then cmd.Parameters.Add("@Driver", SqlDbType.NVarChar, 200).Value = "%" & txtDriver.Text.Trim() & "%"
                If txtBus.Text.Trim() <> "" Then cmd.Parameters.Add("@Bus", SqlDbType.NVarChar, 200).Value = "%" & txtBus.Text.Trim() & "%"
                If txtCrewName.Text.Trim() <> "" Then cmd.Parameters.Add("@CrewSearch", SqlDbType.NVarChar, 200).Value = "%" & txtCrewName.Text.Trim() & "%"
                Using da As New SqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using
        If exportOnly Then
            exportRows = dt
            Return True
        End If
        ' Retain monthly totals without calculating per-bus daily subtotals.
        Dim totalKM As Decimal = 0D
        Dim totalPickups As Long = 0
        Dim totalArrivals As Long = 0
        Dim excluded As Integer = 0
        For Each r As DataRow In dt.Rows
            If Not IsDBNull(r("TotalKM")) Then
                totalKM += Convert.ToDecimal(r("TotalKM"))
            Else
                excluded += 1
            End If
            totalPickups += Convert.ToInt64(r("Pickups"))
            totalArrivals += Convert.ToInt64(r("Arrivals"))
        Next
        If gvReport.AllowPaging Then
            Dim lastPage As Integer = Math.Max(0, (dt.Rows.Count - 1) \ gvReport.PageSize)
            gvReport.PageIndex = Math.Min(gvReport.PageIndex, lastPage)
        End If
        gvReport.DataSource = dt
        gvReport.DataBind()
        lblTotalOrders.Text = dt.Rows.Count.ToString()
        lblTotalKM.Text = totalKM.ToString("#,##0") & (" " & ChrW(1603) & ChrW(1605))
        lblTotalPickups.Text = totalPickups.ToString()
        lblTotalArrivals.Text = totalArrivals.ToString()
        If excluded > 0 Then lblMessage.Text = (ChrW(1593) & ChrW(1583) & ChrW(1583) & " " & ChrW(1575) & ChrW(1604) & ChrW(1571) & ChrW(1608) & ChrW(1575) & ChrW(1605) & ChrW(1585) & " " & ChrW(1575) & ChrW(1604) & ChrW(1605) & ChrW(1587) & ChrW(1578) & ChrW(1576) & ChrW(1593) & ChrW(1583) & ChrW(1577) & " " & ChrW(1605) & ChrW(1606) & " " & ChrW(1575) & ChrW(1581) & ChrW(1578) & ChrW(1587) & ChrW(1575) & ChrW(1576) & " " & ChrW(1575) & ChrW(1604) & ChrW(1603) & ChrW(1610) & ChrW(1604) & ChrW(1608) & ChrW(1605) & ChrW(1578) & ChrW(1585) & ChrW(1575) & ChrW(1578) & " " & ChrW(1604) & ChrW(1593) & ChrW(1583) & ChrW(1605) & " " & ChrW(1575) & ChrW(1603) & ChrW(1578) & ChrW(1605) & ChrW(1575) & ChrW(1604) & " " & ChrW(1575) & ChrW(1604) & ChrW(1602) & ChrW(1585) & ChrW(1575) & ChrW(1569) & ChrW(1575) & ChrW(1578) & " " & ChrW(1571) & ChrW(1608) & " " & ChrW(1593) & ChrW(1583) & ChrW(1605) & " " & ChrW(1589) & ChrW(1581) & ChrW(1578) & ChrW(1607) & ChrW(1575) & ":" & " ") & excluded.ToString()
        Return True
    End Function
    Protected Sub ReportRowDataBound(ByVal sender As Object, ByVal e As GridViewRowEventArgs) Handles gvReport.RowDataBound
        If e.Row.RowType <> DataControlRowType.DataRow Then Return
        Dim link As HyperLink = TryCast(e.Row.FindControl("hlOrder"), HyperLink)
        If link IsNot Nothing Then
            Dim id As String = Convert.ToString(DataBinder.Eval(e.Row.DataItem, "orderID"), CultureInfo.InvariantCulture)
            link.Text = System.Web.HttpUtility.HtmlEncode(id)
            Dim orderUrl As String = ResolveUrl("~/AmendMovementOrder.aspx") & "?orderID=" & System.Web.HttpUtility.UrlEncode(id) & "&src=DailyReport"
            link.NavigateUrl = orderUrl
            link.Attributes("onclick") = "window.open(this.href,'orderPopup','width=1200,height=800,scrollbars=yes,resizable=yes'); return false;"
        End If
    End Sub
    Protected Sub btnSearch_Click(ByVal sender As Object, ByVal e As EventArgs)
        gvReport.PageIndex = 0
        LoadData()
    End Sub
    Protected Sub ReportPageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs) Handles gvReport.PageIndexChanging
        gvReport.PageIndex = e.NewPageIndex
        LoadData()
    End Sub
    Protected Sub txtBus_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtBus.TextChanged
        Dim value As String = txtBus.Text.Trim()
        ' Only expand a unique three-digit suffix. Multiple matches remain available for manual selection.
        If Not System.Text.RegularExpressions.Regex.IsMatch(value, "^[0-9]{3}$") Then Return
        Try
            Using con As New SqlConnection(conStr)
                con.Open()
                Using cmd As New SqlCommand("SELECT DISTINCT TOP (2) LTRIM(RTRIM(CONVERT(nvarchar(200),Bus))) AS Bus FROM dbo.bus WHERE Bus IS NOT NULL AND RIGHT(LTRIM(RTRIM(CONVERT(nvarchar(200),Bus))),3)=@Suffix;", con)
                    cmd.Parameters.Add("@Suffix", SqlDbType.NVarChar, 3).Value = value
                    Dim found As New List(Of String)()
                    Using rdr As SqlDataReader = cmd.ExecuteReader()
                        While rdr.Read()
                            found.Add(Convert.ToString(rdr("Bus")))
                        End While
                    End Using
                    If found.Count = 1 Then txtBus.Text = found(0)
                End Using
            End Using
        Catch ex As Exception
            System.Diagnostics.Trace.TraceError("Monthly report bus lookup: " & ex.Message)
        End Try
    End Sub
    Private Shared Function ContentTypesXml() As String
        Return "<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types""><Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relati" & _
               "onships+xml""/><Default Extension=""xml"" ContentType=""application/xml""/><Override PartName=""/xl/workbook.xml"" ContentType=""application/vnd.openxmlformats-officedo" & _
               "cument.spreadsheetml.sheet.main+xml""/><Override PartName=""/xl/worksheets/sheet1.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.wo" & _
               "rksheet+xml""/><Override PartName=""/xl/styles.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml""/></Types>"
    End Function
    Private Shared Function RootRelsXml() As String
        Return "<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships""><Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocume" & _
               "nt/2006/relationships/officeDocument"" Target=""xl/workbook.xml""/></Relationships>"
    End Function
    Private Shared Function WorkbookXml() As String
        Return "<workbook xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"" xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships""><bookV" & _
               "iews><workbookView activeTab=""0""/></bookViews><sheets><sheet name=""Monthly Report"" sheetId=""1"" r:id=""rId1""/></sheets></workbook>"
    End Function
    Private Shared Function WorkbookRelsXml() As String
        Return "<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships""><Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocume" & _
               "nt/2006/relationships/worksheet"" Target=""worksheets/sheet1.xml""/><Relationship Id=""rId2"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationshi" & _
               "ps/styles"" Target=""styles.xml""/></Relationships>"
    End Function
    Private Shared Function StylesXml() As String
        Return "<styleSheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main""><numFmts count=""2""><numFmt numFmtId=""164"" formatCode=""dd/mm/yyyy""/><numFmt numFmtI" & _
               "d=""165"" formatCode=""hh:mm""/></numFmts><fonts count=""3""><font><sz val=""11""/><color rgb=""FF222222""/><name val=""Tahoma""/></font><font><b/><sz val=""11""/><color rgb=" & _
               """FFFFFFFF""/><name val=""Tahoma""/></font><font><u/><b/><sz val=""11""/><color rgb=""FF0055BB""/><name val=""Tahoma""/></font></fonts><fills count=""3""><fill><patternFill" & _
               " patternType=""none""/></fill><fill><patternFill patternType=""gray125""/></fill><fill><patternFill patternType=""solid""><fgColor rgb=""FF7F0000""/><bgColor indexed=""6" & _
               "4""/></patternFill></fill></fills><borders count=""2""><border><left/><right/><top/><bottom/><diagonal/></border><border><left style=""thin""><color rgb=""FFE6E6E6""/>" & _
               "</left><right style=""thin""><color rgb=""FFE6E6E6""/></right><top style=""thin""><color rgb=""FFE6E6E6""/></top><bottom style=""thin""><color rgb=""FFE6E6E6""/></bottom><d" & _
               "iagonal/></border></borders><cellStyleXfs count=""1""><xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""0""/></cellStyleXfs><cellXfs count=""9""><xf numFmtId=""0"" font" & _
               "Id=""0"" fillId=""0"" borderId=""1"" xfId=""0"" applyNumberFormat=""1"" applyFont=""1"" applyFill=""1"" applyBorder=""1"" applyAlignment=""1""><alignment horizontal=""center"" vert" & _
               "ical=""center"" /></xf><xf numFmtId=""0"" fontId=""1"" fillId=""2"" borderId=""1"" xfId=""0"" applyNumberFormat=""1"" applyFont=""1"" applyFill=""1"" applyBorder=""1"" applyAlignme" & _
               "nt=""1""><alignment horizontal=""center"" vertical=""center"" wrapText=""1""/></xf><xf numFmtId=""164"" fontId=""0"" fillId=""0"" borderId=""1"" xfId=""0"" applyNumberFormat=""1"" " & _
               "applyFont=""1"" applyFill=""1"" applyBorder=""1"" applyAlignment=""1""><alignment horizontal=""center"" vertical=""center"" /></xf><xf numFmtId=""165"" fontId=""0"" fillId=""0"" " & _
               "borderId=""1"" xfId=""0"" applyNumberFormat=""1"" applyFont=""1"" applyFill=""1"" applyBorder=""1"" applyAlignment=""1""><alignment horizontal=""center"" vertical=""center"" /></" & _
               "xf><xf numFmtId=""1"" fontId=""0"" fillId=""0"" borderId=""1"" xfId=""0"" applyNumberFormat=""1"" applyFont=""1"" applyFill=""1"" applyBorder=""1"" applyAlignment=""1""><alignment " & _
               "horizontal=""center"" vertical=""center"" /></xf><xf numFmtId=""49"" fontId=""0"" fillId=""0"" borderId=""1"" xfId=""0"" applyNumberFormat=""1"" applyFont=""1"" applyFill=""1"" app" & _
               "lyBorder=""1"" applyAlignment=""1""><alignment horizontal=""center"" vertical=""center"" /></xf><xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""1"" xfId=""0"" applyNumber" & _
               "Format=""1"" applyFont=""1"" applyFill=""1"" applyBorder=""1"" applyAlignment=""1""><alignment horizontal=""right"" vertical=""center"" readingOrder=""2""/></xf><xf numFmtId=""1" & _
               """ fontId=""2"" fillId=""0"" borderId=""1"" xfId=""0"" applyNumberFormat=""1"" applyFont=""1"" applyFill=""1"" applyBorder=""1"" applyAlignment=""1""><alignment horizontal=""center" & _
               """ vertical=""center"" /></xf><xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""1"" xfId=""0"" applyNumberFormat=""1"" applyFont=""1"" applyFill=""1"" applyBorder=""1"" applyA" & _
               "lignment=""1""><alignment horizontal=""right"" vertical=""center"" readingOrder=""2"" wrapText=""1""/></xf></cellXfs><cellStyles count=""1""><cellStyle name=""Normal"" xfId=""" & _
               "0"" builtinId=""0""/></cellStyles></styleSheet>"
    End Function

    ' Native Office Open XML export. The report data, not rendered GridView HTML,
    ' is the source of every exported cell.
    ' Standard ZIP (stored entries), implemented with .NET 4.0 base classes.
    ' XLSX does not require compressed entries. No external assembly is needed.
    Private NotInheritable Class StoredXlsxZip
        Private NotInheritable Class PartInfo
            Public NameBytes As Byte()
            Public Crc As UInteger
            Public Size As UInteger
            Public Offset As UInteger
        End Class
        Private ReadOnly target As MemoryStream
        Private ReadOnly writer As BinaryWriter
        Private ReadOnly parts As New List(Of PartInfo)()
        Private Shared ReadOnly crcTable As UInteger() = BuildCrcTable()
        Private finished As Boolean

        Public Sub New(ByVal output As MemoryStream)
            target = output
            writer = New BinaryWriter(output)
        End Sub

        Private Shared Function BuildCrcTable() As UInteger()
            Dim table(255) As UInteger
            For i As Integer = 0 To 255
                Dim c As UInteger = CUInt(i)
                For j As Integer = 0 To 7
                    If (c And 1UI) <> 0UI Then
                        c = (c >> 1) Xor &HEDB88320UI
                    Else
                        c = c >> 1
                    End If
                Next
                table(i) = c
            Next
            Return table
        End Function

        Private Shared Function Crc32(ByVal data As Byte()) As UInteger
            Dim c As UInteger = &HFFFFFFFFUI
            For Each b As Byte In data
                c = crcTable(CInt((c Xor CUInt(b)) And &HFFUI)) Xor (c >> 8)
            Next
            Return c Xor &HFFFFFFFFUI
        End Function

        Public Sub AddPart(ByVal name As String, ByVal data As Byte())
            If finished Then Throw New InvalidOperationException("ZIP already finished.")
            Dim p As New PartInfo()
            p.NameBytes = Encoding.ASCII.GetBytes(name)
            p.Crc = Crc32(data)
            p.Size = CUInt(data.Length)
            p.Offset = CUInt(target.Position)
            writer.Write(&H04034B50UI) ' Local file header
            writer.Write(CUShort(20)) ' Version needed
            writer.Write(CUShort(0)) ' Flags
            writer.Write(CUShort(0)) ' Method: stored
            writer.Write(CUShort(0)) ' DOS time
            writer.Write(CUShort(33)) ' DOS date: 1980-01-01
            writer.Write(p.Crc)
            writer.Write(p.Size)
            writer.Write(p.Size)
            writer.Write(CUShort(p.NameBytes.Length))
            writer.Write(CUShort(0)) ' Extra length
            writer.Write(p.NameBytes)
            writer.Write(data)
            parts.Add(p)
        End Sub

        Public Sub Finish()
            If finished Then Return
            Dim centralStart As UInteger = CUInt(target.Position)
            For Each p As PartInfo In parts
                writer.Write(&H02014B50UI) ' Central directory header
                writer.Write(CUShort(20)) ' Version made by
                writer.Write(CUShort(20)) ' Version needed
                writer.Write(CUShort(0)) ' Flags
                writer.Write(CUShort(0)) ' Method
                writer.Write(CUShort(0)) ' Time
                writer.Write(CUShort(33)) ' Date
                writer.Write(p.Crc)
                writer.Write(p.Size)
                writer.Write(p.Size)
                writer.Write(CUShort(p.NameBytes.Length))
                writer.Write(CUShort(0)) ' Extra length
                writer.Write(CUShort(0)) ' Comment length
                writer.Write(CUShort(0)) ' Starting disk
                writer.Write(CUShort(0)) ' Internal attributes
                writer.Write(0UI) ' External attributes
                writer.Write(p.Offset)
                writer.Write(p.NameBytes)
            Next
            Dim centralSize As UInteger = CUInt(target.Position - CLng(centralStart))
            writer.Write(&H06054B50UI) ' End of central directory
            writer.Write(CUShort(0))
            writer.Write(CUShort(0))
            writer.Write(CUShort(parts.Count))
            writer.Write(CUShort(parts.Count))
            writer.Write(centralSize)
            writer.Write(centralStart)
            writer.Write(CUShort(0)) ' Comment length
            writer.Flush()
            finished = True
        End Sub
    End Class

    Private Shared Sub AddXmlPart(ByVal zip As StoredXlsxZip, ByVal name As String, ByVal xml As String)
        Dim content As String = "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" & xml
        zip.AddPart(name, New UTF8Encoding(False).GetBytes(content))
    End Sub
    Private Const SpreadsheetNs As String = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    Private Const OfficeRelNs As String = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    Private Const PackageRelNs As String = "http://schemas.openxmlformats.org/package/2006/relationships"

    Private Shared Function CleanCellText(ByVal value As Object) As String
        If value Is Nothing OrElse Convert.IsDBNull(value) Then Return String.Empty
        Dim raw As String = Convert.ToString(value, CultureInfo.InvariantCulture)
        Dim cleaned As New StringBuilder()
        Dim i As Integer = 0
        While i < raw.Length
            Dim ch As Char = raw(i)
            If Char.IsHighSurrogate(ch) AndAlso i + 1 < raw.Length AndAlso Char.IsLowSurrogate(raw(i + 1)) Then
                If cleaned.Length + 2 > 32767 Then Exit While
                cleaned.Append(ch).Append(raw(i + 1))
                i += 2
                Continue While
            End If
            If XmlConvert.IsXmlChar(ch) AndAlso Not Char.IsSurrogate(ch) Then
                If cleaned.Length >= 32767 Then Exit While
                cleaned.Append(ch)
            End If
            i += 1
        End While
        ' Protect literal strings such as _x000D_ from Excel's XML escape decoding.
        Return System.Text.RegularExpressions.Regex.Replace(cleaned.ToString(), "_x[0-9A-Fa-f]{4}_", Function(m) "_x005F_" & m.Value.Substring(1))
    End Function

    Private Shared Sub StartCell(ByVal w As XmlWriter, ByVal address As String, ByVal style As Integer)
        w.WriteStartElement("c", SpreadsheetNs)
        w.WriteAttributeString("r", address)
        w.WriteAttributeString("s", style.ToString(CultureInfo.InvariantCulture))
    End Sub
    Private Shared Sub TextCell(ByVal w As XmlWriter, ByVal address As String, ByVal value As Object, ByVal style As Integer)
        StartCell(w, address, style)
        ' Inline strings preserve the bus registration exactly, including hyphens and zeros.
        w.WriteAttributeString("t", "inlineStr")
        w.WriteStartElement("is", SpreadsheetNs)
        w.WriteStartElement("t", SpreadsheetNs)
        w.WriteAttributeString("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve")
        w.WriteString(CleanCellText(value))
        w.WriteEndElement()
        w.WriteEndElement()
        w.WriteEndElement()
    End Sub
    Private Shared Sub NumericCell(ByVal w As XmlWriter, ByVal address As String, ByVal value As Object, ByVal style As Integer)
        Dim number As Decimal
        If value Is Nothing OrElse Convert.IsDBNull(value) Then
            StartCell(w, address, style)
            w.WriteEndElement()
        ElseIf Decimal.TryParse(Convert.ToString(value, CultureInfo.InvariantCulture), NumberStyles.Number Or NumberStyles.AllowExponent, CultureInfo.InvariantCulture, number) Then
            StartCell(w, address, style)
            w.WriteElementString("v", SpreadsheetNs, number.ToString(CultureInfo.InvariantCulture))
            w.WriteEndElement()
        Else
            TextCell(w, address, value, style)
        End If
    End Sub
    Private Shared Sub DateCell(ByVal w As XmlWriter, ByVal address As String, ByVal value As Object)
        If value Is Nothing OrElse Convert.IsDBNull(value) Then
            StartCell(w, address, 2)
            w.WriteEndElement()
            Return
        End If
        Dim day As DateTime
        If TypeOf value Is DateTime Then
            day = CType(value, DateTime)
        ElseIf Not DateTime.TryParse(Convert.ToString(value, CultureInfo.InvariantCulture), CultureInfo.InvariantCulture, DateTimeStyles.None, day) Then
            TextCell(w, address, value, 0)
            Return
        End If
        If day.Year < 1900 Then
            TextCell(w, address, day.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture), 0)
            Return
        End If
        Dim serial As Double = day.Date.ToOADate()
        If day.Date < New DateTime(1900, 3, 1) Then serial -= 1
        StartCell(w, address, 2)
        w.WriteElementString("v", SpreadsheetNs, serial.ToString("R", CultureInfo.InvariantCulture))
        w.WriteEndElement()
    End Sub
    Private Shared Sub TimeCell(ByVal w As XmlWriter, ByVal address As String, ByVal value As Object)
        If value Is Nothing OrElse Convert.IsDBNull(value) OrElse String.IsNullOrWhiteSpace(Convert.ToString(value)) Then
            StartCell(w, address, 3)
            w.WriteEndElement()
            Return
        End If
        Dim clock As TimeSpan
        If TypeOf value Is TimeSpan Then
            clock = CType(value, TimeSpan)
        ElseIf TypeOf value Is DateTime Then
            clock = CType(value, DateTime).TimeOfDay
        ElseIf Not TimeSpan.TryParse(Convert.ToString(value, CultureInfo.InvariantCulture).Trim(), CultureInfo.InvariantCulture, clock) Then
            Dim dt As DateTime
            If Not DateTime.TryParse(Convert.ToString(value, CultureInfo.InvariantCulture), CultureInfo.InvariantCulture, DateTimeStyles.None, dt) Then
                TextCell(w, address, value, 0)
                Return
            End If
            clock = dt.TimeOfDay
        End If
        If clock.TotalDays < 0 OrElse clock.TotalDays >= 1 Then
            TextCell(w, address, value, 0)
            Return
        End If
        StartCell(w, address, 3)
        w.WriteElementString("v", SpreadsheetNs, clock.TotalDays.ToString("R", CultureInfo.InvariantCulture))
        w.WriteEndElement()
    End Sub

    Private Function BuildMonthlyXlsx(ByVal rows As DataTable) As Byte()
        If rows.Rows.Count > 1048575 Then Throw New InvalidOperationException("The report exceeds Excel's row limit. Please narrow the search.")
        Dim headers() As String = {"رقم الأمر", "التاريخ", "السائق", "الباص", "وقت التحرك", "وقت العودة", "كم البداية", "كم النهاية", "كم الأمر", "عدد المغادرين", "عدد القادمين", "الملاحظات", "مأمور النقليات"}
        Dim widths() As Integer = {13, 14, 27, 17, 15, 15, 15, 15, 13, 20, 20, 45, 19}
        Dim links As New List(Of KeyValuePair(Of String, String))()
        Dim settings As New XmlWriterSettings()
        settings.Encoding = New UTF8Encoding(False)
        settings.CloseOutput = False
        Using output As New MemoryStream()
            Dim zip As New StoredXlsxZip(output)
            AddXmlPart(zip, "[Content_Types].xml", ContentTypesXml())
            AddXmlPart(zip, "_rels/.rels", RootRelsXml())
            AddXmlPart(zip, "xl/workbook.xml", WorkbookXml())
            AddXmlPart(zip, "xl/_rels/workbook.xml.rels", WorkbookRelsXml())
            AddXmlPart(zip, "xl/styles.xml", StylesXml())
            Using sheetStream As New MemoryStream()
                Using w As XmlWriter = XmlWriter.Create(sheetStream, settings)
                    w.WriteStartDocument(True)
                    w.WriteStartElement("worksheet", SpreadsheetNs)
                    w.WriteAttributeString("xmlns", "r", Nothing, OfficeRelNs)
                    Dim lastRow As String = (rows.Rows.Count + 1).ToString(CultureInfo.InvariantCulture)
                    w.WriteStartElement("dimension", SpreadsheetNs)
                    w.WriteAttributeString("ref", "A1:M" & lastRow)
                    w.WriteEndElement()
                    w.WriteStartElement("sheetViews", SpreadsheetNs)
                    w.WriteStartElement("sheetView", SpreadsheetNs)
                    w.WriteAttributeString("workbookViewId", "0")
                    w.WriteAttributeString("rightToLeft", "0")
                    w.WriteStartElement("pane", SpreadsheetNs)
                    w.WriteAttributeString("ySplit", "1")
                    w.WriteAttributeString("topLeftCell", "A2")
                    w.WriteAttributeString("activePane", "bottomLeft")
                    w.WriteAttributeString("state", "frozen")
                    w.WriteEndElement()
                    w.WriteStartElement("selection", SpreadsheetNs)
                    w.WriteAttributeString("pane", "bottomLeft")
                    w.WriteAttributeString("activeCell", "A2")
                    w.WriteAttributeString("sqref", "A2")
                    w.WriteEndElement()
                    w.WriteEndElement()
                    w.WriteEndElement()
                    w.WriteStartElement("sheetFormatPr", SpreadsheetNs)
                    w.WriteAttributeString("defaultRowHeight", "18")
                    w.WriteEndElement()
                    w.WriteStartElement("cols", SpreadsheetNs)
                    For i As Integer = 0 To widths.Length - 1
                        Dim idx As String = (i + 1).ToString(CultureInfo.InvariantCulture)
                        w.WriteStartElement("col", SpreadsheetNs)
                        w.WriteAttributeString("min", idx)
                        w.WriteAttributeString("max", idx)
                        w.WriteAttributeString("width", widths(i).ToString(CultureInfo.InvariantCulture))
                        w.WriteAttributeString("customWidth", "1")
                        w.WriteEndElement()
                    Next
                    w.WriteEndElement()
                    w.WriteStartElement("sheetData", SpreadsheetNs)
                    w.WriteStartElement("row", SpreadsheetNs)
                    w.WriteAttributeString("r", "1")
                    w.WriteAttributeString("ht", "30")
                    w.WriteAttributeString("customHeight", "1")
                    For i As Integer = 0 To headers.Length - 1
                        TextCell(w, ChrW(65 + i) & "1", headers(i), 1)
                    Next
                    w.WriteEndElement()
                    For i As Integer = 0 To rows.Rows.Count - 1
                        Dim row As DataRow = rows.Rows(i)
                        Dim n As String = (i + 2).ToString(CultureInfo.InvariantCulture)
                        w.WriteStartElement("row", SpreadsheetNs)
                        w.WriteAttributeString("r", n)
                        NumericCell(w, "A" & n, row("orderID"), 7)
                        DateCell(w, "B" & n, row("DATE"))
                        TextCell(w, "C" & n, row("DriverName"), 6)
                        TextCell(w, "D" & n, row("Bus"), 5)
                        TimeCell(w, "E" & n, row("StartTime"))
                        TimeCell(w, "F" & n, row("EndTime"))
                        NumericCell(w, "G" & n, row("StartKM"), 4)
                        NumericCell(w, "H" & n, row("EndKM"), 4)
                        NumericCell(w, "I" & n, row("TotalKM"), 4)
                        NumericCell(w, "J" & n, row("Pickups"), 4)
                        NumericCell(w, "K" & n, row("Arrivals"), 4)
                        TextCell(w, "L" & n, row("Notes"), 8)
                        NumericCell(w, "M" & n, row("CreatorID"), 4)
                        w.WriteEndElement()
                        Dim id As String = Convert.ToString(row("orderID"), CultureInfo.InvariantCulture)
                        If id <> "" Then
                            Dim relative As String = ResolveUrl("~/AmendMovementOrder.aspx") & "?orderID=" & System.Web.HttpUtility.UrlEncode(id) & "&src=DailyReport"
                            links.Add(New KeyValuePair(Of String, String)("A" & n, New Uri(Request.Url, relative).AbsoluteUri))
                        End If
                    Next
                    w.WriteEndElement()
                    w.WriteStartElement("autoFilter", SpreadsheetNs)
                    w.WriteAttributeString("ref", "A1:M" & lastRow)
                    w.WriteEndElement()
                    If links.Count > 0 Then
                        w.WriteStartElement("hyperlinks", SpreadsheetNs)
                        For i As Integer = 0 To links.Count - 1
                            w.WriteStartElement("hyperlink", SpreadsheetNs)
                            w.WriteAttributeString("ref", links(i).Key)
                            w.WriteAttributeString("r", "id", OfficeRelNs, "rId" & (i + 1).ToString(CultureInfo.InvariantCulture))
                            w.WriteEndElement()
                        Next
                        w.WriteEndElement()
                    End If
                    w.WriteEndElement()
                    w.WriteEndDocument()
                End Using
                zip.AddPart("xl/worksheets/sheet1.xml", sheetStream.ToArray())
            End Using
            If links.Count > 0 Then
                Using relStream As New MemoryStream()
                    Using w As XmlWriter = XmlWriter.Create(relStream, settings)
                        w.WriteStartDocument(True)
                        w.WriteStartElement("Relationships", PackageRelNs)
                        For i As Integer = 0 To links.Count - 1
                            w.WriteStartElement("Relationship", PackageRelNs)
                            w.WriteAttributeString("Id", "rId" & (i + 1).ToString(CultureInfo.InvariantCulture))
                            w.WriteAttributeString("Type", OfficeRelNs & "/hyperlink")
                            w.WriteAttributeString("Target", links(i).Value)
                            w.WriteAttributeString("TargetMode", "External")
                            w.WriteEndElement()
                        Next
                        w.WriteEndElement()
                        w.WriteEndDocument()
                    End Using
                    zip.AddPart("xl/worksheets/_rels/sheet1.xml.rels", relStream.ToArray())
                End Using
            End If
            zip.Finish()
            Return output.ToArray()
        End Using
    End Function
    Protected Sub btnExcel_Click(ByVal sender As Object, ByVal e As EventArgs)
        ' The SQL data contains all matching orders regardless of the displayed page.
        If Not LoadData(True) Then Return
        Dim content() As Byte = BuildMonthlyXlsx(exportRows)
        Response.Clear()
        Response.BufferOutput = True
        Response.Charset = ""
        Response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        Response.AddHeader("Content-Disposition", "attachment; filename=MonthlyReport_" & txtDate.Text.Trim() & ".xlsx")
        Response.Cache.SetNoStore()
        Response.BinaryWrite(content)
        Response.Flush()
        Response.End()
    End Sub
End Class
