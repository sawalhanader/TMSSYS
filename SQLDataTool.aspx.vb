Imports System
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Configuration
Imports System.Collections.Generic
Imports System.Text
Imports System.Web.Script.Serialization
Imports System.IO
Imports ClosedXML.Excel

Partial Class SQLDataTool
    Inherits System.Web.UI.Page

    Private ReadOnly ConnStr As String =
        ConfigurationManager.ConnectionStrings("constr").ConnectionString


    Protected Sub Page_Load(
        ByVal sender As Object,
        ByVal e As EventArgs
    ) Handles Me.Load

        Response.ContentEncoding = Encoding.UTF8
        Response.Charset = "utf-8"

        If Not IsPostBack Then

            LoadTables()

            lblMsg.Text =
                "Select a table to begin."

        End If

    End Sub


    ' ============================================================
    ' LOAD TABLES
    ' ============================================================

    Private Sub LoadTables()

        ddlTables.Items.Clear()

        ddlTables.Items.Add(
            New ListItem(
                "-- Select Database Table --",
                ""
            )
        )

        Dim sql As String =
            "SELECT " &
            "s.name AS SchemaName, " &
            "t.name AS TableName " &
            "FROM sys.tables t " &
            "INNER JOIN sys.schemas s " &
            "ON t.schema_id = s.schema_id " &
            "WHERE t.is_ms_shipped = 0 " &
            "ORDER BY s.name, t.name"

        Using con As New SqlConnection(ConnStr)

            Using cmd As New SqlCommand(sql, con)

                con.Open()

                Using dr As SqlDataReader =
                    cmd.ExecuteReader()

                    While dr.Read()

                        Dim schemaName As String =
                            dr("SchemaName").ToString()

                        Dim tableName As String =
                            dr("TableName").ToString()

                        Dim fullName As String =
                            schemaName & "." & tableName

                        ddlTables.Items.Add(
                            New ListItem(
                                tableName,
                                fullName
                            )
                        )

                    End While

                End Using

            End Using

        End Using

    End Sub


    ' ============================================================
    ' TABLE CHANGED
    ' ============================================================

    Protected Sub ddlTables_SelectedIndexChanged(
        ByVal sender As Object,
        ByVal e As EventArgs
    )

        hfSelectedColumns.Value = ""
        hfConditions.Value = ""

        LoadColumns()

        gvData.DataSource = Nothing
        gvData.DataBind()

        lblRowCount.Text = ""

        Session.Remove("SQLQueryResult")

        pnlSQL.Visible = False

    End Sub


    ' ============================================================
    ' LOAD TABLE COLUMNS
    ' ============================================================

    Private Sub LoadColumns()

        litAvailableColumns.Text = ""

        ddlSortColumn.Items.Clear()

        ddlSortColumn.Items.Add(
            New ListItem(
                "-- No Sorting --",
                ""
            )
        )

        If ddlTables.SelectedValue = "" Then
            Exit Sub
        End If

        Dim schemaName As String = ""
        Dim tableName As String = ""

        GetTableParts(
            ddlTables.SelectedValue,
            schemaName,
            tableName
        )

        Dim sql As String =
            "SELECT c.name " &
            "FROM sys.columns c " &
            "INNER JOIN sys.tables t " &
            "ON c.object_id = t.object_id " &
            "INNER JOIN sys.schemas s " &
            "ON t.schema_id = s.schema_id " &
            "WHERE s.name = @Schema " &
            "AND t.name = @Table " &
            "ORDER BY c.column_id"

        Dim html As New StringBuilder()

        Using con As New SqlConnection(ConnStr)

            Using cmd As New SqlCommand(sql, con)

                cmd.Parameters.Add(
                    "@Schema",
                    SqlDbType.NVarChar,
                    128
                ).Value = schemaName

                cmd.Parameters.Add(
                    "@Table",
                    SqlDbType.NVarChar,
                    128
                ).Value = tableName

                con.Open()

                Using dr As SqlDataReader =
                    cmd.ExecuteReader()

                    While dr.Read()

                        Dim columnName As String =
                            dr(0).ToString()

                        html.Append(
                            "<option value=""" &
                            Server.HtmlEncode(columnName) &
                            """>" &
                            Server.HtmlEncode(columnName) &
                            "</option>"
                        )

                        ddlSortColumn.Items.Add(
                            New ListItem(
                                columnName,
                                columnName
                            )
                        )

                    End While

                End Using

            End Using

        End Using

        litAvailableColumns.Text =
            html.ToString()

        lblMsg.Text =
            "Table selected: " & tableName

    End Sub


    ' ============================================================
    ' EXECUTE QUERY BUTTON
    ' ============================================================

    Protected Sub btnExecute_Click(
        ByVal sender As Object,
        ByVal e As EventArgs
    )

        Try

            lblMsg.Text = ""
            lblRowCount.Text = ""

            If ddlTables.SelectedValue = "" Then

                lblMsg.Text =
                    "Please select a database table."

                Exit Sub

            End If


            If hfSelectedColumns.Value.Trim() = "" Then

                lblMsg.Text =
                    "Please select at least one column."

                Exit Sub

            End If


            Dim result As QueryResult =
                BuildAndExecuteQuery()

            gvData.DataSource =
                result.Data

            gvData.DataBind()


            ' Save result for Excel export

            Session("SQLQueryResult") =
                result.Data


            lblRowCount.Text =
                result.Data.Rows.Count.ToString("#,##0") &
                " row(s) returned"


            litSQL.Text =
                Server.HtmlEncode(
                    result.DisplaySQL
                )

            pnlSQL.Visible = True

            lblMsg.Text =
                "Query executed successfully."

        Catch ex As Exception

            lblMsg.Text =
                "Error: " & ex.Message

            pnlSQL.Visible = False

        End Try

    End Sub


    ' ============================================================
    ' BUILD AND EXECUTE SELECT QUERY
    ' ============================================================

    Private Function BuildAndExecuteQuery() As QueryResult

        Dim schemaName As String = ""
        Dim tableName As String = ""

        GetTableParts(
            ddlTables.SelectedValue,
            schemaName,
            tableName
        )


        ' ========================================================
        ' GET VALID DATABASE COLUMNS
        ' ========================================================

        Dim validColumns As List(Of String) =
            GetValidColumns(
                schemaName,
                tableName
            )


        ' ========================================================
        ' SELECTED COLUMNS
        ' ========================================================

        Dim requestedColumns() As String =
            hfSelectedColumns.Value.Split("|"c)

        Dim selectedSQL As New List(Of String)


        For Each column As String In requestedColumns

            column = column.Trim()

            If column <> "" Then

                If Not validColumns.Contains(column) Then

                    Throw New Exception(
                        "Invalid column: " &
                        column
                    )

                End If


                selectedSQL.Add(
                    QuoteIdentifier(column)
                )

            End If

        Next


        If selectedSQL.Count = 0 Then

            Throw New Exception(
                "No valid columns selected."
            )

        End If


        ' ========================================================
        ' MAXIMUM ROWS
        ' ========================================================

        Dim topClause As String = ""

        Select Case ddlTop.SelectedValue

            Case "100"

                topClause = "TOP 100 "

            Case "500"

                topClause = "TOP 500 "

            Case "1000"

                topClause = "TOP 1000 "

            Case "5000"

                topClause = "TOP 5000 "

            Case "10000"

                topClause = "TOP 10000 "

            Case "ALL"

                topClause = ""

            Case Else

                topClause = "TOP 1000 "

        End Select


        ' ========================================================
        ' BUILD SELECT
        ' ========================================================

        Dim sql As New StringBuilder()


        sql.Append(
            "SELECT " &
            topClause &
            String.Join(
                ", ",
                selectedSQL.ToArray()
            )
        )


        sql.Append(
            " FROM " &
            QuoteIdentifier(schemaName) &
            "." &
            QuoteIdentifier(tableName)
        )


        ' ========================================================
        ' CONDITIONS
        ' ========================================================

        Dim conditions As List(Of QueryCondition) =
            ReadConditions()

        Dim parameters As New List(Of SqlParameter)

        Dim whereParts As New List(Of String)

        Dim conditionNumber As Integer = 0


        For Each condition As QueryCondition In conditions

            If String.IsNullOrWhiteSpace(
                condition.Column
            ) Then

                Continue For

            End If


            If Not validColumns.Contains(
                condition.Column
            ) Then

                Throw New Exception(
                    "Invalid condition column: " &
                    condition.Column
                )

            End If


            Dim logic As String = "AND"

            If condition.Logic IsNot Nothing Then

                logic =
                    condition.Logic.Trim().ToUpper()

            End If


            If logic <> "AND" AndAlso
               logic <> "OR" Then

                logic = "AND"

            End If


            Dim op As String = ""

            If condition.Operator IsNot Nothing Then

                op =
                    condition.Operator.Trim().ToUpper()

            End If


            Dim allowedOperators() As String = {
                "=",
                "<>",
                ">",
                ">=",
                "<",
                "<=",
                "LIKE",
                "STARTS",
                "ENDS",
                "NOT LIKE",
                "IS NULL",
                "IS NOT NULL"
            }


            If Array.IndexOf(
                allowedOperators,
                op
            ) < 0 Then

                Throw New Exception(
                    "Invalid operator."
                )

            End If


            Dim columnSQL As String =
                QuoteIdentifier(
                    condition.Column
                )

            Dim clause As String = ""


            ' ====================================================
            ' NULL OPERATORS
            ' ====================================================

            If op = "IS NULL" OrElse
               op = "IS NOT NULL" Then

                clause =
                    columnSQL &
                    " " &
                    op


            Else

                conditionNumber += 1

                Dim parameterName As String =
                    "@P" &
                    conditionNumber.ToString()


                Dim parameterValue As Object =
                    condition.Value


                If parameterValue Is Nothing Then

                    parameterValue = ""

                End If


                Select Case op


                    Case "LIKE"

                        clause =
                            columnSQL &
                            " LIKE " &
                            parameterName

                        parameterValue =
                            "%" &
                            condition.Value &
                            "%"


                    Case "STARTS"

                        clause =
                            columnSQL &
                            " LIKE " &
                            parameterName

                        parameterValue =
                            condition.Value &
                            "%"


                    Case "ENDS"

                        clause =
                            columnSQL &
                            " LIKE " &
                            parameterName

                        parameterValue =
                            "%" &
                            condition.Value


                    Case "NOT LIKE"

                        clause =
                            columnSQL &
                            " NOT LIKE " &
                            parameterName

                        parameterValue =
                            "%" &
                            condition.Value &
                            "%"


                    Case Else

                        clause =
                            columnSQL &
                            " " &
                            op &
                            " " &
                            parameterName

                End Select


                parameters.Add(
                    New SqlParameter(
                        parameterName,
                        parameterValue
                    )
                )

            End If


            ' ====================================================
            ' ADD CONDITION
            ' ====================================================

            If whereParts.Count = 0 Then

                whereParts.Add(
                    clause
                )

            Else

                whereParts.Add(
                    logic &
                    " " &
                    clause
                )

            End If

        Next


        If whereParts.Count > 0 Then

            sql.Append(
                " WHERE " &
                String.Join(
                    " ",
                    whereParts.ToArray()
                )
            )

        End If


        ' ========================================================
        ' ORDER BY
        ' ========================================================

        Dim sortColumn As String =
            ddlSortColumn.SelectedValue


        If sortColumn <> "" Then

            If Not validColumns.Contains(
                sortColumn
            ) Then

                Throw New Exception(
                    "Invalid sorting column."
                )

            End If


            Dim sortDirection As String =
                ddlSortDirection.SelectedValue


            If sortDirection <> "DESC" Then

                sortDirection = "ASC"

            End If


            sql.Append(
                " ORDER BY " &
                QuoteIdentifier(sortColumn) &
                " " &
                sortDirection
            )

        End If


        ' ========================================================
        ' EXECUTE QUERY
        ' ========================================================

        Dim dt As New DataTable()


        Using con As New SqlConnection(ConnStr)

            Using cmd As New SqlCommand(
                sql.ToString(),
                con
            )

                cmd.CommandTimeout = 300


                For Each p As SqlParameter In parameters

                    cmd.Parameters.Add(p)

                Next


                Using da As New SqlDataAdapter(cmd)

                    da.Fill(dt)

                End Using

            End Using

        End Using


        ' ========================================================
        ' RETURN RESULT
        ' ========================================================

        Dim qr As New QueryResult()

        qr.Data = dt

        qr.DisplaySQL =
            BuildDisplaySQL(
                sql.ToString(),
                parameters
            )

        Return qr

    End Function


    ' ============================================================
    ' BUILD SQL PREVIEW WITH VALUES
    ' ============================================================

    Private Function BuildDisplaySQL(
        ByVal sql As String,
        ByVal parameters As List(Of SqlParameter)
    ) As String

        Dim display As String =
            sql


        For i As Integer =
            parameters.Count - 1 To 0 Step -1

            Dim p As SqlParameter =
                parameters(i)

            Dim valueText As String = ""


            If p.Value Is Nothing OrElse
               p.Value Is DBNull.Value Then

                valueText = "NULL"

            Else

                valueText =
                    "'" &
                    p.Value.ToString().Replace(
                        "'",
                        "''"
                    ) &
                    "'"

            End If


            display =
                display.Replace(
                    p.ParameterName,
                    valueText
                )

        Next


        Return display

    End Function


    ' ============================================================
    ' READ CONDITIONS FROM JAVASCRIPT JSON
    ' ============================================================

    Private Function ReadConditions() As List(Of QueryCondition)

        Dim result As New List(Of QueryCondition)

        Dim json As String =
            hfConditions.Value


        If String.IsNullOrWhiteSpace(json) Then

            Return result

        End If


        Try

            Dim serializer As New JavaScriptSerializer()


            Dim conditions() As QueryCondition =
                serializer.Deserialize(Of QueryCondition())(
                    json
                )


            If conditions IsNot Nothing Then

                result.AddRange(
                    conditions
                )

            End If


        Catch ex As Exception

            Throw New Exception(
                "Unable to read query conditions."
            )

        End Try


        Return result

    End Function


    ' ============================================================
    ' GET VALID TABLE COLUMNS
    ' ============================================================

    Private Function GetValidColumns(
        ByVal schemaName As String,
        ByVal tableName As String
    ) As List(Of String)

        Dim result As New List(Of String)


        Dim sql As String =
            "SELECT c.name " &
            "FROM sys.columns c " &
            "INNER JOIN sys.tables t " &
            "ON c.object_id = t.object_id " &
            "INNER JOIN sys.schemas s " &
            "ON t.schema_id = s.schema_id " &
            "WHERE s.name = @Schema " &
            "AND t.name = @Table " &
            "ORDER BY c.column_id"


        Using con As New SqlConnection(ConnStr)

            Using cmd As New SqlCommand(sql, con)

                cmd.Parameters.Add(
                    "@Schema",
                    SqlDbType.NVarChar,
                    128
                ).Value = schemaName


                cmd.Parameters.Add(
                    "@Table",
                    SqlDbType.NVarChar,
                    128
                ).Value = tableName


                con.Open()


                Using dr As SqlDataReader =
                    cmd.ExecuteReader()

                    While dr.Read()

                        result.Add(
                            dr(0).ToString()
                        )

                    End While

                End Using

            End Using

        End Using


        Return result

    End Function


    ' ============================================================
    ' SPLIT SCHEMA.TABLE
    ' ============================================================

    Private Sub GetTableParts(
        ByVal fullTableName As String,
        ByRef schemaName As String,
        ByRef tableName As String
    )

        Dim parts() As String =
            fullTableName.Split("."c)


        If parts.Length <> 2 Then

            Throw New Exception(
                "Invalid database table."
            )

        End If


        schemaName =
            parts(0)

        tableName =
            parts(1)

    End Sub


    ' ============================================================
    ' SAFE SQL IDENTIFIER
    ' ============================================================

    Private Function QuoteIdentifier(
        ByVal value As String
    ) As String

        Return "[" &
               value.Replace(
                   "]",
                   "]]"
               ) &
               "]"

    End Function


    ' ============================================================
    ' EXPORT REAL XLSX USING CLOSEDXML
    ' ============================================================

    Protected Sub btnExport_Click(
        ByVal sender As Object,
        ByVal e As EventArgs
    )

        Try

            Dim dt As DataTable =
                TryCast(
                    Session("SQLQueryResult"), 
                    DataTable
                )


            If dt Is Nothing Then

                lblMsg.Text =
                    "Please execute a query before exporting."

                Exit Sub

            End If


            If dt.Columns.Count = 0 Then

                lblMsg.Text =
                    "There is no data to export."

                Exit Sub

            End If


            ' ====================================================
            ' CREATE EXCEL WORKBOOK
            ' ====================================================

            Using workbook As New XLWorkbook()


                Dim ws As IXLWorksheet =
                    workbook.Worksheets.Add(
                        "Query Results"
                    )


                ' =================================================
                ' HEADERS
                ' =================================================

                For col As Integer =
                    0 To dt.Columns.Count - 1

                    ws.Cell(
                        1,
                        col + 1
                    ).Value =
                        dt.Columns(col).ColumnName

                Next


                ' =================================================
                ' DATA
                ' =================================================

                For row As Integer =
                    0 To dt.Rows.Count - 1


                    For col As Integer =
                        0 To dt.Columns.Count - 1


                        Dim value As Object =
                            dt.Rows(row)(col)


                        Dim cell As IXLCell =
                            ws.Cell(
                                row + 2,
                                col + 1
                            )


                        If value Is Nothing OrElse
                           value Is DBNull.Value Then

                            cell.Value = ""

                        Else

                            Dim dataType As Type =
                                dt.Columns(col).DataType


                            ' =====================================
                            ' DATE
                            ' =====================================

                            If dataType Is GetType(DateTime) Then

                                Dim dateValue As DateTime =
                                    Convert.ToDateTime(value)

                                cell.Value =
                                    dateValue


                                ' Date only if midnight

                                If dateValue.TimeOfDay =
                                   TimeSpan.Zero Then

                                    cell.Style.DateFormat.Format =
                                        "dd/MM/yyyy"

                                Else

                                    cell.Style.DateFormat.Format =
                                        "dd/MM/yyyy HH:mm"

                                End If


                                ' =====================================
                                ' INTEGER
                                ' =====================================

                            ElseIf dataType Is GetType(Int16) OrElse
                                   dataType Is GetType(Int32) OrElse
                                   dataType Is GetType(Int64) OrElse
                                   dataType Is GetType(Integer) Then


                                cell.Value =
                                    Convert.ToInt64(value)


                                ' =====================================
                                ' DECIMAL / DOUBLE
                                ' =====================================

                            ElseIf dataType Is GetType(Decimal) OrElse
                                   dataType Is GetType(Double) OrElse
                                   dataType Is GetType(Single) Then


                                cell.Value =
                                    Convert.ToDouble(value)


                                ' =====================================
                                ' BOOLEAN
                                ' =====================================

                            ElseIf dataType Is GetType(Boolean) Then

                                cell.Value =
                                    Convert.ToBoolean(value)


                                ' =====================================
                                ' TIME
                                ' =====================================

                            ElseIf dataType Is GetType(TimeSpan) Then

                                Dim ts As TimeSpan =
                                    CType(
                                        value, 
                                        TimeSpan
                                    )

                                cell.Value =
                                    ts.ToString(
                                        "hh\:mm"
                                    )


                                ' =====================================
                                ' TEXT
                                ' =====================================

                            Else

                                cell.Value =
                                    value.ToString()

                            End If

                        End If

                    Next

                Next


                ' =================================================
                ' HEADER STYLE
                ' =================================================

                Dim headerRange As IXLRange =
                    ws.Range(
                        1,
                        1,
                        1,
                        dt.Columns.Count
                    )


                headerRange.Style.Font.Bold =
                    True


                headerRange.Style.Alignment.Horizontal =
                    XLAlignmentHorizontalValues.Center


                headerRange.Style.Alignment.Vertical =
                    XLAlignmentVerticalValues.Center


                headerRange.Style.Fill.BackgroundColor =
                    XLColor.FromHtml(
                        "#7B1E24"
                    )


                headerRange.Style.Font.FontColor =
                    XLColor.White


                ' =================================================
                ' BORDERS
                ' =================================================

                If dt.Rows.Count > 0 Then

                    Dim allRange As IXLRange =
                        ws.Range(
                            1,
                            1,
                            dt.Rows.Count + 1,
                            dt.Columns.Count
                        )


                    allRange.Style.Border.TopBorder =
                        XLBorderStyleValues.Thin

                    allRange.Style.Border.BottomBorder =
                        XLBorderStyleValues.Thin

                    allRange.Style.Border.LeftBorder =
                        XLBorderStyleValues.Thin

                    allRange.Style.Border.RightBorder =
                        XLBorderStyleValues.Thin

                End If


                ' =================================================
                ' AUTO FILTER
                ' =================================================

                If dt.Rows.Count > 0 Then

                    ws.Range(
                        1,
                        1,
                        dt.Rows.Count + 1,
                        dt.Columns.Count
                    ).SetAutoFilter()

                Else

                    ws.Range(
                        1,
                        1,
                        1,
                        dt.Columns.Count
                    ).SetAutoFilter()

                End If


                ' =================================================
                ' FREEZE HEADER
                ' =================================================

                ws.SheetView.FreezeRows(
                    1
                )


                ' =================================================
                ' AUTO FIT COLUMNS
                ' =================================================

                ws.Columns().AdjustToContents()


                ' =================================================
                ' MAXIMUM COLUMN WIDTH
                ' =================================================

                For col As Integer =
                    1 To dt.Columns.Count


                    If ws.Column(col).Width > 50 Then

                        ws.Column(col).Width =
                            50

                        ws.Column(col).Style.Alignment.WrapText =
                            True

                    End If

                Next


                ' =================================================
                ' VERTICAL ALIGNMENT
                ' =================================================

                ws.CellsUsed().Style.Alignment.Vertical =
                    XLAlignmentVerticalValues.Center


                ' =================================================
                ' FILE NAME
                ' =================================================

                Dim tablePart As String =
                    "Query"


                If ddlTables.SelectedValue <> "" Then

                    Dim tableParts() As String =
                        ddlTables.SelectedValue.Split("."c)


                    If tableParts.Length = 2 Then

                        tablePart =
                            tableParts(1)

                    End If

                End If


                Dim fileName As String =
                    tablePart &
                    "_" &
                    DateTime.Now.ToString(
                        "yyyyMMdd_HHmmss"
                    ) &
                    ".xlsx"


                ' =================================================
                ' SAVE TO MEMORY
                ' =================================================

                Using ms As New MemoryStream()


                    workbook.SaveAs(
                        ms
                    )


                    Dim fileBytes() As Byte =
                        ms.ToArray()


                    ' =============================================
                    ' SEND XLSX TO BROWSER
                    ' =============================================

                    Response.Clear()
                    Response.ClearContent()
                    Response.ClearHeaders()

                    Response.Buffer = True


                    Response.ContentType =
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


                    Response.AddHeader(
                        "Content-Disposition",
                        "attachment; filename=""" &
                        fileName &
                        """"
                    )


                    Response.AddHeader(
                        "Content-Length",
                        fileBytes.Length.ToString()
                    )


                    Response.BinaryWrite(
                        fileBytes
                    )


                    Response.Flush()


                    HttpContext.Current.ApplicationInstance.CompleteRequest()

                End Using

            End Using


        Catch ex As Exception

            lblMsg.Text =
                "Excel export error: " &
                ex.Message

        End Try

    End Sub


    ' ============================================================
    ' CLEAR RESULTS
    ' ============================================================

    Protected Sub btnClear_Click(
        ByVal sender As Object,
        ByVal e As EventArgs
    )

        gvData.DataSource = Nothing
        gvData.DataBind()


        Session.Remove(
            "SQLQueryResult"
        )


        lblRowCount.Text = ""


        lblMsg.Text =
            "Results cleared."


        pnlSQL.Visible = False

    End Sub


    ' ============================================================
    ' QUERY CONDITION CLASS
    ' ============================================================

    Public Class QueryCondition

        Public Property Logic As String

        Public Property Column As String

        Public Property [Operator] As String

        Public Property Value As String

    End Class


    ' ============================================================
    ' QUERY RESULT CLASS
    ' ============================================================

    Private Class QueryResult

        Public Property Data As DataTable

        Public Property DisplaySQL As String

    End Class

End Class