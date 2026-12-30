Imports System
Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Globalization
Imports System.Collections.Generic

' Shared by DailyReport and AmendMovementOrder. Place under /Reporting/App_Code/.
' Only positive, plausible historic trip distances enter the median.
Public NotInheritable Class TmsSmartKmValidator
    Private Sub New()
    End Sub

    Public Class Assessment
        Public Level As String = "OK"   ' OK | WARNING | SEVERE | HARD
        Public Message As String = String.Empty
        Public Distance As Decimal = 0D
        Public MedianKm As Decimal = 0D
        Public SampleCount As Integer = 0
        Public LastEndKm As Nullable(Of Decimal) = Nothing
        Public LastEndDate As Nullable(Of DateTime) = Nothing
        Public NextStartKm As Nullable(Of Decimal) = Nothing
        Public NextStartDate As Nullable(Of DateTime) = Nothing
        Public FocusField As String = "endkm"   ' Start KM when odometer continuity is suspicious
        Public ContinuityNote As String = String.Empty
        Public WarningLimit As Decimal = 180D
        Public SevereLimit As Decimal = 1000D

        Public Function Signature() As String
            Return Level & "|" & Distance.ToString(CultureInfo.InvariantCulture) & "|" &
                MedianKm.ToString(CultureInfo.InvariantCulture) & "|" &
                SampleCount.ToString(CultureInfo.InvariantCulture) & "|" &
                If(LastEndKm.HasValue, LastEndKm.Value.ToString(CultureInfo.InvariantCulture), "-") & "|" &
                If(LastEndDate.HasValue, LastEndDate.Value.ToString("yyyyMMdd", CultureInfo.InvariantCulture), "-") & "|" &
                If(NextStartKm.HasValue, NextStartKm.Value.ToString(CultureInfo.InvariantCulture), "-") & "|" &
                If(NextStartDate.HasValue, NextStartDate.Value.ToString("yyyyMMdd", CultureInfo.InvariantCulture), "-") & "|" & FocusField
        End Function
    End Class

    ' Decode ASCII-safe Unicode escapes. Arabic warning text is never compiler-codepage-dependent.
    Public Shared Function Arabic(ByVal encodedText As String) As String
        If String.IsNullOrEmpty(encodedText) Then Return If(encodedText, "")
        If encodedText.IndexOf("\u", StringComparison.Ordinal) < 0 Then Return encodedText
        Dim result As New System.Text.StringBuilder(encodedText.Length)
        Dim i As Integer = 0
        While i < encodedText.Length
            If i + 5 < encodedText.Length AndAlso encodedText(i) = "\"c AndAlso encodedText(i + 1) = "u"c Then
                Dim code As Integer
                If Integer.TryParse(encodedText.Substring(i + 2, 4), NumberStyles.AllowHexSpecifier,
                                    CultureInfo.InvariantCulture, code) Then
                    result.Append(ChrW(code))
                    i += 6
                    Continue While
                End If
            End If
            result.Append(encodedText(i))
            i += 1
        End While
        Return result.ToString()
    End Function

    Public Shared Function IsManager(ByVal permission As Object) As Boolean
        Dim p As Integer
        Return Integer.TryParse(Convert.ToString(permission), p) AndAlso p = 3
    End Function

    Public Shared Function Evaluate(ByVal con As SqlConnection, ByVal tr As SqlTransaction,
                                    ByVal orderId As Integer, ByVal workDate As DateTime,
                                    ByVal bus As String, ByVal startKm As Decimal,
                                    ByVal endKm As Decimal) As Assessment
        Dim a As New Assessment()
        a.Distance = endKm - startKm
        If a.Distance <= 0D Then
            a.Level = "HARD"
            a.Message = TmsSmartKmValidator.Arabic("\u0643\u0645 \u0627\u0644\u0646\u0647\u0627\u064A\u0629 \u064A\u062C\u0628 \u0623\u0646 \u064A\u0643\u0648\u0646 \u0623\u0643\u0628\u0631 \u0645\u0646 \u0643\u0645 \u0627\u0644\u0628\u062F\u0627\u064A\u0629.")
            Return a
        End If

        Dim distances As New List(Of Decimal)()
        Dim busName As String = If(bus, "").Trim()
        If busName <> "" Then
            ' A closed movement may have a mistaken odometer reading in historical data;
            ' only 1..1000 km historical trip distances count toward normal distance.
            Const sql As String = "SELECT TOP (100) startkm, endkm, [DATE] FROM dbo.ORDERinfo " &
                "WHERE LTRIM(RTRIM(Bus))=@Bus AND orderID<>@OrderID " &
                "AND ([DATE]<@WorkDate OR ([DATE]=@WorkDate AND orderID<@OrderID)) " &
                "AND startkm IS NOT NULL AND endkm IS NOT NULL " &
                "ORDER BY [DATE] DESC, orderID DESC"
            Using cmd As New SqlCommand(sql, con, tr)
                cmd.Parameters.Add("@Bus", SqlDbType.NVarChar, 100).Value = busName
                cmd.Parameters.Add("@OrderID", SqlDbType.Int).Value = orderId
                cmd.Parameters.Add("@WorkDate", SqlDbType.Date).Value = workDate.Date
                Using rd As SqlDataReader = cmd.ExecuteReader()
                    While rd.Read()
                        Dim s As Decimal = Convert.ToDecimal(rd("startkm"))
                        Dim e As Decimal = Convert.ToDecimal(rd("endkm"))
                        Dim trip As Decimal = e - s
                        If trip > 0D AndAlso trip <= 1000D Then
                            If Not a.LastEndKm.HasValue Then
                                a.LastEndKm = e
                                a.LastEndDate = Convert.ToDateTime(rd("DATE"))
                            End If
                            distances.Add(trip)
                        End If
                        If distances.Count >= 20 Then Exit While
                    End While
                End Using
            End Using
        End If

        ' The next VALID movement is valuable when *both* entered readings are wrong:
        ' a realistic distance can still have a wildly incorrect odometer range.
        If busName <> "" Then
            Const nextSql As String = "SELECT TOP (100) startkm, endkm, [DATE] FROM dbo.ORDERinfo " &
                "WHERE LTRIM(RTRIM(Bus))=@Bus AND orderID<>@OrderID " &
                "AND ([DATE]>@WorkDate OR ([DATE]=@WorkDate AND orderID>@OrderID)) " &
                "AND startkm IS NOT NULL AND endkm IS NOT NULL " &
                "ORDER BY [DATE] ASC, orderID ASC"
            Using cmdNext As New SqlCommand(nextSql, con, tr)
                cmdNext.Parameters.Add("@Bus", SqlDbType.NVarChar, 100).Value = busName
                cmdNext.Parameters.Add("@OrderID", SqlDbType.Int).Value = orderId
                cmdNext.Parameters.Add("@WorkDate", SqlDbType.Date).Value = workDate.Date
                Using readerNext As SqlDataReader = cmdNext.ExecuteReader()
                    While readerNext.Read()
                        Dim previousKm As Decimal = Convert.ToDecimal(readerNext("startkm"))
                        Dim finishedKm As Decimal = Convert.ToDecimal(readerNext("endkm"))
                        If finishedKm > previousKm AndAlso finishedKm - previousKm <= 1000D Then
                            a.NextStartKm = previousKm
                            a.NextStartDate = Convert.ToDateTime(readerNext("DATE"))
                            Exit While
                        End If
                    End While
                End Using
            End Using
        End If

        a.SampleCount = distances.Count
        If distances.Count >= 5 Then
            distances.Sort()
            Dim mid As Integer = distances.Count \ 2
            If distances.Count Mod 2 = 0 Then
                a.MedianKm = (distances(mid - 1) + distances(mid)) / 2D
            Else
                a.MedianKm = distances(mid)
            End If
            a.WarningLimit = Math.Max(180D, a.MedianKm * 3D)
            a.SevereLimit = Math.Max(1000D, a.MedianKm * 8D)
        End If

        If a.Distance > 5000D Then
            a.Level = "HARD"   ' Physically implausible as one movement: correct input, no override.
        ElseIf a.Distance >= a.SevereLimit Then
            a.Level = "SEVERE" ' Admin-only documented exception.
        ElseIf a.Distance >= a.WarningLimit Then
            a.Level = "WARNING" ' Officer confirmation.
        End If

        ' Compare both ends of this order to VALID nearby movements for this bus.
        ' This may flag two plausible-looking readings that were both typed incorrectly.
        If a.LastEndKm.HasValue AndAlso a.LastEndDate.HasValue Then
            Dim daysBefore As Double = workDate.Date.Subtract(a.LastEndDate.Value.Date).TotalDays
            If daysBefore >= 0 AndAlso daysBefore <= 7 Then
                AddContinuityCheck(a, startKm - a.LastEndKm.Value, TmsSmartKmValidator.Arabic("\u0627\u0644\u062D\u0631\u0643\u0629 \u0627\u0644\u0633\u0627\u0628\u0642\u0629"), a.LastEndKm.Value)
            End If
        End If
        If a.NextStartKm.HasValue AndAlso a.NextStartDate.HasValue Then
            Dim daysAfter As Double = a.NextStartDate.Value.Date.Subtract(workDate.Date).TotalDays
            If daysAfter >= 0 AndAlso daysAfter <= 7 Then
                AddContinuityCheck(a, a.NextStartKm.Value - endKm, TmsSmartKmValidator.Arabic("\u0627\u0644\u062D\u0631\u0643\u0629 \u0627\u0644\u062A\u0627\u0644\u064A\u0629"), a.NextStartKm.Value)
            End If
        End If

        If a.Level <> "OK" Then
            a.Message = TmsSmartKmValidator.Arabic("\u0627\u0644\u0645\u0633\u0627\u0641\u0629 \u0627\u0644\u0645\u062D\u0633\u0648\u0628\u0629: ") & a.Distance.ToString("N0", CultureInfo.InvariantCulture) & TmsSmartKmValidator.Arabic(" \u0643\u0645.") & vbLf &
                If(a.SampleCount >= 5,
                   TmsSmartKmValidator.Arabic("\u0627\u0644\u0645\u0633\u0627\u0641\u0629 \u0627\u0644\u0645\u0639\u062A\u0627\u062F\u0629 (\u0627\u0644\u0648\u0633\u064A\u0637) \u0644\u0647\u0630\u0627 \u0627\u0644\u0628\u0627\u0635: ") & a.MedianKm.ToString("N0", CultureInfo.InvariantCulture) & TmsSmartKmValidator.Arabic(" \u0643\u0645 \u0645\u0646 \u0622\u062E\u0631 ") & a.SampleCount.ToString() & TmsSmartKmValidator.Arabic(" \u062D\u0631\u0643\u0629 \u0635\u0627\u0644\u062D\u0629."),
                   TmsSmartKmValidator.Arabic("\u0644\u0627 \u062A\u0648\u062C\u062F \u0628\u064A\u0627\u0646\u0627\u062A \u062A\u0627\u0631\u064A\u062E\u064A\u0629 \u0643\u0627\u0641\u064A\u0629\u061B \u062A\u0645 \u062A\u0637\u0628\u064A\u0642 \u062D\u062F\u0648\u062F \u0627\u0644\u062D\u0645\u0627\u064A\u0629 \u0627\u0644\u0627\u0641\u062A\u0631\u0627\u0636\u064A\u0629.")) & vbLf &
                a.ContinuityNote &
                If(a.Level = "HARD", TmsSmartKmValidator.Arabic("\u0644\u0627 \u064A\u0645\u0643\u0646 \u062D\u0641\u0638 \u0647\u0630\u0647 \u0627\u0644\u0642\u0631\u0627\u0621\u0629. \u062A\u062D\u0642\u0642 \u0645\u0646 \u0643\u0645 \u0627\u0644\u0628\u062F\u0627\u064A\u0629 \u0648\u0643\u0645 \u0627\u0644\u0646\u0647\u0627\u064A\u0629 \u0645\u0639\u0627\u064B."),
                   If(a.Level = "SEVERE", TmsSmartKmValidator.Arabic("\u062A\u062A\u0637\u0644\u0628 \u0647\u0630\u0647 \u0627\u0644\u0642\u0631\u0627\u0621\u0629 \u0627\u0633\u062A\u062B\u0646\u0627\u0621 \u0645\u0646 \u0627\u0644\u0645\u062F\u064A\u0631 \u0645\u0639 \u062A\u062F\u0648\u064A\u0646 \u0627\u0644\u0633\u0628\u0628."),
                      TmsSmartKmValidator.Arabic("\u0627\u0644\u0642\u0631\u0627\u0621\u0629 \u063A\u064A\u0631 \u0645\u0639\u062A\u0627\u062F\u0629\u061B \u0631\u0627\u062C\u0639 \u0627\u0644\u0642\u0631\u0627\u0621\u062A\u064A\u0646 \u0642\u0628\u0644 \u0627\u0644\u062A\u0623\u0643\u064A\u062F.")))
        End If
        Return a
    End Function

    Private Shared Sub AddContinuityCheck(ByVal a As Assessment, ByVal gap As Decimal,
                                          ByVal movementLabel As String, ByVal comparisonKm As Decimal)
        Dim size As Decimal = Math.Abs(gap)
        If size <= 500D Then Return
        Dim severity As String = If(size > 10000D, "HARD", If(size > 2000D, "SEVERE", "WARNING"))
        If severity = "HARD" OrElse (severity = "SEVERE" AndAlso a.Level <> "HARD") OrElse
           (severity = "WARNING" AndAlso a.Level = "OK") Then
            a.Level = severity
        End If
        ' A problem relative to an adjacent vehicle reading usually means Start KM
        ' should be checked first, but the officer should inspect BOTH readings.
        a.FocusField = "startkm"
        a.ContinuityNote &= TmsSmartKmValidator.Arabic("\u0641\u0631\u0642 \u063A\u064A\u0631 \u0645\u0639\u062A\u0627\u062F \u0639\u0646 \u0642\u0631\u0627\u0621\u0629 ") & movementLabel & ": " &
            size.ToString("N0", CultureInfo.InvariantCulture) & TmsSmartKmValidator.Arabic(" \u0643\u0645 (\u0645\u0631\u062C\u0639 \u0627\u0644\u0639\u062F\u0627\u062F ") &
            comparisonKm.ToString("N0", CultureInfo.InvariantCulture) & ")." & vbLf
    End Sub

    Public Shared Sub WriteOverride(ByVal con As SqlConnection, ByVal tr As SqlTransaction,
                                    ByVal orderId As Integer, ByVal sourcePage As String,
                                    ByVal vehicle As String, ByVal oldStart As Object, ByVal oldEnd As Object,
                                    ByVal newStart As Decimal, ByVal newEnd As Decimal,
                                    ByVal assessment As Assessment, ByVal userID As Integer,
                                    ByVal reason As String)
        Const sql As String = "INSERT INTO dbo.TMS_KmValidationOverrides " &
            "(OrderID, SourcePage, Vehicle, OldStartKm, OldEndKm, NewStartKm, NewEndKm, " &
            "DistanceKm, Level, MedianKm, HistoryCount, ApprovedByUserID, Reason) VALUES " &
            "(@OrderID,@Source,@Bus,@OldStart,@OldEnd,@NewStart,@NewEnd,@Distance,@Level,@Median,@Count,@User,@Reason)"
        Using cmd As New SqlCommand(sql, con, tr)
            cmd.Parameters.Add("@OrderID", SqlDbType.Int).Value = orderId
            cmd.Parameters.Add("@Source", SqlDbType.NVarChar, 40).Value = sourcePage
            cmd.Parameters.Add("@Bus", SqlDbType.NVarChar, 100).Value = If(vehicle, "").Trim()
            cmd.Parameters.Add("@OldStart", SqlDbType.Decimal).Value = If(oldStart Is Nothing OrElse oldStart Is DBNull.Value, CType(DBNull.Value, Object), oldStart)
            cmd.Parameters.Add("@OldEnd", SqlDbType.Decimal).Value = If(oldEnd Is Nothing OrElse oldEnd Is DBNull.Value, CType(DBNull.Value, Object), oldEnd)
            cmd.Parameters.Add("@NewStart", SqlDbType.Decimal).Value = newStart
            cmd.Parameters.Add("@NewEnd", SqlDbType.Decimal).Value = newEnd
            cmd.Parameters.Add("@Distance", SqlDbType.Decimal).Value = assessment.Distance
            cmd.Parameters.Add("@Level", SqlDbType.NVarChar, 20).Value = assessment.Level
            cmd.Parameters.Add("@Median", SqlDbType.Decimal).Value = assessment.MedianKm
            cmd.Parameters.Add("@Count", SqlDbType.Int).Value = assessment.SampleCount
            cmd.Parameters.Add("@User", SqlDbType.Int).Value = userID
            cmd.Parameters.Add("@Reason", SqlDbType.NVarChar, 1000).Value = reason
            cmd.ExecuteNonQuery()
        End Using
    End Sub
End Class
