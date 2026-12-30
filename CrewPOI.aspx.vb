Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Configuration

Imports System.Xml.Linq
Imports System.Text.RegularExpressions
Imports System.IO
Imports System.Globalization
Partial Class CrewPOI
    Inherits System.Web.UI.Page

    Dim cs As String = ConfigurationManager.ConnectionStrings("constr").ConnectionString

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        If Not IsPostBack Then
            LoadGrid("")
            LoadPOIs()
        End If
    End Sub

    Private Sub LoadGrid(ByVal searchText As String)

        Using con As New SqlConnection(cs)

            Dim sql As String = "SELECT ID,GeofenceName,Longitude,Latitude FROM GeofencePoints WHERE (@Search='' OR CAST(ID AS NVARCHAR(50)) LIKE '%' + @Search + '%' OR GeofenceName LIKE '%' + @Search + '%') ORDER BY ID"

            Using cmd As New SqlCommand(sql, con)

                cmd.Parameters.AddWithValue("@Search", searchText.Trim())

                Dim da As New SqlDataAdapter(cmd)
                Dim dt As New DataTable()

                da.Fill(dt)

                gvPOI.DataSource = dt
                gvPOI.DataBind()

            End Using

        End Using

    End Sub

    Protected Sub btnSearch_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnSearch.Click
        LoadGrid(txtSearch.Text.Trim())
    End Sub

    Protected Sub btnShowAll_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnShowAll.Click
        txtSearch.Text = ""
        LoadGrid("")
    End Sub

    Protected Sub btnSave_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnSave.Click

        If txtID.Text.Trim() = "" Or txtGeofenceName.Text.Trim() = "" Or txtLongitude.Text.Trim() = "" Or txtLatitude.Text.Trim() = "" Then
            lblMsg.Text = "يرجى إدخال الرقم واسم الموقع وخط الطول وخط العرض."
            Exit Sub
        End If

        Using con As New SqlConnection(cs)

            Dim exists As Boolean = False

            Using checkCmd As New SqlCommand("SELECT COUNT(*) FROM GeofencePoints WHERE ID=@ID", con)

                checkCmd.Parameters.AddWithValue("@ID", txtID.Text.Trim())

                con.Open()

                exists = Convert.ToInt32(checkCmd.ExecuteScalar()) > 0

            End Using

            Dim sql As String

            If exists Then
                sql = "UPDATE GeofencePoints SET GeofenceName=@GeofenceName,Longitude=@Longitude,Latitude=@Latitude WHERE ID=@ID"
                '   LogHelper.WriteLog(Session("ID"), Session("UserName"), "Edit POI", "POI", txtGeofenceName.Text.Trim(), "Location modified")
            Else
                sql = "INSERT INTO GeofencePoints (ID,GeofenceName,Longitude,Latitude) VALUES (@ID,@GeofenceName,@Longitude,@Latitude)"
                '  LogHelper.WriteLog(Session("ID"), Session("UserName"), "Add POI", "POI", txtGeofenceName.Text.Trim(), "Added new location")
            End If

            Using cmd As New SqlCommand(sql, con)

                cmd.Parameters.AddWithValue("@ID", txtID.Text.Trim())
                cmd.Parameters.AddWithValue("@GeofenceName", txtGeofenceName.Text.Trim())
                cmd.Parameters.AddWithValue("@Longitude", txtLongitude.Text.Trim())
                cmd.Parameters.AddWithValue("@Latitude", txtLatitude.Text.Trim())

                cmd.ExecuteNonQuery()

            End Using

        End Using

        lblMsg.Text = "تم الحفظ بنجاح."
        ClearForm()
        LoadGrid(txtSearch.Text.Trim())

    End Sub

    Protected Sub gvPOI_RowCommand(ByVal sender As Object, ByVal e As GridViewCommandEventArgs)

        Dim index As Integer = Convert.ToInt32(e.CommandArgument)
        Dim id As String = gvPOI.DataKeys(index).Value.ToString()

        If e.CommandName = "EditPOI" Then

            Using con As New SqlConnection(cs)
                Using cmd As New SqlCommand("SELECT ID,GeofenceName,Longitude,Latitude FROM GeofencePoints WHERE ID=@ID", con)

                    cmd.Parameters.AddWithValue("@ID", id)
                    con.Open()

                    Using dr As SqlDataReader = cmd.ExecuteReader()

                        If dr.Read() Then

                            txtID.Text = dr("ID").ToString()
                            txtGeofenceName.Text = dr("GeofenceName").ToString()
                            txtLongitude.Text = dr("Longitude").ToString()
                            txtLatitude.Text = dr("Latitude").ToString()

                            lblMsg.Text = "تم تحميل البيانات للتعديل."

                        End If

                    End Using

                End Using
            End Using

        ElseIf e.CommandName = "DeletePOI" Then

            Dim poiName As String = ""

            Using con As New SqlConnection(cs)

                con.Open()

                'Get POI name before deleting
                Using cmdGet As New SqlCommand("SELECT GeofenceName FROM GeofencePoints WHERE ID=@ID", con)
                    cmdGet.Parameters.AddWithValue("@ID", id)

                    Dim obj = cmdGet.ExecuteScalar()
                    If obj IsNot Nothing Then
                        poiName = obj.ToString()
                    End If
                End Using

                'Delete POI
                Using cmd As New SqlCommand("DELETE FROM GeofencePoints WHERE ID=@ID", con)
                    cmd.Parameters.AddWithValue("@ID", id)
                    cmd.ExecuteNonQuery()
                End Using

            End Using

            LogHelper.WriteLog(Convert.ToInt32(Session("ID")), Session("UserName").ToString(), "Delete POI", "POI", Convert.ToInt32(id), "Location deleted: " & poiName)

            lblMsg.Text = "تم حذف الموقع بنجاح: " & poiName
            ClearForm()
            LoadGrid(txtSearch.Text.Trim())

        End If

    End Sub

    Protected Sub btnClear_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnClear.Click
        ClearForm()
    End Sub

    Private Sub ClearForm()

        txtID.Text = ""
        txtGeofenceName.Text = ""
        txtLongitude.Text = ""
        txtLatitude.Text = ""
        lblMsg.Text = ""

    End Sub
    Protected Sub btnImportKml_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnImportKml.Click

        lblKmlMsg.Text = ""
        lblKmlMsg.ForeColor = Drawing.Color.Red

        If Not fuKml.HasFile Then
            lblKmlMsg.Text = "يرجى اختيار ملف KML أولاً."
            Return
        End If

        If Path.GetExtension(fuKml.FileName).ToLower() <> ".kml" Then
            lblKmlMsg.Text = "يسمح فقط برفع ملفات KML."
            Return
        End If

        Dim insertedCount As Integer = 0
        Dim skippedCount As Integer = 0

        Try
            Dim kmlDoc As XDocument = XDocument.Load(fuKml.FileContent)

            Dim placemarks = kmlDoc.Descendants().
                Where(Function(x) x.Name.LocalName = "Placemark")

            Using con As New SqlConnection(cs)
                con.Open()

                For Each pm As XElement In placemarks

                    Dim originalName As String = GetKmlElementValue(pm, "name")
                    Dim geofenceName As String = CleanKmlName(originalName)

                    If String.IsNullOrWhiteSpace(geofenceName) Then
                        skippedCount += 1
                        Continue For
                    End If

                    Dim coordinateNodes = pm.Descendants().
                        Where(Function(x) x.Name.LocalName = "coordinates")

                    For Each coordinateNode As XElement In coordinateNodes

                        Dim coordinatesText As String = coordinateNode.Value.Trim()

                        Dim coordinatePoints() As String = coordinatesText.Split(
                            New Char() {" "c, ControlChars.Cr, ControlChars.Lf, ControlChars.Tab},
                            StringSplitOptions.RemoveEmptyEntries
                        )

                        For Each coordinatePoint As String In coordinatePoints

                            Dim parts() As String = coordinatePoint.Split(","c)

                            If parts.Length < 2 Then
                                skippedCount += 1
                                Continue For
                            End If

                            Dim longitude As Decimal
                            Dim latitude As Decimal

                            Dim validLongitude As Boolean = Decimal.TryParse(
                                parts(0).Trim(),
                                NumberStyles.Any,
                                CultureInfo.InvariantCulture,
                                longitude
                            )

                            Dim validLatitude As Boolean = Decimal.TryParse(
                                parts(1).Trim(),
                                NumberStyles.Any,
                                CultureInfo.InvariantCulture,
                                latitude
                            )

                            If Not validLongitude OrElse Not validLatitude Then
                                skippedCount += 1
                                Continue For
                            End If

                            'Avoid inserting the same POI coordinate more than once.
                            Dim checkSql As String =
                                "SELECT COUNT(*) FROM GeofencePoints " &
                                "WHERE GeofenceName = @GeofenceName " &
                                "AND Longitude = @Longitude " &
                                "AND Latitude = @Latitude"

                            Dim exists As Integer

                            Using checkCmd As New SqlCommand(checkSql, con)
                                checkCmd.Parameters.AddWithValue("@GeofenceName", geofenceName)
                                checkCmd.Parameters.AddWithValue("@Longitude", longitude)
                                checkCmd.Parameters.AddWithValue("@Latitude", latitude)

                                exists = Convert.ToInt32(checkCmd.ExecuteScalar())
                            End Using

                            If exists = 0 Then

                                Dim crewID As Integer = ExtractCrewID(originalName)

                                If crewID = 0 Then
                                    skippedCount += 1
                                    Continue For
                                End If

                                Dim insertSql As String =
                                    "INSERT INTO GeofencePoints (ID, GeofenceName, Longitude, Latitude) " &
                                    "VALUES (@ID, @GeofenceName, @Longitude, @Latitude)"

                                Using insertCmd As New SqlCommand(insertSql, con)
                                    insertCmd.Parameters.AddWithValue("@ID", crewID)
                                    insertCmd.Parameters.AddWithValue("@GeofenceName", geofenceName)
                                    insertCmd.Parameters.AddWithValue("@Longitude", longitude)
                                    insertCmd.Parameters.AddWithValue("@Latitude", latitude)
                                    insertCmd.ExecuteNonQuery()
                                End Using

                                insertedCount += 1

                            Else
                                skippedCount += 1
                            End If

                        Next

                    Next

                Next

            End Using

            lblKmlMsg.ForeColor = Drawing.Color.Green
            lblKmlMsg.Text = "تم استيراد " & insertedCount &
                             " نقطة بنجاح. تم تجاوز " & skippedCount &
                             " نقطة مكررة أو غير صالحة."

            LoadPOIs()

        Catch ex As Exception
            lblKmlMsg.ForeColor = Drawing.Color.Red
            lblKmlMsg.Text = "حدث خطأ أثناء قراءة ملف KML: " & ex.Message
        End Try

    End Sub
    Private Function ExtractCrewID(ByVal text As String) As Integer

        If String.IsNullOrWhiteSpace(text) Then
            Return 0
        End If

        Dim m As Match = Regex.Match(text, "\d{3,10}")

        If m.Success Then
            Return Convert.ToInt32(m.Value)
        End If

        Return 0

    End Function
    Private Sub LoadPOIs()

        Dim dt As New DataTable()

        Using con As New SqlConnection(cs)

            Dim sql As String =
                "SELECT ID, GeofenceName, Longitude, Latitude " &
                "FROM GeofencePoints " &
                "ORDER BY ID DESC"

            Using da As New SqlDataAdapter(sql, con)
                da.Fill(dt)
            End Using

        End Using

        gvPOI.DataSource = dt
        gvPOI.DataBind()

    End Sub
    Private Function GetKmlElementValue(ByVal parent As XElement, ByVal elementName As String) As String

        Dim el As XElement = parent.Elements().
            FirstOrDefault(Function(x) x.Name.LocalName = elementName)

        If el Is Nothing Then
            Return ""
        End If

        Return el.Value.Trim()

    End Function
    Protected Sub chkSelectPOI_CheckedChanged(ByVal sender As Object, ByVal e As EventArgs)

        Dim chk As CheckBox = TryCast(sender, CheckBox)

        If chk Is Nothing OrElse Not chk.Checked Then
            Return
        End If

        Dim row As GridViewRow = TryCast(chk.NamingContainer, GridViewRow)

        If row Is Nothing Then
            Return
        End If

        Dim lblID As Label = TryCast(row.FindControl("lblPOIID"), Label)
        Dim lblName As Label = TryCast(row.FindControl("lblPOIName"), Label)
        Dim lblLongitude As Label = TryCast(row.FindControl("lblLongitude"), Label)
        Dim lblLatitude As Label = TryCast(row.FindControl("lblLatitude"), Label)

        If lblID IsNot Nothing Then
            txtID.Text = lblID.Text.Trim()
        End If

        If lblName IsNot Nothing Then
            txtGeofenceName.Text = lblName.Text.Trim()
        End If

        If lblLongitude IsNot Nothing Then
            txtLongitude.Text = lblLongitude.Text.Trim()
        End If

        If lblLatitude IsNot Nothing Then
            txtLatitude.Text = lblLatitude.Text.Trim()
        End If

        For Each gridRow As GridViewRow In gvPOI.Rows

            If gridRow.RowIndex <> row.RowIndex Then

                Dim otherChk As CheckBox = TryCast(
                    gridRow.FindControl("chkSelectPOI"), 
                    CheckBox
                )

                If otherChk IsNot Nothing Then
                    otherChk.Checked = False
                End If

            End If

        Next

    End Sub

    Private Function CleanKmlName(ByVal originalName As String) As String

        If String.IsNullOrWhiteSpace(originalName) Then
            Return ""
        End If

        'Example: 24363/انتونيلا/السابع becomes انتونيلا/السابع
        Dim result As String = Regex.Replace(
            originalName.Trim(),
            "^\s*\d{3,10}\s*[/\-\|]*\s*",
            ""
        )

        Return result.Trim()

    End Function

    Protected Sub btnDeleteSelected_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDeleteSelected.Click
        Dim deletedCount As Integer = 0

        Using con As New SqlConnection(cs)
            con.Open()

            For Each row As GridViewRow In gvPOI.Rows

                If row.RowType = DataControlRowType.DataRow Then

                    Dim chk As CheckBox = TryCast(row.FindControl("chkSelectPOI"), CheckBox)

                    If chk IsNot Nothing AndAlso chk.Checked Then

                        Dim poiID As Integer = Convert.ToInt32(row.Cells(1).Text)

                        Dim sql As String = "DELETE FROM GeofencePoints WHERE ID = @ID"

                        Using cmd As New SqlCommand(sql, con)
                            cmd.Parameters.AddWithValue("@ID", poiID)
                            deletedCount += cmd.ExecuteNonQuery()
                        End Using

                    End If

                End If

            Next

        End Using

        If deletedCount > 0 Then
            lblMsg.ForeColor = Drawing.Color.Green
            lblMsg.Text = "تم حذف " & deletedCount & " موقع بنجاح."
        Else
            lblMsg.ForeColor = Drawing.Color.Red
            lblMsg.Text = "لم يتم تحديد أي موقع للحذف."
        End If

        LoadPOIs()
    End Sub
End Class