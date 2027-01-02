<%@ Page Language="VB"
AutoEventWireup="false"
CodeFile="CrewPOI.aspx.vb"
Inherits="CrewPOI"
%>

<!DOCTYPE html>
<html dir="rtl" lang="ar">
<head id="Head1" runat="server" AutoEventWireup="false">
    <meta charset="utf-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <title>إدارة نقاط المواقع</title>

    <link rel="stylesheet" href="https://unpkg.com/leaflet/dist/leaflet.css" />
    <script src="https://unpkg.com/leaflet/dist/leaflet.js"></script>

    <script>

        function toggleAllPOIs(source) {

            var grid = document.getElementById("<%= gvPOI.ClientID %>");

            if (grid === null) {
                return;
            }

            var checkboxes = grid.querySelectorAll("input[type='checkbox']");

            for (var i = 0; i < checkboxes.length; i++) {

                if (checkboxes[i] !== source) {
                    checkboxes[i].checked = source.checked;
                }

            }

        }
        var selectMapObj = null;
        var selectMarker = null;

        function openSelectMap() {
            document.getElementById("mapPopup").style.display = "block";

            setTimeout(function () {
                if (selectMapObj === null) {
                    selectMapObj = L.map('selectMap').setView([31.9539, 35.9106], 11);

                    L.tileLayer(
    'https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}',
    {
        maxZoom: 19,
        attribution: '&copy; Esri'
    }
).addTo(selectMapObj);

                    selectMapObj.on('click', function (e) {
                        var lat = e.latlng.lat.toFixed(8);
                        var lng = e.latlng.lng.toFixed(8);

                        document.getElementById("<%= txtLatitude.ClientID %>").value = lat;
                        document.getElementById("<%= txtLongitude.ClientID %>").value = lng;

                        if (selectMarker !== null) {
                            selectMapObj.removeLayer(selectMarker);
                        }

                        var poiName = document.getElementById("<%= txtGeofenceName.ClientID %>").value;

                        if (poiName === "") {
                            poiName = "موقع جديد";
                        }

                        selectMarker = L.marker([lat, lng]).addTo(selectMapObj)
    .bindTooltip(poiName, {
        permanent: true,
        direction: "top",
        offset: [0, -10],
        className: "poiLabel"
    })
    .bindPopup(
        "<b>" + poiName + "</b><br>" +
        "Lat: " + lat + "<br>" +
        "Lng: " + lng
    )
    .openPopup();
                    });
                }

                selectMapObj.invalidateSize(true);

                var currentLat = document.getElementById("<%= txtLatitude.ClientID %>").value;
                var currentLng = document.getElementById("<%= txtLongitude.ClientID %>").value;

                if (currentLat !== "" && currentLng !== "") {
                    selectMapObj.setView([currentLat, currentLng], 15);

                    if (selectMarker !== null) {
                        selectMapObj.removeLayer(selectMarker);
                    }

                    selectMarker = L.marker([currentLat, currentLng]).addTo(selectMapObj);
                }

            }, 400);
        }

        function closeSelectMap() {
            document.getElementById("mapPopup").style.display = "none";
        }
    </script>

    <style>
        .poiLabel{
    background:white;
    border:1px solid #7f0000;
    color:#7f0000;
    font-weight:bold;
    padding:3px 7px;
    border-radius:5px;
    direction:rtl;
    text-align:center;
}
        body{font-family:Tahoma;background:#f4f5f7;margin:0}
        .wrap{max-width:1100px;margin:20px auto;background:white;padding:20px;border-radius:12px}
        .title{font-size:22px;font-weight:bold;color:#7f0000;margin-bottom:15px}
        .grid{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin-bottom:15px}
        .inp{padding:8px;border:1px solid #ccc;border-radius:6px;width:100%;text-align:center;box-sizing:border-box}
        .btn{padding:8px 18px;border:0;border-radius:8px;cursor:pointer;font-weight:bold;margin:3px}
        .save{background:#7f0000;color:white}
        .clear{background:#777;color:white}
        .search{background:#004b7f;color:white}
        .import{background:#1f7a1f;color:white}
        .gv{width:100%;border-collapse:collapse;margin-top:15px}
        .gv th{background:#7f0000;color:white;padding:8px}
        .gv td{border:1px solid #ddd;padding:6px;text-align:center}
        .msg{font-weight:bold;color:green;margin:10px 0;display:block}
        .searchBox,.importBox{background:#fafafa;border:1px solid #ddd;padding:12px;border-radius:10px;margin-bottom:15px}
        .importTitle{font-weight:bold;color:#1f7a1f;margin-bottom:8px}
        .mapPopup{position:fixed;top:0;left:0;width:100%;height:100%;background:rgba(0,0,0,.65);z-index:999999;}
        .mapBox{width:95%;height:90%;margin:25px auto;background:white;border-radius:10px;padding:10px;position:relative;}
        #selectMap{width:100%;height:100%;}
        .closeMap{position:absolute;right:15px;top:10px;z-index:999999;color:red;font-weight:bold;text-decoration:none;background:white;padding:6px 10px;border-radius:6px;}
        .mapTitle{position:absolute;top:10px;right:110px;z-index:999999;background:white;padding:6px 12px;border-radius:6px;font-weight:bold;color:#7f0000;}
    </style>
<link rel="stylesheet" href="css/tms-unified.css" />
<script src="js/tms-i18n.js"></script>
</head>

<body>
<form id="form1" runat="server" enctype="multipart/form-data">

<div id="mapPopup" class="mapPopup" style="display:none;">
    <div class="mapBox">
        <a href="javascript:void(0)" class="closeMap" onclick="closeSelectMap()">✖ إغلاق</a>
        <div class="mapTitle">اضغط على الخريطة لاختيار الموقع</div>
        <div id="selectMap"></div>
    </div>
</div>

<div class="wrap">

    <div class="title tms-hide-tab-header">إدارة نقاط المواقع الجغرافية</div>

    <div class="searchBox">
        <asp:TextBox ID="txtSearch" runat="server" CssClass="inp" placeholder="بحث بالرقم أو اسم الموقع"></asp:TextBox>
        <asp:Button ID="btnSearch" runat="server" Text="بحث" CssClass="btn search" />
        <asp:Button ID="btnShowAll" runat="server" Text="عرض الكل" CssClass="btn clear" />
    </div>

    <div class="importBox">
        <div class="importTitle">استيراد المواقع من ملف KML</div>

        <asp:FileUpload ID="fuKml" runat="server" CssClass="inp" />
        <asp:Button ID="btnImportKml" runat="server"
    Text="استيراد ملف KML"
    CssClass="btn import"
    OnClick="btnImportKml_Click" />

        <asp:Label ID="lblKmlMsg" runat="server" CssClass="msg"></asp:Label>
    </div>

    <div class="grid">
        <asp:TextBox ID="txtID" runat="server" CssClass="inp" placeholder="الرقم"></asp:TextBox>
        <asp:TextBox ID="txtGeofenceName" runat="server" CssClass="inp" placeholder="اسم الموقع"></asp:TextBox>
        <asp:TextBox ID="txtLongitude" runat="server" CssClass="inp" placeholder="خط الطول"></asp:TextBox>
        <asp:TextBox ID="txtLatitude" runat="server" CssClass="inp" placeholder="خط العرض"></asp:TextBox>
        <asp:Button ID="btnOpenMap" runat="server" Text="اختيار من الخريطة" CssClass="btn search" OnClientClick="openSelectMap(); return false;" />
    </div>

    <asp:Button ID="btnSave" runat="server" Text="حفظ / تعديل" CssClass="btn save" />
    <asp:Button ID="btnClear" runat="server" Text="تفريغ" CssClass="btn clear" />

    <asp:Label ID="lblMsg" runat="server" CssClass="msg"></asp:Label>
    <asp:Button ID="btnDeleteSelected" runat="server"
    Text="حذف المحدد"
    CssClass="btn clear"
    OnClick="btnDeleteSelected_Click"
    OnClientClick="return confirm('هل أنت متأكد من حذف جميع المواقع المحددة؟');" />
    <asp:GridView ID="gvPOI" runat="server"
    AutoGenerateColumns="False"
    CssClass="gv"
    DataKeyNames="ID"
    OnRowCommand="gvPOI_RowCommand">

    <Columns>

        <asp:TemplateField HeaderText="تحديد">
            <HeaderTemplate>
                <input type="checkbox" id="chkSelectAll"
                    onclick="toggleAllPOIs(this);" />
                <br />
                الكل
            </HeaderTemplate>

            <ItemTemplate>
                <asp:CheckBox ID="chkSelectPOI" runat="server"
                    AutoPostBack="true"
                    OnCheckedChanged="chkSelectPOI_CheckedChanged" />
            </ItemTemplate>
        </asp:TemplateField>

        <asp:TemplateField HeaderText="الرقم">
            <ItemTemplate>
                <asp:Label ID="lblPOIID" runat="server"
                    Text='<%# Eval("ID") %>'></asp:Label>
            </ItemTemplate>
        </asp:TemplateField>

        <asp:TemplateField HeaderText="اسم الموقع">
            <ItemTemplate>
                <asp:Label ID="lblPOIName" runat="server"
                    Text='<%# Eval("GeofenceName") %>'></asp:Label>
            </ItemTemplate>
        </asp:TemplateField>

        <asp:TemplateField HeaderText="خط الطول">
            <ItemTemplate>
                <asp:Label ID="lblLongitude" runat="server"
                    Text='<%# Eval("Longitude") %>'></asp:Label>
            </ItemTemplate>
        </asp:TemplateField>

        <asp:TemplateField HeaderText="خط العرض">
            <ItemTemplate>
                <asp:Label ID="lblLatitude" runat="server"
                    Text='<%# Eval("Latitude") %>'></asp:Label>
            </ItemTemplate>
        </asp:TemplateField>

        <asp:ButtonField Text="حذف" CommandName="DeletePOI" />

    </Columns>

</asp:GridView>

</div>

</form>
</body>
</html>