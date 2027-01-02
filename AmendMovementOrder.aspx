<%@ Page Language="VB" AutoEventWireup="false" CodeFile="AmendMovementOrder.aspx.vb" Inherits="AmendMovementOrder" %>

<!DOCTYPE html>
<html dir="rtl" lang="ar">
<head id="Head1" runat="server">
    <meta charset="utf-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <title>تعديل بيانات أمر حركة</title>
<script src="https://ajax.googleapis.com/ajax/libs/jquery/1.12.4/jquery.min.js"></script>
<script src="https://ajax.googleapis.com/ajax/libs/jqueryui/1.12.1/jquery-ui.min.js"></script>
<link rel="stylesheet" href="https://ajax.googleapis.com/ajax/libs/jqueryui/1.12.1/themes/smoothness/jquery-ui.css" />
    <script src="js/Timepicker.js"></script>
    <link rel="stylesheet" href="css/timepicker-addon.css" />

    <style type="text/css">
        .route-pickup-label {
    border-color: #16833c !important;
    color: #0b5c27 !important;
}

.route-arrival-label {
    border-color: #c62828 !important;
    color: #9b1515 !important;
}
        
        .route-start-button {
    border: 1px solid #7f0000;
    border-radius: 999px;
    padding: 7px 14px;
    background: #fff;
    color: #7f0000;
    font-family: Tahoma;
    font-weight: bold;
    cursor: pointer;
}

.route-start-button:hover {
    background: #f7eaea;
}

.route-start-button.active {
    background: #7f0000;
    color: #fff;
}
        /* =========================
   ROUTE MAP
========================= */
.route-start-marker {
    width: 38px;
    height: 38px;
    border-radius: 50%;
    background: #1565c0;
    color: #fff;
    border: 3px solid #fff;
    box-shadow: 0 2px 8px rgba(0,0,0,.45);
    display: flex;
    align-items: center;
    justify-content: center;
    font-family: Tahoma;
    font-size: 15px;
    font-weight: bold;
}

.route-poi-label {
    background: rgba(255, 255, 255, 0.95) !important;
    border: 1px solid #7f0000 !important;
    border-radius: 5px !important;
    color: #222 !important;
    font-family: Tahoma !important;
    font-size: 12px !important;
    font-weight: bold !important;
    padding: 3px 6px !important;
    box-shadow: 0 1px 4px rgba(0, 0, 0, 0.25) !important;
    direction: rtl !important;
    white-space: nowrap !important;
    margin: 0 !important;
}

.route-poi-label:before {
    display: none !important;
}

.route-pickup-label {
    border-color: #16833c !important;
    color: #0b5c27 !important;
}

.route-arrival-label {
    border-color: #c62828 !important;
    color: #9b1515 !important;
}

.route-start-label {
    border-color: #1565c0 !important;
    color: #0d47a1 !important;
}

.route-map-overlay {
    position: fixed;
    top: 0;
    right: 0;
    bottom: 0;
    left: 0;
    z-index: 1000000;
    display: flex;
    align-items: center;
    justify-content: center;
    padding: 15px;
    background: rgba(0, 0, 0, .55);
}

.route-map-card {
    width: 1200px;
    max-width: 98vw;
    height: 90vh;
    background: #fff;
    border-radius: 14px;
    overflow: hidden;
    display: flex;
    flex-direction: column;
    box-shadow: 0 15px 50px rgba(0,0,0,.35);
}

.route-map-header {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    padding: 10px 14px;
    border-bottom: 1px solid #ddd;
    background: #fff;
}

.route-map-title {
    color: #7f0000;
    font-size: 18px;
    font-weight: 900;
}

.route-map-actions {
    display: flex;
    gap: 8px;
    align-items: center;
}

.route-map-close {
    border: 0;
    border-radius: 999px;
    padding: 7px 15px;
    background: #7f0000;
    color: #fff;
    font-family: Tahoma;
    font-weight: bold;
    cursor: pointer;
}

.route-map-body {
    position: relative;
    flex: 1;
    min-height: 0;
}

#movementRouteMap {
    width: 100%;
    height: 100%;
    min-height: 550px;
}

.route-summary {
    padding: 8px 14px;
    border-bottom: 1px solid #ddd;
    background: #f7f7f7;
    font-size: 13px;
    font-weight: bold;
}

.route-error {
    color: #b71c1c;
}

.route-success {
    color: #1b5e20;
}

/* Numbered map markers */
.route-number-marker {
    border: 0 !important;
    background: transparent !important;
}

.route-marker-number {
    width: 32px;
    height: 32px;
    border-radius: 50%;
    color: #fff;
    border: 3px solid #fff;
    box-shadow: 0 2px 7px rgba(0,0,0,.45);
    display: flex;
    align-items: center;
    justify-content: center;
    font-family: Tahoma;
    font-size: 13px;
    font-weight: 900;
}

.route-marker-pickup {
    background: #16833c;
}

.route-marker-arrival {
    background: #c62828;
}

.route-popup {
    min-width: 220px;
    direction: rtl;
    text-align: right;
    font-family: Tahoma;
    line-height: 1.8;
}

.route-popup-title {
    color: #7f0000;
    font-weight: 900;
}

/* Keep routing instructions from taking map space */
.leaflet-routing-container {
    max-height: 280px;
    overflow: auto;
    font-family: Tahoma;
    font-size: 11px;
}

@media (max-width:800px) {
    .route-map-card {
        width: 100%;
        height: 95vh;
    }

    .leaflet-routing-container {
        display: none;
    }
}
@media print {
    .route-map-overlay,
    .route-map-button {
        display: none !important;
    }
}
       .drag-handle{
    width:20px;
    text-align:center;
    cursor:move;
    color:#7f0000;
    font-size:16px;
    font-weight:bold;
    user-select:none;
}

.row-placeholder{
    height:42px;
    background:#fff3f3;
    border:2px dashed #7f0000;
}

.drag-row td{
    background:#fff;
}
        
        .printRow2{
display:flex;
gap:10px;
width:100%;
align-items:flex-start;
}
.cardHalf{ width:100%; }
        
        /* ========== SCREEN ========== */
.twoTables{
display:flex;
flex-direction:row;
gap:14px;
width:100%;
align-items:flex-start;
}


.sub-card{
width:50%;
}


  /* ====== HEADER ====== */
     .page-header{
margin-bottom:12px;
}


.page-header-row{
display:flex;
justify-content:space-between;
align-items:center;
}


/* العنوان */
.page-title{
font-size:22px;
font-weight:800;
color:#7f0000;
}


/* رقم أمر الحركة */
.order-number{
display:flex;
align-items:center;
gap:10px;
font-size:15px;
}


.order-number-label{
color:#555;
font-weight:600;
}


/* الدائرة */
.order-number-value{
min-width:48px;
height:32px;
padding:0 14px;
display:flex;
align-items:center;
justify-content:center;
background:#fff;
border:1px solid #ddd;
border-radius:999px;
font-weight:800;
color:#7f0000;
box-shadow:0 1px 3px rgba(0,0,0,.08);
}
@media print{

  /* ================= PAGE SETUP ================= */

  .drag-col{
      display:none !important;
  }

  @page{
      size:A4 portrait;
      margin:1mm;
  }

  html, body{
      background:#fff !important;
      -webkit-print-color-adjust:exact !important;
      print-color-adjust:exact !important;
      font-family:Tahoma !important;
      height:auto !important;
  }

  /* ================= HIDE NON PRINT ================= */

  .noPrint{
      display:none !important;
  }

  /* ================= LAYOUT ================= */

  .printRow2,
  .twoTables,
  .print-two-columns{
      display:flex !important;
      flex-direction:row !important;
      flex-wrap:nowrap !important;
      gap:6px !important;
      width:100% !important;
      break-inside:avoid !important;
      page-break-inside:avoid !important;
  }

  .cardHalf{
      width:100% !important;
  }

  /* ================= CARDS ================= */

  .card{
      border:1px solid #ddd !important;
      box-shadow:none !important;
      margin-bottom:6px !important;
      padding:8px 10px !important;
      break-inside:avoid !important;
      page-break-inside:avoid !important;
  }

  .sub-card{
      border:1px solid #e0e0e0 !important;
      padding:6px !important;
      break-inside:avoid !important;
      page-break-inside:avoid !important;
  }

  /* ================= TITLES ================= */

  .page-header{
      margin-bottom:6px !important;
  }

  .page-title{
      font-size:18px !important;
      font-weight:900 !important;
  }

  .card-title,
  .title,
  .sub-card-title{
      font-size:16px !important;
      font-weight:900 !important;
      margin:0 0 4px 0 !important;
      padding:0 !important;
  }

  /* ================= TABLES ================= */

  table.trip,
  .trip-table{
      width:100% !important;
      border-collapse:collapse !important;
      table-layout:auto !important;
      font-size:16px !important;
      font-weight:900 !important;
  }

  table.trip th,
  table.trip td,
  .trip-table th,
  .trip-table td{
  padding:3px 3px !important;
       border:1px solid #e0e0e0 !important;
            vertical-align:top !important;
  }

  /* TABLE HEADER */

  table.trip th,
  .trip-table th{
      background:#7f0000 !important;
      color:#fff !important;
      white-space:nowrap !important;
      font-weight:900 !important;
      text-align:center !important;
  }


  /* ================= INPUTS ================= */

  .asp-input,
  .asp-input1{
     
      box-sizing:border-box !important;
      font-size:13px !important;
      font-weight:900 !important;
      padding:3px 5px !important;
      line-height:15px !important;
      min-height:22px !important;
      height:auto !important;
      border-radius:6px !important;
      border:1px solid #999 !important;
      background:#fff !important;
  }

  /* DATE/TIME RTL FIX */

  input[placeholder*="yyyy"],
  input[placeholder*="HH"],
  input[placeholder*="mm"],
  .date-center,
  .time-center{
      direction:ltr !important;
      unicode-bidi:plaintext !important;
      text-align:right !important;
      font-weight:700 !important;
  }


 
  /* ================= ID COLUMN  ================= */

table.trip th:nth-child(2),
.trip-table td:nth-child(2){
   width:7ch !important;
    min-width:7ch !important;
    max-width:7ch !important;
}

  /* ================= TEXT WRAPPING ================= */



  /* ADDRESS COLUMN */

  table.trip td:nth-child(4),
  .trip-table td:nth-child(4){
      white-space:normal !important;
      overflow-wrap:anywhere !important;
      word-break:break-word !important;
  }

  /* ================= PAGE BREAK CONTROL ================= */

  table,
  tr,
  td,
  th,
  .card,
  .sub-card{
      break-inside:avoid !important;
      page-break-inside:avoid !important;
  }

}
        
        *{box-sizing:border-box}
        body{font-family:Tahoma;background:#f4f5f7;margin:0}
        .wrap{max-width:1100px;margin:16px auto;padding:0 12px}

        .pageTitle{display:flex;justify-content:flex-end;align-items:center;gap:12px;margin-bottom:10px}
        .pageTitle h1{margin:0;color:#7f0000;font-size:26px;font-weight:800}
        .pill{background:#fff;border:1px solid #e6e6e6;border-radius:999px;padding:8px 14px;min-width:190px;display:flex;gap:8px;align-items:center;justify-content:center}
        .pill .lbl{color:#555;font-size:13px}
        .pill .num{color:#7f0000;font-weight:800}

        .card{background:#fff;border:1px solid #e6e6e6;border-radius:14px;padding:14px;margin-bottom:12px}
        .title{font-size:18px;font-weight:800;color:#7f0000;margin:0 0 10px 0;text-align:right}
        label{font-size:12px;color:#666;display:block;margin-bottom:4px}

        .grid{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:10px}
        .grid-2{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:10px}
        .grid-3{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:10px}
        @media(max-width:900px){.grid,.grid-2,.grid-3{grid-template-columns:1fr}}

        .inp,.asp-input{
            width:100%;padding:9px 10px;border:1px solid #d0d0d0;border-radius:10px;font-size:13px
        }
        .asp-input{padding:6px 8px;border-radius:8px}
        .asp-input[disabled]{background:#f3f3f3}

        .btn{border:0;border-radius:999px;padding:8px 16px;cursor:pointer;font-weight:800}
        .btn-primary{background:#7f0000;color:#fff}
        .btn-secondary{background:#fff;border:1px solid #d0d0d0}
        .msg{font-weight:800;margin-top:8px;display:block}

        .gv{width:100%;border-collapse:collapse;font-size:13px}
        .gv th{background:#7f0000;color:#fff;padding:8px;text-align:center}
        .gv td{border:1px solid #eee;padding:6px}

        .twoTables{display:flex;gap:16px}
        .sub-card{background:#fafafa;border:1px solid #e0e0e0;border-radius:12px;padding:12px;width:50%}
        .sub-card-title{font-size:15px;font-weight:800;color:#7f0000;text-align:center;margin-bottom:8px}
        @media(max-width:900px){.twoTables{flex-direction:column}.sub-card{width:100%}}

        table.trip{width:100%;border-collapse:collapse;font-size:12px}
        table.trip th{background:#7f0000;color:#fff;padding:6px;text-align:center;white-space:nowrap}
        table.trip td{border:1px solid #e0e0e0;padding:4px}

        .footerBar{display:flex;justify-content:flex-end;gap:10px;align-items:center}
        .save-bar{background:#000;animation:indeterminate 1.2s infinite linear}
        @keyframes indeterminate{
            0%{transform:translateX(-100%);width:30%}
            50%{width:55%}
            100%{transform:translateX(300%);width:30%}
        }
        
.gv img{
max-width:14px !important;
max-height:14px !important;
width:14px !important;
height:14px !important;
object-fit:contain;
}
          .style1
        {
          width:105px !important;
    
        }
        .style3
        {
            width: 280px;
        }
        .style4
        {
            width: 380px;
        }
        .style5
        {
            width: 80px;
        }
        
        
        
        .popupOverlay{
  position:fixed;
  inset:0;
  background:rgba(0,0,0,.35);
  display:flex;
  align-items:center;
  justify-content:center;
  z-index:999999;
}

.popupCard{
  width:980px;
  max-width:95vw;
  max-height:85vh;
  overflow:auto;
  background:#fff;
  border:1px solid #ddd;
  border-radius:14px;
  padding:12px;
  box-shadow:0 10px 30px rgba(0,0,0,.25);
}

.popupHeader{
  display:flex;
  align-items:center;
  justify-content:space-between;
  gap:10px;
  margin-bottom:10px;
}

.popupTitle{
  font-weight:800;
  color:#7f0000;
  font-size:16px;
}

.popupClose{
  font-size:16px;
  color:#c62828;
  text-decoration:none;
  padding:2px 8px;
  border-radius:8px;
}
.popupClose:hover{ background:#f3f3f3; }
      
    </style>

<script type="text/javascript">
    // MAP FUNCTIONS


    var movementRouteMap = null;
    var movementRoutingControl = null;

    var movementRouteMarkers = [];
    var movementRouteWaypoints = [];

    var pickupRoutePoints = [];
    var arrivalRoutePoints = [];

    var routeStartMarker = null;
    var selectedRouteStart = "";


    /* =====================================================
    INITIALIZE MAP
    ===================================================== */
    function LoadCrewMap() {

        var mapElement =
        document.getElementById(
            "movementRouteMap"
        );

        if (!mapElement) {
            alert("movementRouteMap not found");
            return;
        }

        if (typeof L === "undefined") {
            alert("Leaflet library not loaded");
            return;
        }

        if (movementRouteMap !== null) {

            try {
                movementRouteMap.remove();
            }
            catch (e) {
            }

            movementRouteMap = null;
        }

        movementRoutingControl = null;
        movementRouteMarkers = [];
        movementRouteWaypoints = [];

        pickupRoutePoints = [];
        arrivalRoutePoints = [];

        routeStartMarker = null;
        selectedRouteStart = "";

        movementRouteMap =
        L.map(
            "movementRouteMap",
            {
                zoomControl: true
            }
        );

        var streetLayer =
        L.tileLayer(
            "https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png",
            {
                maxZoom: 19,
                attribution:
                    "&copy; OpenStreetMap contributors"
            }
        );

        var satelliteLayer =
        L.tileLayer(
            "https://server.arcgisonline.com/ArcGIS/rest/services/" +
            "World_Imagery/MapServer/tile/{z}/{y}/{x}",
            {
                maxZoom: 20,
                attribution:
                    "Esri World Imagery"
            }
        );

        streetLayer.addTo(
        movementRouteMap
    );

        L.control.layers(
        {
            "الخريطة": streetLayer,
            "الأقمار الصناعية":
                satelliteLayer
        }
    ).addTo(
        movementRouteMap
    );

        movementRouteMap.setView(
        [31.9539, 35.9106],
        11
    );

        window.setTimeout(
        function () {

            movementRouteMap.invalidateSize();

        },
        300
    );

        var summary =
        document.getElementById(
            "routeSummary"
        );

        if (summary) {

            summary.innerHTML =
            "تم فتح الخريطة، اختر نقطة البداية.";
        }
    }


    /* =====================================================
    HTML ENCODE
    ===================================================== */
    function routeHtmlEncode(value) {

        return $("<div/>")
        .text(value || "")
        .html();
    }


    /* =====================================================
    ADD CREW POI
    ===================================================== */
    function AddCrew(
    crewID,
    crewName,
    poiName,
    latitude,
    longitude,
    crewType,
    crewArea
) {

        if (movementRouteMap === null) {
            return;
        }

        var lat =
        parseFloat(latitude);

        var lon =
        parseFloat(longitude);

        if (
        isNaN(lat) ||
        isNaN(lon)
    ) {
            return;
        }

        crewType =
        String(
            crewType || ""
        ).toUpperCase();

        var point = {

            CrewID: crewID,
            CrewName: crewName,
            PoiName: poiName,

            Latitude: lat,
            Longitude: lon,

            LatLng:
            L.latLng(
                lat,
                lon
            ),

            CrewType:
            crewType,
            CrewArea: Number(crewArea) === 2 ? 2 : 1,

            Distance: 0,
            Marker: null
        };

        if (
        crewType === "PICKUP"
    ) {

            pickupRoutePoints.push(
            point
        );

        }
        else {

            arrivalRoutePoints.push(
            point
        );
        }

        var temporaryNumber =
        pickupRoutePoints.length +
        arrivalRoutePoints.length;

        var routeTitle =
        crewType === "PICKUP"
            ? "صعود"
            : "نزول";

        var markerClass =
        crewType === "PICKUP"
            ? "route-marker-pickup"
            : "route-marker-arrival";

        var marker =
        L.marker(
            point.LatLng,
            {
                icon:
                    createRouteIcon(
                        temporaryNumber,
                        markerClass
                    )
            }
        );

        marker.bindPopup(
        buildPopup(
            point,
            temporaryNumber,
            routeTitle
        )
    );

        marker.bindTooltip(
    routeTitle +
    " - " +
    poiName,
    {
        permanent: true,
        direction: "right",
        offset: [10, 0],
        className: "route-poi-label",
        opacity: 1
    }
);

        marker.addTo(
        movementRouteMap
    );

        point.Marker =
        marker;

        movementRouteMarkers.push(
        marker
    );

        fitCrewPoints();
    }


    /* =====================================================
    MARKER ICON
    ===================================================== */
    function createRouteIcon(
    number,
    markerClass
) {

        return L.divIcon({

            className:
            "route-number-marker",

            html:
            "<div class='route-marker-number " +
            markerClass +
            "'>" +
            number +
            "</div>",

            iconSize:
            [32, 32],

            iconAnchor:
            [16, 16],

            popupAnchor:
            [0, -18]
        });
    }


    /* =====================================================
    POPUP
    ===================================================== */
    function buildPopup(
    point,
    sequence,
    routeTitle
) {

        return (
        "<div class='route-popup'>" +

            "<div class='route-popup-title'>" +
                sequence +
                " - " +
                routeTitle +
            "</div>" +

            "<div><strong>النوع:</strong> " +
                routeTitle +
            "</div>" +

            "<div><strong>الرقم:</strong> " +
                routeHtmlEncode(
                    point.CrewID
                ) +
            "</div>" +

            "<div><strong>الاسم:</strong> " +
                routeHtmlEncode(
                    point.CrewName
                ) +
            "</div>" +

            "<div><strong>الموقع:</strong> " +
                routeHtmlEncode(
                    point.PoiName
                ) +
            "</div>" +

        "</div>"
    );
    }


    /* =====================================================
    FIT ALL CREW POIS BEFORE START SELECTION
    ===================================================== */
    function fitCrewPoints() {

        var allPoints =
        pickupRoutePoints.concat(
            arrivalRoutePoints
        );

        if (
        allPoints.length === 0
    ) {
            return;
        }

        var bounds = [];

        for (
        var i = 0;
        i < allPoints.length;
        i++
    ) {

            bounds.push(
            allPoints[i].LatLng
        );
        }

        movementRouteMap.fitBounds(
        L.latLngBounds(
            bounds
        ),
        {
            padding: [50, 50],
            maxZoom: 15
        }
    );
    }


    /* =====================================================
    SELECT START
    ===================================================== */
    function selectRouteStart(
    startType
) {

        if (
        movementRouteMap === null
    ) {
            return;
        }

        selectedRouteStart =
        startType;

        $(".route-start-button")
        .removeClass("active");

        var startName;
        var startLatitude;
        var startLongitude;

        if (
        startType ===
        "CITY_TERMINAL"
    ) {

            $(".route-start-button")
            .eq(1)
            .addClass("active");

            startName =
            "مبنى المدينة";

            /*
            * Replace with your exact
            * City Terminal coordinates.
            */
            startLatitude =
            31.957180248018982;

            startLongitude =
            35.85646541617446;

        }
        else {

            $(".route-start-button")
            .eq(0)
            .addClass("active");

            startName =
            "المطار";

            /*
            * Queen Alia Airport area.
            * Replace with your exact point.
            */
            startLatitude =
            31.717886505070354;

            startLongitude =
            35.968139619793966;
        }

        // Show only the crew assigned to the selected office.
        var activeArea = startType === 'CITY_TERMINAL' ? 2 : 1;
        pickupRoutePoints.concat(arrivalRoutePoints).forEach(function (point) {
            if (!point.Marker) return;
            if (point.CrewArea === activeArea) {
                if (!movementRouteMap.hasLayer(point.Marker)) point.Marker.addTo(movementRouteMap);
            } else if (movementRouteMap.hasLayer(point.Marker)) {
                movementRouteMap.removeLayer(point.Marker);
            }
        });

        addOrUpdateStartMarker(
        startName,
        startLatitude,
        startLongitude
    );

        calculateAndSortPoints(
        startLatitude,
        startLongitude
    );

        buildMovementWaypoints(
        startLatitude,
        startLongitude
    );

        drawCrewRoute();
    }


    /* =====================================================
    START MARKER
    ===================================================== */
    function addOrUpdateStartMarker(
    pointName,
    latitude,
    longitude
) {

        var latLng =
        L.latLng(
            latitude,
            longitude
        );

        if (
        routeStartMarker !== null
    ) {

            try {

                movementRouteMap.removeLayer(
                routeStartMarker
            );

            }
            catch (e) {
            }

            routeStartMarker = null;
        }

        var startIcon =
        L.divIcon({

            className:
                "route-number-marker",

            html:
                "<div class='route-start-marker'>" +
                "S" +
                "</div>",

            iconSize:
                [38, 38],

            iconAnchor:
                [19, 19],

            popupAnchor:
                [0, -20]
        });

        routeStartMarker =
        L.marker(
            latLng,
            {
                icon: startIcon,
                zIndexOffset: 1000
            }
        );

        routeStartMarker.bindPopup(
        "<div class='route-popup'>" +
            "<div class='route-popup-title'>" +
                "نقطة البداية" +
            "</div>" +
            "<div>" +
                routeHtmlEncode(
                    pointName
                ) +
            "</div>" +
        "</div>"
    );

        routeStartMarker.bindTooltip(
    pointName,
    {
        permanent: true,
        direction: "right",
        offset: [12, 0],
        className: "route-poi-label route-start-label",
        opacity: 1
    }
);

        routeStartMarker.addTo(
        movementRouteMap
    );
    }


    /* =====================================================
    DISTANCE
    ===================================================== */
    function calculateDistanceKm(
    latitude1,
    longitude1,
    latitude2,
    longitude2
) {

        var earthRadiusKm =
        6371;

        var latitudeDifference =
        degreesToRadians(
            latitude2 -
            latitude1
        );

        var longitudeDifference =
        degreesToRadians(
            longitude2 -
            longitude1
        );

        var firstLatitude =
        degreesToRadians(
            latitude1
        );

        var secondLatitude =
        degreesToRadians(
            latitude2
        );

        var a =
        Math.sin(
            latitudeDifference / 2
        ) *
        Math.sin(
            latitudeDifference / 2
        ) +

        Math.cos(
            firstLatitude
        ) *
        Math.cos(
            secondLatitude
        ) *

        Math.sin(
            longitudeDifference / 2
        ) *
        Math.sin(
            longitudeDifference / 2
        );

        var c =
        2 *
        Math.atan2(
            Math.sqrt(a),
            Math.sqrt(1 - a)
        );

        return earthRadiusKm * c;
    }


    function degreesToRadians(
    degrees
) {

        return degrees *
        Math.PI /
        180;
    }


    /* =====================================================
    SORT
    ===================================================== */
    function calculateAndSortPoints(
    startLatitude,
    startLongitude
) {

        var i;

        for (
        i = 0;
        i < arrivalRoutePoints.length;
        i++
    ) {

            arrivalRoutePoints[i].Distance =
            calculateDistanceKm(
                startLatitude,
                startLongitude,
                arrivalRoutePoints[i].Latitude,
                arrivalRoutePoints[i].Longitude
            );
        }

        for (
        i = 0;
        i < pickupRoutePoints.length;
        i++
    ) {

            pickupRoutePoints[i].Distance =
            calculateDistanceKm(
                startLatitude,
                startLongitude,
                pickupRoutePoints[i].Latitude,
                pickupRoutePoints[i].Longitude
            );
        }

        /*
        * Drop-off priority:
        * nearest to farthest.
        */
        arrivalRoutePoints.sort(
        function (a, b) {
            return a.Distance -
                b.Distance;
        }
    );

        /*
        * Pickup after drop-off:
        * farthest to nearest.
        */
        pickupRoutePoints.sort(
        function (a, b) {
            return b.Distance -
                a.Distance;
        }
    );
    }

    /* =====================================================
    BUILD FINAL WAYPOINT ORDER
    ===================================================== */
    function buildMovementWaypoints(
    startLatitude,
    startLongitude
) {

        movementRouteWaypoints = [];

        /* Start point */
        movementRouteWaypoints.push(
        L.latLng(
            startLatitude,
            startLongitude
        )
    );

        var sequence = 1;
        var i;
        var point;

        /*
        * DROP-OFF HAS PRIORITY.
        * Arrival: nearest to farthest.
        */
        for (
        i = 0;
        i < arrivalRoutePoints.length;
        i++
    ) {

            point =
            arrivalRoutePoints[i];
            if (point.CrewArea !== (selectedRouteStart === 'CITY_TERMINAL' ? 2 : 1)) continue;

            movementRouteWaypoints.push(
            point.LatLng
        );

            updateCrewMarker(
            point,
            sequence,
            "نزول",
            "route-marker-arrival"
        );

            sequence++;
        }

        /*
        * Pickup after all drop-offs.
        * Pickup: farthest to nearest.
        */
        for (
        i = 0;
        i < pickupRoutePoints.length;
        i++
    ) {

            point =
            pickupRoutePoints[i];
            if (point.CrewArea !== (selectedRouteStart === 'CITY_TERMINAL' ? 2 : 1)) continue;

            movementRouteWaypoints.push(
            point.LatLng
        );

            updateCrewMarker(
            point,
            sequence,
            "صعود",
            "route-marker-pickup"
        );

            sequence++;
        }
    }

    /* =====================================================
    UPDATE MARKERS AFTER SORT
    ===================================================== */
    function updateCrewMarker(
    point,
    sequence,
    routeTitle,
    markerClass
) {

        if (!point.Marker) {
            return;
        }

        point.Marker.setIcon(
        createRouteIcon(
            sequence,
            markerClass
        )
    );

        point.Marker.setPopupContent(
        buildPopup(
            point,
            sequence,
            routeTitle
        )
    );

        point.Marker.unbindTooltip();

        point.Marker.bindTooltip(
    sequence +
    " - " +
    routeTitle +
    " - " +
    point.PoiName,
    {
        permanent: true,
        direction: "right",
        offset: [10, 0],
        className:
            point.CrewType === "PICKUP"
                ? "route-poi-label route-pickup-label"
                : "route-poi-label route-arrival-label",
        opacity: 1
    }
);
    }


    /* =====================================================
    DRAW ROAD ROUTE
    ===================================================== */
    function drawCrewRoute() {

        var summaryElement =
        document.getElementById(
            "routeSummary"
        );

        if (
        movementRouteMap === null
    ) {

            return;
        }

        if (
        movementRouteWaypoints.length <
        2
    ) {

            if (summaryElement) {

                summaryElement.innerHTML =
                "<span class='route-error'>" +
                "لا توجد نقاط كافية لإنشاء المسار." +
                "</span>";
            }

            return;
        }

        if (
        movementRoutingControl !== null
    ) {

            try {

                movementRouteMap.removeControl(
                movementRoutingControl
            );

            }
            catch (e) {
            }

            movementRoutingControl =
            null;
        }

        movementRouteMap.fitBounds(
        L.latLngBounds(
            movementRouteWaypoints
        ),
        {
            padding: [50, 50],
            maxZoom: 15
        }
    );

        window.setTimeout(
        function () {

            movementRouteMap.invalidateSize();

        },
        250
    );

        if (
        typeof L.Routing ===
        "undefined"
    ) {

            if (summaryElement) {

                summaryElement.innerHTML =
    "<span class='route-success'>" +

    "النزول أولاً: " +
    arrivalRoutePoints.length +

    " | الصعود بعد النزول: " +
    pickupRoutePoints.length +

    " | المسافة: " +
    distanceKm.toFixed(1) +
    " كم" +

    " | الوقت المتوقع: " +
    formatRouteDuration(
        totalTime
    ) +

    "</span>";
            }

            return;
        }

        if (summaryElement) {

            summaryElement.innerHTML =
            "تم ترتيب النقاط، جاري حساب المسار...";
        }

        try {

            movementRoutingControl =
            L.Routing.control({

                waypoints:
                    movementRouteWaypoints,

                router:
                    L.Routing.osrmv1({
                        serviceUrl:
                            "https://router.project-osrm.org/route/v1"
                    }),

                routeWhileDragging:
                    false,

                addWaypoints:
                    false,

                draggableWaypoints:
                    false,

                fitSelectedRoutes:
                    true,

                showAlternatives:
                    false,

                createMarker:
                    function () {

                        return null;
                    },

                lineOptions: {

                    styles: [
                        {
                            color:
                                "#7f0000",

                            opacity:
                                0.9,

                            weight:
                                6
                        }
                    ],

                    extendToWaypoints:
                        true,

                    missingRouteTolerance:
                        10
                }

            }).addTo(
                movementRouteMap
            );

            movementRoutingControl.on(
            "routesfound",
            function (event) {

                if (
                    !event.routes ||
                    event.routes.length === 0
                ) {

                    return;
                }

                var route =
                    event.routes[0];

                var distanceKm =
                    route.summary
                        .totalDistance /
                    1000;

                var totalTime =
                    route.summary
                        .totalTime;

                if (summaryElement) {

                    summaryElement.innerHTML =
                        "<span class='route-success'>" +

                        "الصعود: " +
                        pickupRoutePoints.length +

                        " | النزول: " +
                        arrivalRoutePoints.length +

                        " | المسافة: " +
                        distanceKm.toFixed(1) +
                        " كم" +

                        " | الوقت المتوقع: " +
                        formatRouteDuration(
                            totalTime
                        ) +

                        "</span>";
                }
            }
        );

            movementRoutingControl.on(
            "routingerror",
            function (event) {

                if (summaryElement) {

                    summaryElement.innerHTML =
                        "<span class='route-error'>" +
                        "تم عرض وترتيب النقاط، ولكن تعذر حساب طريق السيارات." +
                        "</span>";
                }

                if (window.console) {

                    console.log(
                        "Routing error:",
                        event
                    );
                }
            }
        );

        }
        catch (error) {

            if (summaryElement) {

                summaryElement.innerHTML =
                "<span class='route-error'>" +
                "خطأ أثناء إنشاء المسار: " +
                routeHtmlEncode(
                    error.message
                ) +
                "</span>";
            }
        }
    }


    /* =====================================================
    FORMAT DURATION
    ===================================================== */
    function formatRouteDuration(
    totalSeconds
) {

        var minutes =
        Math.round(
            totalSeconds / 60
        );

        if (
        minutes < 60
    ) {

            return minutes +
            " دقيقة";
        }

        var hours =
        Math.floor(
            minutes / 60
        );

        var remainingMinutes =
        minutes % 60;

        if (
        remainingMinutes === 0
    ) {

            return hours +
            " ساعة";
        }

        return hours +
        " ساعة و " +
        remainingMinutes +
        " دقيقة";
    }




    function attachAutoSort() {
        // Disabled: no automatic rearrangement on the Amendment page.
    }

    function reorderTable(tbodyId) {
        var tbody = $("#" + tbodyId);

        var rows = tbody.find("tr").get();

        rows.sort(function (a, b) {
            var aHasData = hasData($(a)) ? 1 : 0;
            var bHasData = hasData($(b)) ? 1 : 0;

            return bHasData - aHasData; // filled rows first
        });

        $.each(rows, function (index, row) {
            tbody.append(row);
        });
    }

    function hasData(row) {
        var hasValue = false;

        row.find("input").each(function () {
            if ($(this).val().trim() !== "") {
                hasValue = true;
                return false;
            }
        });

        return hasValue;
    }


    function getPickupOrder() {
        var order = [];
        $("#pickupBody tr").each(function (i) {
            var id = $(this).find("input[id*='arrid']").val();
            order.push(id);
        });
        $("#<%= hfPickupOrder.ClientID %>").val(order.join(","));
    }


    function initSortable() {

        $("#pickupBody").sortable({
            items: "tr",
            handle: ".drag-handle",
            helper: fixWidthHelper,
            placeholder: "row-placeholder",
            cursor: "move"
        });

        $("#arrivalBody").sortable({
            items: "tr",
            handle: ".drag-handle",
            helper: fixWidthHelper,
            placeholder: "row-placeholder",
            cursor: "move"
        });
    }

    // Fix column width while dragging (VERY IMPORTANT for tables)
    function fixWidthHelper(e, tr) {
        var $originals = tr.children();
        var $helper = tr.clone();
        $helper.children().each(function (index) {
            $(this).width($originals.eq(index).width());
        });
        return $helper;
    }

    // IMPORTANT: Works with UpdatePanel
    Sys.Application.add_load(function () {
        initSortable();
    });

    function printA4RJ() {
        try {
            var area = document.getElementById("printArea");
            if (!area) {
                alert("printArea غير موجود - تأكد من ClientIDMode='Static'");
                return false;
            }

            // اخفاء كل شيء ما عدا printArea
            var all = document.body.children;
            for (var i = 0; i < all.length; i++) {
                if (all[i].id !== "form1") continue;
            }

            // نفذ الطباعة
            window.print();
            return false;

        } catch (e) {
            alert("خطأ في الطباعة: " + e.message);
            return false;
        }
    }



    function syncAmendPickupDate() {
        var move = document.getElementById('<%= txtMoveDate.ClientID %>');
        var pick = document.getElementById('<%= PICKDATE.ClientID %>');
        if (move && pick && !pick.getAttribute('data-manually-edited')) pick.value = move.value;
    }
    function initPickers() {
        var timeBoxstart = $('#<%= txtStart.ClientID %>');
        var timeBoxEnd = $('#<%= txtEnd.ClientID %>');
        var dateBox = $('#<%= txtMoveDate.ClientID %>');
        var dateSearchBox = $('#<%= txtSearchDate.ClientID %>');
        var dateBox2 = $('#<%= PICKDATE.ClientID %>');

        // use ASP.NET ClientID (never hardcode)  PICKDATE

        dateBox.off('change.tmsSync').on('change.tmsSync', syncAmendPickupDate);
        dateBox2.off('input.tmsSync').on('input.tmsSync', function(){ dateBox2.attr('data-manually-edited','1'); });
        // TIMEPICKER (destroy then re-init = most reliable)
        if (timeBoxstart.length && $.fn.timepicker) {
            try { timeBoxstart.timepicker('remove'); } catch (e) { }
            timeBoxstart.timepicker();
        }

        if (timeBoxEnd.length && $.fn.timepicker) {
            try { timeBoxEnd.timepicker('remove'); } catch (e) { }
            timeBoxEnd.timepicker();
        }

        // DATEPICKER (destroy then re-init)
        if (dateBox.length && $.fn.datepicker) {
            try { dateBox.datepicker('destroy'); } catch (e) { }
            dateBox.datepicker({ dateFormat: 'dd/mm/yy', onSelect: function(){ syncAmendPickupDate(); } });
        }
        if (dateBox2.length && $.fn.datepicker) {
            try { dateBox2.datepicker('destroy'); } catch (e) { }
            dateBox2.datepicker({ dateFormat: 'dd/mm/yy', onSelect: function(){ dateBox2.attr('data-manually-edited','1'); } });
        }
        if (dateSearchBox.length && $.fn.datepicker) {
            try { dateSearchBox.datepicker('destroy'); } catch (e) { }
            dateSearchBox.datepicker({ dateFormat: 'dd/mm/yy' });
        }
    }

    // Runs on first load AND after every UpdatePanel async postback




    function scrollToId(id) {
        var el = document.getElementById(id);
        if (!el) {
            alert("لم يتم العثور على العنصر: " + id);
            return;
        }

        // If inside a scrollable container, scroll that container
        var parent = el.parentElement;
        while (parent) {
            var style = window.getComputedStyle(parent);
            var overflowY = style.overflowY;
            if ((overflowY === "auto" || overflowY === "scroll") && parent.scrollHeight > parent.clientHeight) {
                parent.scrollTop = el.offsetTop - 10;
                el.style.outline = "2px solid #7f0000";
                setTimeout(function () { el.style.outline = ""; }, 1500);
                return;
            }
            parent = parent.parentElement;
        }

        // Otherwise scroll window
        el.scrollIntoView({ behavior: "smooth", block: "start" });
        el.style.outline = "2px solid #7f0000";
        setTimeout(function () { el.style.outline = ""; }, 1500);
    }


    function fixWidthHelper(e, tr) {
        var $originals = tr.children();
        var $helper = tr.clone();
        $helper.children().each(function (index) {
            $(this).width($originals.eq(index).outerWidth());
        });
        return $helper;
    }

    function initSortable() {
        if ($("#pickupBody").length) {
            try { $("#pickupBody").sortable("destroy"); } catch (e) { }

            $("#pickupBody").sortable({
                items: "> tr",
                handle: ".drag-handle",
                helper: fixWidthHelper,
                placeholder: "row-placeholder",
                cursor: "move",
                tolerance: "pointer"
            });
        }

        if ($("#arrivalBody").length) {
            try { $("#arrivalBody").sortable("destroy"); } catch (e) { }

            $("#arrivalBody").sortable({
                items: "> tr",
                handle: ".drag-handle",
                helper: fixWidthHelper,
                placeholder: "row-placeholder",
                cursor: "move",
                tolerance: "pointer"
            });
        }
    }

    // Uses the jQuery UI already included on this page. Rebind only new
    // controls after an UpdatePanel refresh; no postback while typing.
    function initSearchBusDropdown() {
        var input = $(document.getElementById('<%= txtSearchBus.ClientID %>'));
        var hidden = document.getElementById('<%= hfSearchBusOptions.ClientID %>');
        var toggle = $('#tmsBusToggle');
        var wrap = $('#tmsBusCombo');
        if (!input.length || !hidden || !wrap.length || !$.fn.autocomplete) return;
        if (input.data('tmsBusDropdownReady')) return;
        var buses = [];
        try { buses = JSON.parse(hidden.value || '[]'); } catch (e) { buses = []; }
        if (!Array.isArray(buses)) buses = [];
        function normalize(value) {
            return String(value || '').replace(/[٠-٩]/g, function(c) { return String(c.charCodeAt(0) - 1632); })
                .replace(/[۰-۹]/g, function(c) { return String(c.charCodeAt(0) - 1776); })
                .replace(/[^0-9a-z]/gi, '').toLowerCase();
        }
        function submitBusSearch() {
            var button = document.getElementById('<%= btnSearch.ClientID %>');
            if (button && !button.disabled) button.click();
        }
        // Only auto-select an unambiguous match for exactly three trailing digits.
        // Keep the normal dropdown and manual search for all other input.
        function suffixMatches(value) {
            var digits = $.trim(String(value || ''))
                .replace(/[٠-٩]/g, function(c) { return String(c.charCodeAt(0) - 1632); })
                .replace(/[۰-۹]/g, function(c) { return String(c.charCodeAt(0) - 1776); });
            if (!/^\d{3}$/.test(digits)) return [];
            var matches = [];
            $.each(buses, function(i, bus) {
                if (typeof bus !== 'string') return;
                var full = normalize(bus);
                if (full.length >= 3 && full.slice(-3) === digits && $.inArray(bus, matches) === -1) {
                    matches.push(bus);
                }
            });
            return matches;
        }
        var completedValue = null;
        function completeUniqueSuffix() {
            var matches = suffixMatches(input.val());
            if (matches.length !== 1 || matches[0] === input.val()) return false;
            completedValue = matches[0];
            input.val(completedValue);
            input.autocomplete('close');
            return true;
        }
        input.autocomplete({
            appendTo: wrap,
            search: function() { return completedValue === null || input.val() !== completedValue; },
            minLength: 0,
            delay: 0,
            autoFocus: false,
            position: { my: 'left top', at: 'left bottom+4', collision: 'flipfit' },
            source: function(request, response) {
                var raw = $.trim(request.term || '').toLowerCase();
                var term = normalize(raw);
                var exactSuffix = suffixMatches(request.term);
                if (exactSuffix.length > 0) {
                    response(exactSuffix);
                    return;
                }
                var matches = $.grep(buses, function(bus) {
                    if (typeof bus !== 'string') return false;
                    return !raw || bus.toLowerCase().indexOf(raw) !== -1 ||
                        (term.length > 0 && normalize(bus).indexOf(term) !== -1);
                });
                response(matches);
            },
            focus: function(event) { event.preventDefault(); },
            select: function(event, ui) {
                event.preventDefault();
                input.val(ui.item.value);
                input.autocomplete('close');
                window.setTimeout(submitBusSearch, 0);
                return false;
            },
            open: function() {
                input.autocomplete('widget').css('width', wrap.outerWidth() + 'px');
                toggle.attr('aria-expanded', 'true');
            },
            close: function() { toggle.attr('aria-expanded', 'false'); }
        });
        toggle.on('mousedown.tmsBus', function(e) { e.preventDefault(); });
        toggle.on('click.tmsBus', function() {
            completedValue = null;
            if (input.autocomplete('widget').is(':visible')) {
                input.autocomplete('close');
            } else {
                input.focus();
                input.autocomplete('search', '');
            }
        });
        input.on('focus.tmsBus', function() {
            if (!$.trim(input.val())) input.autocomplete('search', '');
        });
        input.on('input.tmsBus', function() {
            completedValue = null;
            if (completeUniqueSuffix()) submitBusSearch();
        });
        input.on('keydown.tmsBus', function(e) {
            if (e.which === 13 && !e.isDefaultPrevented()) {
                e.preventDefault();
                completeUniqueSuffix();
                input.autocomplete('close');
                submitBusSearch();
            }
        });
        input.data('tmsBusDropdownReady', true);
    }

    function pageLoad(sender, args) {
        var saveFlag = document.getElementById('<%= hfCrewSavePostback.ClientID %>');
        if (saveFlag) saveFlag.value = '0';

        initPickers();
        initSearchBusDropdown();
        initSortable();
        tmsInitCrewRowDeleteButtons();
        // attachAutoSort automatic call disabled; officer confirmation is required.
    }

/* TMS crew row removal. Keeps ten server controls per table. Values are
   sent to the existing ASP.NET page so disabled/read-only fields are saved correctly. */
var tmsCrewRowRemovalBusy = false;
function tmsCrewTableRows(tbodyId) {
    var body = document.getElementById(tbodyId);
    if (!body) return null;
    var result = [];
    var rows = body.querySelectorAll('tr');
    for (var r = 0; r < rows.length; r++) {
        var cells = rows[r].querySelectorAll('td:not(.drag-col)');
        var entry = [];
        for (var c = 0; c < 4; c++) {
            var textbox = cells.length > c ? cells[c].querySelector('input[type="text"]') : null;
            entry.push(textbox ? textbox.value : '');
        }
        result.push(entry);
    }
    return result;
}
function tmsRemoveCrewRow(rowElement, askBeforeDelete) {
    if (tmsCrewRowRemovalBusy || !rowElement) return false;
    var body = rowElement.parentNode;
    if (!body || (body.id !== 'pickupBody' && body.id !== 'arrivalBody')) return false;
    var pickup = tmsCrewTableRows('pickupBody');
    var arrival = tmsCrewTableRows('arrivalBody');
    if (!pickup || !arrival || pickup.length !== 10 || arrival.length !== 10) return false;
    var bodyRows = body.querySelectorAll('tr');
    var rowIndex = -1;
    for (var i = 0; i < bodyRows.length; i++) if (bodyRows[i] === rowElement) { rowIndex = i; break; }
    if (rowIndex < 0) return false;
    var list = (body.id === 'pickupBody') ? pickup : arrival;
    var record = list[rowIndex];
    var hasText = false;
    for (var v = 0; v < record.length; v++) if (String(record[v] || '').trim() !== '') { hasText = true; break; }
    if (!hasText) return false;
    if (askBeforeDelete && !window.confirm('هل تريد حذف هذا السطر ونقل بقية الطاقم للأعلى؟')) return false;
    list.splice(rowIndex, 1);
    list.push(['', '', '', '']);
    var hidden = document.getElementById('<%= hfCrewRowUpdate.ClientID %>');
    if (!hidden) return false;
    hidden.value = JSON.stringify({pickup:pickup, arrival:arrival});
    tmsCrewRowRemovalBusy = true;
    if (typeof __doPostBack === 'function') {
        __doPostBack('<%= btnCrewRowUpdate.UniqueID %>', '');
    } else {
        tmsCrewRowRemovalBusy = false;
        hidden.value = '';
        alert('تعذر حذف السطر. يرجى تحديث الصفحة والمحاولة مرة أخرى.');
    }
    return false;
}
function tmsInitCrewRowDeleteButtons() {
    tmsCrewRowRemovalBusy = false;
    var bodies = ['pickupBody', 'arrivalBody'];
    for (var b = 0; b < bodies.length; b++) {
        var body = document.getElementById(bodies[b]);
        if (!body) continue;
        var rows = body.querySelectorAll('tr');
        for (var i = 0; i < rows.length; i++) {
            var cell = rows[i].querySelector('td.drag-handle');
            if (!cell || cell.querySelector('.crew-row-delete')) continue;
            var btn = document.createElement('button');
            btn.type = 'button';
            btn.className = 'crew-row-delete';
            btn.title = 'حذف السطر ونقل السطور التالية للأعلى';
            btn.setAttribute('aria-label', 'حذف السطر');
            btn.textContent = '×';
            btn.addEventListener('mousedown', function(e) {e.preventDefault(); e.stopPropagation();});
            btn.addEventListener('pointerdown', function(e) {e.stopPropagation();});
            btn.addEventListener('click', function(e) {
                e.preventDefault();
                e.stopPropagation();
                var tr = this.closest ? this.closest('tr') : this.parentNode.parentNode;
                tmsRemoveCrewRow(tr, true);
            });
            cell.appendChild(btn);
        }
    }
}
// Clearing an employee ID or name also removes and compacts that entry.
// Capture CHANGE before ASP.NET's inline AutoPostBack handler can submit a stale row.
if (!window.tmsCrewRowClearListenerInstalled) {
    window.tmsCrewRowClearListenerInstalled = true;
    document.addEventListener('change', function(e) {
        var field = e.target;
        if (!field || field.tagName !== 'INPUT' || String(field.value).trim() !== '') return;
        var row = field.closest ? field.closest('tr') : null;
        if (!row || !row.parentNode) return;
        var bodyId = row.parentNode.id;
        if (bodyId !== 'pickupBody' && bodyId !== 'arrivalBody') return;
        var cells = row.querySelectorAll('td:not(.drag-col)');
        var employeeID = cells.length ? cells[0].querySelector('input[type="text"]') : null;
        var employeeName = cells.length > 1 ? cells[1].querySelector('input[type="text"]') : null;
        if (field !== employeeID && field !== employeeName) return;
        e.preventDefault();
        e.stopImmediatePropagation();
        tmsRemoveCrewRow(row, false);
    }, true);
}


</script>
<link rel="stylesheet"
      href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css" />

<script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>

<!-- Leaflet Routing Machine -->
<link rel="stylesheet"
      href="https://unpkg.com/leaflet-routing-machine@3.2.12/dist/leaflet-routing-machine.css" />

<script src="https://unpkg.com/leaflet-routing-machine@3.2.12/dist/leaflet-routing-machine.js"></script>
<style type="text/css">


/* Searchable vehicle selector (search panel only). */
.tms-bus-combo { position:relative; min-width:0; direction:ltr; }
.tms-bus-combo .tms-bus-search-input { direction:ltr; text-align:center; padding-right:34px; }
.tms-bus-toggle { position:absolute; right:1px; top:1px; bottom:1px; width:31px; display:flex; align-items:center; justify-content:center; background:#fff; color:#7f0000; border:0; border-left:1px solid #e5e5e5; border-radius:0 9px 9px 0; cursor:pointer; }
.tms-bus-toggle:hover,.tms-bus-toggle:focus { background:#f9eeee; outline:1px solid #7f0000; }
.tms-bus-toggle svg { width:15px; height:15px; }
.tms-bus-combo .ui-autocomplete { position:absolute; z-index:10050!important; max-height:245px; overflow-y:auto; overflow-x:hidden; box-sizing:border-box; border:1px solid #d7d7d7; border-radius:10px; padding:4px; background:#fff; box-shadow:0 8px 24px rgba(0,0,0,.14); font:13px Tahoma,Arial,sans-serif; direction:ltr; text-align:center; }
.tms-bus-combo .ui-menu-item-wrapper { padding:8px 10px; border:1px solid transparent; border-radius:6px; cursor:pointer; color:#222; }
.tms-bus-combo .ui-menu-item-wrapper.ui-state-active { background:#7f0000; color:#fff; border-color:#7f0000; margin:0; }
.tms-bus-combo .ui-helper-hidden-accessible { position:absolute; }
@media print { .tms-bus-combo .ui-autocomplete { display:none!important; } }

/* Align pickup and arrival column headers. Arrival has no date field. */
.arrival-date-spacer { height: 33px; }
@media print { .arrival-date-spacer { display: none !important; } }
/* Editable movement-order tables: row delete next to the drag handle. */
.trip-table .drag-handle { width:52px!important; min-width:52px!important; white-space:nowrap; vertical-align:middle; }
.trip-table thead .drag-col { width:52px!important; min-width:52px!important; }
.crew-row-delete { display:inline-flex; align-items:center; justify-content:center; width:19px; height:20px; margin-inline-start:6px; padding:0; border:0; border-radius:4px; background:#fff0f0; color:#b30000; font-family:Tahoma,Arial,sans-serif; font-weight:900; font-size:18px; line-height:1; cursor:pointer; vertical-align:middle; }
.crew-row-delete:hover, .crew-row-delete:focus { background:#b30000; color:#fff; outline:2px solid #e3aaaa; }
@media print { .crew-row-delete {display:none!important;} }
@media print { #tmsSavedAmendNotice { display:none!important; } }
</style>
<link rel="stylesheet" href="css/tms-unified.css" />
<script src="js/tms-i18n.js"></script>
</head>

<body>
<form id="form1" runat="server">

<asp:ScriptManager ID="ScriptManager1" runat="server" />

<div class="wrap">

    <!-- ====== SEARCH + RESULTS ====== -->
    <asp:UpdatePanel ID="upSearch" runat="server" UpdateMode="Conditional" ChildrenAsTriggers="true">
        <ContentTemplate>

            <div class="card noPrint">
                <div class="title">بحث عن أمر حركة</div>

                <div class="grid">
                    <div>
                        <label>رقم أمر الحركة</label>
                        <asp:TextBox ID="txtSearchOrderNo" runat="server" CssClass="inp" />
                    </div>

                    <div>
                        <label>تاريخ التحرك (اختياري)</label>
                        <asp:TextBox ID="txtSearchDate" runat="server" CssClass="inp" placeholder="dd/MM/yyyy" autocomplete="off"/>
                    </div>

                    <div>
                        <asp:Label ID="lblSearchBusCaption" runat="server" AssociatedControlID="txtSearchBus" Text="رقم المركبة (اختياري)" />
                        <div class="tms-bus-combo" id="tmsBusCombo">
                            <asp:TextBox ID="txtSearchBus" runat="server" CssClass="inp tms-bus-search-input"
                                AutoPostBack="false" autocomplete="off" placeholder="ابحث عن مركبة" MaxLength="50" />
                            <button type="button" id="tmsBusToggle" class="tms-bus-toggle" title="عرض المركبات" aria-label="عرض قائمة المركبات" aria-expanded="false">
                                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="m6 9 6 6 6-6" /></svg>
                            </button>
                            <asp:HiddenField ID="hfSearchBusOptions" runat="server" />
                        </div>
                    </div>

                    <div style="align-self:end;display:flex;gap:8px;justify-content:flex-end">
                        <asp:Button ID="btnSearch" runat="server" CssClass="btn btn-primary" Text="بحث" OnClick="btnSearch_Click" />
                        <asp:Button ID="btnClear" runat="server" CssClass="btn btn-secondary" Text="مسح" OnClick="btnClear_Click" />
                    </div>
                </div>

                <asp:Label ID="lblSearchMsg" runat="server" CssClass="msg" />
            </div>

            <div class="card noPrint">
                <div class="title">نتائج البحث</div>

                <asp:GridView ID="gvOrders" runat="server"
                    AutoGenerateColumns="False"
                    CssClass="gv"
                    DataKeyNames="orderID"
                    OnSelectedIndexChanged="gvOrders_SelectedIndexChanged"
                    OnRowDeleting="gvOrders_RowDeleting"
                    OnRowCommand="gvOrders_RowCommand">

                    <Columns>
                        <asp:ButtonField Text="فتح" CommandName="OPEN" ButtonType="Link" />
                        <asp:BoundField DataField="orderID" HeaderText="رقم الأمر" />
                        <asp:BoundField DataField="DATE" HeaderText="تاريخ التحرك" />
                        <asp:BoundField DataField="Bus" HeaderText="المركبة" />
                        <asp:BoundField DataField="DriverName" HeaderText="السائق" />
                        <asp:BoundField DataField="StartTime" HeaderText="وقت التحرك" />
                        <asp:BoundField DataField="EndTime" HeaderText="وقت العودة" />
                     <asp:TemplateField HeaderText="ضابط النقليات">
    <ItemTemplate>
        <span class="creator-badge">
            <%# Eval("CreatorID") %>
        </span>
    </ItemTemplate>
</asp:TemplateField>
<asp:TemplateField HeaderText="">
<ItemStyle Width="26px" HorizontalAlign="Center" />
<ItemTemplate>
<asp:ImageButton
ID="btnDelete"
runat="server"
ImageUrl="~/Images/red-delete-icon-circle.jpeg"
Width="15px"
Height="15px"
CommandName="Delete"
ToolTip="حذف"
OnClientClick="return confirm('هل أنت متأكد من الحذف؟');"  />
</ItemTemplate>
</asp:TemplateField>
                    </Columns>
                </asp:GridView>
            </div>

        </ContentTemplate>
    </asp:UpdatePanel>

    <!-- ====== EDIT (NEW DESIGN) ====== -->
    <asp:UpdatePanel ID="upEdit" runat="server" UpdateMode="Conditional" ChildrenAsTriggers="true">
        <ContentTemplate>
        <div class="page">
        <asp:HiddenField ID="hfOrderID" runat="server" />
        <asp:HiddenField ID="hfCrewRowUpdate" runat="server" />
        <asp:LinkButton ID="btnCrewRowUpdate" runat="server" Style="display:none" CausesValidation="false" />
            <asp:HiddenField ID="hfOrderNo" runat="server" />
            <asp:HiddenField ID="hfEditVisible" runat="server" Value="0" />
            <asp:HiddenField ID="hfPickRow" runat="server" />
            <asp:HiddenField ID="hfPickupOrder" runat="server" />
            <asp:HiddenField ID="hfRouteRequest" runat="server" />
<asp:HiddenField ID="hfCrewSavePostback" runat="server" Value="0" />
<asp:HiddenField ID="hfRoutePoints" runat="server" />
<asp:HiddenField ID="hfRouteMissing" runat="server" />
<asp:HiddenField ID="HiddenField1" runat="server" />

<asp:Panel ID="pnlPickPopup" runat="server" Visible="false" CssClass="popupOverlay">
    <div class="popupCard">
        <div class="popupHeader">
            <div class="popupTitle">نتائج البحث</div> <asp:LinkButton ID="btnClosePopup" runat="server" CssClass="popupClose"
                OnClick="btnClosePopup_Click">✖</asp:LinkButton>
        </div>
            <asp:GridView ID="gvPickPopup" runat="server" AutoGenerateColumns="False" 
            CssClass="gv" DataKeyNames="CID" OnRowCommand="gvPickPopup_RowCommand">
            <Columns>
                <asp:ButtonField CommandName="Choose" Text="اختيار" />
                <asp:BoundField DataField="CID" HeaderText="الرقم" />
                <asp:BoundField DataField="CArName" HeaderText="الاسم" />
                <asp:BoundField DataField="CAdd" HeaderText="العنوان" />
                <asp:BoundField DataField="PickupTime" HeaderText="الوقت" />
            </Columns>
        </asp:GridView>
           

        <div style="margin-top:10px; text-align:left;">
            <asp:Button ID="btnClosePopup2" runat="server" Text="إغلاق"
                CssClass="btn btn-secondary" OnClick="btnClosePopup_Click" />
        </div>
    </div>
</asp:Panel>

<asp:HiddenField ID="hfArrRow" runat="server" />

<asp:Panel ID="pnlArrPopup" runat="server" Visible="false" CssClass="popupOverlay">
  <div class="popupCard">
    <div class="popupHeader">
      <div class="popupTitle">نتائج البحث (النزول)</div>
      <asp:LinkButton ID="btnCloseArrPopup" runat="server" CssClass="popupClose"
          OnClick="btnCloseArrPopup_Click">✖</asp:LinkButton>
    </div>

    <asp:GridView ID="gvArrPopup" runat="server"
        AutoGenerateColumns="False"
        CssClass="gv"
        DataKeyNames="ID"
        OnRowCommand="gvArrPopup_RowCommand">
      <Columns>
        <asp:ButtonField Text="اختيار" CommandName="Choose" />
        <asp:BoundField DataField="ID" HeaderText="الرقم" />
        <asp:BoundField DataField="Name" HeaderText="الاسم" />
        <asp:BoundField DataField="HomeAddress" HeaderText="العنوان" />
      </Columns>
    </asp:GridView>

    <div style="margin-top:10px; text-align:left;">
      <asp:Button ID="btnCloseArrPopup2" runat="server" Text="إغلاق"
          CssClass="btn btn-secondary" OnClick="btnCloseArrPopup_Click" />
        
    </div>
  </div>
</asp:Panel>
            <!-- هذا هو الجزء الذي سيتم طباعته -->
            <div id="printArea" runat="server" ClientIDMode="Static">

              

                 <header class="page-header">
    <asp:Panel ID="pnlEdit" runat="server" Visible="false">
        
        <div class="page-header-row">
 <!-- العنوان -->
            <div class="page-title tms-hide-tab-header">
                أمر حركة مركبة
            </div>
            <!-- رقم أمر الحركة -->
            <div class="order-number">
                
                <span class="order-number-label">رقم أمر الحركة :</span>
                <span class="order-number-value">
                    <asp:Label ID="lblOrderPill" runat="server" />
                </span>
            </div>

           

        </div>

  
</header>




               

                    <!-- بيانات المركبة -->
                    <div class="printRow2">
                 <div class="card cardHalf">
    <div class="title">بيانات المركبة</div>

    <div class="grid">
        <div>
            <label>رقم المركبة</label>
           <asp:TextBox ID="txtBusNo"    runat="server"    CssClass="inp"    AutoPostBack="true"    OnTextChanged="txtBusNo_TextChanged" />
        </div>

        <div>
            <label>اسم السائق</label>
            <asp:TextBox ID="txtDriver" runat="server" CssClass="inp" />
        </div>

        <div>
            <label>تاريخ التحرك</label>
            <asp:TextBox ID="txtMoveDate" runat="server" CssClass="inp" placeholder="yyyy-MM-dd" autocomplete="off" />
        </div>

        <div>
            <label>الساعة</label>
            <asp:TextBox ID="txtStart" runat="server" CssClass="inp" placeholder="HH:mm" />
        </div>
    </div>
</div>
                    </div>

                    <!-- تفاصيل الرحلة -->
                    <div class="card">
                        <div class="title">تفاصيل الرحلة</div>

                        <div class="twoTables">
                            <!-- PICKUP -->
                            <div class="twoTables">
                            <div class="sub-card">
                                <div class="sub-card-title">جدول الصعود</div>
                                 <div class="sub-card-title">

                              <div class="noPrint">
                                       
                                    <asp:TextBox ID="PICKDATE" runat="server" CssClass="inp" 
                                        ForeColor="#CE3000" placeholder="yyyy-MM-dd" autocomplete="off"></asp:TextBox>
                                       
                                    </div>
                            </div>
                                <table class="trip">
                                    <thead>
                                        <tr>
                                          <th class="noPrint drag-col" style="width:20px"></th>  <th class="style1">الرقم</th><th class="style3">الاسم</th>
                                            <th class="style4">العنوان</th><th class="style5">الوقت</th>
                                        </tr>
                                    </thead>
                                 <tbody id="pickupBody">
                                        <tr class="drag-row">
                                            <td class="drag-handle noPrint drag-col">☰</td>
                                            <td class="style1"><asp:TextBox ID="arrid1" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style3"><asp:TextBox ID="arrname1" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style4"><asp:TextBox ID="arrAddress_1" runat="server" CssClass="asp-input" /></td>
                                            <td class="style5"><asp:TextBox ID="ArrTime_1" runat="server" CssClass="asp-input" /></td></tr>
                                         <tr class="drag-row">
                                            <td class="drag-handle noPrint drag-col">☰</td>
                                            <td class="style1"><asp:TextBox ID="arrid2" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style3"><asp:TextBox ID="arrname2" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style4"><asp:TextBox ID="arrAddress_2" runat="server" CssClass="asp-input" /></td>
                                            <td class="style5"><asp:TextBox ID="ArrTime_2" runat="server" CssClass="asp-input" /></td></tr>
                                         <tr class="drag-row">
                                            <td class="drag-handle noPrint drag-col">☰</td>
                                            <td class="style1"><asp:TextBox ID="arrid3" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style3"><asp:TextBox ID="arrname3" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style4"><asp:TextBox ID="arrAddress_3" runat="server" CssClass="asp-input" /></td>
                                            <td class="style5"><asp:TextBox ID="ArrTime_3" runat="server" CssClass="asp-input" /></td></tr>
                                       <tr class="drag-row">
                                            <td class="drag-handle noPrint drag-col">☰</td>
                                            <td class="style1"><asp:TextBox ID="arrid4" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style3"><asp:TextBox ID="arrname4" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style4"><asp:TextBox ID="arrAddress_4" runat="server" CssClass="asp-input" /></td>
                                            <td class="style5"><asp:TextBox ID="ArrTime_4" runat="server" CssClass="asp-input" /></td></tr>
                                        <tr class="drag-row">
                                            <td class="drag-handle noPrint drag-col">☰</td>
                                            <td class="style1"><asp:TextBox ID="arrid5" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style3"><asp:TextBox ID="arrname5" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style4"><asp:TextBox ID="arrAddress_5" runat="server" CssClass="asp-input" /></td>
                                            <td class="style5"><asp:TextBox ID="ArrTime_5" runat="server" CssClass="asp-input" /></td></tr>
                                        <tr class="drag-row">
                                            <td class="drag-handle noPrint drag-col">☰</td>
                                            <td class="style1"><asp:TextBox ID="arrid6" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style3"><asp:TextBox ID="arrname6" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style4"><asp:TextBox ID="arrAddress_6" runat="server" CssClass="asp-input" /></td>
                                            <td class="style5"><asp:TextBox ID="ArrTime_6" runat="server" CssClass="asp-input" /></td></tr>
                                        <tr class="drag-row">
                                            <td class="drag-handle noPrint drag-col">☰</td>
                                            <td class="style1"><asp:TextBox ID="arrid7" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style3"><asp:TextBox ID="arrname7" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style4"><asp:TextBox ID="arrAddress_7" runat="server" CssClass="asp-input" /></td>
                                            <td class="style5"><asp:TextBox ID="ArrTime_7" runat="server" CssClass="asp-input" /></td></tr>
                                        <tr class="drag-row">
                                            <td class="drag-handle noPrint drag-col">☰</td>
                                            <td class="style1"><asp:TextBox ID="arrid8" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style3"><asp:TextBox ID="arrname8" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style4"><asp:TextBox ID="arrAddress_8" runat="server" CssClass="asp-input" /></td>
                                            <td class="style5"><asp:TextBox ID="ArrTime_8" runat="server" CssClass="asp-input" /></td></tr>
                                       <tr class="drag-row">
                                            <td class="drag-handle noPrint drag-col">☰</td>
                                            <td class="style1"><asp:TextBox ID="arrid9" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style3"><asp:TextBox ID="arrname9" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style4"><asp:TextBox ID="arrAddress_9" runat="server" CssClass="asp-input" /></td>
                                            <td class="style5"><asp:TextBox ID="ArrTime_9" runat="server" CssClass="asp-input" /></td></tr>
                                        <tr class="drag-row">
                                            <td class="drag-handle noPrint drag-col">☰</td>
                                            <td class="style1"><asp:TextBox ID="arrid10" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style3"><asp:TextBox ID="arrname10" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style4"><asp:TextBox ID="arrAddress_10" runat="server" CssClass="asp-input" /></td>
                                            <td class="style5"><asp:TextBox ID="ArrTime_10" runat="server" CssClass="asp-input" /></td></tr>
                                    </tbody>
                                </table>
                            </div>

                            <!-- ARRIVAL -->
                            <div class="sub-card">
                                <div class="sub-card-title">جدول النزول</div>
                                <!-- Match the pickup date row height without requiring an arrival date. -->
                                <div class="sub-card-title noPrint">
                                    <div class="arrival-date-spacer" aria-hidden="true"></div>
                                </div>
                                <table class="trip">
                                    <thead>
                                        <tr>
                                        <th class="noPrint drag-col" style="width:20px"></th>    <th class="style1">الرقم</th><th class="style3">الاسم</th>
                                            <th class="style4">العنوان</th><th class="style5">الوقت</th>
                                        </tr>
                                    </thead>
                              <tbody id="arrivalBody">
                                        <tr class="drag-row">
                                            <td class="drag-handle noPrint drag-col">☰</td>
                                            <td class="style1"><asp:TextBox ID="txtUpID_1" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style3"><asp:TextBox ID="txtUpName_1" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style4"><asp:TextBox ID="txtUpAddress_1" runat="server" CssClass="asp-input" /></td>
                                            <td class="style5"><asp:TextBox ID="txtUpTime_1" runat="server" CssClass="asp-input" /></td></tr>
                                        <tr class="drag-row">
                                            <td class="drag-handle noPrint drag-col">☰</td>
                                            <td class="style1"><asp:TextBox ID="txtUpID_2" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style3"><asp:TextBox ID="txtUpName_2" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style4"><asp:TextBox ID="txtUpAddress_2" runat="server" CssClass="asp-input" /></td>
                                            <td class="style5"><asp:TextBox ID="txtUpTime_2" runat="server" CssClass="asp-input" /></td></tr>
                                        <tr class="drag-row">
                                            <td class="drag-handle noPrint drag-col">☰</td>
                                            <td class="style1"><asp:TextBox ID="txtUpID_3" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style3"><asp:TextBox ID="txtUpName_3" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style4"><asp:TextBox ID="txtUpAddress_3" runat="server" CssClass="asp-input" /></td>
                                            <td class="style5"><asp:TextBox ID="txtUpTime_3" runat="server" CssClass="asp-input" /></td></tr>
                                        <tr class="drag-row">
                                            <td class="drag-handle noPrint drag-col">☰</td>
                                            <td class="style1"><asp:TextBox ID="txtUpID_4" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style3"><asp:TextBox ID="txtUpName_4" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style4"><asp:TextBox ID="txtUpAddress_4" runat="server" CssClass="asp-input" /></td>
                                            <td class="style5"><asp:TextBox ID="txtUpTime_4" runat="server" CssClass="asp-input" /></td></tr>
                                        <tr class="drag-row">
                                            <td class="drag-handle noPrint drag-col">☰</td>
                                            <td class="style1"><asp:TextBox ID="txtUpID_5" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style3"><asp:TextBox ID="txtUpName_5" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style4"><asp:TextBox ID="txtUpAddress_5" runat="server" CssClass="asp-input" /></td>
                                            <td class="style5"><asp:TextBox ID="txtUpTime_5" runat="server" CssClass="asp-input" /></td></tr>
                                        <tr class="drag-row">
                                            <td class="drag-handle noPrint drag-col">☰</td>
                                            <td class="style1"><asp:TextBox ID="txtUpID_6" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style3"><asp:TextBox ID="txtUpName_6" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style4"><asp:TextBox ID="txtUpAddress_6" runat="server" CssClass="asp-input" /></td>
                                            <td class="style5"><asp:TextBox ID="txtUpTime_6" runat="server" CssClass="asp-input" /></td></tr>
                                       <tr class="drag-row">
                                            <td class="drag-handle noPrint drag-col">☰</td>
                                            <td class="style1"><asp:TextBox ID="txtUpID_7" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style3"><asp:TextBox ID="txtUpName_7" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style4"><asp:TextBox ID="txtUpAddress_7" runat="server" CssClass="asp-input" /></td>
                                            <td class="style5"><asp:TextBox ID="txtUpTime_7" runat="server" CssClass="asp-input" /></td></tr>
                                        <tr class="drag-row">
                                            <td class="drag-handle noPrint drag-col">☰</td>
                                            <td class="style1"><asp:TextBox ID="txtUpID_8" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style3"><asp:TextBox ID="txtUpName_8" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style4"><asp:TextBox ID="txtUpAddress_8" runat="server" CssClass="asp-input" /></td>
                                            <td class="style5"><asp:TextBox ID="txtUpTime_8" runat="server" CssClass="asp-input" /></td></tr>
                                        <tr class="drag-row">
                                            <td class="drag-handle noPrint drag-col">☰</td>
                                            <td class="style1"><asp:TextBox ID="txtUpID_9" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style3"><asp:TextBox ID="txtUpName_9" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style4"><asp:TextBox ID="txtUpAddress_9" runat="server" CssClass="asp-input" /></td>
                                            <td class="style5"><asp:TextBox ID="txtUpTime_9" runat="server" CssClass="asp-input" /></td></tr>
                                        <tr class="drag-row">
                                            <td class="drag-handle noPrint drag-col">☰</td>
                                            <td class="style1"><asp:TextBox ID="txtUpID_10" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style3"><asp:TextBox ID="txtUpName_10" runat="server" CssClass="asp-input" AutoPostBack="true" /></td>
                                            <td class="style4"><asp:TextBox ID="txtUpAddress_10" runat="server" CssClass="asp-input" /></td>
                                            <td class="style5"><asp:TextBox ID="txtUpTime_10" runat="server" CssClass="asp-input" /></td></tr>
                                    </tbody>
                                </table>
                            </div>
                            </div>
                        </div>
                    </div>
                     <div class="grid-3">
                            <div>
                       <label for="txtnote">الملاحظات</label>    
                         <asp:TextBox ID="txtNotes" runat="server" TextMode="MultiLine" Rows="3"  CssClass="asp-input"></asp:TextBox></div></div>
</asp:Panel>

                    <!-- بيانات العداد -->
                     <asp:Panel ID="Panel1" runat="server">
                    <div class="printRow2">
                    <div class="card cardHalf">
                        <div class="title">بيانات العداد والعودة</div>

                        <div class="grid-3">
                            <div>
                                <label>رقم العداد عند التحرك</label>
                                <asp:TextBox ID="txtStartMileage" runat="server" CssClass="inp" />
                            </div>
                            <div>
                                <label>رقم العداد عند العودة</label>
                                <asp:TextBox ID="txtEndMileage" runat="server" CssClass="inp" />
                            </div>
                            <div>
                                <label>وقت العودة</label>
                                <asp:TextBox ID="txtEnd" runat="server" CssClass="inp" placeholder="HH:mm" />
                            </div>
</asp:Panel>
                            <!-- الأزرار خارج الطباعة (إذا بدك تظهرها بالطباعة شيل noPrint) -->
                            <asp:Panel ID="footerBar" runat="server">
                            <div class="noPrint" style="display:flex;align-items:flex-end;justify-content:flex-end">
                                <div  class="footerBar">
                                <asp:Button ID="btnUpdate" runat="server" OnClientClick="return prepareAmendSave();" CssClass="btn btn-primary" Text="حفظ وطباعة" OnClick="btnUpdate_Click" />
                                <asp:Button ID="btnRouteYes" runat="server" Text="" style="display:none;" />
                                <asp:Button ID="btnRouteNo" runat="server" Text="" style="display:none;" />
<asp:LinkButton ID="lnkShowCrewMap"
    runat="server"
    CssClass="btn btn-secondary route-map-button"
    Text="عرض المسار على الخريطة"
    OnClick="lnkShowCrewMap_Click" />
                                </div>
                            </div>
</asp:Panel>
                        </div>

                        <asp:Label ID="lblSaveMsg" runat="server" CssClass="msg noPrint" />

<asp:Panel ID="pnlSmartAmendKm" runat="server" Visible="false" CssClass="noPrint"
    Style="position:fixed;inset:0;z-index:1150000;background:rgba(0,0,0,.58);display:flex;justify-content:center;align-items:center;padding:16px;direction:rtl;">
    <div role="dialog" aria-modal="true" aria-label="التحقق الذكي من قراءة العداد"
         style="width:600px;max-width:96vw;max-height:90vh;overflow:auto;background:#fff;border-radius:14px;border-top:5px solid #9b0000;padding:24px;box-shadow:0 14px 48px rgba(0,0,0,.35);font-family:Tahoma;">
         <div style="font-size:19px;font-weight:bold;color:#9b0000;margin-bottom:12px;">⚠ تحقق من قراءة عداد المركبة</div>
         <asp:Label ID="lblSmartAmendKm" runat="server" Style="display:block;white-space:pre-line;line-height:1.9;margin:12px 0;color:#333;" />
         <asp:Panel ID="pnlSmartAmendReason" runat="server">
             <div style="margin:10px 0;">سبب الاستثناء (إلزامي للمدير):</div>
             <asp:TextBox ID="txtSmartAmendReason" runat="server" TextMode="MultiLine" Rows="3"
                 Style="box-sizing:border-box;width:100%;padding:8px;border-radius:8px;border:1px solid #bbb;" />
         </asp:Panel>
         <div style="display:flex;gap:10px;flex-wrap:wrap;margin-top:18px;">
             <asp:Button ID="btnSmartAmendConfirm" runat="server" Text="تأكيد قراءة العداد وحفظها" CausesValidation="false"
                Style="border:0;border-radius:8px;padding:10px 16px;background:#7f0000;color:#fff;font-weight:bold;cursor:pointer;" />
             <asp:Button ID="btnSmartAmendCancel" runat="server" Text="تصحيح البيانات" CausesValidation="false"
                Style="border:1px solid #bbb;border-radius:8px;padding:10px 16px;background:#eee;color:#333;font-weight:bold;cursor:pointer;" />
         </div>
    </div>
</asp:Panel>
<asp:Panel ID="pnlRepeatCrewConfirm" runat="server" Visible="false" CssClass="noPrint" Style="position:fixed;inset:0;background:rgba(0,0,0,.55);z-index:1100000;display:flex;align-items:center;justify-content:center;padding:16px;direction:rtl;">
  <div role="dialog" aria-modal="true" aria-label="تأكيد إعادة نقل الطاقم" style="width:800px;max-width:96vw;max-height:90vh;overflow:auto;border:1px solid #b71c1c;border-radius:14px;background:white;padding:18px 22px;box-shadow:0 15px 45px rgba(0,0,0,.35);font-family:Tahoma;text-align:right;">
    <div style="color:#7f0000;font-size:19px;font-weight:bold;margin-bottom:10px;">⚠ تأكيد إعادة اصطحاب / إعادة إيصال الطاقم</div>
    <p style="font-size:14px;color:#333;line-height:1.9;margin:8px 0;">هذا الموظف موجود في أمر حركة آخر. إذا كانت هذه <b>رحلة جديدة فعلية</b> لإعادة اصطحاب أو إيصال نفس الموظف، يمكنك تأكيد الحفظ. وإذا كان المقصود تعديل الرحلة السابقة، يرجى فتح أمر الحركة الموجود وتعديله بدلاً من إنشاء أمر آخر.</p>
    <asp:Literal ID="litRepeatCrewConflicts" runat="server" />
    <div style="display:flex;gap:10px;flex-wrap:wrap;justify-content:flex-start;margin-top:16px;">
      <asp:Button ID="btnConfirmRepeatCrew" runat="server" Text="نعم، حفظ كرحلة إعادة اصطحاب / إيصال" CausesValidation="false" Style="border:0;border-radius:8px;background:#7f0000;color:#fff;font-family:Tahoma;font-weight:bold;padding:11px 16px;cursor:pointer;" />
      <asp:Button ID="btnCancelRepeatCrew" runat="server" Text="إلغاء والعودة إلى الأمر" CausesValidation="false" Style="border:1px solid #bbb;border-radius:8px;background:#fff;color:#333;font-family:Tahoma;font-weight:bold;padding:11px 16px;cursor:pointer;" />
    </div>
  </div>
</asp:Panel>
                    </div>
                    </div>
                
            </div>
</div>
<asp:Panel ID="pnlCrewMap"
    runat="server"
    ClientIDMode="Static"
    Visible="false"
    CssClass="route-map-overlay noPrint"
    Style="display:flex;">

    <div class="route-map-card">

        <div class="route-map-header">

            <div class="route-map-title">

                مسار أمر الحركة رقم:

                <asp:Label ID="lblMapOrderNumber"
                    runat="server" />

            </div>

            <div class="route-map-actions">

    <button type="button"
        class="route-start-button"
        onclick="selectRouteStart('AIRPORT');">
        مكتب المطار
    </button>

    <button type="button"
        class="route-start-button"
        onclick="selectRouteStart('CITY_TERMINAL');">
        مكتب السابع
    </button>

    <asp:LinkButton ID="lnkCloseMap"
        runat="server"
        CssClass="route-map-close"
        Text="إغلاق"
        OnClick="lnkCloseMap_Click" />

</div>

        </div>

        <div id="routeSummary"
            class="route-summary">
            سيتم اختيار المكتب تلقائياً حسب منطقة الطاقم. المنطقة 1: المطار، المنطقة 2: مكتب السابع. اختر المكتب لعرض طاقمه فقط.
        </div>

        <div class="route-map-body">

            <div id="movementRouteMap"></div>

        </div>

    </div>

</asp:Panel>


   </ContentTemplate>

       <Triggers>

    <asp:AsyncPostBackTrigger
        ControlID="gvOrders"
        EventName="SelectedIndexChanged" />

    <asp:AsyncPostBackTrigger
        ControlID="btnUpdate"
        EventName="Click" />



</Triggers>
    </asp:UpdatePanel>

</div>



<style type="text/css">
    .route-decision-overlay {
        display: none;
        position: fixed;
        z-index: 999999;
        left: 0;
        top: 0;
        width: 100%;
        height: 100%;
        background: rgba(0,0,0,.38);
        align-items: center;
        justify-content: center;
        direction: rtl;
    }
    .route-decision-box {
        width: min(520px, calc(100% - 36px));
        background: #fff;
        border-radius: 14px;
        box-shadow: 0 12px 38px rgba(0,0,0,.28);
        padding: 24px;
        text-align: center;
        font-family: Tahoma, Arial, sans-serif;
    }
    .route-decision-title {
        font-size: 20px;
        font-weight: 700;
        margin-bottom: 14px;
    }
    .route-decision-message {
        font-size: 16px;
        line-height: 1.9;
        margin-bottom: 22px;
    }
    .route-decision-actions {
        display: flex;
        gap: 12px;
        justify-content: center;
    }
    .route-decision-actions button {
        min-width: 120px;
        padding: 10px 18px;
        border-radius: 8px;
        border: 0;
        cursor: pointer;
        font-family: Tahoma, Arial, sans-serif;
        font-size: 15px;
    }
    .route-yes { background: #0d6efd; color: #fff; }
    .route-no { background: #e9ecef; color: #222; }
</style>

<!-- Movement closing validation: appears in the middle of the page before an invalid amendment is saved. -->
<div id="movementCloseValidationOverlay" class="noPrint" role="dialog" aria-modal="true"
     aria-labelledby="movementCloseValidationTitle" style="display:none;position:fixed;inset:0;z-index:1200000;
     background:rgba(0,0,0,.56);align-items:center;justify-content:center;padding:16px;direction:rtl;">
  <div style="width:570px;max-width:95vw;background:#fff;border:2px solid #b71c1c;border-radius:14px;
       box-shadow:0 14px 48px rgba(0,0,0,.35);padding:22px 24px;text-align:right;font-family:Tahoma,Arial,sans-serif;">
    <div id="movementCloseValidationTitle" style="color:#9b0000;font-weight:bold;font-size:19px;margin-bottom:12px;">
      &#9888; بيانات إغلاق الحركة غير صحيحة
    </div>
    <div style="font-size:14px;line-height:1.85;color:#333;margin-bottom:8px;">لا يمكن حفظ إغلاق الحركة قبل تصحيح البيانات التالية:</div>
    <div id="movementCloseValidationMessage" style="color:#9b0000;white-space:pre-line;font-weight:bold;
         font-size:14px;line-height:1.95;max-height:40vh;overflow:auto;"></div>
    <div style="text-align:left;margin-top:18px;">
      <button type="button" onclick="hideMovementCloseValidation();" style="cursor:pointer;background:#7f0000;color:#fff;
              border:0;border-radius:9px;padding:10px 22px;font: bold 14px Tahoma,Arial,sans-serif;">
        تصحيح البيانات
      </button>
    </div>
  </div>
</div>

<div id="routeDecisionOverlay" class="route-decision-overlay">
    <div class="route-decision-box">
        <div class="route-decision-title">ترتيب مسار الطاقم</div>
        <div id="routeDecisionMessage" class="route-decision-message"></div>
        <div class="route-decision-actions">
            <button type="button" class="route-yes" onclick="routeDecisionChoose(true);">اعتماد الترتيب</button>
            <button type="button" class="route-no" onclick="routeDecisionChoose(false);">الإبقاء على الترتيب الحالي</button>
        </div>
    </div>
</div>

<script type="text/javascript">
    // Front-end feedback for common closing mistakes; VB.NET repeats the checks
    // on the server, including for direct postbacks and repeat-crew confirmation.
    var movementCloseValidationFocusId = "";

    function showMovementCloseValidation(message, focusId) {
        var box = document.getElementById("movementCloseValidationOverlay");
        var text = document.getElementById("movementCloseValidationMessage");
        movementCloseValidationFocusId = focusId || "<%= txtEndMileage.ClientID %>";
        if (text) text.textContent = message || "يرجى مراجعة بيانات العداد ووقت العودة.";
        if (box) box.style.display = "flex";
    }

    function hideMovementCloseValidation() {
        var box = document.getElementById("movementCloseValidationOverlay");
        if (box) box.style.display = "none";
        var input = document.getElementById(movementCloseValidationFocusId);
        if (input) { input.focus(); if (input.select) input.select(); }
    }

    function validateClosingBeforeSave() {
        var startField = document.getElementById("<%= txtStartMileage.ClientID %>");
        var endField = document.getElementById("<%= txtEndMileage.ClientID %>");
        var endTimeField = document.getElementById("<%= txtEnd.ClientID %>");
        if (!endField) return true;

        var endText = $.trim(endField.value || "");
        // Existing open orders may legitimately have no closing KM.
        if (!endText) return true;

        var startText = startField ? $.trim(startField.value || "") : "";
        var timeText = endTimeField ? $.trim(endTimeField.value || "") : "";
        var errors = [];
        var focus = endField.id;
        if (!startText) {
            errors.push("• أدخل قراءة العداد عند التحرك أولاً.");
            if (startField) focus = startField.id;
        }

        // Only compare immediately when decimal values are unambiguous.
        // Other formats are checked by the server using its SQL-compatible parser.
        var plainNumber = /^\d+(?:\.\d+)?$/;
        if (plainNumber.test(startText) && plainNumber.test(endText)) {
            if (Number(endText) <= Number(startText)) {
                errors.push("• قراءة العداد عند العودة يجب أن تكون أكبر من قراءة العداد عند التحرك.");
                focus = endField.id;
            }
        } else if (endText.charAt(0) === "-") {
            errors.push("• قراءة العداد عند العودة لا يمكن أن تكون سالبة.");
            focus = endField.id;
        }
        if (!timeText) {
            errors.push("• أدخل وقت العودة لإغلاق الحركة مع قراءة العداد النهائية.");
            if (errors.length === 1 && endTimeField) focus = endTimeField.id;
        }
        if (errors.length) {
            showMovementCloseValidation(errors.join("\n"), focus);
            return false;
        }
        return true;
    }

    function countAmendCrewRows() {
        var count = 0;
        $("#pickupBody tr, #arrivalBody tr").each(function () {
            var hasValue = false;
            $(this).find("input[type='text']").each(function () {
                if ($.trim($(this).val()) !== "") {
                    hasValue = true;
                    return false;
                }
            });
            if (hasValue) count++;
        });
        return count;
    }

    function normalizeDisplayedRouteOrder() {
        normalizeRouteTable(
            "pickupBody",
            ["arrid", "arrname", "arrAddress_", "ArrTime_"]
        );

        normalizeRouteTable(
            "arrivalBody",
            ["txtUpID_", "txtUpName_", "txtUpAddress_", "txtUpTime_"]
        );
    }

    function normalizeRouteTable(tbodyId, prefixes) {
        var rows = $("#" + tbodyId + " tr").get();
        var data = [];

        $.each(rows, function (_, row) {
            var item = [];
            $.each(prefixes, function (_, prefix) {
                var input = $(row).find("input[id*='" + prefix + "']").first();
                item.push(input.length ? input.val() : "");
            });
            data.push(item);
        });

        for (var i = 1; i <= 10; i++) {
            var item = (i <= data.length) ? data[i - 1] : ["", "", "", ""];
            for (var c = 0; c < prefixes.length; c++) {
                var ctl = $("[id$='" + prefixes[c] + i + "']");
                if (ctl.length) ctl.val(item[c] || "");
            }
        }
    }

    function prepareAmendSave() {
        // Validate closing fields before any route-order confirmation/postback.
        if (!validateClosingBeforeSave()) return false;

        var decision = $("#<%= hfRouteRequest.ClientID %>").val();

        // Second/programmatic click after the officer has chosen YES or NO.
        if (decision === "YES" || decision === "NO") {
            normalizeDisplayedRouteOrder();
            getPickupOrder();
            document.getElementById('<%= hfCrewSavePostback.ClientID %>').value = '1';
            return true;
        }

        // With fewer than two crew rows there is nothing useful to rearrange.
        if (countAmendCrewRows() < 2) {
            $("#<%= hfRouteRequest.ClientID %>").val("NO");
            normalizeDisplayedRouteOrder();
            getPickupOrder();
            document.getElementById('<%= hfCrewSavePostback.ClientID %>').value = '1';
            return true;
        }

        var overlay = document.getElementById("routeDecisionOverlay");
        var msg = document.getElementById("routeDecisionMessage");

        if (msg) {
            msg.textContent = "هل تريد إعادة ترتيب الطاقم حسب المواقع قبل حفظ التعديل؟";
        }
        if (overlay) {
            overlay.style.display = "flex";
        }

        // Critical: stop the first postback. Confirmation happens in the browser.
        return false;
    }

    // Show only after the SQL transaction has committed successfully.
    // Printing never happens before the officer chooses Yes.
    function tmsAmendSavedSuccessfully(isLinked) {
        var saved = document.getElementById('tmsSavedAmendNotice');
        if (!saved) {
            saved = document.createElement('div');
            saved.id = 'tmsSavedAmendNotice';
            saved.className = 'noPrint';
            saved.style.cssText = 'position:fixed;inset:0;z-index:2000000;background:rgba(0,0,0,.55);display:flex;align-items:center;justify-content:center;direction:rtl;font-family:Tahoma,Arial,sans-serif';
            saved.innerHTML = '<div role="dialog" aria-modal="true" style="background:#fff;border-radius:14px;padding:26px;text-align:center;width:420px;max-width:92vw;box-shadow:0 10px 38px rgba(0,0,0,.35)">' +
                '<h3 style="color:#14732f;margin:0 0 12px">✓ تم حفظ أمر الحركة بنجاح</h3>' +
                '<p style="font-size:16px;color:#333;margin:0 0 22px">هل تريد طباعة أمر الحركة الآن؟</p>' +
                '<div style="display:flex;justify-content:center;gap:12px">' +
                '<button id="tmsPrintSavedYes" type="button" style="background:#7f0000;color:white;border:0;border-radius:8px;padding:11px 23px;cursor:pointer;font-weight:bold">نعم، طباعة</button>' +
                '<button id="tmsPrintSavedNo" type="button" style="background:white;color:#333;border:1px solid #aaa;border-radius:8px;padding:11px 23px;cursor:pointer;font-weight:bold">لا، شكراً</button>' +
                '</div></div>';
            document.body.appendChild(saved);
        }
        saved.style.display = 'flex';
        function finish() {
            saved.style.display = 'none';
            if (isLinked) {
                window.close();
                // Normal browser tabs cannot always close themselves.
                if (!window.closed) {
                    var area = document.getElementById('printArea');
                    if (area) area.style.display = 'none';
                    saved.style.display = 'flex';
                    saved.innerHTML = '<div style="background:white;border-radius:12px;padding:25px;text-align:center;max-width:90vw"><h3 style="color:green">تم حفظ التعديل بنجاح</h3><p>يمكنك إغلاق هذه الصفحة.</p><button type="button" onclick="window.close();" style="padding:10px 20px;cursor:pointer">إغلاق</button></div>';
                }
            }
        }
        document.getElementById('tmsPrintSavedYes').onclick = function () {
            saved.style.display = 'none';
            // Chrome returns from print() once the print dialog is dismissed.
            window.print();
            finish();
        };
        document.getElementById('tmsPrintSavedNo').onclick = finish;
    }

    function showRouteDecisionModal(message, yesButtonId, noButtonId) {
        var msg = document.getElementById("routeDecisionMessage");
        var overlay = document.getElementById("routeDecisionOverlay");
        if (msg) msg.textContent = message;
        if (overlay) overlay.style.display = "flex";
    }

    function routeDecisionChoose(useSuggestedOrder) {
        var overlay = document.getElementById("routeDecisionOverlay");
        if (overlay) overlay.style.display = "none";

        // Capture the exact visual order BEFORE any UpdatePanel postback can rebuild the rows.
        normalizeDisplayedRouteOrder();

        $("#<%= hfRouteRequest.ClientID %>").val(
            useSuggestedOrder ? "YES" : "NO"
        );

        // Now perform the one and only save postback.
        document.getElementById("<%= btnUpdate.ClientID %>").click();
    }
</script>

</form>
</body>
</html>