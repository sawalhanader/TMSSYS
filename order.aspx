<%@ Page Language="VB" AutoEventWireup="false" CodeFile="order.aspx.vb" Inherits="order" MaintainScrollPositionOnPostback="true" %>
<%@ Register Assembly="AjaxControlToolkit" Namespace="AjaxControlToolkit" TagPrefix="ajaxToolkit" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml" dir="rtl" lang="ar">
<head id="Head1" runat="server">
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>أمر حركة مركبة</title>

<script src="https://ajax.googleapis.com/ajax/libs/jquery/1.12.4/jquery.min.js"></script>
<script src="https://ajax.googleapis.com/ajax/libs/jqueryui/1.12.1/jquery-ui.min.js"></script>
<link rel="stylesheet" href="https://ajax.googleapis.com/ajax/libs/jqueryui/1.12.1/themes/smoothness/jquery-ui.css" />
<script src="js/Timepicker.js"></script>
<link rel="stylesheet" href="css/timepicker-addon.css" />
<link rel="stylesheet" href="css/tms-unified.css" />

<link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css" />
<script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
<link rel="stylesheet" href="https://unpkg.com/leaflet-routing-machine@3.2.12/dist/leaflet-routing-machine.css" />
<script src="https://unpkg.com/leaflet-routing-machine@3.2.12/dist/leaflet-routing-machine.js"></script>

<style type="text/css">
*{box-sizing:border-box}body{margin:0;font-family:"Segoe UI",Tahoma,Arial,sans-serif;background:#f4f5f7;color:#222}.page{max-width:1200px;margin:20px auto 40px;padding:0 16px}.page-header,.card-header,.page-footer,.order-number,.mapRouteTools{display:flex;align-items:center}.page-header{justify-content:space-between;gap:16px;flex-wrap:wrap;margin-bottom:16px}.page-title{font-size:20px;font-weight:700;color:#7f0000}.order-number{gap:8px;font-size:16px}.order-number-label{color:#555}.order-number-value{min-width:80px;padding:4px 10px;border-radius:999px;background:#fff;border:1px solid #e0e0e0;text-align:center;font-weight:600;color:#7f0000}.card{background:#fff;border-radius:14px;padding:18px 20px 20px;margin-bottom:16px;box-shadow:0 2px 6px rgba(0,0,0,.05)}.card-header{justify-content:space-between;margin-bottom:12px;gap:12px}.card-title{font-size:18px;font-weight:700;color:#7f0000;margin:0}.grid-2,.grid-3,.grid-responsive-2{display:grid;gap:12px 24px}.grid-2{grid-template-columns:repeat(2,minmax(0,1fr))}.grid-3{grid-template-columns:repeat(3,minmax(0,1fr))}.grid-responsive-2{grid-template-columns:repeat(2,minmax(0,1fr));gap:16px}.field{display:flex;flex-direction:column;gap:4px}.field label{font-size:13px;color:#555}.asp-input,.asp-input1{width:100%;padding:7px 10px;border-radius:8px;border:1px solid #d0d0d0;font-size:13px;text-align:center}.asp-input:focus,.asp-input1:focus{outline:none;border-color:#c62828;box-shadow:0 0 0 2px rgba(198,40,40,.15)}.sub-card{background:#fafafa;border-radius:12px;padding:12px;border:1px solid #e0e0e0}.sub-card-title{font-size:15px;font-weight:700;color:#7f0000;margin-bottom:8px;text-align:center}.trip-table{width:100%;border-collapse:collapse;font-size:12px}.trip-table th{background:#7f0000;color:#fff;padding:6px 4px;border:1px solid #6a0000}.trip-table td{padding:3px;border:1px solid #e0e0e0}.trip-table .asp-input{border:none;border-radius:0;padding:4px 6px;font-size:12px}.btn{border:none;padding:8px 18px;border-radius:999px;font-size:13px;cursor:pointer;display:inline-flex;align-items:center;justify-content:center;gap:6px}.btn-primary{background:#7f0000;color:#fff}.btn-secondary{background:#fff;color:#333;border:1px solid #d0d0d0}.page-footer{justify-content:flex-start;gap:10px;flex-wrap:wrap}.mapLink{color:#0066cc;font-weight:bold;text-decoration:none;cursor:pointer}.mapLink:hover{color:#cc0000;text-decoration:underline}.popupOverlay{position:fixed;inset:0;background:rgba(0,0,0,.35);display:flex;align-items:center;justify-content:center;z-index:999999}.popupCard{width:980px;max-width:95vw;max-height:85vh;overflow:auto;background:#fff;border:1px solid #ddd;border-radius:14px;padding:12px;box-shadow:0 10px 30px rgba(0,0,0,.25)}.popupHeader{display:flex;justify-content:space-between;margin-bottom:10px}.popupTitle{font-weight:800;color:#7f0000}.popupClose{font-size:16px;color:#c62828;text-decoration:none}.gv{width:100%;border-collapse:collapse;font-size:13px}.gv th{background:#7f0000;color:#fff;padding:8px;text-align:center}.gv td{border:1px solid #eee;padding:6px}.save-bar{height:100%;width:30%;background:#000;animation:indeterminate 1.2s infinite linear}@keyframes indeterminate{0%{transform:translateX(-100%);width:30%}50%{width:55%}100%{transform:translateX(300%);width:30%}}
.mapPopup{position:fixed;inset:0;background:rgba(0,0,0,.6);z-index:99999}.mapBox{width:95%;height:90%;background:#fff;margin:20px auto;border-radius:10px;position:relative;padding:72px 10px 10px}.closeMap{position:absolute;right:15px;top:12px;z-index:999999;color:red;font-weight:bold;text-decoration:none}.mapRouteTools{position:absolute;top:8px;right:120px;left:15px;min-height:38px;z-index:999998;gap:8px;direction:rtl;flex-wrap:wrap}.routeSelect{min-width:125px;padding:7px;border:1px solid #aaa;border-radius:7px;font-family:Tahoma}.routeButton{border:none;border-radius:8px;padding:8px 15px;cursor:pointer;font-family:Tahoma;font-size:13px;font-weight:bold}.routeCalculateButton{background:#7f0000;color:#fff}.routeClearButton{background:#fff;color:#333;border:1px solid #aaa}.whatsappRouteButton{background:#25d366;color:#fff}.whatsappRouteButton:disabled{background:#999;color:#eee;cursor:not-allowed}.routeSummary{background:#fff;border:1px solid #ddd;border-radius:8px;padding:7px 12px;font-family:Tahoma;font-size:13px;font-weight:bold;color:#7f0000}.routeNumberIcon{background:transparent;border:none}.routeNumber{width:34px;height:34px;line-height:29px;border-radius:50%;background:#7f0000;border:3px solid #fff;color:#fff;text-align:center;font-size:14px;font-weight:bold;box-shadow:0 2px 7px rgba(0,0,0,.55)}.routeStartNumber{background:#006400}.poiTextLabel{background:#fff;border:2px solid #9b4b4b;color:#7f0000;font-weight:bold;font-size:14px;padding:5px 10px;border-radius:5px;white-space:nowrap;text-align:center;box-shadow:0 1px 3px rgba(0,0,0,.25)}#crewMap{width:100%;height:100%}.leaflet-routing-container{display:none!important}
.drag-handle{width:20px;min-width:20px;text-align:center;cursor:move;color:#7f0000;font-size:16px;font-weight:bold;user-select:none;touch-action:none}.drag-row td{background:#fff}.row-placeholder td{height:42px;background:#fff3f3!important;border:2px dashed #7f0000!important}.ui-sortable-helper{background:#fff;box-shadow:0 5px 14px rgba(0,0,0,.25)}
@media(max-width:900px){.grid-2,.grid-3,.grid-responsive-2{grid-template-columns:1fr}}@media(max-width:700px){.mapRouteTools{right:10px;left:10px;top:45px;flex-wrap:wrap}.mapBox{padding-top:110px}.routeSummary{width:100%}}
@media print{.noPrint,.drag-col{display:none!important}@page{size:A4 portrait;margin:1mm}html,body{background:#fff!important;font-family:Tahoma!important}.print-two-columns{display:flex!important;flex-direction:row!important;gap:5px!important;width:100%!important}.print-two-columns .sub-card{width:49%!important}.card{border:1px solid #ddd!important;box-shadow:none!important;padding:8px 10px!important;margin-bottom:6px!important}.trip-table{font-size:13px!important;font-weight:700!important}.trip-table th,.trip-table td{padding:3px!important}.asp-input,.asp-input1{font-size:12px!important;font-weight:700!important;padding:3px 5px!important}}
</style>

<!-- Original page-design rules. Sorting only adds the narrow drag column. -->
<style type="text/css">
body{margin:0;padding:0;font-family:"Segoe UI",Tahoma,Arial,sans-serif;background-color:#f4f5f7;color:#222}
.page{max-width:1200px;margin:20px auto 40px auto;padding:0 16px}
.page-header{display:flex;justify-content:space-between;align-items:center;gap:16px;margin-bottom:16px;flex-wrap:wrap}
.page-title{font-size:20px;font-weight:700;color:#7f0000}
.order-number{display:flex;align-items:center;gap:8px;font-size:16px}
.order-number-label{color:#555}
.order-number-value{min-width:80px;padding:4px 10px;border-radius:999px;background-color:#fff;border:1px solid #e0e0e0;text-align:center;font-weight:600;color:#7f0000}
.card{background-color:#fff;border-radius:14px;padding:18px 20px 20px 20px;margin-bottom:16px;box-shadow:0 2px 6px rgba(0,0,0,.05)}
.card-header{display:flex;align-items:center;justify-content:space-between;margin-bottom:12px;gap:12px}
.card-title{font-size:18px;font-weight:700;color:#7f0000;position:relative;padding-bottom:4px}
.card-title:after{content:"";position:absolute;right:0;bottom:0;width:40px;height:2px;background-color:#c62828;border-radius:999px}
.grid-2{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:12px 24px}
.grid-3{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px 24px}
.grid-responsive-2{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:16px}
.print-two-columns{display:flex!important;flex-direction:row!important;justify-content:space-between!important;gap:5px!important;width:100%!important}
.print-two-columns .sub-card{width:49%!important;margin-bottom:8px!important}
.print-two-columns table{width:100%!important}
.field{display:flex;flex-direction:column;gap:4px}
.field label{font-size:13px;color:#555}
.asp-input{padding:7px 10px;border-radius:8px;border:1px solid #d0d0d0;font-size:13px;width:100%}
.asp-input:focus{outline:none;border-color:#c62828;box-shadow:0 0 0 2px rgba(198,40,40,.15)}
.asp-input1{padding:7px 10px;border-radius:8px;border:1px solid #d0d0d0;font-size:13px;text-align:center!important}
.sub-card{background-color:#fafafa;border-radius:12px;padding:12px 12px 14px 12px;border:1px solid #e0e0e0}
.sub-card-title{font-size:15px;font-weight:700;color:#7f0000;margin-bottom:8px;text-align:center}
.trip-table{width:100%;border-collapse:collapse;font-size:12px}
.trip-table thead th{background-color:#7f0000;color:#fff;padding:6px 4px;text-align:center;font-weight:600;border:1px solid #6a0000;white-space:nowrap}
.trip-table tbody td{padding:3px;border:1px solid #e0e0e0}
.trip-table .asp-input{border-style:none;border-color:inherit;border-width:medium;border-radius:0;width:100%;padding:4px 6px;font-size:12px;margin-left:0}
.trip-table .asp-input:focus{box-shadow:none;border:none;outline:2px solid rgba(198,40,40,.35)}
.page-footer{display:flex;justify-content:flex-start;gap:10px;margin-top:10px;flex-wrap:wrap}
.btn{border:none;padding:8px 18px;border-radius:999px;font-size:13px;cursor:pointer;display:inline-flex;align-items:center;justify-content:center;gap:6px;transition:transform .08s ease-out,box-shadow .08s ease-out,background-color .15s}
.btn-primary{background-color:#7f0000;color:#fff;box-shadow:0 2px 4px rgba(0,0,0,.2)}
.btn-primary:hover{background-color:#9b0000;transform:translateY(-1px);box-shadow:0 4px 8px rgba(0,0,0,.25)}
.btn-secondary{background-color:#fff;color:#333;border:1px solid #d0d0d0}
.btn-secondary:hover{background-color:#f1f1f1;transform:translateY(-1px)}
.style1{width:80px}.style3{width:280px}.style4{width:380px}.style5{width:80px}
@media(max-width:900px){.grid-2,.grid-3,.grid-responsive-2{grid-template-columns:1fr}}
@media print{
  .drag-col{display:none!important}
  @page{size:A4 portrait;margin:1mm}
  html,body{background:#fff!important;-webkit-print-color-adjust:exact!important;print-color-adjust:exact!important;font-family:Tahoma!important;height:auto!important}
  .noPrint{display:none!important}
  .printRow2,.twoTables,.print-two-columns{display:flex!important;flex-direction:row!important;flex-wrap:nowrap!important;gap:6px!important;width:100%!important;break-inside:avoid!important;page-break-inside:avoid!important}
  .card{border:1px solid #ddd!important;box-shadow:none!important;margin-bottom:6px!important;padding:8px 10px!important;break-inside:avoid!important;page-break-inside:avoid!important}
  .sub-card{border:1px solid #e0e0e0!important;padding:6px!important;break-inside:avoid!important;page-break-inside:avoid!important}
  .page-header{margin-bottom:6px!important}.page-title{font-size:18px!important;font-weight:900!important}
  .card-title,.title,.sub-card-title{font-size:16px!important;font-weight:900!important;margin:0 0 4px 0!important;padding:0!important}
  .trip-table{width:100%!important;border-collapse:collapse!important;table-layout:auto!important;font-size:16px!important;font-weight:900!important}
  .trip-table th,.trip-table td{padding:3px!important;border:1px solid #e0e0e0!important;vertical-align:top!important}
  .trip-table th{background:#7f0000!important;color:#fff!important;white-space:nowrap!important;font-weight:900!important;text-align:center!important}
  .asp-input,.asp-input1{box-sizing:border-box!important;font-size:13px!important;font-weight:900!important;padding:3px 5px!important;line-height:15px!important;min-height:22px!important;height:auto!important;border-radius:6px!important;border:1px solid #999!important;background:#fff!important}
  input[placeholder*="yyyy"],input[placeholder*="HH"],input[placeholder*="mm"],.date-center,.time-center{direction:ltr!important;unicode-bidi:plaintext!important;text-align:right!important;font-weight:900!important}
  .trip-table th:nth-child(2),.trip-table td:nth-child(2){width:7ch!important;min-width:7ch!important;max-width:7ch!important}
  .trip-table td:nth-child(4){white-space:normal!important;overflow-wrap:anywhere!important;word-break:break-word!important}
  table,tr,td,th,.card,.sub-card{break-inside:avoid!important;page-break-inside:avoid!important}
}
</style>

<script type="text/javascript">
function initPickers(){var timeBox=$('#<%= txtStartTime.ClientID %>');var endTimeBox=$('#<%= txtEndTime.ClientID %>');var dateBox=$('#<%= TextBox10.ClientID %>');var pickDate=$('#<%= PICKDATE.ClientID %>');if(timeBox.length&&$.fn.timepicker){try{timeBox.timepicker('remove')}catch(e){}timeBox.timepicker()}if(endTimeBox.length&&$.fn.timepicker){try{endTimeBox.timepicker('remove')}catch(e){}endTimeBox.timepicker()}if(dateBox.length&&$.fn.datepicker){try{dateBox.datepicker('destroy')}catch(e){}dateBox.datepicker({dateFormat:'yy-mm-dd'})}if(pickDate.length&&$.fn.datepicker){try{pickDate.datepicker('destroy')}catch(e){}pickDate.datepicker({dateFormat:'yy-mm-dd'})}}
var officeBusData=<%= BusOfficeData %>,selectedOfficeBus=null;
function loadOfficeBusList(){var selector=document.getElementById("ddlOfficeBus");if(!selector)return;selector.options.length=0;selector.options.add(new Option("اختر المركبة",""));selectedOfficeBus=null;if(!officeBusData)officeBusData=[];for(var i=0;i<officeBusData.length;i++){var bus=officeBusData[i],number=String(bus.BusNumber||"");if(number==="")continue;var label=number;if(bus.DeviceName)label+=" - "+bus.DeviceName;selector.options.add(new Option(label,number))}updateWhatsAppButtonState()}
function officeBusChanged(){var selector=document.getElementById("ddlOfficeBus");selectedOfficeBus=null;if(selector&&selector.selectedIndex>0){for(var i=0;i<officeBusData.length;i++)if(String(officeBusData[i].BusNumber||"")===String(selector.value||"")){selectedOfficeBus=officeBusData[i];break}}updateWhatsAppButtonState()}
function updateWhatsAppButtonState(){var button=document.getElementById("btnShareCrewRoute"),locations=window.lastCalculatedRouteLocations||[];if(button)button.disabled=!(locations.length>=2&&selectedOfficeBus&&String(selectedOfficeBus.MobileNumber||"").replace(/\D/g,"")!=="")}
function pageLoad(sender,args){initPickers();initMovementTableSorting();AttachEnterMove();if(document.getElementById("ddlOfficeBus"))loadOfficeBusList()}
function showRouteDecisionModal(message, yesClientId, noClientId) {
  var old = document.getElementById('tmsRouteConfirmOverlay');
  if (old && old.parentNode) old.parentNode.removeChild(old);
  var overlay = document.createElement('div');
  overlay.id = 'tmsRouteConfirmOverlay';
  overlay.setAttribute('role', 'presentation');
  overlay.style.cssText = 'position:fixed;inset:0;z-index:2147483647;background:rgba(0,0,0,.50);display:flex;align-items:center;justify-content:center;padding:16px;box-sizing:border-box;';
  var dialog = document.createElement('div');
  dialog.setAttribute('role', 'dialog');
  dialog.setAttribute('aria-modal', 'true');
  dialog.setAttribute('aria-label', 'تأكيد ترتيب المسار');
  dialog.style.cssText = 'width:min(440px,100%);background:#fff;color:#222;border-radius:12px;padding:24px;box-shadow:0 16px 48px rgba(0,0,0,.3);font-family:Tahoma,Arial,sans-serif;text-align:center;direction:rtl;box-sizing:border-box;';
  var title = document.createElement('div');
  title.textContent = 'تأكيد ترتيب المسار';
  title.style.cssText = 'font-size:19px;font-weight:bold;margin-bottom:14px;';
  var body = document.createElement('div');
  body.textContent = message;
  body.style.cssText = 'font-size:15px;line-height:1.9;white-space:pre-wrap;margin-bottom:22px;';
  var actions = document.createElement('div');
  actions.style.cssText = 'display:flex;justify-content:center;gap:12px;';
  function choose(id) {
    overlay.parentNode.removeChild(overlay);
    var target = document.getElementById(id);
    if (target) target.click();
    else window.alert('تعذر إكمال تأكيد ترتيب المسار. يرجى تحديث الصفحة.');
  }
  function makeButton(label, primary, id) {
    var button = document.createElement('button');
    button.type = 'button';
    button.textContent = label;
    button.style.cssText = 'min-width:100px;border-radius:8px;padding:10px 20px;cursor:pointer;font-family:inherit;font-size:15px;font-weight:bold;border:1px solid #800020;' + (primary ? 'background:#800020;color:#fff;' : 'background:#fff;color:#800020;');
    button.onclick = function () { choose(id); };
    return button;
  }
  actions.appendChild(makeButton('نعم', true, yesClientId));
  actions.appendChild(makeButton('لا', false, noClientId));
  dialog.appendChild(title);
  dialog.appendChild(body);
  dialog.appendChild(actions);
  overlay.appendChild(dialog);
  document.body.appendChild(overlay);
  actions.firstChild.focus();
}
function printA4RJ(){window.print();return false}

function tmsPreserveManualOrder(){
  if(!window.jQuery)return true;
  var groups=[['txtUpID_','txtUpName_','txtUpAddress_','txtUpTime_'],['arrid','arrname','arrAddress_','ArrTime_']];
  $('.trip-table tbody').each(function(groupIndex){
    if(groupIndex>=groups.length)return;
    var prefixes=groups[groupIndex],values=[];
    $(this).children('tr').each(function(){
      var tr=$(this),item=[];
      prefixes.forEach(function(prefix){var el=tr.find('input[id*="'+prefix+'"]').first();item.push(el.length?el.val():'');});
      values.push(item);
    });
    for(var n=1;n<=10;n++){
      var row=values[n-1]||['','','',''];
      prefixes.forEach(function(prefix,c){var ctl=$('[id$="'+prefix+n+'"]');if(ctl.length)ctl.val(row[c]);});
    }
  });
  return true;
}


function sortableWidthHelper(event,row){var originals=row.children(),helper=row.clone();helper.children().each(function(index){$(this).width(originals.eq(index).outerWidth())});return helper}
function initMovementTableSorting(){if(!window.jQuery||!$.fn.sortable)return;$(".trip-table tbody").each(function(){var body=$(this),table=body.closest(".trip-table"),headerRow=table.find("thead tr").first();if(headerRow.children(".drag-col").length===0){headerRow.prepend("<th class='drag-col noPrint' style='width:20px;min-width:20px'></th>")}body.children("tr").each(function(){var row=$(this);row.addClass("drag-row");if(row.children(".drag-handle").length===0){row.prepend("<td class='drag-handle drag-col noPrint' title='اسحب لتغيير الترتيب'>☰</td>")}});if(body.hasClass("ui-sortable")){try{body.sortable("destroy")}catch(error){}}body.sortable({items:"> tr",handle:".drag-handle",helper:sortableWidthHelper,placeholder:"row-placeholder",cursor:"move",axis:"y",tolerance:"pointer",start:function(event,ui){ui.placeholder.html("<td colspan='5'>&nbsp;</td>");ui.placeholder.height(ui.item.outerHeight())}})})}
function tmsLookupBusOnEnter(e){e=e||window.event;var key=e.keyCode||e.which;if(e.key==='Enter'||key===13){if(e.preventDefault)e.preventDefault();e.returnValue=false;var lookup=document.getElementById('btnLookupBus');if(lookup){lookup.click();}return false;}return true;}
function SetNextFocusOnEnter(e){e=e||window.event;var key=e.keyCode||e.which;if(e.key!=='Enter'&&key!==13)return true;if(e.preventDefault)e.preventDefault();e.returnValue=false;var obj=e.target||e.srcElement;var id=obj.id;var nextId="";if(id.indexOf("txtUpID_")>=0||id.indexOf("txtUpName_")>=0){var n=parseInt(id.substring(id.lastIndexOf("_")+1),10);if(n<10)nextId=id.substring(0,id.lastIndexOf("_")+1)+(n+1)}else if(id.indexOf("arrid")>=0){var m=id.match(/arrid(\d+)$/);if(m&&parseInt(m[1],10)<10)nextId=id.replace(/arrid\d+$/,"arrid"+(parseInt(m[1],10)+1))}else if(id.indexOf("arrname")>=0){var m2=id.match(/arrname(\d+)$/);if(m2&&parseInt(m2[1],10)<10)nextId=id.replace(/arrname\d+$/,"arrname"+(parseInt(m2[1],10)+1))}if(nextId!==""){var hf=document.getElementById('<%= hfNextFocus.ClientID %>');if(hf)hf.value=nextId}if(typeof __doPostBack==="function"&&obj.name){__doPostBack(obj.name,"")}else if(obj.onchange){obj.onchange()}return false}
function AttachEnterMove(){var inputs=document.getElementsByTagName("input");for(var i=0;i<inputs.length;i++){var id=inputs[i].id;if(id.indexOf("txtUpID_")>=0||id.indexOf("txtUpName_")>=0||id.indexOf("arrid")>=0||id.indexOf("arrname")>=0)inputs[i].onkeydown=SetNextFocusOnEnter}}
</script>
<script src="js/tms-i18n.js"></script>
</head>
<body>
<form id="form1" runat="server">
<asp:ScriptManager ID="ScriptManager1" runat="server"></asp:ScriptManager>

<asp:UpdatePanel ID="upMain" runat="server" UpdateMode="Conditional" ChildrenAsTriggers="true">
<ContentTemplate>
<asp:HiddenField ID="hfNextFocus" runat="server" />
<asp:HiddenField ID="HiddenField1" runat="server" />
<asp:HiddenField ID="hfPickRow" runat="server" />
<asp:HiddenField ID="hfArrRow" runat="server" />

<asp:Panel ID="pnlPickPopup" runat="server" Visible="false" CssClass="popupOverlay">
<div class="popupCard"><div class="popupHeader"><div class="popupTitle">نتائج البحث</div><asp:LinkButton ID="btnClosePopup" runat="server" CssClass="popupClose" OnClick="btnClosePopup_Click">✖</asp:LinkButton></div>
<asp:GridView ID="gvPickPopup" runat="server" AutoGenerateColumns="False" CssClass="gv" DataKeyNames="CID" OnRowCommand="gvPickPopup_RowCommand"><Columns><asp:ButtonField Text="اختيار" CommandName="Choose" /><asp:BoundField DataField="CID" HeaderText="الرقم" /><asp:BoundField DataField="CArName" HeaderText="الاسم" /><asp:BoundField DataField="CAdd" HeaderText="العنوان" /><asp:BoundField DataField="PickupTime" HeaderText="الوقت" /></Columns></asp:GridView>
<div style="margin-top:10px;text-align:left"><asp:Button ID="btnClosePopup2" runat="server" Text="إغلاق" CssClass="btn btn-secondary" OnClick="btnClosePopup_Click" /></div></div>
</asp:Panel>

<asp:Panel ID="pnlArrPopup" runat="server" Visible="false" CssClass="popupOverlay">
<div class="popupCard"><div class="popupHeader"><div class="popupTitle">نتائج البحث (النزول)</div><asp:LinkButton ID="btnCloseArrPopup" runat="server" CssClass="popupClose" OnClick="btnCloseArrPopup_Click">✖</asp:LinkButton></div>
<asp:GridView ID="gvArrPopup" runat="server" AutoGenerateColumns="False" CssClass="gv" DataKeyNames="ID" OnRowCommand="gvArrPopup_RowCommand"><Columns><asp:ButtonField Text="اختيار" CommandName="Choose" /><asp:BoundField DataField="ID" HeaderText="الرقم" /><asp:BoundField DataField="Name" HeaderText="الاسم" /><asp:BoundField DataField="HomeAddress" HeaderText="العنوان" /></Columns></asp:GridView>
<div style="margin-top:10px;text-align:left"><asp:Button ID="btnCloseArrPopup2" runat="server" Text="إغلاق" CssClass="btn btn-secondary" OnClick="btnCloseArrPopup_Click" /></div></div>
</asp:Panel>

<div id="printArea" runat="server" ClientIDMode="Static"><div class="page">
<header class="page-header"><div class="page-title tms-hide-tab-header">أمر حركة مركبة</div><div class="order-number"><span id="spOrderNumber" runat="server" class="order-number-label">رقم أمر الحركة:</span><asp:Label ID="lblOrderNumber" runat="server" CssClass="order-number-value"></asp:Label></div></header>
<section class="card"><div class="card-header"><h2 class="card-title">بيانات المركبة</h2><div class="order-number"><span class="order-number-label">  مأمور النقليات:</span><asp:Label ID="Label2" runat="server" CssClass="order-number-value"></asp:Label></div></div>
<div class="grid-2"><div class="field"><label>رقم المركبة</label><asp:TextBox ID="TextBox21" runat="server" CssClass="asp-input" AutoPostBack="true" onkeydown="return tmsLookupBusOnEnter(event);"></asp:TextBox><asp:Button ID="btnLookupBus" runat="server" ClientIDMode="Static" Text="Lookup bus" CausesValidation="false" UseSubmitBehavior="false" OnClick="btnLookupBus_Click" Style="display:none" /></div><div class="field"><label>اسم السائق</label><asp:TextBox ID="txtDriverName" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></div><div class="field"><label>تاريخ التحرك</label><asp:TextBox ID="TextBox10" runat="server" CssClass="asp-input" ForeColor="#CE3000" placeholder="yyyy-MM-dd" autocomplete="off"></asp:TextBox></div><div class="field"><label>الساعة</label><asp:TextBox ID="txtStartTime" runat="server" CssClass="asp-input" placeholder="HH:mm" autocomplete="off"></asp:TextBox></div></div></section>
<section class="card"><div class="card-header"><h2 class="card-title">تفاصيل الرحلة</h2></div><div class="grid-responsive-2 print-two-columns">
<div class="sub-card"><div class="sub-card-title">جدول الصعود</div><div class="noPrint"><asp:TextBox ID="PICKDATE" runat="server" CssClass="asp-input1" ForeColor="#CE3000" placeholder="yyyy-MM-dd" autocomplete="off"></asp:TextBox></div><table class="trip-table"><thead><tr><th class="style1">الرقم</th><th class="style3">الاسم</th><th class="style4">العنوان</th><th class="style5">الوقت</th></tr></thead><tbody id="pickupBody">
<tr>
<td class="style1"><asp:TextBox ID="txtUpID_1" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style3"><asp:TextBox ID="txtUpName_1" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style4"><asp:TextBox ID="txtUpAddress_1" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
<td class="style5"><asp:TextBox ID="txtUpTime_1" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
</tr>
<tr>
<td class="style1"><asp:TextBox ID="txtUpID_2" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style3"><asp:TextBox ID="txtUpName_2" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style4"><asp:TextBox ID="txtUpAddress_2" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
<td class="style5"><asp:TextBox ID="txtUpTime_2" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
</tr>
<tr>
<td class="style1"><asp:TextBox ID="txtUpID_3" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style3"><asp:TextBox ID="txtUpName_3" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style4"><asp:TextBox ID="txtUpAddress_3" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
<td class="style5"><asp:TextBox ID="txtUpTime_3" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
</tr>
<tr>
<td class="style1"><asp:TextBox ID="txtUpID_4" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style3"><asp:TextBox ID="txtUpName_4" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style4"><asp:TextBox ID="txtUpAddress_4" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
<td class="style5"><asp:TextBox ID="txtUpTime_4" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
</tr>
<tr>
<td class="style1"><asp:TextBox ID="txtUpID_5" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style3"><asp:TextBox ID="txtUpName_5" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style4"><asp:TextBox ID="txtUpAddress_5" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
<td class="style5"><asp:TextBox ID="txtUpTime_5" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
</tr>
<tr>
<td class="style1"><asp:TextBox ID="txtUpID_6" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style3"><asp:TextBox ID="txtUpName_6" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style4"><asp:TextBox ID="txtUpAddress_6" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
<td class="style5"><asp:TextBox ID="txtUpTime_6" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
</tr>
<tr>
<td class="style1"><asp:TextBox ID="txtUpID_7" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style3"><asp:TextBox ID="txtUpName_7" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style4"><asp:TextBox ID="txtUpAddress_7" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
<td class="style5"><asp:TextBox ID="txtUpTime_7" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
</tr>
<tr>
<td class="style1"><asp:TextBox ID="txtUpID_8" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style3"><asp:TextBox ID="txtUpName_8" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style4"><asp:TextBox ID="txtUpAddress_8" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
<td class="style5"><asp:TextBox ID="txtUpTime_8" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
</tr>
<tr>
<td class="style1"><asp:TextBox ID="txtUpID_9" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style3"><asp:TextBox ID="txtUpName_9" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style4"><asp:TextBox ID="txtUpAddress_9" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
<td class="style5"><asp:TextBox ID="txtUpTime_9" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
</tr>
<tr>
<td class="style1"><asp:TextBox ID="txtUpID_10" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style3"><asp:TextBox ID="txtUpName_10" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style4"><asp:TextBox ID="txtUpAddress_10" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
<td class="style5"><asp:TextBox ID="txtUpTime_10" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
</tr>
</tbody></table></div>
<div class="sub-card"><div class="sub-card-title">جدول النزول</div><div class="noPrint"><asp:TextBox ID="TextBox1" runat="server" CssClass="asp-input" ForeColor="#CE3000" Enabled="False"></asp:TextBox></div><table class="trip-table"><thead><tr><th class="style1">الرقم</th><th class="style3">الاسم</th><th class="style4">العنوان</th><th class="style5">الوقت</th></tr></thead><tbody id="arrivalBody">
<tr>
<td class="style1"><asp:TextBox ID="arrid1" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style3"><asp:TextBox ID="arrname1" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style4"><asp:TextBox ID="arrAddress_1" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
<td class="style5"><asp:TextBox ID="ArrTime_1" runat="server" CssClass="asp-input"></asp:TextBox></td>
</tr>
<tr>
<td class="style1"><asp:TextBox ID="arrid2" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style3"><asp:TextBox ID="arrname2" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style4"><asp:TextBox ID="arrAddress_2" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
<td class="style5"><asp:TextBox ID="ArrTime_2" runat="server" CssClass="asp-input"></asp:TextBox></td>
</tr>
<tr>
<td class="style1"><asp:TextBox ID="arrid3" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style3"><asp:TextBox ID="arrname3" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style4"><asp:TextBox ID="arrAddress_3" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
<td class="style5"><asp:TextBox ID="ArrTime_3" runat="server" CssClass="asp-input"></asp:TextBox></td>
</tr>
<tr>
<td class="style1"><asp:TextBox ID="arrid4" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style3"><asp:TextBox ID="arrname4" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style4"><asp:TextBox ID="arrAddress_4" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
<td class="style5"><asp:TextBox ID="ArrTime_4" runat="server" CssClass="asp-input"></asp:TextBox></td>
</tr>
<tr>
<td class="style1"><asp:TextBox ID="arrid5" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style3"><asp:TextBox ID="arrname5" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style4"><asp:TextBox ID="arrAddress_5" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
<td class="style5"><asp:TextBox ID="ArrTime_5" runat="server" CssClass="asp-input"></asp:TextBox></td>
</tr>
<tr>
<td class="style1"><asp:TextBox ID="arrid6" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style3"><asp:TextBox ID="arrname6" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style4"><asp:TextBox ID="arrAddress_6" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
<td class="style5"><asp:TextBox ID="ArrTime_6" runat="server" CssClass="asp-input"></asp:TextBox></td>
</tr>
<tr>
<td class="style1"><asp:TextBox ID="arrid7" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style3"><asp:TextBox ID="arrname7" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style4"><asp:TextBox ID="arrAddress_7" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
<td class="style5"><asp:TextBox ID="ArrTime_7" runat="server" CssClass="asp-input"></asp:TextBox></td>
</tr>
<tr>
<td class="style1"><asp:TextBox ID="arrid8" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style3"><asp:TextBox ID="arrname8" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style4"><asp:TextBox ID="arrAddress_8" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
<td class="style5"><asp:TextBox ID="ArrTime_8" runat="server" CssClass="asp-input"></asp:TextBox></td>
</tr>
<tr>
<td class="style1"><asp:TextBox ID="arrid9" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style3"><asp:TextBox ID="arrname9" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style4"><asp:TextBox ID="arrAddress_9" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
<td class="style5"><asp:TextBox ID="ArrTime_9" runat="server" CssClass="asp-input"></asp:TextBox></td>
</tr>
<tr>
<td class="style1"><asp:TextBox ID="arrid10" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style3"><asp:TextBox ID="arrname10" runat="server" CssClass="asp-input" AutoPostBack="true"></asp:TextBox></td>
<td class="style4"><asp:TextBox ID="arrAddress_10" runat="server" CssClass="asp-input" Enabled="False"></asp:TextBox></td>
<td class="style5"><asp:TextBox ID="ArrTime_10" runat="server" CssClass="asp-input"></asp:TextBox></td>
</tr>
</tbody></table></div></div>
<div class="noPrint" style="margin-top:12px"><asp:LinkButton ID="lnkShowCrewMap" runat="server" CssClass="mapLink" CausesValidation="false" OnClick="lnkShowCrewMap_Click">🗺 عرض على الخريطه</asp:LinkButton></div></section>
<section class="card"><div class="grid-3"><div class="field"><label>الملاحظات</label><asp:TextBox ID="txtNotes" runat="server" TextMode="MultiLine" Rows="3" CssClass="asp-input"></asp:TextBox></div></div></section>
<asp:Panel ID="pnlMileageReturn" runat="server"><section class="card"><div class="card-header"><h2 class="card-title">بيانات العداد والعودة</h2></div><div class="grid-3"><div class="field"><label>رقم العداد عند التحرك</label><asp:TextBox ID="txtStartMileage" runat="server" CssClass="asp-input"></asp:TextBox></div><div class="field"><label>رقم العداد عند العودة</label><asp:TextBox ID="txtEndMileage" runat="server" CssClass="asp-input"></asp:TextBox></div><div class="field"><label>ساعة العودة</label><asp:TextBox ID="txtEndTime" runat="server" CssClass="asp-input" autocomplete="off"></asp:TextBox></div></div></section></asp:Panel>
</div></div>
</ContentTemplate>
<Triggers><asp:AsyncPostBackTrigger ControlID="TextBox21" EventName="TextChanged" /><asp:AsyncPostBackTrigger ControlID="btnLookupBus" EventName="Click" /><asp:PostBackTrigger ControlID="lnkShowCrewMap" /></Triggers>
</asp:UpdatePanel>

<asp:UpdatePanel ID="upSave" runat="server" UpdateMode="Conditional"><ContentTemplate><div class="page"><div class="noPrint"><section class="card"><asp:Panel ID="pnlCreateRepeatConfirm" runat="server" Visible="false" CssClass="noPrint" Style="position:fixed;inset:0;background:rgba(0,0,0,.55);z-index:1100000;display:flex;align-items:center;justify-content:center;padding:16px;direction:rtl;">
<div style="background:#fff;max-width:900px;width:100%;max-height:85vh;overflow:auto;border-radius:12px;padding:20px;box-sizing:border-box;font-family:Tahoma;text-align:right;">
<h3 style="color:#800000;margin-top:0;">تأكيد رحلة إعادة اصطحاب / إيصال</h3>
<asp:Literal ID="litCreateRepeatConflicts" runat="server" />
<div style="display:flex;gap:10px;justify-content:flex-start;flex-wrap:wrap;margin-top:14px;">
<asp:Button ID="btnCreateRepeatConfirm" runat="server" Text="نعم، حفظ كرحلة ثانية" CssClass="btn btn-primary" CausesValidation="false" />
<asp:Button ID="btnCreateRepeatCancel" runat="server" Text="إلغاء والعودة إلى الأمر" CssClass="btn btn-secondary" CausesValidation="false" />
</div></div></asp:Panel>
<div class="page-footer"><asp:Button ID="btnRouteYes" runat="server" Text="Route Yes" Style="display:none" UseSubmitBehavior="false" /><asp:Button ID="btnRouteNo" runat="server" Text="Route No" Style="display:none" UseSubmitBehavior="false" /><asp:Button ID="Button2" runat="server" CssClass="btn btn-primary" Text="حفظ وطباعة" OnClientClick="return tmsPreserveManualOrder();" /><asp:Button ID="Button3" runat="server" Text="طباعة" Style="display:none" OnClientClick="return false;" /><asp:Button ID="Button1" runat="server" CssClass="btn btn-secondary" Text="أمر حركة جديد" /><asp:Label ID="lblSaveMsg" runat="server"></asp:Label></div></section></div></div></ContentTemplate></asp:UpdatePanel>
<asp:UpdateProgress ID="upProgSave" runat="server" AssociatedUpdatePanelID="upSave" DisplayAfter="200"><ProgressTemplate><div style="position:fixed;inset:0;background:rgba(0,0,0,.35);display:flex;align-items:center;justify-content:center;z-index:99999"><div style="width:340px;background:#fff;padding:18px;border-radius:14px;box-shadow:0 8px 30px rgba(0,0,0,.25);text-align:center;font-family:Tahoma"><div style="font-weight:bold;margin-bottom:10px">جاري حفظ أمر الحركة...</div><div style="height:10px;width:100%;border:1px solid #000;border-radius:8px;overflow:hidden"><div class="save-bar"></div></div><div style="margin-top:10px;font-size:12px">يرجى الانتظار</div></div></div></ProgressTemplate></asp:UpdateProgress>

<asp:Panel ID="pnlCrewMap" runat="server" Visible="false" CssClass="mapPopup"><div class="mapBox"><asp:LinkButton ID="lnkCloseMap" runat="server" CssClass="closeMap" CausesValidation="false" OnClick="lnkCloseMap_Click">✖ إغلاق</asp:LinkButton><div class="mapRouteTools"><label>نقطة البداية:</label><select id="ddlRouteStart" class="routeSelect"><option value="CITY">مبنى المدينة</option><option value="AIRPORT">مكتب المطار</option></select><label>طريقة الترتيب:</label><select id="ddlRouteType" class="routeSelect"><option value="FASTEST">الأسرع</option><option value="SHORTEST">الأقصر</option></select><button type="button" id="btnCalculateCrewRoute" class="routeButton routeCalculateButton" onclick="return calculateCrewBestRoute();">حساب المسار</button><button type="button" class="routeButton routeClearButton" onclick="return clearCrewRoute(true);">مسح المسار</button><label>مركبة الإرسال:</label><select id="ddlOfficeBus" class="routeSelect" onchange="officeBusChanged();"><option value="">اختر المركبة</option></select><button type="button" id="btnShareCrewRoute" class="routeButton whatsappRouteButton" disabled="disabled" onclick="return shareCrewRouteWhatsApp();">مشاركة عبر واتساب</button><span id="crewRouteSummary" class="routeSummary"></span></div><div id="crewMap"></div></div></asp:Panel>

<script type="text/javascript">
var crewMapObj=null,crewMapMarkers=[],arrivalRouteLocations=[],pickupRouteLocations=[],crewRouteControl=null,crewRouteNumberMarkers=[];
window.lastCalculatedRouteLocations=[];window.lastCalculatedRouteDistanceKm=0;window.lastCalculatedRouteTimeSeconds=0;window.lastCalculatedRouteType="";
var routeStartingPoints={CITY:{id:"CITY-START",name:"مبنى المدينة",poi:"مبنى المدينة",lat:31.957180248018982,lng:35.85646541617446,isStart:true},AIRPORT:{id:"AIRPORT-START",name:"مكتب المطار",poi:"مكتب المطار",lat:31.717886505070354,lng:35.968139619793966,isStart:true}};

function LoadCrewMap(){
    var mapDiv=document.getElementById("crewMap");
    if(!mapDiv){alert("crewMap div not found");return}
    if(typeof L==="undefined"){alert("Leaflet library is not loaded.");return}
    if(crewMapObj!==null){try{crewMapObj.remove()}catch(ex){}crewMapObj=null}
    crewMapMarkers=[];arrivalRouteLocations=[];pickupRouteLocations=[];crewRouteControl=null;crewRouteNumberMarkers=[];
    crewMapObj=L.map("crewMap").setView([31.9539,35.9106],11);
    L.tileLayer("https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}",{maxZoom:19,attribution:"&copy; Esri"}).addTo(crewMapObj);
    function AddCrew(id,name,poi,lat,lng,locationType){
        lat=parseFloat(lat);lng=parseFloat(lng);locationType=String(locationType||"PICKUP").toUpperCase();
        if(isNaN(lat)||isNaN(lng))return;
        var typeText=locationType==="ARRIVAL"?"نزول":"صعود";
        var marker=L.marker([lat,lng]).addTo(crewMapObj);
        marker.bindPopup("<div style='font-family:Tahoma;text-align:right'><b>النوع:</b> "+typeText+"<br/><b>الرقم:</b> "+escapeRouteText(id)+"<br/><b>الاسم:</b> "+escapeRouteText(name)+"<br/><b>الموقع:</b> "+escapeRouteText(poi)+"</div>");
        L.marker([lat,lng],{interactive:false,icon:L.divIcon({className:"poiTextLabel",html:escapeRouteText(poi)+" - "+typeText,iconSize:[260,35],iconAnchor:[280,20]})}).addTo(crewMapObj);
        crewMapMarkers.push(marker);addCrewRouteLocation(id,name,poi,lat,lng,locationType);
    }
<%= CrewMapData %>
    setTimeout(function(){if(!crewMapObj)return;crewMapObj.invalidateSize(true);if(crewMapMarkers.length>0){var group=L.featureGroup(crewMapMarkers);crewMapObj.fitBounds(group.getBounds().pad(.2))}},700);
    loadOfficeBusList();
}

function addCrewRouteLocation(id,name,poi,lat,lng,locationType){
    var target=locationType==="ARRIVAL"?arrivalRouteLocations:pickupRouteLocations;
    for(var i=0;i<target.length;i++){if(String(target[i].id)===String(id)||(Math.abs(target[i].lat-lat)<.000001&&Math.abs(target[i].lng-lng)<.000001))return}
    target.push({id:id||"",name:name||"",poi:poi||"",lat:parseFloat(lat),lng:parseFloat(lng),locationType:locationType});
}

function getSelectedStartingPoint(){var selector=document.getElementById("ddlRouteStart"),key=selector?selector.value:"CITY",source=routeStartingPoints[key]||routeStartingPoints.CITY;return{id:source.id,name:source.name,poi:source.poi,lat:source.lat,lng:source.lng,isStart:true}}
function getSelectedRouteType(){var selector=document.getElementById("ddlRouteType");return selector?selector.value:"FASTEST"}

function calculateCrewBestRoute(){
    if(!crewMapObj){alert("الخريطة غير جاهزة.");return false}
    var total=arrivalRouteLocations.length+pickupRouteLocations.length;
    if(total===0){alert("لا توجد مواقع على الخريطة.");return false}
    if(total>19){alert("الحد الأقصى هو 19 موقعاً بالإضافة إلى نقطة البداية.");return false}
    if(typeof L.Routing==="undefined"){alert("مكتبة حساب المسار لم يتم تحميلها.");return false}
    var locations=[getSelectedStartingPoint()],i;
    for(i=0;i<arrivalRouteLocations.length;i++)locations.push(arrivalRouteLocations[i]);
    for(i=0;i<pickupRouteLocations.length;i++)locations.push(pickupRouteLocations[i]);
    var button=document.getElementById("btnCalculateCrewRoute"),summary=document.getElementById("crewRouteSummary");
    clearCrewRoute(false);if(button){button.disabled=true;button.innerHTML="جاري الحساب..."}if(summary)summary.innerHTML="جاري حساب أفضل ترتيب للمواقع...";
    requestRouteMatrix(locations,function(error,result){
        if(button){button.disabled=false;button.innerHTML="حساب المسار"}
        if(error){if(summary)summary.innerHTML="تعذر حساب المسار.";alert("تعذر حساب المسار:\n"+error);return}
        var routeType=getSelectedRouteType(),matrix=routeType==="SHORTEST"?result.distances:result.durations;
        var indexes=calculateArrivalThenPickupOrder(matrix,arrivalRouteLocations.length,pickupRouteLocations.length),ordered=[];
        for(var x=0;x<indexes.length;x++)ordered.push(locations[indexes[x]]);
        drawCrewBestRoute(ordered,routeType);
    });
    return false;
}

function requestRouteMatrix(locations,callback){
    var coordinates=[];for(var i=0;i<locations.length;i++)coordinates.push(locations[i].lng+","+locations[i].lat);
    var xhr=new XMLHttpRequest(),url="https://router.project-osrm.org/table/v1/driving/"+coordinates.join(";")+"?annotations=duration,distance";
    xhr.open("GET",url,true);xhr.onreadystatechange=function(){if(xhr.readyState!==4)return;if(xhr.status<200||xhr.status>=300){callback("HTTP "+xhr.status,null);return}try{var result=JSON.parse(xhr.responseText);if(result.code!=="Ok"){callback(result.message||"Routing server error.",null);return}callback(null,result)}catch(ex){callback("Invalid routing response.",null)}};xhr.onerror=function(){callback("Cannot connect to the routing server.",null)};xhr.send(null);
}

function getMatrixValue(matrix,fromIndex,toIndex){if(!matrix||!matrix[fromIndex]||matrix[fromIndex][toIndex]===null||typeof matrix[fromIndex][toIndex]==="undefined")return Number.MAX_VALUE;var value=parseFloat(matrix[fromIndex][toIndex]);return isNaN(value)?Number.MAX_VALUE:value}
function calculateArrivalThenPickupOrder(matrix,arrivalCount,pickupCount){
    var result=[0],arrivals=[],pickups=[],i;
    for(i=1;i<=arrivalCount;i++)arrivals.push(i);
    arrivals.sort(function(a,b){return getMatrixValue(matrix,0,a)-getMatrixValue(matrix,0,b)});
    for(i=0;i<arrivals.length;i++)result.push(arrivals[i]);
    for(i=0;i<pickupCount;i++)pickups.push(arrivalCount+1+i);
    pickups.sort(function(a,b){return getMatrixValue(matrix,0,b)-getMatrixValue(matrix,0,a)});
    for(i=0;i<pickups.length;i++)result.push(pickups[i]);
    return result;
}

function drawCrewBestRoute(locations,routeType){
    var waypoints=[];for(var i=0;i<locations.length;i++)waypoints.push(L.latLng(locations[i].lat,locations[i].lng));
    crewRouteControl=L.Routing.control({waypoints:waypoints,router:L.Routing.osrmv1({serviceUrl:"https://router.project-osrm.org/route/v1"}),routeWhileDragging:false,addWaypoints:false,draggableWaypoints:false,fitSelectedRoutes:true,showAlternatives:false,createMarker:function(){return null},lineOptions:{styles:[{opacity:.95,weight:7}],extendToWaypoints:true,missingRouteTolerance:0}}).addTo(crewMapObj);
    crewRouteControl.on("routesfound",function(event){if(!event.routes||event.routes.length===0)return;var route=event.routes[0],distance=route.summary.totalDistance/1000,time=route.summary.totalTime;window.lastCalculatedRouteLocations=locations.slice(0);window.lastCalculatedRouteDistanceKm=distance;window.lastCalculatedRouteTimeSeconds=time;window.lastCalculatedRouteType=routeType;var summary=document.getElementById("crewRouteSummary");if(summary)summary.innerHTML=(routeType==="SHORTEST"?"أقصر مسار":"أسرع مسار")+" | عدد المواقع: "+(locations.length-1)+" | المسافة: "+distance.toFixed(1)+" كم | الوقت المتوقع: "+formatCrewRouteTime(time);showCrewRouteNumbers(locations);updateWhatsAppButtonState()});
    crewRouteControl.on("routingerror",function(){var summary=document.getElementById("crewRouteSummary");if(summary)summary.innerHTML="تعذر رسم الطريق بين بعض المواقع."});
}

function showCrewRouteNumbers(locations){removeCrewRouteNumbers();for(var i=0;i<locations.length;i++){var location=locations[i],text=i===0?"ب":String(i),css=i===0?"routeNumber routeStartNumber":"routeNumber",icon=L.divIcon({className:"routeNumberIcon",html:"<div class='"+css+"'>"+text+"</div>",iconSize:[34,34],iconAnchor:[17,17]}),marker=L.marker([location.lat,location.lng],{icon:icon,zIndexOffset:2000}).addTo(crewMapObj);marker.bindPopup("<div style='font-family:Tahoma;text-align:right'><b>"+(i===0?"نقطة البداية":"ترتيب الخدمة: "+i)+"</b><br/><b>الرقم:</b> "+escapeRouteText(location.id)+"<br/><b>الاسم:</b> "+escapeRouteText(location.name)+"<br/><b>الموقع:</b> "+escapeRouteText(location.poi)+"</div>");crewRouteNumberMarkers.push(marker)}}
function clearCrewRoute(clearSummary){if(typeof clearSummary==="undefined")clearSummary=true;if(crewRouteControl&&crewMapObj){try{crewMapObj.removeControl(crewRouteControl)}catch(e){}crewRouteControl=null}removeCrewRouteNumbers();window.lastCalculatedRouteLocations=[];window.lastCalculatedRouteDistanceKm=0;window.lastCalculatedRouteTimeSeconds=0;window.lastCalculatedRouteType="";if(clearSummary){var summary=document.getElementById("crewRouteSummary");if(summary)summary.innerHTML=""}updateWhatsAppButtonState();return false}
function removeCrewRouteNumbers(){if(!crewMapObj){crewRouteNumberMarkers=[];return}for(var i=0;i<crewRouteNumberMarkers.length;i++)try{if(crewMapObj.hasLayer(crewRouteNumberMarkers[i]))crewMapObj.removeLayer(crewRouteNumberMarkers[i])}catch(e){}crewRouteNumberMarkers=[]}

function shareCrewRouteWhatsApp(){
    var locations=window.lastCalculatedRouteLocations||[];
    if(locations.length<2){alert("يرجى حساب المسار أولاً قبل المشاركة.");return false}
    if(!selectedOfficeBus||!selectedOfficeBus.MobileNumber){alert("يرجى اختيار المركبة التي سيتم إرسال المسار إليها.");return false}
    var lines=["مسار أمر الحركة"],orderNumber=getElementTextBySuffix("lblOrderNumber"),busNumber=getControlValueBySuffix("TextBox21"),driverName=getControlValueBySuffix("txtDriverName");
    if(orderNumber)lines.push("رقم أمر الحركة: "+orderNumber);if(busNumber)lines.push("رقم المركبة: "+busNumber);if(driverName)lines.push("اسم السائق: "+driverName);
    lines.push("نوع المسار: "+(window.lastCalculatedRouteType==="SHORTEST"?"أقصر مسار":"أسرع مسار"));lines.push("المسافة المحسوبة: "+window.lastCalculatedRouteDistanceKm.toFixed(1)+" كم");lines.push("الوقت المتوقع: "+formatCrewRouteTime(window.lastCalculatedRouteTimeSeconds));
    lines.push("");lines.push("مواقع النزول:");var found=false,number=1,i,location;
    for(i=1;i<locations.length;i++){location=locations[i];if(location.locationType!=="ARRIVAL")continue;found=true;lines.push(number+"- "+(location.name||"")+" ("+(location.id||"")+") - "+(location.poi||""));number++}if(!found)lines.push("لا يوجد نزول");
    lines.push("");lines.push("مواقع الصعود:");found=false;number=1;
    for(i=1;i<locations.length;i++){location=locations[i];if(location.locationType!=="PICKUP")continue;found=true;lines.push(number+"- "+(location.name||"")+" ("+(location.id||"")+") - "+(location.poi||""));number++}if(!found)lines.push("لا يوجد صعود");
    var mapsUrl=buildGoogleMapsRoute(locations);if(mapsUrl){lines.push("");lines.push("فتح المسار على Google Maps:");lines.push(mapsUrl)}
    lines.push("المركبة المستلمة للمسار: "+selectedOfficeBus.BusNumber);lines.push("المكتب المسؤول: "+(String(selectedOfficeBus.OfficeCode||"").toUpperCase()==="AIRPORT"?"مكتب المطار":"مبنى المدينة"));
    var phone=String(selectedOfficeBus.MobileNumber||"").replace(/\D/g,"");if(!phone){alert("لا يوجد رقم واتساب صحيح للمركبة المحددة.");return false}
    window.open("https://wa.me/"+phone+"?text="+encodeURIComponent(lines.join("\n")),"_blank");return false;
}

function buildGoogleMapsRoute(locations){if(!locations||locations.length<2)return"";var destination=locations[locations.length-1].lat+","+locations[locations.length-1].lng,waypoints=[];for(var i=1;i<locations.length-1;i++)waypoints.push(locations[i].lat+","+locations[i].lng);var url="https://www.google.com/maps/dir/?api=1&destination="+encodeURIComponent(destination)+"&travelmode=driving";if(waypoints.length)url+="&waypoints="+encodeURIComponent(waypoints.join("|"));return url}
function getControlValueBySuffix(suffix){var elements=document.querySelectorAll("[id$='"+suffix+"']");return elements&&elements.length?(elements[0].value||""):""}
function getElementTextBySuffix(suffix){var elements=document.querySelectorAll("[id$='"+suffix+"']");if(!elements||!elements.length)return"";return String(elements[0].innerText||elements[0].textContent||"").replace(/^\s+|\s+$/g,"")}
function formatCrewRouteTime(seconds){if(!seconds||seconds<=0)return"0 دقيقة";var minutes=Math.round(seconds/60),hours=Math.floor(minutes/60),remaining=minutes%60;return hours>0?hours+" ساعة و "+remaining+" دقيقة":remaining+" دقيقة"}
function escapeRouteText(value){if(value===null||typeof value==="undefined")return"";return String(value).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;").replace(/'/g,"&#039;")}
</script>
</form>
</body>
</html>
