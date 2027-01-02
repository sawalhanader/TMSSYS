<%@ Page CompilerOptions="/r:/site/bin_dotnet/mscorlib.dll /r:/site/bin_dotnet/netstandard.dll" Language="VB" AutoEventWireup="false" CodeFile="CabinCrewArrival.aspx.vb" Inherits="CabinCrewArrival" %>
<!DOCTYPE html><html><head runat="server"><meta name="viewport" content="width=device-width, initial-scale=1" /><title>Cabin Crew Arrival</title>
<style>
:root{--navy:#142d49;--blue:#244d74;--accent:#c92136;--border:#d9e3ed;--muted:#62768c}
*{box-sizing:border-box}body{font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#203247;margin:0;background:#f3f6fa}
.page-header{display:flex;align-items:center;justify-content:space-between;gap:16px;background:linear-gradient(105deg,#142d49,#28567e);color:#fff;padding:19px 22px;border-bottom:4px solid var(--accent)}
.page-header h2{display:block;margin:0 0 5px;font-size:21px;font-weight:650;letter-spacing:.2px}.page-header p{margin:0;color:#cbd8e6;font-size:12px}.header-tag{border:1px solid #7793ad;border-radius:20px;padding:7px 12px;font-size:11px;white-space:nowrap;color:#edf4fa}
.workspace{padding:14px 16px 24px}.toolbar{display:flex;flex-wrap:wrap;gap:12px;align-items:end;padding:15px 17px;background:#fff;border:1px solid var(--border);border-radius:10px;box-shadow:0 2px 8px rgba(24,48,73,.04);margin:0 0 12px}
.tool-group{display:flex;align-items:center;gap:9px;flex-wrap:wrap}.tool-group label{font-weight:650;color:#344e68}.tool-group input[type=date]{border:1px solid #b9c9d9;border-radius:6px;padding:8px 10px;min-height:36px;background:#fff;color:#243c54}
.toolbar input[type=submit]{background:#244d74;color:white;border:1px solid #1c3e5f;border-radius:6px;padding:9px 14px;cursor:pointer;font-weight:600;min-height:36px}.toolbar input[type=submit]:hover{background:#173958}
.toolbar input[type=file]{max-width:260px;font-size:12px}.toolbar input[type=text]{padding:7px;border:1px solid #b9c8d6;border-radius:5px}
.searchbar{display:flex;align-items:center;gap:10px;flex-wrap:wrap;padding:12px 16px;background:#fff;border:1px solid var(--border);border-radius:10px;margin-bottom:10px}.searchbar label{font-weight:650;color:#344e68}.searchbar input{width:410px;max-width:100%;flex:1;min-width:200px;padding:9px 11px;border:1px solid #b9c9d9;border-radius:6px;outline:none}.searchbar input:focus{border-color:#2b6aa0;box-shadow:0 0 0 3px rgba(43,106,160,.1)}.searchbar button{padding:9px 13px;background:#eaf0f6;color:#244d74;border:1px solid #cbd8e4;border-radius:6px;cursor:pointer}.searchbar span{color:var(--muted);font-size:12px}
.status-panel{display:flex;flex-wrap:wrap;gap:8px;margin:0 0 12px}.status{display:block;background:#fff;border:1px solid var(--border);border-radius:7px;padding:9px 12px;color:#41617d;font-size:12px;font-weight:600;max-width:100%;overflow-wrap:anywhere}.status:empty{display:none}#<%= lblStatus.ClientID %>{color:#1f7451}#<%= lblCount.ClientID %>{color:#1d4c78}
.arrival-sticky-controls{position:sticky;top:0;z-index:40;background:#f3f6fa;padding-top:3px;padding-bottom:2px}
.grid-shell{background:#fff;border:1px solid var(--border);border-radius:10px;overflow:visible;max-width:none;box-shadow:0 2px 10px rgba(24,48,73,.04)}
.roster-grid{width:100%;border-collapse:separate;border-spacing:0;table-layout:auto;min-width:1500px;font-size:11.5px}.roster-grid th{position:sticky;top:var(--arrival-header-offset,0px);z-index:2;background:#213f5e;color:#fff;text-align:left;padding:11px 9px;white-space:nowrap;border-right:1px solid #47627e;font-weight:650}.roster-grid td{padding:9px 8px;border-bottom:1px solid #e0e7ee;border-right:1px solid #e9eef3;white-space:nowrap;height:33px;vertical-align:middle}
.roster-grid tr.flight-group-even td{background:#fff}.roster-grid tr.flight-group-odd td{background:#f4f8fc}.roster-grid tr.first-flight-row td{border-top:3px solid #7b99b4}.roster-grid tr.arrival-arrived td{background:#dceefe!important}.roster-grid tr.arrival-deleted td{background:#ffb06b!important}.roster-grid tr.arrival-alone:not(.arrival-arrived) td{background:#e5cfb4!important}.roster-grid tr:hover td{filter:brightness(.975)}.roster-grid tr.arrival-delayed td:nth-child(3){color:#c50000!important;font-weight:bold}
.roster-grid td.mobile-cell{color:#1266a5;font-size:12px;font-weight:700;text-decoration:underline}.roster-grid td.arabic-cell{font-weight:650;font-size:12px}.flight-live-label a{font-weight:750;color:#145c9b;text-decoration:none;border-bottom:1px solid #9abbd6}.flight-live-label a:hover{color:#a81832;border-bottom-color:#a81832}.flight-live-status{color:#436782;font-size:11px}.roster-grid input[type=text]{border:1px solid #b9c9d9;border-radius:5px;padding:6px 7px;font-size:12px;background:#fff}.roster-grid input[type=text]:focus{outline:2px solid #a7c8e4}
@media(max-width:750px){.page-header{padding:15px}.page-header h2{font-size:18px}.header-tag{display:none}.workspace{padding:9px}.toolbar,.searchbar{padding:12px}.tool-group{width:100%}.searchbar input{width:100%}}
.flight-live-status{display:inline-flex;align-items:center;gap:5px;margin-left:8px;vertical-align:middle}
.rj-actual-time{display:inline-block;background:#125e9c;color:#fff;border:1px solid #0b4c81;border-radius:5px;padding:5px 9px;font-size:12px;font-weight:800;letter-spacing:.2px;white-space:nowrap}
.rj-flight-state{display:inline-block;background:#e4f3e9;color:#17643a;border:1px solid #add6bd;border-radius:5px;padding:5px 7px;font-size:11px;font-weight:800;white-space:nowrap}
.arrival-delayed .rj-flight-state{background:#ffe5e5;color:#a90000;border-color:#e6b1b1}
.flight-origin{font-weight:750;color:#263d51;margin-left:4px}

/* Flight column follows its content instead of reserving a fixed 370px. */
.roster-grid th:nth-child(3), .roster-grid td:nth-child(3){width:1%;white-space:nowrap;min-width:0}

/* ADJ airport live-board trial */
.arrival-tabs{display:flex;gap:8px;margin:0 0 12px;align-items:center}
.arrival-tab{border:1px solid #bdccdb;background:#fff;color:#244d74;border-radius:7px;padding:10px 17px;font-weight:700;cursor:pointer}
.arrival-tab.active{background:#244d74;color:#fff;border-color:#244d74}
.adj-panel{background:#fff;border:1px solid #d9e3ed;border-radius:10px;padding:16px;min-height:500px}
.adj-panel p{color:#47627e;margin:0 0 12px}
.adj-frame{width:100%;height:75vh;min-height:560px;border:1px solid #d9e3ed;border-radius:8px}
.adj-board-link{display:inline-block;margin:0 0 12px;color:#145c9b;font-weight:700}

/* Read-only cockpit crew displayed above cabin crew in each flight group. */
.roster-grid tr.cockpit-row td{background:#edf2f8!important;color:#203d5a;border-bottom:1px solid #d7e1ec}
.roster-grid tr.cockpit-row td:first-child{font-weight:750;color:#1c4c77}
.roster-grid tr.cockpit-warning td{background:#fff6e8!important;color:#80561a}
.ground-duty-inline{display:inline-flex;align-items:center;gap:6px;white-space:nowrap;cursor:pointer}.ground-duty-inline input{accent-color:#244d74}.ground-duty-toggle{display:flex;align-items:center;gap:14px;flex-wrap:wrap;padding:9px 15px;background:#fff;border:1px solid #d7e1ec;border-radius:8px;margin-bottom:8px}.ground-duty-toggle label{font-weight:700;color:#244d74;cursor:pointer}.ground-duty-toggle input{vertical-align:middle;accent-color:#244d74}.ground-duty-toggle span{font-size:11px;color:#687c8d}.ground-duty-panel{background:#fff;border:1px solid #d7e1ec;border-radius:9px;margin:0 0 12px;padding:13px}.ground-duty-panel h3{margin:0 0 10px;color:#244d74}.ground-duty-scroll{overflow-x:auto}.ground-duty-table{border-collapse:collapse;width:100%;font-size:12px}.ground-duty-table th{background:#244d74;color:#fff;text-align:left;padding:9px}.ground-duty-table td{border-bottom:1px solid #e1e8ef;padding:8px}.ground-duty-table tr:nth-child(even){background:#f3f7fb}
</style>
<style type="text/css">
/* Clear dispatch status indicators */
.dropoff-pill{display:inline-flex;align-items:center;gap:5px;padding:5px 9px;border-radius:5px;font-weight:800;font-size:11px;white-space:nowrap;letter-spacing:.15px}
.dropoff-pill.no-dropoff{background:#e2e6eb;color:#344254;border:1px solid #aeb8c4}
.dropoff-pill.deleted{background:#fce7e7;color:#a32626;border:1px solid #e8b3b3}
.dropoff-pill.switched{background:#fff0d1;color:#885a00;border:1px solid #e7c579}
.dropoff-pill.required{background:#e2f3e7;color:#21623b;border:1px solid #b5d9c0}
.roster-grid tr.no-dropoff-required{background:#edf0f3!important;color:#576574}
.roster-grid tr.no-dropoff-required td{background:#edf0f3!important}
.roster-grid tr.no-dropoff-required input[type=text]{background:#e0e4e9!important;color:#53606b!important}
</style><link rel="stylesheet" href="css/tms-unified.css" />
<script src="js/tms-i18n.js"></script>
</head><body><form id="form1" runat="server"><header class="page-header tms-hide-tab-header"><div><h2>Cabin Crew Arrival Schedule</h2><p>Flight arrivals, crew drop-off and transportation assignments</p></div><div class="header-tag">TRANSPORTATION MANAGEMENT SYSTEM</div></header><main class="workspace">
<div class="arrival-tabs" role="tablist" aria-label="Arrival views">
<button type="button" id="rosterTab" class="arrival-tab active" onclick="switchArrivalView('roster')">Crew Arrival Roster</button>
<button type="button" id="adjTab" class="arrival-tab" onclick="switchArrivalView('adj')">ADJ Live Flights (Trial)</button>
</div>
<div id="rosterView">
<div id="arrivalStickyControls" class="arrival-sticky-controls"><div class="toolbar"><div id="arrivalUploadGroup" runat="server" class="tool-group"><asp:FileUpload ID="fuArrival" runat="server" accept=".xlsx" />
<asp:Button ID="btnUpload" runat="server" Text="Upload Excel" OnClick="Upload_Click" /></div>
<asp:TextBox ID="txtDate" runat="server" Style="display:none" />
<div class="tool-group"><label for="arrivalCalendar">Arrival date</label><input id="arrivalCalendar" type="date" onchange="arrivalCalendarChanged(this)" />
<script type="text/javascript">
(function(){
  function syncCalendar(){
    var hidden=document.getElementById('<%= txtDate.ClientID %>');
    var picker=document.getElementById('arrivalCalendar');
    if(!hidden || !picker)return;
    var m=/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(hidden.value.trim());
    if(m)picker.value=m[3]+'-'+('0'+m[2]).slice(-2)+'-'+('0'+m[1]).slice(-2);
  }
  window.arrivalCalendarChanged=function(picker){
    var hidden=document.getElementById('<%= txtDate.ClientID %>');
    if(!hidden || !picker.value)return;
    var p=picker.value.split('-');
    hidden.value=p[2]+'/'+p[1]+'/'+p[0];
    document.getElementById('<%= btnLoad.ClientID %>').click();
  };
  if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',syncCalendar);
  else syncCalendar();
})();
</script>
<asp:Button ID="btnLoad" runat="server" Text="Load / Refresh" OnClick="Load_Click" /></div>
<div class="tool-group"><label class="ground-duty-inline"><input type="checkbox" id="showGroundDuties" onchange="filterArrivalGroups()" /> Show Ground Duties / Courses</label></div></div>
<div class="searchbar"><label for="arrivalSearch">Search arrival roster</label><input id="arrivalSearch" type="text" placeholder="Flight, crew ID, name, mobile, address..." oninput="filterArrivalGroups()" autocomplete="off"/><button type="button" onclick="document.getElementById('arrivalSearch').value='';filterArrivalGroups();">Clear</button><span id="arrivalSearchCount"></span></div>
<div class="status-panel"><asp:Label ID="lblStatus" runat="server" CssClass="status" />
<asp:Label ID="lblLive" runat="server" CssClass="status" />
<asp:Label ID="lblCount" runat="server" CssClass="status" /></div></div>
<script type="text/javascript">
(function(){
 function updateArrivalStickyHeight(){
   var el=document.getElementById('arrivalStickyControls');
   if(!el)return;
   document.documentElement.style.setProperty('--arrival-header-offset',Math.ceil(el.getBoundingClientRect().height)+'px');
 }
 if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',updateArrivalStickyHeight);
 else updateArrivalStickyHeight();
 window.addEventListener('load',updateArrivalStickyHeight);
 window.addEventListener('resize',updateArrivalStickyHeight);
 if(window.ResizeObserver){
   var el=document.getElementById('arrivalStickyControls');
   if(el)new ResizeObserver(updateArrivalStickyHeight).observe(el);
 }
})();
</script>
<!-- No full-page timer. Flight status is updated on manual Load / Refresh until a separate AJAX status endpoint is available. -->
<script>
function arrivalBusKey(ev,box){
 if(ev.key!=='Enter' && ev.keyCode!==13)return true;
 ev.preventDefault();
 if(box.dataset.busSaving==='1')return false;
 var cell=box.parentNode, err=cell.querySelector('.arrival-bus-error');
 var row=box.closest('tr'), driver=row.querySelector('.arrival-driver');
 var original=box.value;
 box.dataset.busSaving='1';box.disabled=true;err.textContent='';
 var body='id='+encodeURIComponent(box.getAttribute('data-arrival-id'))+'&bus='+encodeURIComponent(original);
 fetch('ArrivalBusSave.ashx',{method:'POST',credentials:'same-origin',headers:{'Content-Type':'application/x-www-form-urlencoded; charset=UTF-8'},body:body})
 .then(function(r){if(!r.ok)throw new Error('HTTP '+r.status);return r.json()})
 .then(function(x){if(!x.ok)throw new Error(x.error||'Save failed');box.value=x.bus;if(driver)driver.textContent=x.driver;})
 .catch(function(e){err.textContent=e.message;box.value=original;})
 .then(function(){box.disabled=false;box.dataset.busSaving='0';box.focus();});
 return false;
}

var arrivalStatusInFlight = {};
function canonicalRJ(v){
 var m=String(v||'').toUpperCase().replace(/[^A-Z0-9]/g,'').match(/^RJ0*(\d{1,4})$/);
 return m ? 'RJ'+String(parseInt(m[1],10)) : '';
}
function arrivalCityName(raw){
 // Airport feeds occasionally return concatenated flight rows. Never display
 // unrelated flight numbers, schedules, or airport descriptions as a city.
 var s=String(raw||'').replace(/\s+/g,' ').trim();
 if(!s || s.length>90 || /\bRJ\s*0*\d{1,4}\b/i.test(s) ||
    /\b(?:STA|ETA|ETD|departed|airborne|scheduled|arrived|delayed)\b/i.test(s) ||
    /\b\d{1,2}:\d{2}\b/.test(s))return '';
 var m=s.match(/^(.+?)\s*\(\s*[A-Z]{3}\s*\)(?:\s|$)/i);
 if(m)s=m[1];
 else {
  m=s.match(/^(.+?)\s*[-–]\s*[A-Z]{3}(?:\s|$)/i);
  if(m)s=m[1];
 }
 s=s.replace(/^([A-Za-z]+)\s+\1\b/i,'$1').trim();
 // Do not print full airport marketing names or mixed route text.
 if(s.length>38 || /\b(?:airport|international|queen alia|int\.?l)\b/i.test(s))return '';
 return s;
}
function setOriginName(row,raw){
 var node=row.querySelector('.flight-origin');
 if(!node||!raw)return;
 var clean=arrivalCityName(raw);
 if(!clean)return;
 node.textContent=clean;
 setArrivalFlightLink(row,clean);
}
function arrivalTimeString(t){return t ? ' | RJ time '+t : '';}
function refreshArrivalLive(){
 var dateField=document.getElementById('<%= txtDate.ClientID %>');
 var dateText=dateField ? dateField.value.trim() : '';
 var statusLabel=document.getElementById('<%= lblLive.ClientID %>');
 fetch('ArrivalLiveStatus.ashx?date='+encodeURIComponent(dateText)+'&t='+Date.now(),
       {credentials:'same-origin',cache:'no-store'})
 .then(function(r){if(!r.ok)throw new Error('HTTP '+r.status);return r.json();})
 .then(function(data){
   if(!data.ok)throw new Error(data.error||'Source unavailable');
   var sourceFlights=data.flights||{}, flights={};
   Object.keys(sourceFlights).forEach(function(k){var n=canonicalRJ(k);if(n)flights[n]=sourceFlights[k];});
   var rows=document.querySelectorAll('#<%= gvArrival.ClientID %> tr[data-flight]');
   var matched=0, crew=0;
   Array.prototype.forEach.call(rows,function(row){
     var key=canonicalRJ(row.getAttribute('data-flight')), info=flights[key], cell=row.cells[2];
     var label=cell?cell.querySelector('.flight-live-label'):null;
     var statusNode=cell?cell.querySelector('.flight-live-status'):null;
     var base=row.getAttribute('data-sta-label');
     if(!base && label){base=label.textContent;row.setAttribute('data-sta-label',base);}
     row.classList.remove('arrival-arrived','arrival-delayed');
     if(info){
       row.setAttribute('data-rj-live-status',String(info.status||''));
       row.setAttribute('data-rj-live-time',String(info.time||''));
       row.setAttribute('data-rj-live-origin',arrivalCityName(info.origin||''));
       crew++;
       if(info.origin && row.classList.contains('first-flight-row')){
         var originNode=row.querySelector('.flight-origin');
         if(originNode){
           var city=String(info.origin).replace(/^([A-Za-z]+)\s+\1\b/i,'$1').trim();
           if(city){setOriginName(row,info.origin);}
         }
       }
       var st=(info.status||'').toLowerCase();
       if(st==='arrived'||st==='landed'||st==='arr')row.classList.add('arrival-arrived');
       if(st==='delayed')row.classList.add('arrival-delayed');
       if(label){
         if(statusNode){
           var time=String(info.time||'').trim();
           var status=String(info.status||'').trim();
           statusNode.textContent='';
           if(time){
             var timeBadge=document.createElement('span');
             timeBadge.className='rj-actual-time';
             timeBadge.textContent='RJ ARRIVAL '+time;
             timeBadge.title='Arrival time reported by Royal Jordanian';
             statusNode.appendChild(timeBadge);
           }
           if(status){
             var stateBadge=document.createElement('span');
             stateBadge.className='rj-flight-state';
             stateBadge.textContent=status.toUpperCase();
             statusNode.appendChild(stateBadge);
           }
         }
       }
       matched++;
     }else{
       row.removeAttribute('data-rj-live-status');row.removeAttribute('data-rj-live-time');row.removeAttribute('data-rj-live-origin');
       if(statusNode)statusNode.textContent='';
     }
   });
   if(statusLabel)statusLabel.textContent='RJ live status: '+Object.keys(flights).length+
      ' flights from '+(data.source||'source')+'; '+matched+' crew rows matched. '+(matched===0?'Source examples: '+Object.keys(sourceFlights).slice(0,6).join(', ')+'; roster example: '+(rows[0]?rows[0].getAttribute('data-flight'):'none')+'. ':'')+'Checked '+(data.checked||'')+
      ' (refresh every 5 minutes)';
 })
 .catch(function(err){
    if(statusLabel)statusLabel.textContent='RJ live status unavailable: '+err.message+
       '. Scheduled times remain unchanged.';
 });
}
window.addEventListener('load',function(){refreshArrivalLive();setInterval(refreshArrivalLive,300000);});
function filterArrivalGroups(){
 var search=document.getElementById('arrivalSearch');
 var q=search?search.value.toLocaleLowerCase().trim():'';
 var toggle=document.getElementById('showGroundDuties');
 var showGround=!!(toggle&&toggle.checked);
 var grid=document.getElementById('<%= gvArrival.ClientID %>');if(!grid)return;
 var rows=Array.prototype.slice.call(grid.querySelectorAll('tr')).filter(function(r){return r.querySelector('td')});
 // Cockpit rows are inserted immediately BEFORE their matching flight header.
 // Group from the bottom up so those rows stay with the correct flight.
 var groups=[], group=[];
 for(var i=rows.length-1;i>=0;i--){
   var r=rows[i];group.unshift(r);
   if(r.classList.contains('first-flight-row')){
     // Include any cockpit rows directly preceding this header.
     while(i>0&&rows[i-1].hasAttribute('data-cockpit-readonly')){i--;group.unshift(rows[i]);}
     groups.unshift(group);group=[];
   }
 }
 if(group.length)groups.unshift(group);
 var count=0;
 groups.forEach(function(g){
   var flightRow=null;
   for(var j=0;j<g.length;j++)if(g[j].classList.contains('first-flight-row')){flightRow=g[j];break;}
   var flight=flightRow?(flightRow.getAttribute('data-flight')||''):'';
   var isFlight=/^RJ0*\d{1,4}$/i.test(flight);
   var allowed=showGround||isFlight;
   var match=allowed&&(!q||g.some(function(r){return r.textContent.toLocaleLowerCase().indexOf(q)>=0}));
   g.forEach(function(r){r.style.display=match?'':'none'});
   if(match)count+=g.filter(function(r){return !r.hasAttribute('data-cockpit-readonly')}).length;
 });
 var label=document.getElementById('arrivalSearchCount');if(label)label.textContent=count+' crew shown';
}
window.addEventListener('load',filterArrivalGroups);

// Resolve origin city from live airport listings without a SQL route table.
// Use the origin displayed in the live arrivals grid to build the flight link.
// No Google search, Airportia homepage or second route lookup on click.
function airportiaCitySlug(city){
 var s=String(city||'').trim().toLowerCase();
 s=s.replace(/\([^)]*\)/g,' ').replace(/\s+/g,' ').trim();
 // Remove repeated city names found in RJ arrivals, e.g. Washington Washington Dulles.
 s=s.replace(/^([a-z]+)\s+\1\b/i,'$1').trim();
 // Airportia uses the city rather than the airport's marketing name.
 var aliases=[
  [/^istanbul(?:\s|$)/,'istanbul'],
  [/^washington(?:\s|$)/,'washington'],
  [/^london(?:\s|$)/,'london'],
  [/^new york(?:\s|$)/,'new-york'],
  [/^paris(?:\s|$)/,'paris'],
  [/^rome(?:\s|$)/,'rome'],
  [/^chicago(?:\s|$)/,'chicago'],
  [/^detroit(?:\s|$)/,'detroit'],
  [/^frankfurt(?:\s|$)/,'frankfurt'],
  [/^dubai(?:\s|$)/,'dubai'],
  [/^amman(?:\s|$)|^marka(?:\s|$)/,'amman'],
  [/^sharm(?:\s|$)/,'sharm-el-sheikh'],
  [/^jeddah(?:\s|$)/,'jeddah'],
  [/^manchester(?:\s|$)/,'manchester'],
  [/^bangkok(?:\s|$)/,'bangkok']
 ];
 for(var i=0;i<aliases.length;i++)if(aliases[i][0].test(s))return aliases[i][1];
 s=s.replace(/\b(international|intl|airport|terminal|airfield)\b/g,' ').replace(/\s+/g,' ').trim();
 return s.normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/[^a-z0-9]+/g,'-').replace(/^-+|-+$/g,'');
}
function setArrivalFlightLink(row,origin){
 var flight=canonicalRJ(row.getAttribute('data-flight'));
 var anchor=row.querySelector('.flight-live-label a');
 if(!flight||!anchor||!origin)return;
 // Keep origin visible. The handler resolves a verified URL if the directory
 // did not already provide one. Never guess an Airportia slug here.
 if(anchor.getAttribute('href').indexOf('airportia.com/flights/')<0){
   anchor.href='ArrivalAirportiaLink.ashx?flight='+encodeURIComponent(flight)+'&origin='+encodeURIComponent(origin);
 }
}
function loadArrivalOrigins(){
 var rows=document.querySelectorAll('#<%= gvArrival.ClientID %> tr.first-flight-row[data-flight]');
 var flights=[];
 Array.prototype.forEach.call(rows,function(row){
   var flight=canonicalRJ(row.getAttribute('data-flight'));
   if(flight && flights.indexOf(flight)<0)flights.push(flight);
 });
 if(!flights.length)return;
 var dateField=document.getElementById('<%= txtDate.ClientID %>');
 var dateText=dateField?dateField.value:'';
 fetch('ArrivalFlightDirectory.ashx?date='+encodeURIComponent(dateText)+'&flights='+encodeURIComponent(flights.join(',')),{credentials:'same-origin',cache:'no-store'})
 .then(function(r){if(!r.ok)throw new Error('HTTP '+r.status);return r.json();})
 .then(function(data){
   if(!data.ok)return;
   Array.prototype.forEach.call(rows,function(row){
     var key=canonicalRJ(row.getAttribute('data-flight'));
     var item=(data.flights||{})[key];
     if(!item)return;
     var node=row.querySelector('.flight-origin');
     if(node && item.origin)setOriginName(row,item.origin);
     var anchor=row.querySelector('.flight-live-label a');
     if(anchor && item.url && /^https:\/\/[^\/]*airportia\.com\//i.test(String(item.url))){anchor.href=item.url;anchor.title='Open Airportia page for '+key;}
   });
 }).catch(function(){/* Flight numbers and RJ statuses remain visible. */});
}
window.addEventListener('load',loadArrivalOrigins);
</script>
<div class="grid-shell"><asp:GridView ID="gvArrival" runat="server" AutoGenerateColumns="False" CssClass="grid roster-grid" GridLines="None" OnRowDataBound="Arrival_RowDataBound" OnRowCommand="Arrival_RowCommand" DataKeyNames="ArrivalID" EmptyDataText="No arrival records for the selected date.">
<Columns>
<asp:BoundField DataField="ArrivalDate" HeaderText="Flight Date" DataFormatString="{0:dd/MM/yyyy}" HtmlEncode="False" ItemStyle-Width="95px" />
<asp:BoundField DataField="PickupTime" HeaderText="Drop-off Time" ItemStyle-Width="95px" />
<asp:TemplateField HeaderText="Flight / RJ Live Arrival"><ItemTemplate><span class="flight-live-label"><%# Server.HtmlEncode(Convert.ToString(Eval("FlightDisplay"))) %></span><span class="flight-live-status"></span></ItemTemplate></asp:TemplateField>
<asp:BoundField DataField="CrewID" HeaderText="Crew ID" ItemStyle-Width="75px" />
<asp:BoundField DataField="EnglishName" HeaderText="English Name" ItemStyle-Width="235px" />
<asp:BoundField DataField="Mobile" HeaderText="Mobile" ItemStyle-Width="100px" />
<asp:BoundField DataField="ArabicName" HeaderText="Arabic Name" ItemStyle-Width="125px" />
<asp:BoundField DataField="HomeAddress" HeaderText="Address" ItemStyle-Width="220px" />
<asp:TemplateField HeaderText="Departure Date" ItemStyle-Width="110px"><ItemTemplate><%# Server.HtmlEncode(Convert.ToString(Eval("DepartureDate"))) %></ItemTemplate></asp:TemplateField>
<asp:TemplateField HeaderText="Bus" ItemStyle-Width="120px">
<ItemTemplate>
<asp:TextBox ID="txtArrivalBus" runat="server" Width="72px" Text='<%# Eval("Bus") %>'
 data-arrival-id='<%# Eval("ArrivalID") %>' onkeydown="return arrivalBusKey(event,this);" />
<span class="arrival-bus-error" style="color:#b00020"></span>
</ItemTemplate></asp:TemplateField>
<asp:TemplateField HeaderText="Driver" ItemStyle-Width="120px"><ItemTemplate><asp:Label ID="lblArrivalDriver" runat="server" CssClass="arrival-driver" Text='<%# Eval("Driver") %>' /></ItemTemplate></asp:TemplateField>
<asp:BoundField DataField="GPSNote" HeaderText="GPS Note" ItemStyle-Width="80px" />
<asp:BoundField DataField="DisplayDropOffStatus" HeaderText="Drop-off Status" ItemStyle-Width="120px" />
<asp:BoundField DataField="Area" HeaderText="Area" ItemStyle-Width="45px" />
</Columns></asp:GridView></div>
<% If Not CanViewCrewPhone Then %>
<style type="text/css">.roster-grid th:nth-child(6),.roster-grid td:nth-child(6){display:none!important}.flight-live-status{display:inline-flex;align-items:center;gap:5px;margin-left:8px;vertical-align:middle}
.rj-actual-time{display:inline-block;background:#125e9c;color:#fff;border:1px solid #0b4c81;border-radius:5px;padding:5px 9px;font-size:12px;font-weight:800;letter-spacing:.2px;white-space:nowrap}
.rj-flight-state{display:inline-block;background:#e4f3e9;color:#17643a;border:1px solid #add6bd;border-radius:5px;padding:5px 7px;font-size:11px;font-weight:800;white-space:nowrap}
.arrival-delayed .rj-flight-state{background:#ffe5e5;color:#a90000;border-color:#e6b1b1}
.flight-origin{font-weight:750;color:#263d51;margin-left:4px}

/* Flight column follows its content instead of reserving a fixed 370px. */
.roster-grid th:nth-child(3), .roster-grid td:nth-child(3){width:1%;white-space:nowrap;min-width:0}
</style>
<% End If %>
</div>
<div id="adjView" class="adj-panel" style="display:none">
<p><strong>Amman City Airport live board.</strong> Select Arrivals and filter the airline to Royal Jordanian on the airport website. This trial shows the official board, including flights not in the uploaded crew roster. It does not yet import or match flight records automatically.</p>
<a class="adj-board-link" href="https://ammancityairport.jo/en/flights" target="_blank" rel="noopener noreferrer">Open ADJ official flight board in a new tab</a>
<iframe id="adjBoard" class="adj-frame" title="Amman City Airport live flight board" loading="lazy" referrerpolicy="no-referrer" data-src="https://ammancityairport.jo/en/flights"></iframe>
<p style="margin-top:10px">If the board is blank, the airport website may block embedding. Use the link above instead.</p>
</div>
</main></form>


<script type="text/javascript">
(function(){
  function canon(s){var m=/^\s*RJ\s*0*(\d{1,4})\s*$/i.exec(s||'');return m?'RJ'+parseInt(m[1],10):'';}
  function cockpitRow(first,person,warning){
    var tr=document.createElement('tr');tr.className=warning?'cockpit-warning':'cockpit-row';
    tr.setAttribute('data-cockpit-readonly','1');
    var cells=[];for(var i=0;i<15;i++){cells.push(document.createElement('td'));tr.appendChild(cells[i]);}
    cells[0].textContent=warning?'Review cockpit':(person.sourceDate||'');
    if(warning){cells[4].textContent=warning;cells[4].colSpan=11;for(var k=5;k<15;k++)tr.removeChild(cells[k]);}
    else{
      cells[2].textContent=person.role||'Cockpit crew';
      cells[3].textContent=person.crewId||'';
      cells[4].textContent=person.englishName||'';
      cells[5].textContent=person.mobile||'';
      cells[6].textContent=person.arabicName||'';
      cells[7].textContent=person.address||'';
      cells[11].textContent='Separate transport';
    }
    first.parentNode.insertBefore(tr,first);
  }
  function loadCockpit(){
    var dateInput=document.getElementById('<%= txtDate.ClientID %>');
    if(!dateInput)return;
    var date=dateInput.value.trim();
    var rows=document.querySelectorAll('#<%= gvArrival.ClientID %> tr.first-flight-row[data-flight]');
    Array.prototype.forEach.call(rows,function(row){
      var flight=canon(row.getAttribute('data-flight'));
      if(!flight)return;
      fetch('ArrivalCockpitCrew.ashx?arrival='+encodeURIComponent(flight)+'&date='+encodeURIComponent(date),{credentials:'same-origin',cache:'no-store'})
      .then(function(resp){if(!resp.ok)throw new Error('HTTP '+resp.status);return resp.json();})
      .then(function(data){
        if(!data.ok||!data.matched)return;
        var crew=data.cockpit||[];
        if(!crew.length){cockpitRow(row,null,'No verified cockpit crew in the matched departure.');filterArrivalGroups();return;}
        crew.forEach(function(p){if(!p.sourceDate)p.sourceDate=data.sourceDate||'';cockpitRow(row,p,null);});
        filterArrivalGroups();
      }).catch(function(){/* Keep original cabin roster unchanged if lookup is unavailable. */});
    });
  }
  if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',loadCockpit);
  else loadCockpit();
})();
</script>

<script type="text/javascript">
var arrivalScrollRestoreInProgress=false;
var arrivalTabPositions={roster:null,adj:null};
function arrivalActiveTab(){return document.getElementById('adjView').style.display==='none'?'roster':'adj';}
function arrivalSaveScroll(tab){
 if(arrivalScrollRestoreInProgress)return;
 var p={x:window.pageXOffset||0,y:window.pageYOffset||0};
 arrivalTabPositions[tab]=p;
 try{sessionStorage.setItem('CabinArrivalScroll_'+tab,JSON.stringify(p));}catch(e){}
}
function arrivalRestoreScroll(tab){
 var p=arrivalTabPositions[tab];
 if(!p){try{p=JSON.parse(sessionStorage.getItem('CabinArrivalScroll_'+tab)||'null');}catch(e){}}
 if(!p)return;
 arrivalScrollRestoreInProgress=true;
 var restore=function(){window.scrollTo(p.x||0,p.y||0);};
 restore();
 requestAnimationFrame(function(){restore();requestAnimationFrame(function(){restore();arrivalScrollRestoreInProgress=false;});});
}
function switchArrivalView(view){
 var oldView=arrivalActiveTab();
 arrivalSaveScroll(oldView);
 // Prevent browser scroll clamping when the longer tab becomes hidden.
 var roster=document.getElementById('rosterView'),adj=document.getElementById('adjView');
 var workspace=document.querySelector('.workspace');
 if(workspace){var h=Math.max(document.documentElement.scrollHeight,document.body.scrollHeight);workspace.style.minHeight=Math.max(workspace.offsetHeight,h-workspace.getBoundingClientRect().top)+'px';}
 var isAdj=view==='adj';
 roster.style.display=isAdj?'none':'';
 adj.style.display=isAdj?'':'none';
 document.getElementById('rosterTab').classList.toggle('active',!isAdj);
 document.getElementById('adjTab').classList.toggle('active',isAdj);
 if(isAdj){var frame=document.getElementById('adjBoard');if(!frame.getAttribute('src'))frame.src=frame.getAttribute('data-src');}
 try{sessionStorage.setItem('CabinArrivalSelectedTab',view);}catch(e){}
 arrivalRestoreScroll(view);
}
window.addEventListener('load',function(){
 var tab='roster';try{if(sessionStorage.getItem('CabinArrivalSelectedTab')==='adj')tab='adj';}catch(e){}
 if(tab==='adj')switchArrivalView('adj');else arrivalRestoreScroll('roster');
});
</script><script type="text/javascript">
(function(){
  function parseMinutes(value){
    var m=String(value||'').match(/(?:^|\s)(\d{1,2}):(\d{2})(?:\s*(AM|PM))?/i);
    if(!m)return null;
    var h=parseInt(m[1],10), minute=parseInt(m[2],10);
    if(minute>59||h>23)return null;
    if(m[3]){
      if(h<1||h>12)return null;
      h=(h%12)+(m[3].toUpperCase()==='PM'?12:0);
    }
    return h*60+minute;
  }
  function isTodaySelected(now){
    var picker=document.getElementById('arrivalCalendar');
    if(!picker||!picker.value)return false;
    var year=now.getFullYear(), month=('0'+(now.getMonth()+1)).slice(-2), day=('0'+now.getDate()).slice(-2);
    return picker.value===year+'-'+month+'-'+day;
  }
  function scrollToCurrentArrival(){
    var now=new Date();
    if(!isTodaySelected(now))return;
    var search=document.getElementById('arrivalSearch');
    if(search&&search.value.trim())return;
    var grid=document.getElementById('<%= gvArrival.ClientID %>');
    if(!grid)return;
    var rows=grid.querySelectorAll('tr.first-flight-row');
    var nowMinutes=now.getHours()*60+now.getMinutes();
    var closest=null, closestGap=Infinity, upcoming=null, upcomingGap=Infinity;
    Array.prototype.forEach.call(rows,function(row){
      if(row.style.display==='none')return;
      var cells=row.querySelectorAll('td');
      if(cells.length<2)return;
      var minutes=parseMinutes(cells[1].textContent);
      if(minutes===null)return;
      var gap=Math.abs(minutes-nowMinutes);
      if(gap<closestGap){closest=row;closestGap=gap;}
      var future=minutes-nowMinutes;
      if(future>=0&&future<upcomingGap){upcoming=row;upcomingGap=future;}
    });
    var target=upcoming||closest;
    if(!target)return;
    var controls=document.getElementById('arrivalStickyControls');
    var headerHeight=controls?controls.getBoundingClientRect().height:0;
    var tableHeader=grid.querySelector('th');
    var columnHeight=tableHeader?tableHeader.getBoundingClientRect().height:0;
    var targetTop=target.getBoundingClientRect().top+window.pageYOffset;
    window.scrollTo({top:Math.max(0,Math.round(targetTop-headerHeight-columnHeight-12)),behavior:'auto'});
  }
  // Wait until ASP.NET has rendered the roster and its sticky header has been measured.
  function initialize(){ /* Scroll restoration is handled by arrivalRestoreScroll. */ }
  if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',initialize);
  else initialize();
})();
</script>
<script type="text/javascript">
(function(){
 function updateStatus(){
  var grid=document.getElementById('<%= gvArrival.ClientID %>');
  if(!grid)return;
  Array.prototype.forEach.call(grid.querySelectorAll('tr'),function(row){
   var td=row.querySelectorAll('td');if(td.length<14)return;
   var cell=td[12],area=(td[13].textContent||'').trim();
   var raw=(cell.textContent||'').trim();
   var type='required',label='DROP-OFF REQUIRED',detail='';
   if(/deleted/i.test(raw)){type='deleted';label='DELETED';detail=raw.replace(/deleted\s*-?/i,'').trim();}
   else if(/switched/i.test(raw)){type='switched';label='SWITCHED';detail=raw.replace(/switched\s*-?/i,'').trim();}
   else if((area==='3'||/no drop.off required/i.test(raw)) && row.getAttribute('data-transport-override')!=='1'){type='no-dropoff';label='NO DROP-OFF';row.classList.add('no-dropoff-required');
     var bus=td[9].querySelector('input');if(bus){bus.disabled=true;bus.title='Area 3: no transportation required';bus.placeholder='N/A';}}
   else if(!raw){return;}
   if(cell.querySelector('.dropoff-pill'))return;
   cell.textContent='';
   var pill=document.createElement('span');pill.className='dropoff-pill '+type;
   pill.textContent=label;
   cell.appendChild(pill);
   if(detail){var small=document.createElement('div');small.style.cssText='font-size:10px;margin-top:4px';small.textContent=detail;cell.appendChild(small);}
  });
 }
 var pending=false;
 window.addEventListener('scroll',function(){
   if(pending||arrivalScrollRestoreInProgress)return;
   pending=true;requestAnimationFrame(function(){pending=false;if(!arrivalScrollRestoreInProgress)arrivalSaveScroll(arrivalActiveTab());});
 },{passive:true});
 document.addEventListener('submit',function(){arrivalSaveScroll(arrivalActiveTab());},true);
 if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',updateStatus);else updateStatus();
})();
</script>
<style type="text/css">
.flightaware-track-link{display:inline-block;margin-left:8px;padding:2px 7px;border:1px solid #9bb5cc;border-radius:4px;background:#f5f9fc;color:#164b78!important;font-size:11px;font-weight:700;text-decoration:none;white-space:nowrap}
.flightaware-track-link:hover{background:#dcecf8;text-decoration:underline}
</style>
<script type="text/javascript">
(function(){
 function addFlightAwareLinks(){
  var grid=document.getElementById('<%= gvArrival.ClientID %>');
  if(!grid)return;
  var rows=grid.querySelectorAll('tr.first-flight-row[data-flight]');
  Array.prototype.forEach.call(rows,function(row){
   if(row.querySelector('.flightaware-track-link'))return;
   var flight=canonicalRJ(row.getAttribute('data-flight'));
   var m=/^RJ(\d{1,4})$/.exec(flight||'');
   if(!m)return;
   var label=row.querySelector('.flight-live-label');
   if(!label)return;
   var link=document.createElement('a');
   link.className='flightaware-track-link';
   link.href='https://www.flightaware.com/live/flight/RJA'+m[1];
   link.target='_blank';
   link.rel='noopener noreferrer';
   link.textContent='FlightAware';
   link.title='Track '+flight+' on FlightAware (opens in a new tab)';
   label.appendChild(link);
  });
 }
 if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',addFlightAwareLinks);
 else addFlightAwareLinks();
 window.addEventListener('load',addFlightAwareLinks);
})();
</script>
<style type="text/css">
/* Flight details panel, independent of the live-status feed. */
#arrivalFlightHover{position:fixed;z-index:99999;width:min(520px,calc(100vw - 24px));box-sizing:border-box;background:#fff;border:1px solid #b7cbdc;border-top:4px solid #214c70;border-radius:10px;box-shadow:0 12px 38px rgba(15,40,62,.24);padding:16px;color:#20394f;font:13px Arial,sans-serif;display:none;pointer-events:auto}
#arrivalFlightHover .afh-head{display:flex;justify-content:space-between;align-items:flex-start;gap:12px}
#arrivalFlightHover .afh-name{font-size:19px;font-weight:800;color:#173e60}
#arrivalFlightHover .afh-sub{color:#637e94;font-size:12px;margin-top:3px}
#arrivalFlightHover .afh-status{font-weight:800;color:#207347;font-size:12px;margin-top:8px}
#arrivalFlightHover .afh-status.unknown{color:#9a6817}
#arrivalFlightHover .afh-sides{display:grid;grid-template-columns:1fr 1fr;gap:16px;margin-top:18px}
#arrivalFlightHover .afh-side:last-child{text-align:right}
#arrivalFlightHover .afh-code{font-size:24px;font-weight:800;color:#1c4262}
#arrivalFlightHover .afh-caption{color:#6b8194;font-size:11px;margin-top:6px}
#arrivalFlightHover .afh-value{font-size:17px;font-weight:800;margin-top:3px}
#arrivalFlightHover .afh-route{display:flex;align-items:center;gap:8px;margin:18px 0 10px;color:#337b53}
#arrivalFlightHover .afh-line{height:3px;background:#a7d7b7;flex:1;border-radius:3px}
#arrivalFlightHover .afh-note{font-size:11px;color:#6b8194;margin:8px 0}
#arrivalFlightHover .afh-foot{display:flex;justify-content:space-between;align-items:center;border-top:1px solid #e3ebf2;padding-top:11px;margin-top:12px;gap:10px}
#arrivalFlightHover .afh-link{display:inline-block;background:#214c70;color:white!important;text-decoration:none;border-radius:5px;padding:8px 12px;font-weight:bold}
#arrivalFlightHover .afh-link:hover{background:#123956}
@media(max-width:480px){#arrivalFlightHover{padding:12px}#arrivalFlightHover .afh-name{font-size:16px}}
</style>
<script type="text/javascript">
(function(){
 var panel=null,activeRow=null,hideHandle=null;
 function text(el,selector,value){var n=el.querySelector(selector);if(n)n.textContent=value;}
 function getPanel(){
  if(panel)return panel;
  panel=document.createElement('div');panel.id='arrivalFlightHover';panel.setAttribute('role','tooltip');
  panel.innerHTML='<div class="afh-head"><div><div class="afh-name"></div><div class="afh-sub"></div><div class="afh-status"></div></div><div style="font-size:25px;color:#214c70">&#9992;</div></div>'+
   '<div class="afh-sides"><div class="afh-side"><div class="afh-code">ORIGIN</div><div class="afh-caption">DEPARTURE</div><div class="afh-value">Not available</div></div><div class="afh-side"><div class="afh-code">AMM</div><div class="afh-caption">ARRIVAL</div><div class="afh-value">Not available</div></div></div>'+
   '<div class="afh-route"><span class="afh-from">ORIGIN</span><div class="afh-line"></div><span aria-hidden="true">&#9992;</span><div class="afh-line"></div><span>AMM</span></div>'+
   '<div class="afh-note"></div><div class="afh-foot"><span style="font-size:11px;color:#6b8194">RJ / roster information</span><a class="afh-link" target="_blank" rel="noopener noreferrer">Track on FlightAware</a></div>';
  panel.addEventListener('mouseenter',function(){clearTimeout(hideHandle);});
  panel.addEventListener('mouseleave',hide);
  document.body.appendChild(panel);return panel;
 }
 function hide(){clearTimeout(hideHandle);hideHandle=setTimeout(function(){if(panel)panel.style.display='none';activeRow=null;},180);}
 function show(row){
  clearTimeout(hideHandle);activeRow=row;
  var flight=typeof canonicalRJ==='function'?canonicalRJ(row.getAttribute('data-flight')):'';
  if(!flight)return;
  var box=getPanel(),number=flight.substring(2);
  var city=row.getAttribute('data-rj-live-origin')||'';
  if(!city){var origin=row.querySelector('.flight-origin');city=origin?origin.textContent.trim():'';}
  var status=row.getAttribute('data-rj-live-status')||'';
  var liveTime=row.getAttribute('data-rj-live-time')||'';
  var dateField=document.getElementById('<%= txtDate.ClientID %>');
  var arrivalDate=dateField?dateField.value:'';
  var first=row.cells[0];if(first&&first.textContent.trim())arrivalDate=first.textContent.trim();
  var flightCell=row.cells[2],label=flightCell?flightCell.querySelector('.flight-live-label'):null;
  var flightText=label?label.textContent:'';
  var sta=(flightText.match(/\bSTA\s*(\d{1,2}:\d{2})/i)||[])[1]||'';
  var arrivalValue=liveTime?(liveTime+' (RJ reported)'):(sta?(sta+' (scheduled)'):'Not available');
  text(box,'.afh-name','Royal Jordanian '+number);
  text(box,'.afh-sub',flight+' / RJA'+number+' · '+(city||'Origin not verified')+' to Amman');
  var statusNode=box.querySelector('.afh-status');
  statusNode.textContent=status?status.toUpperCase():'NO VERIFIED LIVE STATUS';
  statusNode.className='afh-status'+(status?'':' unknown');
  text(box,'.afh-side:first-child .afh-code',city||'ORIGIN');
  text(box,'.afh-side:first-child .afh-value','Not available');
  text(box,'.afh-side:last-child .afh-value',arrivalValue);
  text(box,'.afh-from',city||'ORIGIN');
  text(box,'.afh-note','Arrival date: '+(arrivalDate||'Not available')+'. '+(status?'Live status from RJ/QAIA.':'Flight retained from arrival roster; not found in RJ live arrivals.')+' Progress is not shown without verified position data.');
  box.querySelector('.afh-link').href='https://www.flightaware.com/live/flight/RJA'+number;
  box.style.display='block';box.style.visibility='hidden';
  var rect=(flightCell||row).getBoundingClientRect();
  var w=box.offsetWidth,h=box.offsetHeight;
  var left=Math.max(12,Math.min(rect.left,window.innerWidth-w-12));
  var top=rect.bottom+9;if(top+h>window.innerHeight-10)top=Math.max(10,rect.top-h-9);
  box.style.left=Math.round(left)+'px';box.style.top=Math.round(top)+'px';box.style.visibility='visible';
 }
 function setup(){
  var grid=document.getElementById('<%= gvArrival.ClientID %>');if(!grid)return;
  grid.addEventListener('mouseover',function(e){
   var label=e.target.closest?e.target.closest('.flight-live-label'):null;
   if(!label||!grid.contains(label))return;
   var row=label.closest('tr.first-flight-row[data-flight]');if(row&&row!==activeRow)show(row);
  });
  grid.addEventListener('mouseout',function(e){
   var label=e.target.closest?e.target.closest('.flight-live-label'):null;
   if(label&&!label.contains(e.relatedTarget))hide();
  });
  window.addEventListener('scroll',function(){if(panel&&panel.style.display==='block')panel.style.display='none';},{passive:true});
  document.addEventListener('keydown',function(e){if(e.key==='Escape'&&panel)panel.style.display='none';});
 }
 if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',setup);else setup();
})();
</script>
</body></html>