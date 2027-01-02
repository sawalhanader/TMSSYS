<%@ Page Language="VB" AutoEventWireup="false" CodeFile="TransportationSchedule.aspx.vb" Inherits="TransportationSchedule" ResponseEncoding="utf-8" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml" lang="en">
<head id="Head1" runat="server">
    <title>Transportation Staff Schedule</title>
    <meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />

    <style type="text/css">
        body {
            margin: 0;
            padding: 0;
            font-family: Calibri, Arial, Tahoma, sans-serif;
            background: #f3f4f6;
            color: #000000;
        }

        .page {
            padding: 12px;
        }

        .topBar {
            background: #8b0000;
            color: #ffffff;
            padding: 12px 15px;
            border: 1px solid #6f0000;
        }

        .title {
            font-size: 22px;
            font-weight: bold;
        }

        .subTitle {
            font-size: 12px;
            margin-top: 3px;
        }

        .filterBox {
            background: #ffffff;
            border: 1px solid #cccccc;
            padding: 10px;
            margin-top: 10px;
            overflow: hidden;
        }

        .filterItem {
            float: left;
            width: 210px;
            margin-right: 10px;
            margin-bottom: 5px;
        }

        .filterItemSmall {
            float: left;
            width: 140px;
            margin-right: 10px;
            margin-bottom: 5px;
        }

        .filterLabel {
            display: block;
            font-size: 12px;
            font-weight: bold;
            margin-bottom: 4px;
        }

        .select {
            width: 100%;
            padding: 6px;
            border: 1px solid #aaaaaa;
            background: #ffffff;
        }

        .buttonBox {
            float: left;
            margin-top: 19px;
        }

        .btn {
            border: 1px solid #777777;
            background: #eeeeee;
            color: #000000;
            padding: 6px 14px;
            font-weight: bold;
            cursor: pointer;
        }

        .clear {
            clear: both;
        }

        .scheduleBox {
            background: #ffffff;
            border: 1px solid #cccccc;
            margin-top: 10px;
            padding: 10px;
        }

        .scheduleHeading {
            text-align: center;
            margin-bottom: 10px;
        }

        .scheduleHeadingTitle {
            font-size: 19px;
            font-weight: bold;
        }

        .scheduleHeadingSub {
            font-size: 14px;
            margin-top: 3px;
        }

        .tableWrap {
            width: 100%;
            overflow-x: auto;
        }

        .scheduleTable {
            width: 100%;
            min-width: 760px;
            border-collapse: collapse;
            table-layout: fixed;
            background: #ffffff;
        }

        .scheduleTable th {
            border: 1px solid #000000;
            background: #ffffff;
            color: #000000;
            padding: 5px 4px;
            font-size: 13px;
            font-weight: bold;
            text-align: center;
        }

        .scheduleTable th.dateHeader {
            width: 245px;
            text-align: left;
        }

        .employeeName {
            display: block;
            font-size: 12px;
            font-weight: bold;
            white-space: nowrap;
        }

        .employeeId {
            display: block;
            margin-top: 2px;
            font-size: 10px;
            font-weight: normal;
            color: #555555;
        }

        .scheduleTable td {
            border-left: 1px solid #d9d9d9;
            border-right: 1px solid #d9d9d9;
            border-bottom: 1px solid #e4e4e4;
            padding: 3px 5px;
            height: 21px;
            font-size: 13px;
            text-align: center;
        }

        .scheduleTable td.dateCell {
            text-align: left;
            font-weight: bold;
            white-space: nowrap;
        }

        .scheduleTable tr.weekEnd td {
            border-bottom: 2px solid #000000;
        }

        .shiftA,
        .shiftB,
        .shiftOFF {
            font-weight: bold;
        }


        .scheduleTable td.shiftCell {
            cursor: pointer;
        }

        .scheduleTable td.selectedAxis,
        .scheduleTable th.selectedAxis {
            background: #fff2a8 !important;
        }

        .scheduleTable td.selectedCell {
            background: #ffd966 !important;
            outline: 2px solid #8b0000;
            font-weight: bold;
        }

        .message {
            display: block;
            padding: 10px;
            text-align: center;
            font-weight: bold;
            color: #8b0000;
        }

        .footerNote {
            margin-top: 8px;
            font-size: 11px;
            color: #666666;
            text-align: right;
        }

        /* Printed transportation roster: one A4 landscape sheet where contents permit. */
        @page {
            size: A4 landscape;
            margin: 5mm;
        }

        @media print {
            /* Print only the published schedule, regardless of the selected web tab. */
            html, body {
                width: auto !important;
                height: auto !important;
                padding: 0 !important;
                margin: 0 !important;
                overflow: visible !important;
                background: #fff !important;
                color: #000 !important;
                -webkit-print-color-adjust: exact;
                print-color-adjust: exact;
            }
            .page, form, #pnlRosterWorkspace {
                margin: 0 !important;
                padding: 0 !important;
                width: 100% !important;
                max-width: none !important;
                min-width: 0 !important;
                overflow: visible !important;
            }
            /* Hide every other part of this page, including off-screen hidden panels. */
            .topBar, .filterBox, .myLeaveToolbar, .scheduleTabs,
            #schedulePane_approvals, #schedulePane_log, #scheduleAmendModal,
            .leaveModal, .rosterContextMenu, .rosterRecallOverlay,
            .footerNote, .message, .leaveSelfPage {
                display: none !important;
            }
            /* The roster prints even when the user is viewing Manager Approvals / Log. */
            #schedulePane_schedule,
            #schedulePane_schedule[hidden] {
                display: block !important;
                visibility: visible !important;
                margin: 0 !important;
                padding: 0 !important;
                width: 100% !important;
                height: auto !important;
                overflow: visible !important;
            }
            #schedulePane_schedule .scheduleBox {
                margin: 0 !important;
                padding: 0 !important;
                border: 0 !important;
                box-shadow: none !important;
                background: #fff !important;
                width: 100% !important;
                overflow: visible !important;
            }
            #schedulePane_schedule .scheduleHeading {
                display: block !important;
                margin: 0 0 2mm 0 !important;
                padding: 0 !important;
                text-align: center;
                height: auto;
                line-height: 1.1;
            }
            #schedulePane_schedule .scheduleHeadingTitle {
                font-size: 12pt !important;
                font-weight: 700;
                line-height: 1.15;
            }
            #schedulePane_schedule .scheduleHeadingSub {
                font-size: 9pt !important;
                line-height: 1.1;
            }
            #schedulePane_schedule .tableWrap {
                display: block !important;
                overflow: visible !important;
                width: 100% !important;
                max-width: none !important;
                margin: 0 !important;
                padding: 0 !important;
            }
            /* 297 x 210 mm A4 landscape, with 5 mm printer margins.
               The full-month table uses most of the remaining 200 mm height. */
            #tblPublishedSchedule {
                width: 100% !important;
                min-width: 0 !important;
                max-width: 100% !important;
                height: 181mm !important;
                border-collapse: collapse !important;
                table-layout: fixed !important;
                margin: 0 !important;
                padding: 0 !important;
                background: #fff !important;
                page-break-inside: avoid;
                break-inside: avoid;
            }
            #tblPublishedSchedule th {
                border: 0.35pt solid #222 !important;
                padding: 0.6mm 0.35mm !important;
                font-size: 8.8pt !important;
                line-height: 1.0 !important;
                height: auto !important;
                vertical-align: middle !important;
                white-space: normal !important;
                overflow-wrap: anywhere;
                background: #fff !important;
                color: #000 !important;
            }
            #tblPublishedSchedule th.dateHeader {
                width: 45mm !important;
                min-width: 0 !important;
                text-align: left;
            }
            #tblPublishedSchedule .employeeName {
                font-size: 8.2pt !important;
                line-height: 1.05 !important;
                white-space: normal !important;
                overflow-wrap: anywhere;
            }
            #tblPublishedSchedule .employeeId {
                font-size: 7.2pt !important;
                line-height: 1.05 !important;
                margin: 0 !important;
            }
            #tblPublishedSchedule td {
                border: 0.3pt solid #777 !important;
                padding: 0 0.3mm !important;
                font-size: 9.5pt !important;
                line-height: 1.05 !important;
                height: auto !important;
                vertical-align: middle !important;
                overflow-wrap: anywhere;
                background: #fff !important;
                color: #000 !important;
                outline: none !important;
                box-shadow: none !important;
            }
            #tblPublishedSchedule td.dateCell {
                font-size: 9.2pt !important;
                text-align: left !important;
                white-space: nowrap;
            }
            /* Let printed rows grow for multi-line leave or overtime notes while fitting A4 where possible. */
            #tblPublishedSchedule tr {
                page-break-inside: avoid;
                break-inside: avoid;
            }
            #tblPublishedSchedule tr.weekEnd td {
                border-bottom: 0.7pt solid #222 !important;
            }
            /* Keep leave, amended status, and overtime readable inside small cells. */
            #tblPublishedSchedule td.shiftCell div,
            #tblPublishedSchedule .amendPendingMarker,
            #tblPublishedSchedule .amendApprovedMarker {
                display: inline !important;
                padding: 0 !important;
                margin: 0 !important;
                font-size: 7pt !important;
                line-height: 1.0 !important;
                background: none !important;
                border: 0 !important;
                border-radius: 0 !important;
                white-space: normal !important;
                overflow-wrap: anywhere;
                color: #000 !important;
                box-shadow: none !important;
            }
            #tblPublishedSchedule td.shiftCell div + div::before { content: " "; }
            #tblPublishedSchedule td.selectedAxis,
            #tblPublishedSchedule th.selectedAxis,
            #tblPublishedSchedule td.selectedCell {
                background: #fff !important;
                outline: none !important;
            }
        }

        .amendPendingMarker{font-size:10px;color:#9a6500;font-weight:bold;margin-top:3px;white-space:nowrap}
        .amendApprovedMarker{font-size:10px;color:#087443;font-weight:bold;margin-top:3px;white-space:nowrap}
        .amendModal{position:fixed;inset:0;background:rgba(12,22,37,.62);z-index:9999;align-items:center;justify-content:center;padding:16px;box-sizing:border-box}
        .amendDialog{position:relative;background:#fff;width:min(840px,96vw);max-height:90%;overflow-y:auto;border-radius:12px;box-shadow:0 18px 60px rgba(0,0,0,.35)}
        .amendDialog .amendPanel{border:0;margin:0;padding:22px}
        .amendClose{position:absolute;right:12px;top:9px;border:0;background:transparent;font-size:30px;cursor:pointer;color:#444;z-index:1}
        .amendModalOpen{overflow:hidden}
        .shiftCell[data-staff-id]{cursor:context-menu}
        .amendPanel{margin-top:12px;padding:14px;background:white;border:1px solid #ccd3da;border-radius:5px}
        .amendPanel h3{margin:0 0 12px;color:#8b0000}
        .amendGrid{display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:10px;margin-bottom:10px}
        .amendGrid label,.amendPanel label{display:block;font-weight:bold;font-size:12px;margin-bottom:4px}
        .approvalGrid{width:100%;border-collapse:collapse;margin-bottom:10px}
        .approvalGrid th,.approvalGrid td{padding:7px;border:1px solid #ccd3da;text-align:left}
        .approvalGrid th{background:#e8edf3}
        .shiftCell{cursor:context-menu}
        .scheduleTabs{display:flex;flex-wrap:wrap;gap:8px;margin:15px 0 12px}
        .scheduleTab{border:1px solid #ccd3da;border-radius:7px;background:#fff;color:#263849;padding:11px 17px;font-weight:bold;cursor:pointer}
        .scheduleTab.active{background:#8b0000;color:#fff;border-color:#8b0000}
        .approvalCount{display:inline-block;margin-left:7px;min-width:22px;padding:2px 7px;border-radius:20px;background:#b71922;color:white;text-align:center}
        .scheduleTab.active .approvalCount{background:white;color:#8b0000}
        .tabPane[hidden]{display:none!important}

        /* Annual leave balance and absence history */
        .scheduleTable th.staffLeaveHeader{cursor:pointer}
        .scheduleTable th.staffLeaveHeader:hover{background:#fff3cd}
        .leaveModal{position:fixed;inset:0;z-index:10030;background:rgba(12,22,37,.66);display:flex;align-items:center;justify-content:center;padding:15px;box-sizing:border-box}
        .leaveDialog{background:#fff;width:min(1060px,97vw);max-height:93%;overflow:auto;border-radius:12px;padding:21px;box-shadow:0 18px 70px rgba(0,0,0,.35)}
        .leaveDialog h3{margin:0 0 5px;color:#8b0000}
        .leaveHint{color:#5b6573;font-size:12px;margin-bottom:13px}
        .leaveSummaryStats{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:9px;margin:10px 0 15px}
        .leaveStat{border:1px solid #d9e1e9;border-radius:8px;padding:12px;background:#f7f9fc;text-align:center}
        .leaveStat small{display:block;color:#526477;font-size:12px;margin-bottom:6px}
        .leaveStat strong{font-size:21px;color:#203d5e}
        .leaveSummaryGrid{width:100%;border-collapse:collapse;margin:12px 0}
        .leaveSummaryGrid th{background:#203d5e;color:#fff;padding:8px;font-size:12px;text-align:left}
        .leaveSummaryGrid td{padding:7px;border:1px solid #dde4ea;font-size:12px;vertical-align:top}
        .leaveBalanceEditor{background:#eef5fb;border:1px solid #b9cfdf;padding:12px;border-radius:8px;margin:14px 0}
        .leaveBalanceEditor input{width:110px;padding:7px;border:1px solid #91adc3;border-radius:5px}
        .leaveFooter{display:flex;justify-content:flex-end;gap:8px;margin-top:15px}
        .leaveError{color:#9b1c1c;font-weight:bold;display:block;margin-top:8px}
        .myLeaveToolbar{background:#fff;border:1px solid #d7e0e7;margin-top:10px;padding:12px 14px;display:flex;gap:10px;flex-wrap:wrap;align-items:center;border-radius:7px}
        .myLeaveToolbar label{font-weight:bold;color:#203d5e}
        .myLeaveToolbar select{padding:6px 9px;border:1px solid #b5c5d4;border-radius:4px}
        .leaveSelfPage{position:static;inset:auto;z-index:auto;background:transparent;display:block;padding:12px 0}
        .leaveSelfPage .leaveDialog{width:100%;max-height:none;overflow:visible;box-shadow:0 2px 12px rgba(0,0,0,.08)}
        .leaveSelfPage .leaveFooter,.leaveSelfPage button[aria-label="Close"]{display:none!important}
        @media(max-width:750px){.leaveSummaryStats{grid-template-columns:repeat(2,minmax(0,1fr))}}
        @media print{.leaveModal{display:none!important}}
       /* Roster right-click actions; no changes to existing shift colors. */
       .rosterContextMenu{position:fixed;z-index:11050;background:#fff;border:1px solid #cad3dd;border-radius:9px;box-shadow:0 10px 30px rgba(0,0,0,.24);min-width:255px;max-width:min(410px,95vw);max-height:75%;overflow:auto;padding:7px;font-family:Calibri,Arial,Tahoma,sans-serif}
       .rosterContextHead{padding:8px 10px;font-weight:bold;color:#7f0000;border-bottom:1px solid #e2e8f0;font-size:13px}
       .rosterContextInfo{font-size:12px;color:#374151;padding:8px 10px;background:#f8fafc;line-height:1.5;border-radius:5px;margin:4px 0}
       .rosterContextAction{width:100%;display:block;border:0;border-radius:5px;padding:10px 9px;background:#fff;color:#1f2937;text-align:left;cursor:pointer;font-weight:600;font-size:13px}
       .rosterContextAction:hover,.rosterContextAction:focus{background:#f3f4f6}
       .rosterContextDanger{color:#991b1b}
       .rosterContextAction[disabled]{color:#89919b;cursor:default;background:#fff}
       .rosterRecallOverlay{display:none;position:fixed;inset:0;background:rgba(12,22,37,.68);z-index:11060;align-items:center;justify-content:center;padding:15px;box-sizing:border-box}
       .rosterRecallDialog{width:min(500px,96vw);background:#fff;border-radius:11px;padding:20px;box-shadow:0 12px 45px rgba(0,0,0,.3)}
       .rosterRecallDialog h3{margin:0 0 10px;color:#8b0000}
       .rosterRecallDialog textarea{width:100%;box-sizing:border-box;min-height:90px;padding:9px;border:1px solid #a5adb7;border-radius:6px;font-size:14px;font-family:inherit}
       .rosterRecallButtons{display:flex;justify-content:flex-end;gap:9px;margin-top:13px}
       @media print{.rosterContextMenu,.rosterRecallOverlay{display:none!important}}



    </style>

    <script type="text/javascript">

        function clearScheduleSelection() {
            var table = document.getElementById("tblPublishedSchedule");
            if (!table) {
                return;
            }

            var cells = table.getElementsByTagName("td");
            var headers = table.getElementsByTagName("th");
            var i;

            for (i = 0; i < cells.length; i++) {
                cells[i].className = cells[i].className
                    .replace(/\s*selectedAxis/g, "")
                    .replace(/\s*selectedCell/g, "");
            }

            for (i = 0; i < headers.length; i++) {
                headers[i].className = headers[i].className
                    .replace(/\s*selectedAxis/g, "");
            }
        }

        function selectScheduleRow(cell) {
            clearScheduleSelection();

            var rowIndex = cell.getAttribute("data-row-index");
            var table = document.getElementById("tblPublishedSchedule");
            if (!table) { return false; }

            var cells = table.getElementsByTagName("td");
            for (var i = 0; i < cells.length; i++) {
                if (cells[i].getAttribute("data-row-index") == rowIndex) {
                    cells[i].className += " selectedAxis";
                }
            }
            cell.className += " selectedCell";
            return false;
        }

        function selectScheduleColumn(header) {
            clearScheduleSelection();

            var staffId = header.getAttribute("data-staff-id");
            var table = document.getElementById("tblPublishedSchedule");
            if (!table) { return false; }

            var cells = table.getElementsByTagName("td");
            for (var i = 0; i < cells.length; i++) {
                if (cells[i].getAttribute("data-staff-id") == staffId) {
                    cells[i].className += " selectedAxis";
                }
            }
            header.className += " selectedAxis";
            return false;
        }

        function selectScheduleCell(cell) {
            clearScheduleSelection();

            var rowIndex = cell.getAttribute("data-row-index");
            var staffId = cell.getAttribute("data-staff-id");
            var table = document.getElementById("tblPublishedSchedule");

            if (!table) {
                return false;
            }

            var cells = table.getElementsByTagName("td");
            var headers = table.getElementsByTagName("th");
            var i;

            for (i = 0; i < cells.length; i++) {
                if (cells[i].getAttribute("data-row-index") == rowIndex ||
                    cells[i].getAttribute("data-staff-id") == staffId) {
                    cells[i].className += " selectedAxis";
                }
            }

            for (i = 0; i < headers.length; i++) {
                if (headers[i].getAttribute("data-staff-id") == staffId) {
                    headers[i].className += " selectedAxis";
                }
            }

            cell.className += " selectedCell";
            return false;
        }

 
        // Keep single click as column highlighting. Double click opens the employee's leave history.
        function openEmployeeLeaveBalance(cell) {
            var staffId = cell.getAttribute('data-staff-id');
            if (!staffId) return false;
            var hidden = document.getElementById('<%= hfLeaveStaffID.ClientID %>');
            if (hidden) hidden.value = staffId;
            __doPostBack('<%= lnkOpenLeaveBalance.UniqueID %>', '');
            return false;
        }
        function closeEmployeeLeaveBalance() {
            var modal = document.getElementById('<%= pnlLeaveSummary.ClientID %>');
            if (modal) modal.style.display = 'none';
            // Clear the last employee selection so a later filter postback
            // cannot accidentally reuse a previous employee's details.
            var staff = document.getElementById('<%= hfLeaveStaffID.ClientID %>');
            var year = document.getElementById('<%= hfLeaveYear.ClientID %>');
            if (staff) staff.value = '';
            if (year) year.value = '';
            return false;
        }

       function printSchedule() {
            // Print only the published roster. The print CSS reveals the roster tab
            // temporarily for printing without changing the user's selected tab.
            if (!document.getElementById('tblPublishedSchedule')) {
                alert('Please load a published Transportation schedule before printing.');
                return false;
            }
            window.print();
            return false;
        }
    </script>

    <script type="text/javascript">
    function updateAmendFields(){
        var kindControl=document.getElementById('<%= ddlAmendType.ClientID %>');
        if(!kindControl)return;
        var kind=kindControl.value;
        function visible(id,yes){var e=document.getElementById(id);if(e)e.style.display=yes?'block':'none';}
        visible('newShiftField',kind==='ShiftChange');
        visible('otherStaffField',kind==='ShiftSwap'||kind==='OvertimeCoverage');
        visible('coverageStartField',kind==='OvertimeCoverage');visible('coverageEndField',kind==='OvertimeCoverage');
        visible('certificateField',kind==='SickLeave');
        visible('trainingTypeField',kind==='Training');
        visible('endDateField',kind==='AnnualLeave'||kind==='SickLeave'||kind==='Compensatory Leave'||kind==='Training');
        visible('leaveCoverageArea',kind==='AnnualLeave'||kind==='SickLeave'||kind==='Compensatory Leave'||kind==='Training');
        renderLeaveCoverage();
    }

    function parseDMY(s){var p=(s||'').split('/');if(p.length!==3)return null;var d=new Date(+p[2],+p[1]-1,+p[0]);return d.getFullYear()===+p[2]&&d.getMonth()===+p[1]-1&&d.getDate()===+p[0]?d:null;}
    function formatDMY(d){return ('0'+d.getDate()).slice(-2)+'/'+('0'+(d.getMonth()+1)).slice(-2)+'/'+d.getFullYear();}
    function scheduleCode(staff,date){var cells=document.querySelectorAll('.shiftCell[data-staff-id][data-work-date]');for(var i=0;i<cells.length;i++){if(cells[i].getAttribute('data-staff-id')===staff&&cells[i].getAttribute('data-work-date')===date){var s=(cells[i].textContent||'').trim().toUpperCase();return s.indexOf('OFF')===0?'OFF':s.indexOf('B')===0?'B':s.indexOf('A')===0?'A':'CHECK';}}return 'CHECK';}
    function renderLeaveCoverage(){
        var kind=document.getElementById('<%= ddlAmendType.ClientID %>').value,host=document.getElementById('leaveCoverageRows');
        // A one-day Training request starts and ends on the selected start date.
        // The officer can still change the end date for multi-day training.
        if(kind==='Training'){
            var fromInput=document.getElementById('<%= txtAmendDate.ClientID %>');
            var toInput=document.getElementById('<%= txtAmendEnd.ClientID %>');
            if(fromInput&&toInput&&!toInput.value.replace(/^\s+|\s+$/g,'')&&parseDMY(fromInput.value)){
                toInput.value=fromInput.value;
            }
        }
        if(kind!=='AnnualLeave'&&kind!=='SickLeave'&&kind!=='Compensatory Leave'&&kind!=='Training'){host.innerHTML='';return;}
        var start=parseDMY(document.getElementById('<%= txtAmendDate.ClientID %>').value),end=parseDMY(document.getElementById('<%= txtAmendEnd.ClientID %>').value);
        if(!start||!end||end<start||Math.round((end-start)/86400000)>60){host.innerHTML='<small>Enter a valid start and end date to prepare daily coverage.</small>';return;}
        var staff=document.getElementById('<%= ddlAmendStaff.ClientID %>').value,others=document.getElementById('<%= ddlOtherStaff.ClientID %>'),options='';
        for(var k=0;k<others.options.length;k++)if(others.options[k].value&&others.options[k].value!==staff)options+='<option value="'+others.options[k].value+'">'+others.options[k].text.replace(/&/g,'&amp;').replace(/</g,'&lt;')+'</option>';
        var previous={};host.querySelectorAll('tr[data-day]').forEach(function(r){previous[r.getAttribute('data-day')]={staff:r.querySelector('.cover-staff')?.value,start:r.querySelector('.cover-start')?.value,end:r.querySelector('.cover-end')?.value};});
        var html='<table style="width:100%;border-collapse:collapse"><tr><th>Date</th><th>Shift</th><th>Covering employee</th><th>Start (HH:mm)</th><th>End (HH:mm)</th></tr>';
        for(var d=new Date(start),n=0;d<=end;d.setDate(d.getDate()+1),n++){var date=formatDMY(d),shift=scheduleCode(staff,date),off=shift==='OFF',p=previous[date]||{};
            html+='<tr data-day="'+date+'" data-shift="'+shift+'"><td>'+date+'</td><td>'+shift+'</td><td>'+(off?'No coverage required':'<select class="cover-staff" style="width:100%"><option value="">-- Select --</option>'+options+'</select>')+'</td><td>'+(off?'—':'<input type="time" class="cover-start" value="'+(p.start||'')+'"/>')+'</td><td>'+(off?'—':'<input type="time" class="cover-end" value="'+(p.end||'')+'"/>')+'</td></tr>';
        }
        host.innerHTML=html+'</table>';
        host.querySelectorAll('tr[data-day]').forEach(function(r){var p=previous[r.getAttribute('data-day')];if(p&&r.querySelector('.cover-staff'))r.querySelector('.cover-staff').value=p.staff||'';});
    }
    function serializeLeaveCoverage(){
        var kindControl=document.getElementById('<%= ddlAmendType.ClientID %>');
        if(!kindControl)return;
        var kind=kindControl.value;
        if(kind==='Training'){
            var trainingBox=document.getElementById('<%= txtTrainingType.ClientID %>');
            if(!trainingBox || trainingBox.value.replace(/^\s+|\s+$/g,'')===''){
                alert('Training Type / Course Name is required.');
                if(trainingBox){trainingBox.focus();}
                return false;
            }
        }
        if(kind!=='AnnualLeave'&&kind!=='SickLeave'&&kind!=='Compensatory Leave'&&kind!=='Training')return true;
        renderLeaveCoverage();var rows=document.querySelectorAll('#leaveCoverageRows tr[data-day]'),result=[];
        if(!rows.length){alert('Enter a valid leave date range.');return false;}
        for(var i=0;i<rows.length;i++){var r=rows[i],shift=r.getAttribute('data-shift'),staff=r.querySelector('.cover-staff'),start=r.querySelector('.cover-start'),end=r.querySelector('.cover-end');
            if(shift!=='OFF'&&((staff&&staff.value)|| (start&&start.value)||(end&&end.value))&&(!staff.value||!start.value||!end.value)){alert('Complete all overtime fields or leave them blank for '+r.getAttribute('data-day'));return false;}
            result.push({Day:r.getAttribute('data-day'),StaffID:staff?+staff.value:0,Start:start?start.value:'',End:end?end.value:''});
        }
        document.getElementById('<%= hfLeaveCoverage.ClientID %>').value=JSON.stringify(result);return true;
    }
    window.addEventListener('load',function(){['<%= txtAmendDate.ClientID %>','<%= txtAmendEnd.ClientID %>','<%= ddlAmendStaff.ClientID %>'].forEach(function(id){var e=document.getElementById(id);if(e){e.addEventListener('change',renderLeaveCoverage);e.addEventListener('blur',renderLeaveCoverage);}});},false);

    function showScheduleTab(tab){
        var tabs=['schedule','approvals','log'];
        var target=document.getElementById('scheduleTab_'+tab);
        if(!target || target.style.display==='none')tab='schedule';
        for(var i=0;i<tabs.length;i++){
            var key=tabs[i], pane=document.getElementById('schedulePane_'+key),button=document.getElementById('scheduleTab_'+key);
            if(pane)pane.hidden=(key!==tab);
            if(button){button.className='scheduleTab'+(key===tab?' active':'');button.setAttribute('aria-selected',key===tab?'true':'false');}
        }
        var hidden=document.getElementById('<%= hfActiveScheduleTab.ClientID %>');if(hidden)hidden.value=tab;
        return false;
    }
    function restoreScheduleTab(){
        var hidden=document.getElementById('<%= hfActiveScheduleTab.ClientID %>');
        var value=hidden && hidden.value?hidden.value:'schedule';
        showScheduleTab(value==='amend'?'schedule':value);
        if(value==='amend'){if(hidden)hidden.value='amend';openAmendPopup();}
    }
    if(window.addEventListener)window.addEventListener('load',restoreScheduleTab,false);
    function openAmendPopup(){
        var modal=document.getElementById('scheduleAmendModal');
        if(!modal)return;
        modal.style.display='flex';document.body.classList.add('amendModalOpen');
        updateAmendFields();
    }
    function closeAmendPopup(){
        var modal=document.getElementById('scheduleAmendModal');
        if(modal)modal.style.display='none';
        document.body.classList.remove('amendModalOpen');
    }
    if(window.addEventListener)window.addEventListener('keydown',function(e){if(e.key==='Escape')closeAmendPopup();},false);
    // Context menu reads the current roster snapshot, but the server revalidates
    // every withdrawal against the live database before changing anything.
    var rosterContextCell = null;
    function closeRosterContext() {
        var menu = document.getElementById('rosterContextMenu');
        if(menu) menu.style.display='none';
        rosterContextCell=null;
    }
    function makeRosterMenuButton(container, text, callback, danger, disabled) {
        var b=document.createElement('button');b.type='button';
        b.className='rosterContextAction'+(danger?' rosterContextDanger':'');
        b.textContent=text;
        b.disabled=!!disabled;
        if(!disabled) b.onclick=function(e){if(e&&e.stopPropagation)e.stopPropagation();closeRosterContext();callback();};
        container.appendChild(b);return b;
    }
    function rosterContext(e) {
        e=e||window.event;
        var cell=e.currentTarget||e.target||e.srcElement;
        while(cell && (!cell.getAttribute || !cell.getAttribute('data-staff-id') || !cell.getAttribute('data-work-date')))cell=cell.parentNode;
        if(!cell) return true;
        if(e.preventDefault)e.preventDefault();
        if(e.stopPropagation)e.stopPropagation();
        e.returnValue=false;
        var staffId=cell.getAttribute('data-staff-id'),date=cell.getAttribute('data-work-date');
        var menu=document.getElementById('rosterContextMenu');
        if(!menu)return false;
        closeRosterContext();
        rosterContextCell=cell;
        menu.innerHTML='';
        var name='Employee '+staffId;
        var table=document.getElementById('tblPublishedSchedule');
        if(table&&table.rows&&table.rows.length) {
            var column=cell.cellIndex;
            var head=table.rows[0].cells[column];
            if(head){var label=head.querySelector('.employeeName');if(label)name=(label.textContent||'').trim()||name;}
        }
        var heading=document.createElement('div');heading.className='rosterContextHead';
        heading.textContent=name+' — '+date;menu.appendChild(heading);
        var items=[];
        try {items=JSON.parse(cell.getAttribute('data-amend-requests')||'[]');}catch(ex){items=[];}
        if(cell.getAttribute('data-can-amend')==='1') {
            makeRosterMenuButton(menu,'Submit New Amendment',function(){
                var tab=document.getElementById('<%= hfActiveScheduleTab.ClientID %>');if(tab)tab.value='amend';
                var staff=document.getElementById('<%= ddlAmendStaff.ClientID %>');if(staff)staff.value=staffId;
                var from=document.getElementById('<%= txtAmendDate.ClientID %>');if(from)from.value=date;
                var to=document.getElementById('<%= txtAmendEnd.ClientID %>');if(to)to.value=date;
                openAmendPopup();renderLeaveCoverage();
            },false,false);
        }
        for(var i=0;i<items.length;i++) {
            (function(x){
                var info=document.createElement('div');info.className='rosterContextInfo';
                info.textContent='#'+x.id+' — '+x.kind+' — '+x.status+' (submitted by '+x.requestedBy+')';
                menu.appendChild(info);
                if(x.canWithdraw) {
                    makeRosterMenuButton(menu,'Withdraw My Pending Request #'+x.id,function(){openRosterRecallDialog(x);},true,false);
                } else if(x.canRecall) {
                    makeRosterMenuButton(menu,(x.status==='Approved'?'Recall Approved Request #':'Withdraw Pending Request #')+x.id,function(){openRosterRecallDialog(x);},true,false);
                }
            })(items[i]);
        }
        if(!items.length) {
            var no=document.createElement('div');no.className='rosterContextInfo';no.textContent='No active amendment for this employee/date.';menu.appendChild(no);
        } else if(!items.some(function(x){return x.canRecall||x.canWithdraw;})) {
            var readOnly=document.createElement('div');readOnly.className='rosterContextInfo';
            readOnly.textContent='Only the requester can withdraw a pending request. Approved requests require an authorized manager.';menu.appendChild(readOnly);
        }
        var x=e.clientX||0,y=e.clientY||0;
        menu.style.display='block';menu.style.visibility='hidden';
        var rect=menu.getBoundingClientRect();
        menu.style.left=Math.max(6,Math.min(x,window.innerWidth-rect.width-8))+'px';
        menu.style.top=Math.max(6,Math.min(y,window.innerHeight-rect.height-8))+'px';
        menu.style.visibility='visible';
        return false;
    }
    function openRosterRecallDialog(item){
        var overlay=document.getElementById('rosterRecallOverlay');
        var info=document.getElementById('rosterRecallDescription');
        var id=document.getElementById('<%= hfRosterRecallId.ClientID %>');
        var reason=document.getElementById('rosterRecallReason');
        if(!overlay||!id||!reason)return;
        id.value=String(item.id);reason.value='';
        if(info)info.textContent=(item.status==='Approved'?'Recall approved amendment #':'Withdraw pending amendment #')+item.id+' ('+item.kind+'). A pending multi-day request is withdrawn together. Approved changes require manager authorization and safe rollback.';
        overlay.style.display='flex';reason.focus();
    }
    function closeRosterRecallDialog(){
        var overlay=document.getElementById('rosterRecallOverlay');if(overlay)overlay.style.display='none';
    }
    function submitRosterRecall(){
        var reason=document.getElementById('rosterRecallReason');
        var text=reason?reason.value.replace(/^\s+|\s+$/g,''):'';
        if(!text||text.length>1000){alert('Enter a withdrawal / recall reason (1–1000 characters).');if(reason)reason.focus();return false;}
        var destination=document.getElementById('<%= hfRosterRecallReason.ClientID %>');if(destination)destination.value=text;
        var active=document.getElementById('<%= hfActiveScheduleTab.ClientID %>');if(active)active.value='schedule';
        if(!window.confirm('Confirm withdrawal / recall? This action is recorded in the amendment history.'))return false;
        __doPostBack('<%= lnkRosterRecall.UniqueID %>','');return false;
    }
    if(window.addEventListener){
        window.addEventListener('click',function(e){var menu=document.getElementById('rosterContextMenu');if(menu&&menu.style.display==='block'&&!menu.contains(e.target))closeRosterContext();},false);
        window.addEventListener('keydown',function(e){if(e.key==='Escape'){closeRosterContext();closeRosterRecallDialog();}},false);
        window.addEventListener('scroll',closeRosterContext,true);
    }
    if(window.addEventListener)window.addEventListener('load',updateAmendFields,false);
    </script>
<link rel="stylesheet" href="css/tms-unified.css" />
<script src="js/tms-i18n.js"></script>
</head>

<body>
    <form id="form1" runat="server">

        <div class="page">

            <div class="topBar tms-hide-tab-header">
                <div class="title">Transportation Staff Schedule</div>
                <div class="subTitle">TMS integrated published monthly duty roster</div>
            </div>

            <div id="rosterContextMenu" class="rosterContextMenu" style="display:none" role="menu" aria-label="Schedule actions"></div>
            <div id="rosterRecallOverlay" class="rosterRecallOverlay" role="dialog" aria-modal="true" aria-labelledby="rosterRecallTitle" onclick="if(event.target===this)closeRosterRecallDialog();">
              <div class="rosterRecallDialog">
                <h3 id="rosterRecallTitle">Withdraw / Recall Amendment</h3>
                <p id="rosterRecallDescription" style="font-size:13px;line-height:1.6"></p>
                <label for="rosterRecallReason" style="font-weight:bold">Reason (required)</label>
                <textarea id="rosterRecallReason" maxlength="1000" aria-label="Withdrawal reason"></textarea>
                <div class="rosterRecallButtons">
                  <button type="button" class="btn" onclick="closeRosterRecallDialog();">Cancel</button>
                  <button type="button" class="btn" style="background:#8b0000;color:#fff" onclick="return submitRosterRecall();">Confirm Withdrawal / Recall</button>
                </div>
              </div>
            </div>
            <asp:HiddenField ID="hfRosterRecallId" runat="server" />
            <asp:HiddenField ID="hfRosterRecallReason" runat="server" />
            <asp:LinkButton ID="lnkRosterRecall" runat="server" CausesValidation="false" OnClick="lnkRosterRecall_Click" style="display:none" />

            <asp:Panel ID="pnlMyLeaveTools" runat="server" CssClass="myLeaveToolbar" Visible="false">
                <asp:Label runat="server" AssociatedControlID="ddlMyLeaveYear" Text="My absence history year:" />
                <asp:DropDownList ID="ddlMyLeaveYear" runat="server" AutoPostBack="true" OnSelectedIndexChanged="ddlMyLeaveYear_SelectedIndexChanged" />
                <asp:Button ID="btnMyLeaveBalance" runat="server" CssClass="btn" Text="My Absence Balance &amp; History" OnClick="btnMyLeaveBalance_Click" CausesValidation="false" />
                <span style="font-size:12px;color:#536579">Your personal annual balance, sick leave, compensatory leave and training history.</span>
            </asp:Panel>

            <asp:Panel ID="pnlRosterWorkspace" runat="server">
            <div class="filterBox">

                <div class="filterItem">
                    <span class="filterLabel">Section</span>
                    <asp:DropDownList ID="ddlSection"
                                      runat="server"
                                      CssClass="select"
                                      AutoPostBack="true"
                                      OnSelectedIndexChanged="ddlSection_SelectedIndexChanged">
                    </asp:DropDownList>
                </div>

                <div class="filterItemSmall">
                    <span class="filterLabel">Month</span>
                    <asp:DropDownList ID="ddlMonth"
                                      runat="server"
                                      CssClass="select"
                                      AutoPostBack="true"
                                      OnSelectedIndexChanged="ddlMonth_SelectedIndexChanged">
                    </asp:DropDownList>
                </div>

                <div class="filterItemSmall">
                    <span class="filterLabel">Year</span>
                    <asp:DropDownList ID="ddlYear"
                                      runat="server"
                                      CssClass="select"
                                      AutoPostBack="true"
                                      OnSelectedIndexChanged="ddlYear_SelectedIndexChanged">
                    </asp:DropDownList>
                </div>

                <div class="buttonBox">
                    <asp:Button ID="btnLoad"
                                runat="server"
                                Text="Load Schedule"
                                CssClass="btn"
                                OnClick="btnLoad_Click" />

                    <input type="button"
                           value="Print"
                           class="btn"
                           onclick="return printSchedule();" />
                </div>

                <div class="clear"></div>

            </div>


            <asp:HiddenField ID="hfActiveScheduleTab" runat="server" Value="schedule" />
            <asp:Label ID="lblRosterRecallMessage" runat="server" CssClass="message" EnableViewState="false" />
            <div class="scheduleTabs" role="tablist" aria-label="Transportation Schedule Sections">
                <button type="button" id="scheduleTab_schedule" class="scheduleTab active" role="tab" onclick="return showScheduleTab('schedule');">Published Schedule</button>
                <button type="button" id="scheduleTab_approvals" style="<%= If(CanApprove(), "", "display:none") %>" class="scheduleTab" role="tab" onclick="return showScheduleTab('approvals');">Manager Approvals <asp:Label ID="lblPendingCount" runat="server" CssClass="approvalCount" Text="0" /></button>
                <button type="button" id="scheduleTab_log" style="<%= If(CanAccessAmendmentLog(), "", "display:none") %>" class="scheduleTab" role="tab" onclick="return showScheduleTab('log');">Amendment Log</button>
            </div>
            <div id="scheduleAmendModal" class="amendModal" role="dialog" aria-modal="true" aria-labelledby="amendModalTitle" style="display:none" onclick="if(event.target===this)closeAmendPopup();">
              <div class="amendDialog">
                <button type="button" class="amendClose" onclick="closeAmendPopup();" aria-label="Close">&#215;</button>
            <asp:Panel ID="pnlAmend" runat="server" CssClass="amendPanel">
                <h3 id="amendModalTitle">Schedule Amendment Request</h3>
                <asp:Label ID="lblAmendMessage" runat="server" CssClass="message" />
                <asp:HiddenField ID="hfStaffID" runat="server" />
                <asp:HiddenField ID="hfWorkDate" runat="server" />
                <div class="amendGrid">
                    <div><label>Employee</label><asp:DropDownList ID="ddlAmendStaff" runat="server" CssClass="select" /></div>
                    <div><label>Start Date (dd/MM/yyyy)</label><asp:TextBox ID="txtAmendDate" runat="server" CssClass="select" placeholder="dd/MM/yyyy" /></div>
                    <div id="endDateField"><label>End Date (leave / training)</label><asp:TextBox ID="txtAmendEnd" runat="server" CssClass="select" placeholder="dd/MM/yyyy" /></div>
                    <div><label>Amendment Type</label><asp:DropDownList ID="ddlAmendType" runat="server" CssClass="select" onchange="updateAmendFields();"><asp:ListItem Value="AnnualLeave">Annual Leave</asp:ListItem><asp:ListItem Value="Compensatory Leave">Compensatory Leave</asp:ListItem><asp:ListItem Value="SickLeave">Sick Leave</asp:ListItem><asp:ListItem Value="Training">Training</asp:ListItem><asp:ListItem Value="ShiftChange">Shift Change</asp:ListItem><asp:ListItem Value="ShiftSwap">Shift Swap</asp:ListItem><asp:ListItem Value="OvertimeCoverage">Overtime Coverage</asp:ListItem></asp:DropDownList></div>
                    <div id="newShiftField"><label>New Shift</label><asp:DropDownList ID="ddlNewShift" runat="server" CssClass="select" /></div>
                    <div id="otherStaffField"><label>Covering / Swap Employee</label><asp:DropDownList ID="ddlOtherStaff" runat="server" CssClass="select" /></div>
                    <div id="coverageStartField"><label>Coverage Start (dd/MM/yyyy HH:mm)</label><asp:TextBox ID="txtCoverageStart" runat="server" CssClass="select" placeholder="dd/MM/yyyy HH:mm" /></div>
                    <div id="coverageEndField"><label>Coverage End (dd/MM/yyyy HH:mm)</label><asp:TextBox ID="txtCoverageEnd" runat="server" CssClass="select" placeholder="dd/MM/yyyy HH:mm" /></div>
                    <div id="certificateField"><label>Medical Certificate (PDF/JPG/PNG, max 5 MB)</label><asp:FileUpload ID="fuCertificate" runat="server" /></div>
                    <div id="trainingTypeField" style="display:none"><label>Training Type / Course Name (required)</label><asp:TextBox ID="txtTrainingType" runat="server" CssClass="select" MaxLength="200" placeholder="Enter the training type or course name" /></div>
                </div>
                <div id="leaveCoverageArea" style="display:none;margin:12px 0;border:1px solid #cbd5e1;padding:12px;border-radius:8px;overflow:auto">
                    <strong>Daily overtime coverage — optional (including Training)</strong>
                    <p style="font-size:12px">You may leave coverage blank. If assigning overtime, select the covering employee and enter both start/end times.</p>
                    <div id="leaveCoverageRows"></div>
                    <asp:HiddenField ID="hfLeaveCoverage" runat="server" />
                </div>
                <label>Reason / Remarks</label><asp:TextBox ID="txtReason" runat="server" CssClass="select" TextMode="MultiLine" Rows="2" />
                <div style="margin-top:10px"><button type="button" class="btn" onclick="closeAmendPopup();">Cancel</button> <asp:Button ID="btnSubmitAmend" runat="server" CssClass="btn" Text="Submit for Approval" OnClick="btnSubmitAmend_Click" OnClientClick="return serializeLeaveCoverage();" /></div>
            </asp:Panel>
              </div>
            </div>
            <div id="schedulePane_approvals" class="tabPane" hidden="hidden">
            <asp:Panel ID="pnlApprovals" runat="server" CssClass="amendPanel">
                <h3>Pending Manager Approvals</h3>
                <asp:Label ID="lblApprovalMessage" runat="server" CssClass="message" />
                <asp:GridView ID="gvApprovals" runat="server" AutoGenerateColumns="false" CssClass="approvalGrid" DataKeyNames="AmendmentID" OnRowCommand="gvApprovals_RowCommand" OnRowDataBound="gvApprovals_RowDataBound" EmptyDataText="No pending requests for this section.">
                    <Columns>
                        <asp:TemplateField HeaderText="Select"><HeaderTemplate><input type="checkbox" onclick="var c=this.checked;document.querySelectorAll('.bulkSelect').forEach(function(x){x.checked=c;});" /></HeaderTemplate><ItemTemplate><asp:CheckBox ID="chkBulk" runat="server" CssClass="bulkSelect" /></ItemTemplate></asp:TemplateField>
                        <asp:BoundField DataField="AmendmentID" HeaderText="Request" />
                        <asp:BoundField DataField="EmployeeName" HeaderText="Employee" />
                        <asp:BoundField DataField="WorkDateText" HeaderText="Date" />
                        <asp:BoundField DataField="AmendmentType" HeaderText="Type" />
                        <asp:BoundField DataField="OldShift" HeaderText="Original Shift" />
                        <asp:BoundField DataField="NewShift" HeaderText="Requested Shift" />
                        <asp:TemplateField HeaderText="Daily overtime coverage"><ItemTemplate>
                            <asp:DropDownList ID="ddlManagerCover" runat="server" style="max-width:190px" />
                            <asp:TextBox ID="txtManagerStart" runat="server" style="width:125px" placeholder="dd/MM/yyyy HH:mm" Text='<%# Eval("CoverageStartText") %>' />
                            <asp:TextBox ID="txtManagerEnd" runat="server" style="width:125px" placeholder="dd/MM/yyyy HH:mm" Text='<%# Eval("CoverageEndText") %>' />
                        </ItemTemplate></asp:TemplateField>
                        <asp:BoundField DataField="RequestedByUserID" HeaderText="Requested By (User ID)" />
                        <asp:BoundField DataField="RequestedAtText" HeaderText="Submitted At" />
                        <asp:BoundField DataField="CoveringName" HeaderText="Covering / Swap" />
                        <asp:BoundField DataField="Reason" HeaderText="Reason" />
                        <asp:TemplateField HeaderText="Certificate"><ItemTemplate><asp:LinkButton ID="lnkCertificate" runat="server" Text="View" CommandName="Certificate" CommandArgument='<%# Eval("AmendmentID") %>' Visible='<%# Not String.IsNullOrEmpty(Convert.ToString(Eval("AttachmentStoredName"))) %>' /></ItemTemplate></asp:TemplateField>
                        <asp:TemplateField HeaderText="Decision"><ItemTemplate><asp:LinkButton ID="lnkApprove" runat="server" Text="Approve" CommandName="ApproveRequest" CommandArgument='<%# Eval("AmendmentID") %>' /> &nbsp; <asp:LinkButton ID="lnkReject" runat="server" Text="Reject" CommandName="RejectRequest" CommandArgument='<%# Eval("AmendmentID") %>' /></ItemTemplate></asp:TemplateField>
                    </Columns>
                </asp:GridView>
                <div style="margin:12px 0">
                    <asp:Button ID="btnApproveSelected" runat="server" Text="Approve Selected" CssClass="btn" OnClick="btnBulkDecision_Click" />
                    <asp:Button ID="btnRejectSelected" runat="server" Text="Reject Selected" CssClass="btn" OnClick="btnBulkDecision_Click" />
                    <button type="button" id="btnEmailForApprovalClient" class="btn"
                        style="margin-left:6px;background:#175a9c;border-color:#175a9c;color:#ffffff"
                        onclick="if(typeof window.tsOpenApprovalEmail!=='function'){alert('Email script is not loaded. Please refresh the page.');return false;}return window.tsOpenApprovalEmail();">Email for Approval</button>
                </div>
                <asp:HiddenField ID="hfApprovalEmailDraftBody" runat="server" />
                <asp:Button ID="btnApprovalEmailDraftDownload" runat="server" Text="Download Approval Email" 
                    CausesValidation="false" OnClick="btnApprovalEmailDraftDownload_Click"
                    UseSubmitBehavior="true" style="display:none" />
                <script type="text/javascript">
                /* Transportation Schedule: email selected pending requests without a postback. */
                (function () {
                    "use strict";

                    var SUBJECT = "Overtime Approval";
                    var GREETING = "Dear Abu Haitham,";
                    var RECIPIENT = ""; // Optional: enter the authorized recipient's email address.
                    // Optional plain-text signature for the directly prefilled email mode.
                    // Leave blank to use Outlook's own signature via Copy & Open Outlook.
                    var SIGNATURE_TEXT = "";
                    var DAY_MS = 86400000;
                    var MAX_MAILTO_LENGTH = 1800;

                    function clean(value) {
                        return String(value || "").replace(/\s+/g, " ").trim();
                    }

                    function calendarDay(value) {
                        var match = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(clean(value));
                        if (!match) return null;
                        var day = +match[1], month = +match[2], year = +match[3];
                        var date = new Date(Date.UTC(year, month - 1, day));
                        if (date.getUTCFullYear() !== year || date.getUTCMonth() !== month - 1 ||
                            date.getUTCDate() !== day) return null;
                        return date.getTime();
                    }

                    function formatDate(timestamp) {
                        var date = new Date(timestamp);
                        return ("0" + date.getUTCDate()).slice(-2) + "/" +
                            ("0" + (date.getUTCMonth() + 1)).slice(-2) + "/" + date.getUTCFullYear();
                    }

                    function friendlyType(type, reason) {
                        switch (clean(type).toLowerCase().replace(/\s/g, "")) {
                            case "annualleave": return "Annual Leave";
                            case "sickleave": return "Sick Leave";
                            case "compensatoryleave": return "Compensatory Leave";
                            case "shiftchange": return "Shift Change";
                            case "shiftswap": return "Shift Swap";
                            case "overtimecoverage": return "Overtime Coverage";
                            case "training":
                                var match = /^\s*Training Type:\s*([^\r\n]*?)(?=\s+Remarks:|[\r\n]|$)/i.exec(reason);
                                return "Training" + (match && clean(match[1]) ? " - " + clean(match[1]) : "");
                            default: return clean(type);
                        }
                    }

                    function checkbox(row) {
                        return row.querySelector('input[type="checkbox"][id$="chkBulk"]');
                    }

                    function headerMap(grid) {
                        var result = {};
                        if (!grid.rows.length) return result;
                        var cells = grid.rows[0].cells;
                        for (var i = 0; i < cells.length; i++) {
                            result[clean(cells[i].textContent).toLowerCase()] = i;
                        }
                        return result;
                    }

                    function cellText(row, map, key) {
                        var index = map[key];
                        if (typeof index !== "number" || !row.cells[index]) return "";
                        return row.cells[index].textContent || "";
                    }

                    function compactName(value) {
                        var words = clean(value).split(" ");
                        var short = words.length > 1 ? words[0] + " " + words[words.length - 1] : words[0];
                        // Improve readability for names stored entirely in uppercase.
                        if (short === short.toUpperCase()) {
                            short = short.toLowerCase().replace(/(^|[ -])([a-z])/g, function (_, gap, initial) {
                                return gap + initial.toUpperCase();
                            });
                        }
                        return short;
                    }

                    function staffOption(option) {
                        if (!option || !option.value) return null;
                        // VB builds each item as EmployeeID - EmployeeName.
                        // The option VALUE is StaffID, not the employee number.
                        var label = clean(option.text), cut = label.indexOf(" - ");
                        if (cut < 1) return null;
                        var id = clean(label.substring(0, cut));
                        var name = clean(label.substring(cut + 3));
                        if (!id || !name) return null;
                        return { id: id, name: name, staffId: option.value };
                    }

                    function buildEmployeeLookup(grid) {
                        var lookup = Object.create(null);
                        for (var rowIndex = 1; rowIndex < grid.rows.length; rowIndex++) {
                            var ddl = grid.rows[rowIndex].querySelector('select[id$="ddlManagerCover"]');
                            if (!ddl) continue;
                            for (var i = 0; i < ddl.options.length; i++) {
                                var staff = staffOption(ddl.options[i]);
                                if (!staff) continue;
                                var key = staff.name.toLowerCase();
                                if (!lookup[key]) lookup[key] = Object.create(null);
                                lookup[key][staff.staffId] = staff;
                            }
                        }
                        return lookup;
                    }

                    function lookupEmployee(lookup, name) {
                        var matches = lookup[clean(name).toLowerCase()];
                        if (matches) {
                            var keys = Object.keys(matches);
                            if (keys.length === 1) return matches[keys[0]];
                        }
                        // Never guess an employee number if names are duplicated or unmatched.
                        return { id: "", name: name, staffId: "" };
                    }

                    function personText(person) {
                        return compactName(person.name) + " (ID: " + (person.id || "not available") + ")";
                    }

                    function compileSelected(grid) {
                        var headers = headerMap(grid);
                        var lookup = buildEmployeeLookup(grid);
                        var groups = Object.create(null);
                        var count = 0;
                        for (var i = 1; i < grid.rows.length; i++) {
                            var row = grid.rows[i], check = checkbox(row);
                            if (!check || !check.checked) continue;
                            count++;
                            var name = clean(cellText(row, headers, "employee"));
                            var date = calendarDay(cellText(row, headers, "date"));
                            var kind = clean(cellText(row, headers, "type"));
                            var reason = cellText(row, headers, "reason");
                            var oldShift = clean(cellText(row, headers, "original shift"));
                            var newShift = clean(cellText(row, headers, "requested shift"));
                            var requestId = clean(cellText(row, headers, "request"));
                            var cover = row.querySelector('select[id$="ddlManagerCover"]');

                            if (!name || date === null || !kind || !cover) {
                                throw new Error("Unable to read request #" + (requestId || "?") +
                                    ". Please refresh the schedule and try again.");
                            }

                            var employee = lookupEmployee(lookup, name);
                            var covering = cover.value ? staffOption(cover.options[cover.selectedIndex]) : null;
                            if (cover.value && !covering) {
                                throw new Error("Unable to read the covering employee ID for request #" + requestId + ".");
                            }

                            var normalized = kind.toLowerCase().replace(/\s/g, "");
                            var type = friendlyType(kind, reason);
                            var lead = covering || employee;
                            var detail;

                            if (normalized === "shiftchange") {
                                lead = employee;
                                detail = type + (oldShift && newShift ? ": " + oldShift + " to " + newShift : "");
                                covering = null;
                            } else if (normalized === "shiftswap") {
                                lead = employee;
                                detail = type + (covering ? " with " + personText(covering) : " - No swap employee selected");
                            } else if (covering) {
                                detail = "Covering for: " + personText(employee) + " - " + type;
                            } else if (normalized === "overtimecoverage") {
                                detail = type + " - No covering employee selected";
                            } else {
                                detail = type + (oldShift.toUpperCase() === "OFF" ?
                                    " - No coverage required" : " - No coverage assigned");
                            }

                            // Group only identical employee, covering employee, amendment type and reason.
                            // If no unique employee identity can be established, do not merge rows.
                            var key = JSON.stringify([employee.staffId || ("unresolved-" + requestId),
                                name, covering ? covering.staffId : "", kind, clean(reason), detail]);
                            if (!groups[key]) groups[key] = { lead: personText(lead), detail: detail, dates: [], first: i };
                            groups[key].dates.push(date);
                        }

                        if (!count) throw new Error("Please select at least one pending request.");

                        var ranges = [];
                        Object.keys(groups).forEach(function (key) {
                            var group = groups[key];
                            group.dates.sort(function (a, b) { return a - b; });
                            var from = group.dates[0], to = from;
                            for (var j = 1; j <= group.dates.length; j++) {
                                if (j < group.dates.length && group.dates[j] === to + DAY_MS) {
                                    to = group.dates[j];
                                } else {
                                    ranges.push({ from: from, to: to, lead: group.lead,
                                        detail: group.detail, first: group.first });
                                    if (j < group.dates.length) from = to = group.dates[j];
                                }
                            }
                        });

                        ranges.sort(function (a, b) { return a.from - b.from || a.first - b.first; });
                        var lines = [GREETING, "", "Kindly approve the following overtime requests:", ""];
                        ranges.forEach(function (range, i) {
                            var dates = formatDate(range.from);
                            if (range.to !== range.from) dates += " to " + formatDate(range.to);
                            lines.push((i + 1) + ". " + range.lead + " | " + dates);
                            lines.push("    " + range.detail);
                            lines.push("");
                        });
                        return lines.join("\r\n") + "\r\n";
                    }

                    function mailto(body) {
                        var url = "mailto:" + RECIPIENT + "?subject=" + encodeURIComponent(SUBJECT);
                        if (body) url += "&body=" + encodeURIComponent(body);
                        return url;
                    }

                    function selectedSickLeaveCount(grid) {
                        var headers = headerMap(grid), count = 0;
                        for (var i = 1; i < grid.rows.length; i++) {
                            var row = grid.rows[i], check = checkbox(row);
                            if (check && check.checked &&
                                clean(cellText(row, headers, "type")).toLowerCase().replace(/\s/g, "") === "sickleave") count++;
                        }
                        return count;
                    }

                    function downloadCertificateDraft(grid) {
                        // Rebuild the draft from the currently selected rows. The server separately
                        // revalidates live request status, section, manager access and original files.
                        if (!selectedSickLeaveCount(grid)) throw new Error("Select at least one Sick Leave request.");
                        var hidden = document.querySelector('input[id$="hfApprovalEmailDraftBody"]');
                        var download = document.querySelector('input[id$="btnApprovalEmailDraftDownload"]');
                        if (!hidden || !download) throw new Error("The certificate export controls are not installed. Please update the ASPX and VB.NET files.");
                        var body = compileSelected(grid);
                        body += "Sick leave certificate(s) attached.\r\n\r\n";
                        if (SIGNATURE_TEXT) body += SIGNATURE_TEXT + "\r\n";
                        // Base64 protects Unicode and avoids ASP.NET request-validation errors
                        // when the training course/name includes HTML-like characters.
                        hidden.value = btoa(unescape(encodeURIComponent(body)));
                        download.click();
                    }

                    function showDraft(body, grid) {
                        // Retain a copyable draft in TMS in case Outlook is not the default
                        // email application, or Windows cannot accept a long mailto URL.
                        var previous = document.getElementById("tsApprovalEmailPreview");
                        if (previous) previous.parentNode.removeChild(previous);

                        var overlay = document.createElement("div");
                        overlay.id = "tsApprovalEmailPreview";
                        overlay.className = "rosterRecallOverlay";
                        overlay.style.display = "flex";
                        overlay.setAttribute("role", "dialog");
                        overlay.setAttribute("aria-modal", "true");
                        overlay.setAttribute("aria-labelledby", "tsApprovalEmailTitle");

                        var dialog = document.createElement("div");
                        dialog.className = "rosterRecallDialog";
                        dialog.style.width = "min(850px,96vw)";
                        var title = document.createElement("h3");
                        title.id = "tsApprovalEmailTitle";
                        title.textContent = "Approval Email";
                        dialog.appendChild(title);

                        var subject = document.createElement("div");
                        subject.style.fontWeight = "bold";
                        subject.style.marginBottom = "8px";
                        subject.textContent = "Subject: " + SUBJECT;
                        dialog.appendChild(subject);

                        var field = document.createElement("textarea");
                        field.value = body;
                        field.readOnly = true;
                        field.style.minHeight = "300px";
                        field.style.fontFamily = "Calibri, Arial, sans-serif";
                        field.style.lineHeight = "1.5";
                        field.setAttribute("aria-label", "Email body");
                        dialog.appendChild(field);

                        var status = document.createElement("p");
                        status.style.fontSize = "12px";
                        status.setAttribute("aria-live", "polite");

                        var filledBody = body + (SIGNATURE_TEXT ? SIGNATURE_TEXT + "\r\n" : "");
                        var fullUrl = mailto(filledBody);
                        var fits = fullUrl.length <= MAX_MAILTO_LENGTH;
                        var sickCount = selectedSickLeaveCount(grid);
                        status.textContent = sickCount ?
                            sickCount + " selected sick leave request(s). Download the email with the original certificates attached, then open the .eml file in Outlook. Insert your Outlook signature if needed." :
                            "To keep your Outlook signature, select Copy & Open Outlook, then paste the prepared text above the signature with Ctrl+V. You can also open the email prefilled and insert your signature manually.";
                        dialog.appendChild(status);

                        var actions = document.createElement("div");
                        actions.className = "rosterRecallButtons";
                        actions.style.flexWrap = "wrap";

                        function addButton(label, callback, primary) {
                            var button = document.createElement("button");
                            button.type = "button";
                            button.className = "btn";
                            button.textContent = label;
                            if (primary) {
                                button.style.background = "#175a9c";
                                button.style.color = "#fff";
                            }
                            button.onclick = callback;
                            actions.appendChild(button);
                            return button;
                        }

                        function close() {
                            if (overlay.parentNode) overlay.parentNode.removeChild(overlay);
                            document.removeEventListener("keydown", onKey);
                            var trigger = document.getElementById("btnEmailForApprovalClient");
                            if (trigger) trigger.focus();
                        }
                        function onKey(event) {
                            if (event.key === "Escape") close();
                        }

                        function copyBody() {
                            field.focus();
                            field.select();
                            try {
                                if (document.execCommand("copy")) {
                                    status.textContent = "Email body copied. Paste it above your signature in Outlook.";
                                    return true;
                                }
                            } catch (e) { /* Clipboard access depends on the browser security context. */ }
                            if (navigator.clipboard && navigator.clipboard.writeText) {
                                navigator.clipboard.writeText(body).then(function () {
                                    status.textContent = "Email body copied. Click Open Outlook and paste above your signature.";
                                }, function () {
                                    status.textContent = "Press Ctrl+C to copy the selected text, then click Open Outlook.";
                                });
                            } else {
                                status.textContent = "Press Ctrl+C to copy the selected text, then click Open Outlook.";
                            }
                            return false;
                        }

                        addButton("Close", close, false);
                        addButton("Copy Text", copyBody, false);
                        var openButton;
                        if (sickCount) {
                            // The mailto protocol does not support reliable attachments.
                            // Prioritize the downloadable MIME draft with original certificates.
                            addButton("Open Outlook (attach manually)", function () {
                                window.location.href = mailto("");
                            }, false);
                            openButton = addButton("Download Email with Sick Leave Copies", function () {
                                try {
                                    downloadCertificateDraft(grid);
                                    status.textContent = "The server is preparing the draft. Open the downloaded Overtime_Approval.eml in Outlook. If there is an error, close this preview and check the approval message.";
                                } catch (error) {
                                    status.textContent = error.message || "Unable to prepare the certificate draft.";
                                }
                            }, true);
                        } else {
                            addButton("Open Outlook", function () {
                                window.location.href = mailto("");
                            }, false);
                            openButton = addButton("Copy & Open Outlook", function () {
                                if (copyBody()) window.location.href = mailto("");
                            }, true);
                            if (fits) addButton("Open Prefilled Email", function () {
                                window.location.href = fullUrl;
                            }, false);
                        }

                        dialog.appendChild(actions);
                        overlay.appendChild(dialog);
                        document.body.appendChild(overlay);
                        overlay.onclick = function (event) { if (event.target === overlay) close(); };
                        document.addEventListener("keydown", onKey);
                        openButton.focus();

                        // When a personal plain-text signature is explicitly configured, the
                        // prefilled mode includes it. Otherwise let the user keep their own
                        // Outlook signature with the copy-and-open workflow.
                        if (!sickCount && SIGNATURE_TEXT && fits) window.location.href = fullUrl;
                    }

                    function findApprovalGrid() {
                        return document.getElementById("gvApprovals") ||
                            document.querySelector('table[id$="gvApprovals"]');
                    }

                    function openApprovalEmail() {
                        var grid = findApprovalGrid();
                        if (!grid) {
                            window.alert("Cannot find the pending approvals table. Refresh the page and try again.");
                            return false;
                        }
                        try {
                            showDraft(compileSelected(grid), grid);
                        } catch (error) {
                            window.alert(error.message || "Unable to prepare the approval email.");
                        }
                        return false;
                    }

                    // The static button invokes this directly, even if the initialization
                    // event did not run. Its visibility does not depend on JavaScript.
                    window.tsOpenApprovalEmail = openApprovalEmail;

                    function initialize() {
                        var grid = findApprovalGrid();
                        if (!grid) return;

                        var selectAll = grid.rows.length ?
                            grid.rows[0].querySelector('th input[type="checkbox"]') : null;
                        if (selectAll && !selectAll.getAttribute("data-ts-email-select-all")) {
                            selectAll.setAttribute("data-ts-email-select-all", "1");
                            selectAll.onclick = function () {
                                selectAll.indeterminate = false;
                                for (var i = 1; i < grid.rows.length; i++) {
                                    var item = checkbox(grid.rows[i]);
                                    if (item && !item.disabled) item.checked = selectAll.checked;
                                }
                            };
                            grid.addEventListener("change", function (event) {
                                if (event.target === selectAll || !/chkBulk$/.test(event.target.id || "")) return;
                                var total = 0, checked = 0;
                                for (var i = 1; i < grid.rows.length; i++) {
                                    var item = checkbox(grid.rows[i]);
                                    if (!item || item.disabled) continue;
                                    total++;
                                    if (item.checked) checked++;
                                }
                                selectAll.checked = total > 0 && checked === total;
                                selectAll.indeterminate = checked > 0 && checked < total;
                            });
                        }

                        // Backward compatibility if the external JS is used instead of the
                        // recommended inline ASPX block. Do not inject a duplicate button.
                        var existing = document.getElementById("btnEmailForApprovalClient");
                        if (existing) return;
                        var reject = document.querySelector('[id$="btnRejectSelected"]');
                        if (!reject || !reject.parentNode) return;
                        var button = document.createElement("button");
                        button.id = "btnEmailForApprovalClient";
                        button.type = "button";
                        button.className = "btn";
                        button.textContent = "Email for Approval";
                        button.style.cssText = "margin-left:6px;background:#175a9c;border-color:#175a9c;color:#fff";
                        button.onclick = openApprovalEmail;
                        reject.parentNode.insertBefore(button, reject.nextSibling);
                    }

                    if (document.readyState === "loading") {
                        document.addEventListener("DOMContentLoaded", initialize);
                    } else {
                        initialize();
                    }
                    window.addEventListener("load", initialize);
                }());
                </script>
                <label>Manager Remarks (optional)</label><asp:TextBox ID="txtManagerRemarks" runat="server" CssClass="select" TextMode="MultiLine" Rows="2" />
            </asp:Panel>

            </div>
            <div id="schedulePane_log" class="tabPane" hidden="hidden">
                <asp:Panel ID="pnlAmendmentLog" runat="server" CssClass="amendPanel">
                    <h3>Schedule Amendment Log</h3>
                    <div class="amendGrid">
                        <div><label>From Date (dd/MM/yyyy)</label><asp:TextBox ID="txtLogFrom" runat="server" CssClass="select" placeholder="dd/MM/yyyy" /></div>
                        <div><label>To Date (dd/MM/yyyy)</label><asp:TextBox ID="txtLogTo" runat="server" CssClass="select" placeholder="dd/MM/yyyy" /></div>
                        <div><label>Status</label><asp:DropDownList ID="ddlLogStatus" runat="server" CssClass="select"><asp:ListItem Text="All statuses" Value="" /><asp:ListItem Text="Pending" Value="Pending" /><asp:ListItem Text="Approved" Value="Approved" /><asp:ListItem Text="Rejected" Value="Rejected" /><asp:ListItem Text="Cancelled" Value="Cancelled" /><asp:ListItem Text="Rolled Back" Value="RolledBack" /></asp:DropDownList></div>
                    </div>
                    <asp:Button ID="btnFilterLog" runat="server" CssClass="btn" Text="Search Log" OnClick="btnFilterLog_Click" />
                    <div style="margin:10px 0;<%= If(CanApprove(), "", "display:none;") %>"><label>Recall / Rollback Reason (required for manager action)</label><asp:TextBox ID="txtRollbackReason" runat="server" CssClass="select" MaxLength="1000" Width="460px" /></div>
                    <asp:Label ID="lblLogMessage" runat="server" CssClass="message" />
                    <div class="tableWrap" style="margin-top:12px">
                        <asp:GridView ID="gvAmendmentLog" runat="server" AutoGenerateColumns="false" CssClass="approvalGrid" OnRowCommand="gvAmendmentLog_RowCommand" OnRowDataBound="gvAmendmentLog_RowDataBound" EmptyDataText="No amendment records found.">
                            <Columns>
                                <asp:BoundField DataField="AmendmentID" HeaderText="Request" />
                                <asp:BoundField DataField="EmployeeName" HeaderText="Employee" />
                                <asp:BoundField DataField="WorkDateText" HeaderText="Work Date" />
                                <asp:BoundField DataField="AmendmentType" HeaderText="Amendment" />
                                <asp:BoundField DataField="OldShift" HeaderText="Old Shift" />
                                <asp:BoundField DataField="NewShift" HeaderText="New Shift" />
                                <asp:BoundField DataField="CoveringName" HeaderText="Covering / Swap" />
                                <asp:BoundField DataField="Status" HeaderText="Status" />
                                <asp:BoundField DataField="Reason" HeaderText="Reason" />
                                <asp:BoundField DataField="RequestedByUserID" HeaderText="Requested By (ID)" />
                                <asp:BoundField DataField="RequestedAtText" HeaderText="Requested At (UTC)" />
                                <asp:BoundField DataField="ReviewedByText" HeaderText="Reviewed By (ID)" />
                                <asp:BoundField DataField="ReviewedAtText" HeaderText="Reviewed At (UTC)" />
                                <asp:BoundField DataField="ManagerRemarks" HeaderText="Manager Remarks" />
                                <asp:BoundField DataField="RolledBackAtText" HeaderText="Recalled At" />
                                <asp:BoundField DataField="RollbackReason" HeaderText="Recall Reason" />
                                <asp:TemplateField HeaderText="Recall / Rollback">
                                    <ItemTemplate>
                                        <asp:LinkButton ID="lnkRecallAmendment" runat="server"
                                            Text="Recall / Rollback"
                                            CssClass="btn"
                                            CommandName="RollbackAmendment"
                                            CommandArgument='<%# Eval("AmendmentID") %>'
                                            CausesValidation="false"
                                            OnClientClick="return confirm('Recall this request? Pending requests will be withdrawn; approved requests will restore the original shift if safe. A reason is required.');" />
                                    </ItemTemplate>
                                </asp:TemplateField>
                            </Columns>
                        </asp:GridView>
                    </div>
                </asp:Panel>
            </div>
            <div id="schedulePane_schedule" class="tabPane">
            <div class="scheduleBox">

                <div class="scheduleHeading">
                    <asp:Label ID="lblScheduleTitle"
                               runat="server"
                               CssClass="scheduleHeadingTitle">
                    </asp:Label>

                    <br />

                    <asp:Label ID="lblScheduleMonth"
                               runat="server"
                               CssClass="scheduleHeadingSub">
                    </asp:Label>
                </div>

                <asp:Label ID="lblMessage"
                           runat="server"
                           CssClass="message">
                </asp:Label>

                <div class="tableWrap">
                    <asp:PlaceHolder ID="phSchedule" runat="server"></asp:PlaceHolder>
                </div>

                <div class="footerNote">
                    Transportation Section
                </div>

            </div>
            </div>


            </asp:Panel>

            <!-- Personal self-service balance or section officer's double-click balance -->
            <asp:HiddenField ID="hfLeaveStaffID" runat="server" />
            <asp:HiddenField ID="hfLeaveYear" runat="server" />
            <asp:LinkButton ID="lnkOpenLeaveBalance" runat="server" OnClick="lnkOpenLeaveBalance_Click" style="display:none" CausesValidation="false" />
            <asp:Panel ID="pnlLeaveSummary" runat="server" CssClass="leaveModal" Visible="false">
                <div class="leaveDialog" role="dialog" aria-modal="true" aria-labelledby="leaveSummaryTitle">
                    <div style="display:flex;justify-content:space-between;align-items:center;gap:10px">
                        <h3 id="leaveSummaryTitle">Employee Annual Leave Balance &amp; Absence History</h3>
                        <button type="button" class="btn" onclick="return closeEmployeeLeaveBalance();" aria-label="Close">&#215; Close</button>
                    </div>
                    <asp:Label ID="lblLeaveEmployee" runat="server" CssClass="scheduleHeadingSub" />
                    <div class="leaveHint">The remaining balance starts from the recorded balance date. Approved Annual Leave (including future approved dates) on A/B duty days and manually published Annual Leave is charged from that date. Standard pattern: 1.00 day per leave day. 12-hour shift pattern: 1.33 days per leave day. OFF days in approved requests are not charged. Pending requests are separate. The absence history covers the full selected year.</div>
                    <div class="leaveHint"><b>Annual leave calculation:</b> <asp:Label ID="lblLeaveFactor" runat="server" Text="Standard shift pattern (1.00 per day)" /></div>
                    <div class="leaveSummaryStats">
                        <div class="leaveStat"><small>Entered annual balance</small><strong><asp:Label ID="lblLeaveOpening" runat="server" Text="0" /></strong></div>
                        <div class="leaveStat"><small>Annual leave deducted since balance date</small><strong><asp:Label ID="lblLeaveUsed" runat="server" Text="0" /></strong></div>
                        <div class="leaveStat"><small>Remaining annual balance</small><strong><asp:Label ID="lblLeaveRemaining" runat="server" Text="0" /></strong></div>
                        <div class="leaveStat"><small>Pending annual leave (if approved)</small><strong><asp:Label ID="lblLeavePending" runat="server" Text="0" /></strong></div>
                    </div>
                    <asp:Panel ID="pnlLeaveBalanceEditor" runat="server" CssClass="leaveBalanceEditor" Visible="false">
                        <asp:Label runat="server" AssociatedControlID="txtLeaveOpening" Text="Enter annual leave balance (days)" Font-Bold="true" />
                        <asp:TextBox ID="txtLeaveOpening" runat="server" MaxLength="7" />
                        <asp:Label runat="server" AssociatedControlID="txtLeaveAsOf" Text="Balance as of (dd/MM/yyyy)" Font-Bold="true" />
                        <asp:TextBox ID="txtLeaveAsOf" runat="server" MaxLength="10" Width="140px" placeholder="dd/MM/yyyy" />
                        <asp:Label runat="server" AssociatedControlID="ddlLeavePattern" Text="Employee shift pattern / Annual leave deduction" Font-Bold="true" />
                        <asp:DropDownList ID="ddlLeavePattern" runat="server" style="padding:7px;border:1px solid #91adc3;border-radius:5px;margin:0 10px 6px 0;max-width:100%">
                            <asp:ListItem Text="Standard shift (1.00 day per leave day)" Value="1.00" />
                            <asp:ListItem Text="12-hour shift pattern (1.33 days per leave day)" Value="1.33" />
                        </asp:DropDownList>
                        <asp:Button ID="btnSaveLeaveOpening" runat="server" Text="Save Balance" CssClass="btn" OnClick="btnSaveLeaveOpening_Click" CausesValidation="false" />
                        <div class="leaveHint">Manager/Admin only. Choose the employee's shift pattern for the selected year. Enter the balance and the effective date; approved annual leave on/after that date is deducted automatically at the chosen 1.00 or 1.33 rate. Changing the pattern recalculates that year's deductions. Earlier absences stay in history.</div>
                    </asp:Panel>
                    <asp:Label ID="lblLeaveFeedback" runat="server" CssClass="leaveError" />
                    <h4>Absence summary (approved days)</h4>
                    <asp:Label ID="lblLeaveTypeSummary" runat="server" />
                    <h4>Complete leave and absence history for this year</h4>
                    <div class="tableWrap">
                        <asp:GridView ID="gvLeaveHistory" runat="server" AutoGenerateColumns="false" CssClass="leaveSummaryGrid" GridLines="None" EmptyDataText="No absence requests or published annual leave found for this employee and year.">
                            <Columns>
                                <asp:BoundField DataField="RequestNumber" HeaderText="Request" />
                                <asp:BoundField DataField="LeaveType" HeaderText="Type" />
                                <asp:BoundField DataField="FromDate" HeaderText="From" />
                                <asp:BoundField DataField="ToDate" HeaderText="To" />
                                <asp:BoundField DataField="Days" HeaderText="Days" />
                                <asp:BoundField DataField="ChargedDays" HeaderText="Annual Charged (balance days)" DataFormatString="{0:0.##}" />
                                <asp:BoundField DataField="Status" HeaderText="Status" />
                                <asp:BoundField DataField="Details" HeaderText="Training type / Remarks" />
                            </Columns>
                        </asp:GridView>
                    </div>
                    <div class="leaveFooter"><button type="button" class="btn" onclick="return closeEmployeeLeaveBalance();">Close</button></div>
                </div>
            </asp:Panel>

        </div>

    </form>
</body>
</html>
