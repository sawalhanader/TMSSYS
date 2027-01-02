<%@ Page CompilerOptions="/r:/site/bin_dotnet/mscorlib.dll /r:/site/bin_dotnet/netstandard.dll" Language="VB" AutoEventWireup="false" CodeFile="TransportationRoster.aspx.vb" Inherits="TransportationRoster" ResponseEncoding="utf-8" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml" dir="ltr" lang="en">
<head id="Head1" runat="server">
    <title>Transportation Staff Schedule</title>
    <meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />

    <style type="text/css">
        body {
            margin: 0;
            font-family: Tahoma, Arial, sans-serif;
            background: #f4f6f8;
            color: #222;
        }

        .page {
            padding: 14px;
        }

        .header {
            background: #7f0000;
            color: #ffffff;
            padding: 16px 18px;
            margin-bottom: 12px;
        }

        .header h1 {
            margin: 0;
            font-size: 21px;
        }

        .header .sub {
            margin-top: 5px;
            font-size: 12px;
        }

        .tabs {
            margin-bottom: 12px;
        }

        .tabButton {
            border: 1px solid #cccccc;
            background: #ffffff;
            padding: 9px 15px;
            cursor: pointer;
            font-weight: bold;
            margin-right: 5px;
        }

        .tabButtonActive {
            border: 1px solid #7f0000;
            background: #7f0000;
            color: #ffffff;
            padding: 9px 15px;
            cursor: pointer;
            font-weight: bold;
            margin-right: 5px;
        }

        .panel {
            display: none;
        }

        .panelActive {
            display: block;
        }

        .card {
            background: #ffffff;
            border: 1px solid #dddddd;
            padding: 14px;
            margin-bottom: 12px;
        }

        .toolbar {
            overflow: hidden;
        }

        .field {
            float: left;
            width: 180px;
            margin-right: 10px;
            margin-bottom: 10px;
        }

        .fieldWide {
            float: left;
            width: 260px;
            margin-right: 10px;
            margin-bottom: 10px;
        }

        .fieldButton {
            float: left;
            margin-right: 10px;
            margin-top: 19px;
        }

        .field label,
        .fieldWide label {
            display: block;
            font-size: 12px;
            font-weight: bold;
            color: #555555;
            margin-bottom: 4px;
        }

        .input,
        .select {
            width: 100%;
            padding: 7px;
            border: 1px solid #cccccc;
            box-sizing: border-box;
        }

        .btn {
            border: 0;
            padding: 8px 13px;
            cursor: pointer;
            font-weight: bold;
        }

        .btnPrimary {
            background: #7f0000;
            color: #ffffff;
        }

        .btnLight {
            background: #e9ecef;
            color: #222222;
        }


        .selectionTools {
            clear: both;
            margin-top: 10px;
            padding: 8px;
            border: 1px solid #d4d4d4;
            background: #fafafa;
        }

        .selectionTools span {
            font-weight: bold;
            margin-right: 8px;
        }

        .shiftAction {
            border: 1px solid #999999;
            background: #ffffff;
            padding: 6px 14px;
            margin-right: 5px;
            cursor: pointer;
            font-weight: bold;
        }

        .shiftAction:hover {
            background: #eeeeee;
        }

        .rosterSelectableCell {
            cursor: pointer;
            -ms-user-select: none;
            user-select: none;
        }

        .rosterSelected {
            background: #fff3a6 !important;
            outline: 2px solid #b36b00;
        }

        .rosterRowHeader,
        .rosterColumnHeader {
            cursor: pointer;
            -ms-user-select: none;
            user-select: none;
        }

        .rosterRowHeader:hover,
        .rosterColumnHeader:hover {
            background: #a80000 !important;
        }

        /* Client-only selection controls: the dropdown remains independently editable. */
        .rosterBulkFilters {
            margin-bottom: 9px;
            padding-bottom: 8px;
            border-bottom: 1px solid #d4d4d4;
        }
        .rosterWeekdayLabel {
            display: inline-block;
            margin: 3px 8px 3px 0;
            padding: 3px 6px;
            border: 1px solid #ddd;
            background: #fff;
            font-size: 12px;
            cursor: pointer;
            white-space: nowrap;
        }
        .rosterWeekdayLabel input,
        .rosterStaffCheck,
        .rosterStaffMaster,
        .rosterCellCheck {
            vertical-align: middle;
            margin: 0 4px 0 0;
            cursor: pointer;
        }
        .rosterCellCheck {
            width: 13px;
            height: 13px;
        }
        .rosterTable .rosterSelectableCell {
            white-space: nowrap;
        }
        .rosterSelectableCell .shiftSelect {
            vertical-align: middle;
            cursor: pointer;
        }
        .rosterTable .rosterRowHeader:hover {
            background: #f6e8e8 !important;
        }
        .rosterSelectionCount {
            color: #7f0000;
            white-space: nowrap;
        }
        .rosterSelectionStatus {
            min-height: 16px;
            font-size: 12px;
            color: #7f0000;
            margin-top: 6px;
        }

        .selectionHelp {
            font-size: 11px;
            color: #666666;
            margin-top: 6px;
        }

        .message {
            display: block;
            clear: both;
            padding-top: 8px;
            font-weight: bold;
            color: #7f0000;
        }

        .summary {
            display: block;
            margin-bottom: 10px;
            font-size: 13px;
            font-weight: bold;
        }

        .gridWrap {
            overflow: auto;
            border: 1px solid #dddddd;
            background: #ffffff;
        }

        .grid {
            width: 100%;
            border-collapse: collapse;
        }

        .grid th {
            background: #fff2f2;
            color: #7f0000;
            padding: 8px;
            border: 1px solid #dddddd;
            white-space: nowrap;
        }

        .grid td {
            padding: 7px;
            border: 1px solid #e3e3e3;
            white-space: nowrap;
        }

        .staffGrid {
            min-width: 850px;
        }

        .rosterTable {
            border-collapse: collapse;
            width: auto;
            min-width: 1200px;
        }

        .rosterTable th,
        .rosterTable td {
            border: 1px solid #cfcfcf;
            text-align: center;
            padding: 4px;
        }

        .rosterTable th {
            background: #7f0000;
            color: #ffffff;
            font-size: 12px;
        }

        .rosterTable .staffHead {
            min-width: 220px;
            text-align: left;
            padding-left: 8px;
        }

        .rosterTable .staffCell {
            min-width: 220px;
            text-align: left;
            font-weight: bold;
            background: #fafafa;
            padding-left: 8px;
        }

        .dayHead {
            min-width: 48px;
        }

        .dayName {
            display: block;
            font-size: 10px;
            font-weight: normal;
            margin-top: 2px;
        }

        .shiftSelect {
            width: 55px;
            padding: 4px 1px;
            border: 1px solid #bbbbbb;
            font-weight: bold;
        }

        .weekend {
            background: #f0f0f0;
        }

        .small {
            font-size: 11px;
            color: #666666;
            margin-top: 8px;
        }

        .clear {
            clear: both;
        }
    
        .btnExcel { background:#217346; color:#ffffff; }
        .excelUpload { display:inline-block; vertical-align:middle; max-width:235px; margin-left:6px; }
</style>

    <script type="text/javascript">
        function showRosterTab() {
            document.getElementById('rosterPanel').className = 'panel panelActive';
            document.getElementById('staffPanel').className = 'panel';
            document.getElementById('sectionsPanel').className = 'panel';

            document.getElementById('btnRosterTab').className = 'tabButtonActive';
            document.getElementById('btnStaffTab').className = 'tabButton';
            document.getElementById('btnSectionsTab').className = 'tabButton';

            document.getElementById('<%= hidActiveTab.ClientID %>').value = 'rosterPanel';

            return false;
        }

        function showStaffTab() {
            document.getElementById('rosterPanel').className = 'panel';
            document.getElementById('staffPanel').className = 'panel panelActive';
            document.getElementById('sectionsPanel').className = 'panel';

            document.getElementById('btnRosterTab').className = 'tabButton';
            document.getElementById('btnStaffTab').className = 'tabButtonActive';
            document.getElementById('btnSectionsTab').className = 'tabButton';

            document.getElementById('<%= hidActiveTab.ClientID %>').value = 'staffPanel';

            return false;
        }


        function showSectionsTab() {
            document.getElementById('rosterPanel').className = 'panel';
            document.getElementById('staffPanel').className = 'panel';
            document.getElementById('sectionsPanel').className = 'panel panelActive';
            document.getElementById('btnRosterTab').className = 'tabButton';
            document.getElementById('btnStaffTab').className = 'tabButton';
            document.getElementById('btnSectionsTab').className = 'tabButtonActive';
            document.getElementById('<%= hidActiveTab.ClientID %>').value = 'sectionsPanel';
            return false;
        }

        var rosterMouseDown = false;
        var rosterSelecting = true;
        var rosterLastDragCell = null;

        function getRosterTable() {
            return document.querySelector("#rosterPanel table.rosterTable");
        }

        function getRosterCells() {
            var table = getRosterTable();
            return table ? table.querySelectorAll("td[data-roster-cell='1']") : [];
        }

        function getRosterStaffChecks() {
            var table = getRosterTable();
            return table ? table.querySelectorAll("input.rosterStaffCheck") : [];
        }

        function getRosterWeekdayChecks() {
            return document.querySelectorAll("#rosterBulkFilters input.rosterWeekday");
        }

        function setSelected(cell, selected) {
            if (selected) {
                cell.classList.add("rosterSelected");
            } else {
                cell.classList.remove("rosterSelected");
            }
            var checkbox = cell.querySelector("input.rosterCellCheck");
            if (checkbox) checkbox.checked = selected;
        }

        function isRosterSelected(cell) {
            return cell.classList.contains("rosterSelected");
        }

        function setRosterStatus(message) {
            document.getElementById("rosterSelectionStatus").textContent = message;
        }

        function updateRosterSelectionCount() {
            var cells = getRosterCells(), count = 0;
            for (var i = 0; i < cells.length; i++) {
                if (isRosterSelected(cells[i])) count++;
            }
            document.getElementById("rosterSelectionCount").textContent =
                count + (count === 1 ? " cell selected" : " cells selected");
            return count;
        }

        function setRosterChecks(checks, selected) {
            for (var i = 0; i < checks.length; i++) checks[i].checked = selected;
        }

        function syncRosterMaster(masterId, checks) {
            var master = document.getElementById(masterId);
            if (!master) return;
            var count = 0;
            for (var i = 0; i < checks.length; i++) {
                if (checks[i].checked) count++;
            }
            master.checked = checks.length > 0 && count === checks.length;
            master.indeterminate = count > 0 && count < checks.length;
            master.disabled = checks.length === 0;
        }

        // Manual selection keeps the existing highlight, but exits weekday filter mode.
        function resetRosterFilters() {
            var staff = getRosterStaffChecks(), weekdays = getRosterWeekdayChecks();
            setRosterChecks(staff, false);
            setRosterChecks(weekdays, false);
            syncRosterMaster("rosterAllStaff", staff);
            syncRosterMaster("rosterAllWeekdays", weekdays);
        }

        // Only the intersection of checked employees and checked weekdays is selected.
        function rebuildBulkRosterSelection() {
            var staff = getRosterStaffChecks(), weekdays = getRosterWeekdayChecks();
            var selectedStaff = {}, selectedDays = {}, staffCount = 0, dayCount = 0;
            var i;
            for (i = 0; i < staff.length; i++) {
                if (staff[i].checked) {
                    selectedStaff[staff[i].value] = true;
                    staffCount++;
                }
            }
            for (i = 0; i < weekdays.length; i++) {
                if (weekdays[i].checked) {
                    selectedDays[weekdays[i].value] = true;
                    dayCount++;
                }
            }
            syncRosterMaster("rosterAllStaff", staff);
            syncRosterMaster("rosterAllWeekdays", weekdays);

            var cells = getRosterCells();
            for (i = 0; i < cells.length; i++) {
                setSelected(cells[i],
                    selectedStaff[cells[i].getAttribute("data-roster-row")] === true &&
                    selectedDays[cells[i].getAttribute("data-roster-day")] === true);
            }
            var count = updateRosterSelectionCount();
            if (!staffCount || !dayCount) {
                setRosterStatus("Check at least one employee and one day of the week.");
            } else {
                setRosterStatus(count + " matching cells selected. Choose A, B, OFF or Clear Value.");
            }
        }

        function selectRosterGroup(attribute, value) {
            resetRosterFilters();
            var cells = getRosterCells(), matches = [], allSelected = true;
            for (var i = 0; i < cells.length; i++) {
                if (cells[i].getAttribute(attribute) === value) {
                    matches.push(cells[i]);
                    if (!isRosterSelected(cells[i])) allSelected = false;
                }
            }
            for (var j = 0; j < matches.length; j++) setSelected(matches[j], !allSelected);
            updateRosterSelectionCount();
            setRosterStatus("");
        }

        function selectAllRosterCells() {
            resetRosterFilters();
            var cells = getRosterCells();
            for (var i = 0; i < cells.length; i++) setSelected(cells[i], true);
            updateRosterSelectionCount();
            setRosterStatus("");
            return false;
        }

        function clearRosterSelection() {
            resetRosterFilters();
            var cells = getRosterCells();
            for (var i = 0; i < cells.length; i++) setSelected(cells[i], false);
            updateRosterSelectionCount();
            setRosterStatus("Selection cleared. Shift values have not changed.");
            return false;
        }

        function applyShiftToSelection(shiftCode) {
            var cells = getRosterCells(), targets = [], code = shiftCode.toUpperCase();
            // Validate every target first; never silently apply a partial selection.
            for (var i = 0; i < cells.length; i++) {
                if (!isRosterSelected(cells[i])) continue;
                var ddl = cells[i].querySelector("select.shiftSelect");
                var match = -1;
                if (ddl) {
                    for (var j = 0; j < ddl.options.length; j++) {
                        var option = ddl.options[j];
                        if (code === "" ? option.value === "" :
                            option.text.replace(/^\s+|\s+$/g, "").toUpperCase() === code) {
                            match = j;
                            break;
                        }
                    }
                }
                if (match < 0) {
                    setRosterStatus("The requested shift is not available. No values were changed.");
                    return false;
                }
                targets.push({ ddl: ddl, index: match });
            }
            if (!targets.length) {
                setRosterStatus("Select at least one roster cell first.");
                return false;
            }
            for (var k = 0; k < targets.length; k++) {
                targets[k].ddl.selectedIndex = targets[k].index;
            }
            setRosterStatus((code === "" ? "Cleared" : "Assigned " + code + " to") +
                " " + targets.length + (targets.length === 1 ? " cell." : " cells.") +
                " Click Save Changes to save the roster.");
            return false;
        }

        function findRosterAncestor(target, className, table) {
            while (target && target !== table) {
                if (target.classList && target.classList.contains(className)) return target;
                target = target.parentNode;
            }
            return null;
        }

        function isRosterInteractive(target, table) {
            while (target && target !== table) {
                if (/^(INPUT|SELECT|OPTION|LABEL|BUTTON|A)$/.test(target.tagName || "")) return true;
                target = target.parentNode;
            }
            return false;
        }

        function stopRosterSelection() {
            rosterMouseDown = false;
            rosterLastDragCell = null;
        }

        function wireRosterMouseUp() {
            var filters = document.getElementById("rosterBulkFilters");
            var table = getRosterTable();

            filters.addEventListener("change", function (event) {
                if (event.target.id === "rosterAllWeekdays") {
                    setRosterChecks(getRosterWeekdayChecks(), event.target.checked);
                } else if (!event.target.classList.contains("rosterWeekday")) {
                    return;
                }
                rebuildBulkRosterSelection();
            });

            if (table) {
                table.addEventListener("change", function (event) {
                    var target = event.target;
                    if (target.id === "rosterAllStaff") {
                        setRosterChecks(getRosterStaffChecks(), target.checked);
                        rebuildBulkRosterSelection();
                    } else if (target.classList.contains("rosterStaffCheck")) {
                        rebuildBulkRosterSelection();
                    } else if (target.classList.contains("rosterCellCheck")) {
                        var cell = findRosterAncestor(target, "rosterSelectableCell", table);
                        if (cell) {
                            resetRosterFilters();
                            setSelected(cell, target.checked);
                            updateRosterSelectionCount();
                            setRosterStatus("");
                        }
                    }
                });

                table.addEventListener("click", function (event) {
                    if (isRosterInteractive(event.target, table)) return;
                    var row = findRosterAncestor(event.target, "rosterRowHeader", table);
                    var col = findRosterAncestor(event.target, "rosterColumnHeader", table);
                    if (row) selectRosterGroup("data-roster-row", row.getAttribute("data-roster-row"));
                    else if (col) selectRosterGroup("data-roster-date", col.getAttribute("data-roster-date"));
                });

                // Drag starts only on cell background, never on the shift dropdown.
                table.addEventListener("mousedown", function (event) {
                    if (event.button !== 0 || isRosterInteractive(event.target, table)) return;
                    var cell = findRosterAncestor(event.target, "rosterSelectableCell", table);
                    if (!cell) return;
                    event.preventDefault();
                    resetRosterFilters();
                    rosterMouseDown = true;
                    rosterSelecting = !isRosterSelected(cell);
                    rosterLastDragCell = cell;
                    setSelected(cell, rosterSelecting);
                    updateRosterSelectionCount();
                    setRosterStatus("");
                });
                table.addEventListener("mouseover", function (event) {
                    if (!rosterMouseDown) return;
                    var cell = findRosterAncestor(event.target, "rosterSelectableCell", table);
                    if (!cell || cell === rosterLastDragCell) return;
                    rosterLastDragCell = cell;
                    setSelected(cell, rosterSelecting);
                    updateRosterSelectionCount();
                });
            }
            document.addEventListener("mouseup", stopRosterSelection);
            window.addEventListener("blur", stopRosterSelection);
            resetRosterFilters();
            // Browsers may restore checkbox state after a postback.
            var cells = getRosterCells();
            for (var i = 0; i < cells.length; i++) setSelected(cells[i], false);
            updateRosterSelectionCount();
        }

        function restoreActiveTab() {
            var value = document.getElementById('<%= hidActiveTab.ClientID %>').value;

            if (value == 'sectionsPanel') {
                showSectionsTab();
            }
            else if (value == 'staffPanel') {
                showStaffTab();
            }
            else {
                showRosterTab();
            }
        }

        window.addEventListener("load", function () {
            restoreActiveTab();
            wireRosterMouseUp();
        });
    </script>
<link rel="stylesheet" href="css/tms-unified.css" />
<script src="js/tms-i18n.js"></script>
</head>

<body>
    <form id="form1" runat="server">

        <asp:HiddenField ID="hidActiveTab" runat="server" Value="rosterPanel" />

        <div class="page">

            <div class="header tms-hide-tab-header">
                <h1>Transportation Staff Schedule</h1>
                <div class="sub">Monthly roster management - standalone version</div>
            </div>

            <div class="tabs">
                <input id="btnRosterTab"
                       type="button"
                       value="Monthly Roster"
                       class="tabButtonActive"
                       onclick="return showRosterTab();" />

                <input id="btnStaffTab"
                       type="button"
                       value="Transportation Staff"
                       class="tabButton"
                       onclick="return showStaffTab();" />
                <input id="btnSectionsTab"
                       type="button"
                       value="Sections"
                       class="tabButton"
                       onclick="return showSectionsTab();" />
            </div>

            <div id="rosterPanel" class="panel panelActive">

                <div class="card">

                    <div class="toolbar">

                        <div class="field">
                            <label>Section</label>
                            <asp:DropDownList ID="ddlRosterSection"
                                              runat="server"
                                              CssClass="select"
                                              AutoPostBack="true"
                                              OnSelectedIndexChanged="ddlRosterSection_SelectedIndexChanged">
                            </asp:DropDownList>
                        </div>

                        <div class="field">
                            <label>Month</label>
                            <asp:DropDownList ID="ddlMonth"
                                              runat="server"
                                              CssClass="select"
                                              AutoPostBack="true"
                                              OnSelectedIndexChanged="ddlMonth_SelectedIndexChanged">
                            </asp:DropDownList>
                        </div>

                        <div class="field">
                            <label>Year</label>
                            <asp:DropDownList ID="ddlYear"
                                              runat="server"
                                              CssClass="select"
                                              AutoPostBack="true"
                                              OnSelectedIndexChanged="ddlYear_SelectedIndexChanged">
                            </asp:DropDownList>
                        </div>

                        <div class="fieldButton">
                            <asp:Button ID="btnLoadRoster"
                                        runat="server"
                                        Text="Load Roster"
                                        CssClass="btn btnLight"
                                        OnClick="btnLoadRoster_Click" />

                            <asp:Button ID="btnSaveRoster"
                                        runat="server"
                                        Text="Save Changes"
                                        CssClass="btn btnPrimary"
                                        OnClick="btnSaveRoster_Click" />

                            <asp:Button ID="btnExportRoster" runat="server"
                                        Text="Export Excel" CssClass="btn btnExcel"
                                        OnClick="btnExportRoster_Click" />
                            <asp:FileUpload ID="fuRosterExcel" runat="server"
                                            CssClass="excelUpload" accept=".xlsx" />
                            <asp:Button ID="btnImportRoster" runat="server"
                                        Text="Import Excel" CssClass="btn btnExcel"
                                        OnClick="btnImportRoster_Click"
                                        OnClientClick="return confirm('Import this Excel roster into the selected section/month? Existing roster cells for matching employees and dates will be updated.');" />
                        </div>

                    </div>

                    <div class="clear"></div>

                    <div class="selectionTools">
                        <div id="rosterBulkFilters" class="rosterBulkFilters">
                            <span>Days of week:</span>
                            <label class="rosterWeekdayLabel"><input type="checkbox" id="rosterAllWeekdays" /> All days</label>
                            <label class="rosterWeekdayLabel"><input type="checkbox" class="rosterWeekday" value="0" /> Sun</label>
                            <label class="rosterWeekdayLabel"><input type="checkbox" class="rosterWeekday" value="1" /> Mon</label>
                            <label class="rosterWeekdayLabel"><input type="checkbox" class="rosterWeekday" value="2" /> Tue</label>
                            <label class="rosterWeekdayLabel"><input type="checkbox" class="rosterWeekday" value="3" /> Wed</label>
                            <label class="rosterWeekdayLabel"><input type="checkbox" class="rosterWeekday" value="4" /> Thu</label>
                            <label class="rosterWeekdayLabel"><input type="checkbox" class="rosterWeekday" value="5" /> Fri</label>
                            <label class="rosterWeekdayLabel"><input type="checkbox" class="rosterWeekday" value="6" /> Sat</label>
                            <div class="selectionHelp">Check employees in the roster and the weekdays above to select their matching dates throughout the month.</div>
                        </div>
                        <span id="rosterSelectionCount" class="rosterSelectionCount" aria-live="polite">0 cells selected</span>

                        <input type="button"
                               value="A"
                               class="shiftAction"
                               onclick="return applyShiftToSelection('A');" />

                        <input type="button"
                               value="B"
                               class="shiftAction"
                               onclick="return applyShiftToSelection('B');" />

                        <input type="button"
                               value="OFF"
                               class="shiftAction"
                               onclick="return applyShiftToSelection('OFF');" />

                        <input type="button"
                               value="Clear Value"
                               class="shiftAction"
                               onclick="return applyShiftToSelection('');" />

                        <input type="button"
                               value="Select All"
                               class="shiftAction"
                               onclick="return selectAllRosterCells();" />

                        <input type="button"
                               value="Clear Selection"
                               class="shiftAction"
                               onclick="return clearRosterSelection();" />

                        <div class="selectionHelp">
                            Check individual shift cells or click a name/date header to select its entire row/column. You can still edit each dropdown directly. Clear Selection leaves all shift values unchanged.
                        </div>
                        <div id="rosterSelectionStatus" class="rosterSelectionStatus" role="status" aria-live="polite"></div>
                    </div>

                    <asp:Label ID="lblRosterMessage"
                               runat="server"
                               CssClass="message">
                    </asp:Label>

                </div>

                <div class="card">

                    <asp:Label ID="lblRosterSummary"
                               runat="server"
                               CssClass="summary">
                    </asp:Label>

                    <div class="gridWrap">
                        <asp:PlaceHolder ID="phRoster" runat="server"></asp:PlaceHolder>
                    </div>

                    <div class="small">
                        Assign shifts to the highlighted cells and press Save Changes. The checkboxes select cells only; they do not save or erase any shifts.
                    </div>

                </div>

            </div>

            <div id="staffPanel" class="panel">

                <div class="card">

                    <h3 style="margin-top:0;">Add Transportation Employee</h3>

                    <div class="toolbar">

                        <div class="field">
                            <label>Employee ID</label>
                            <asp:TextBox ID="txtEmployeeID"
                                         runat="server"
                                         CssClass="input">
                            </asp:TextBox>
                        </div>

                        <div class="fieldWide">
                            <label>Employee Name</label>
                            <asp:TextBox ID="txtEmployeeName"
                                         runat="server"
                                         CssClass="input">
                            </asp:TextBox>
                        </div>

                        <div class="field">
                            <label>Section</label>
                            <asp:DropDownList ID="ddlStaffSection"
                                              runat="server"
                                              CssClass="select">
                            </asp:DropDownList>
                        </div>

                        <div class="field">
                            <label>Working Pattern</label>
                            <asp:DropDownList ID="ddlStaffPattern"
                                              runat="server"
                                              CssClass="select">
                            </asp:DropDownList>
                        </div>

                        <div class="fieldButton">
                            <asp:Button ID="btnAddStaff"
                                        runat="server"
                                        Text="Add Employee"
                                        CssClass="btn btnPrimary"
                                        OnClick="btnAddStaff_Click" />
                        </div>

                    </div>

                    <div class="clear"></div>

                    <asp:Label ID="lblStaffMessage"
                               runat="server"
                               CssClass="message">
                    </asp:Label>

                </div>

                <div class="card">

                    <div class="toolbar">

                        <div class="field">
                            <label>Filter Section</label>
                            <asp:DropDownList ID="ddlStaffFilterSection"
                                              runat="server"
                                              CssClass="select"
                                              AutoPostBack="true"
                                              OnSelectedIndexChanged="ddlStaffFilterSection_SelectedIndexChanged">
                            </asp:DropDownList>
                        </div>

                    </div>

                    <div class="clear"></div>

                    <div class="gridWrap">

                        <asp:GridView ID="gvStaff"
                                      runat="server"
                                      AutoGenerateColumns="false"
                                      DataKeyNames="StaffID"
                                      CssClass="grid staffGrid"
                                      GridLines="None"
                                      EmptyDataText="No Transportation employees found."
                                      OnRowDataBound="gvStaff_RowDataBound"
                                      OnRowCommand="gvStaff_RowCommand">

                            <Columns>

                                <asp:BoundField DataField="EmployeeID"
                                                HeaderText="Employee ID"
                                                ReadOnly="true" />

                                <asp:TemplateField HeaderText="Employee Name">
                                    <ItemTemplate>
                                        <asp:TextBox ID="txtGridEmployeeName"
                                                     runat="server"
                                                     CssClass="input"
                                                     Text='<%# Bind("EmployeeName") %>'>
                                        </asp:TextBox>
                                    </ItemTemplate>
                                </asp:TemplateField>

                                <asp:TemplateField HeaderText="Section">
                                    <ItemTemplate>
                                        <asp:DropDownList ID="ddlGridSection"
                                                          runat="server"
                                                          CssClass="select">
                                        </asp:DropDownList>
                                    </ItemTemplate>
                                </asp:TemplateField>

                                <asp:TemplateField HeaderText="Working Pattern">
                                    <ItemTemplate>
                                        <asp:DropDownList ID="ddlGridPattern"
                                                          runat="server"
                                                          CssClass="select">
                                        </asp:DropDownList>
                                    </ItemTemplate>
                                </asp:TemplateField>

                                <asp:TemplateField HeaderText="Annual Leave Balance (Days)">
                                    <ItemTemplate>
                                        <asp:TextBox ID="txtGridLeaveBalance" runat="server" CssClass="input" Width="85px" MaxLength="7" Text='<%# Eval("LeaveOpeningText") %>' placeholder="Not entered" />
                                    </ItemTemplate>
                                </asp:TemplateField>

                                <asp:TemplateField HeaderText="Balance As Of (dd/MM/yyyy)">
                                    <ItemTemplate>
                                        <asp:TextBox ID="txtGridLeaveAsOf" runat="server" CssClass="input" Width="110px" MaxLength="10" Text='<%# Eval("LeaveAsOfText") %>' placeholder="dd/MM/yyyy" />
                                    </ItemTemplate>
                                </asp:TemplateField>

                                <asp:TemplateField HeaderText="Active">
                                    <ItemTemplate>
                                        <asp:CheckBox ID="chkGridActive"
                                                      runat="server"
                                                      Checked='<%# Bind("IsActive") %>'>
                                        </asp:CheckBox>
                                    </ItemTemplate>
                                </asp:TemplateField>

                                <asp:TemplateField HeaderText="Save">
                                    <ItemTemplate>
                                        <asp:Button ID="btnSaveStaffRow"
                                                    runat="server"
                                                    Text="Save"
                                                    CssClass="btn btnLight"
                                                    CommandName="SaveStaff"
                                                    CommandArgument='<%# Eval("StaffID") %>' />
                                    </ItemTemplate>
                                </asp:TemplateField>

                            </Columns>

                        </asp:GridView>

                    </div>

                </div>

            </div>

            <div id="sectionsPanel" class="panel">
                <div class="card">
                    <h3 style="margin-top:0;">Add Transportation Section</h3>
                    <div class="toolbar">
                        <div class="fieldWide">
                            <label>Section Name</label>
                            <asp:TextBox ID="txtNewSectionName" runat="server" CssClass="input" MaxLength="150" />
                        </div>
                        <div class="field">
                            <label>Display Order</label>
                            <asp:TextBox ID="txtNewSectionOrder" runat="server" CssClass="input" Text="100" />
                        </div>
                        <div class="fieldButton">
                            <asp:Button ID="btnAddSection" runat="server" Text="Add Section"
                                CssClass="btn btnPrimary" OnClick="btnAddSection_Click" CausesValidation="false" />
                        </div>
                    </div>
                    <div class="clear"></div>
                    <asp:Label ID="lblSectionMessage" runat="server" CssClass="message" />
                </div>
                <div class="card">
                    <h3 style="margin-top:0;">Existing Transportation Sections</h3>
                    <div class="gridWrap">
                        <asp:GridView ID="gvSections" runat="server" AutoGenerateColumns="false"
                            CssClass="grid" GridLines="None" EmptyDataText="No sections found."
                            OnRowCommand="gvSections_RowCommand">
                            <Columns>
                                <asp:BoundField DataField="SectionID" HeaderText="ID" />
                                <asp:TemplateField HeaderText="Section Name">
                                    <ItemTemplate>
                                        <asp:TextBox ID="txtSectionNameRow" runat="server" CssClass="input"
                                            MaxLength="150" Text='<%# Eval("SectionName") %>' />
                                    </ItemTemplate>
                                </asp:TemplateField>
                                <asp:TemplateField HeaderText="Display Order">
                                    <ItemTemplate>
                                        <asp:TextBox ID="txtSectionOrderRow" runat="server" CssClass="input"
                                            Text='<%# Eval("DisplayOrder") %>' />
                                    </ItemTemplate>
                                </asp:TemplateField>
                                <asp:TemplateField HeaderText="Active">
                                    <ItemTemplate>
                                        <asp:CheckBox ID="chkSectionActiveRow" runat="server"
                                            Checked='<%# Eval("IsActive") %>' />
                                    </ItemTemplate>
                                </asp:TemplateField>
                                <asp:TemplateField HeaderText="Actions">
                                    <ItemTemplate>
                                        <asp:Button ID="btnSaveSectionRow" runat="server" Text="Save"
                                            CssClass="btn btnPrimary" CausesValidation="false"
                                            CommandName="SaveSection" CommandArgument='<%# Eval("SectionID") %>' />
                                        <asp:Button ID="btnDeleteSectionRow" runat="server" Text="Delete"
                                            CssClass="btn btnLight" CausesValidation="false"
                                            CommandName="DeleteSection" CommandArgument='<%# Eval("SectionID") %>'
                                            OnClientClick="return confirm('Delete this section? Deletion is blocked if employees are assigned to it.');" />
                                    </ItemTemplate>
                                </asp:TemplateField>
                            </Columns>
                        </asp:GridView>
                    </div>
                </div>
            </div>

        </div>

    </form>
</body>
</html>
