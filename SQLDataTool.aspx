<%@ Page CompilerOptions="/r:/site/bin_dotnet/mscorlib.dll /r:/site/bin_dotnet/netstandard.dll" Language="VB" AutoEventWireup="false"
    CodeFile="SQLDataTool.aspx.vb"
    Inherits="SQLDataTool" %>

<!DOCTYPE html>

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">

    <title>Database Query Builder</title>

    <meta charset="utf-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />

    <style type="text/css">

        * {
            box-sizing: border-box;
        }

        body {
            margin: 0;
            background: #f3f5f8;
            font-family: "Segoe UI", Tahoma, Arial, sans-serif;
            color: #252b36;
        }

        .page {
            width: 96%;
            max-width: 1650px;
            margin: 24px auto;
        }

        .header {
            background: #ffffff;
            border-radius: 12px;
            padding: 20px 24px;
            margin-bottom: 18px;
            border: 1px solid #e2e6eb;
            box-shadow: 0 2px 8px rgba(0,0,0,.05);
        }

        .header-title {
            font-size: 25px;
            font-weight: 700;
            color: #333;
        }

        .header-subtitle {
            color: #777;
            margin-top: 5px;
            font-size: 13px;
        }

        .card {
            background: #ffffff;
            border-radius: 12px;
            border: 1px solid #e0e4e8;
            padding: 20px;
            margin-bottom: 18px;
            box-shadow: 0 2px 8px rgba(0,0,0,.04);
        }

        .card-title {
            font-size: 16px;
            font-weight: 700;
            margin-bottom: 15px;
            color: #333;
            border-bottom: 1px solid #eeeeee;
            padding-bottom: 10px;
        }

        .form-row {
            display: flex;
            gap: 16px;
            align-items: flex-end;
            flex-wrap: wrap;
        }

        .field {
            display: flex;
            flex-direction: column;
            min-width: 180px;
        }

        .field.wide {
            min-width: 350px;
        }

        .field label {
            font-size: 12px;
            font-weight: 600;
            margin-bottom: 6px;
            color: #555;
        }

        select,
        input[type=text] {
            height: 38px;
            border: 1px solid #cfd5dc;
            border-radius: 6px;
            padding: 6px 9px;
            font-family: "Segoe UI", Tahoma;
            background: #fff;
        }

        select:focus,
        input[type=text]:focus {
            border-color: #7b1e24;
            outline: none;
            box-shadow: 0 0 0 2px rgba(123,30,36,.08);
        }

        .column-area {
            display: grid;
            grid-template-columns: 1fr 90px 1fr;
            gap: 14px;
            align-items: center;
        }

        .column-box {
            border: 1px solid #d9dee4;
            background: #fafbfc;
            padding: 12px;
            border-radius: 8px;
        }

        .column-title {
            font-size: 13px;
            font-weight: 700;
            margin-bottom: 8px;
        }

        .column-list {
            width: 100%;
            height: 260px;
            border: 1px solid #ccd2d9;
            border-radius: 6px;
            padding: 5px;
            background: #fff;
        }

        .column-list option {
            padding: 6px;
            border-bottom: 1px solid #f0f0f0;
            cursor: pointer;
        }

        .move-buttons {
            text-align: center;
        }

        .move-btn {
            width: 54px;
            height: 38px;
            display: block;
            margin: 8px auto;
            border: 1px solid #ccd2d9;
            background: #fff;
            border-radius: 6px;
            font-size: 18px;
            cursor: pointer;
        }

        .move-btn:hover {
            background: #f3f3f3;
        }

        .condition-table {
            width: 100%;
            border-collapse: collapse;
        }

        .condition-table th {
            background: #f6f7f9;
            border-bottom: 1px solid #dfe3e8;
            text-align: left;
            padding: 9px;
            font-size: 12px;
        }

        .condition-table td {
            padding: 7px;
            border-bottom: 1px solid #eeeeee;
        }

        .condition-table select,
        .condition-table input {
            width: 100%;
        }

        .condition-index {
            width: 40px;
            text-align: center;
            color: #888;
            font-weight: 600;
        }

        .remove-condition {
            border: none;
            background: #ffe7e7;
            color: #b00020;
            width: 32px;
            height: 32px;
            cursor: pointer;
            border-radius: 5px;
            font-weight: bold;
        }

        .btn {
            min-height: 38px;
            padding: 8px 17px;
            border: none;
            border-radius: 6px;
            font-family: "Segoe UI", Tahoma;
            font-weight: 600;
            cursor: pointer;
        }

        .btn-primary {
            background: #7b1e24;
            color: white;
        }

        .btn-primary:hover {
            background: #64181d;
        }

        .btn-secondary {
            background: #eceff3;
            color: #333;
        }

        .btn-success {
            background: #267447;
            color: #fff;
        }

        .btn-blue {
            background: #275d91;
            color: white;
        }

        .toolbar {
            display: flex;
            gap: 8px;
            align-items: center;
            flex-wrap: wrap;
        }

        .message {
            display: block;
            margin-top: 10px;
            padding: 9px 12px;
            background: #f7f7f7;
            border-radius: 6px;
            font-size: 13px;
        }

        .sql-preview {
            width: 100%;
            border: 1px solid #d9dee4;
            padding: 12px;
            border-radius: 6px;
            background: #1f2329;
            color: #d7e1ec;
            font-family: Consolas, monospace;
            direction: ltr;
            text-align: left;
            white-space: pre-wrap;
            overflow-x: auto;
            font-size: 12px;
            margin-top: 12px;
        }

        .result-wrapper {
            overflow: auto;
            max-height: 650px;
            border: 1px solid #dce1e6;
            border-radius: 7px;
        }

        .grid {
            border-collapse: collapse;
            width: 100%;
            font-size: 12px;
            background: white;
        }

        .grid th {
            position: sticky;
            top: 0;
            z-index: 2;
            background: #7b1e24;
            color: #fff;
            padding: 8px;
            border: 1px solid #6c171d;
            white-space: nowrap;
        }

        .grid td {
            padding: 7px;
            border: 1px solid #e0e3e7;
            white-space: nowrap;
        }

        .grid tr:nth-child(even) td {
            background: #fafafa;
        }

        .grid tr:hover td {
            background: #fff6dc;
        }

        .result-info {
            font-size: 13px;
            font-weight: 600;
            margin-bottom: 10px;
        }

        .hint {
            color: #777;
            font-size: 11px;
            margin-top: 6px;
        }

        @media (max-width: 900px) {

            .column-area {
                grid-template-columns: 1fr;
            }

            .move-buttons {
                display: flex;
                justify-content: center;
            }

            .move-btn {
                display: inline-block;
                margin: 5px;
            }

        }

    </style>

    <script type="text/javascript">

        function getAvailableList() {
            return document.getElementById("lstAvailable");
        }

        function getSelectedList() {
            return document.getElementById("lstSelected");
        }


        /* ===========================================
        COLUMN SELECTION
        =========================================== */

        function moveSelected(fromId, toId) {

            var from = document.getElementById(fromId);
            var to = document.getElementById(toId);

            var moveItems = [];

            for (var i = 0; i < from.options.length; i++) {
                if (from.options[i].selected) {
                    moveItems.push(from.options[i]);
                }
            }

            for (var j = 0; j < moveItems.length; j++) {
                to.appendChild(moveItems[j]);
            }

            saveSelectedColumns();
            refreshConditionColumns();
            refreshSortColumns();
        }


        function moveAll(fromId, toId) {

            var from = document.getElementById(fromId);
            var to = document.getElementById(toId);

            while (from.options.length > 0) {
                to.appendChild(from.options[0]);
            }

            saveSelectedColumns();
            refreshConditionColumns();
            refreshSortColumns();
        }


        function saveSelectedColumns() {

            var list = getSelectedList();
            var values = [];

            for (var i = 0; i < list.options.length; i++) {
                values.push(list.options[i].value);
            }

            document.getElementById(
                "<%= hfSelectedColumns.ClientID %>"
            ).value = values.join("|");
        }


        function restoreSelectedColumns() {

            var hidden = document.getElementById(
                "<%= hfSelectedColumns.ClientID %>"
            ).value;

            if (hidden === "") {
                return;
            }

            var selectedValues = hidden.split("|");

            var available = getAvailableList();
            var selected = getSelectedList();

            for (var v = 0; v < selectedValues.length; v++) {

                for (var i = 0; i < available.options.length; i++) {

                    if (available.options[i].value === selectedValues[v]) {

                        selected.appendChild(available.options[i]);
                        break;
                    }
                }
            }
        }


        /* ===========================================
        DRAG AND DROP
        =========================================== */

        function allowDrop(event) {
            event.preventDefault();
        }


        function dragOption(event) {

            event.dataTransfer.setData(
                "column",
                event.target.value
            );

            event.dataTransfer.setData(
                "source",
                event.target.parentNode.id
            );
        }


        function dropOption(event, targetId) {

            event.preventDefault();

            var column = event.dataTransfer.getData("column");
            var sourceId = event.dataTransfer.getData("source");

            if (!column || !sourceId)
                return;

            var source = document.getElementById(sourceId);
            var target = document.getElementById(targetId);

            for (var i = 0; i < source.options.length; i++) {

                if (source.options[i].value === column) {

                    target.appendChild(source.options[i]);
                    break;
                }
            }

            setupDraggableOptions();

            saveSelectedColumns();
            refreshConditionColumns();
            refreshSortColumns();
        }


        function setupDraggableOptions() {

            var ids = [
                "lstAvailable",
                "lstSelected"
            ];

            for (var x = 0; x < ids.length; x++) {

                var list = document.getElementById(ids[x]);

                if (!list)
                    continue;

                for (var i = 0; i < list.options.length; i++) {

                    list.options[i].draggable = true;
                    list.options[i].ondragstart = dragOption;
                }
            }
        }


        /* ===========================================
        CONDITIONS
        =========================================== */

        function getAllDatabaseColumns() {

            var result = [];
            var added = {};

            var available = getAvailableList();
            var selected = getSelectedList();

            function addFrom(list) {

                if (!list)
                    return;

                for (var i = 0; i < list.options.length; i++) {

                    var value = list.options[i].value;

                    if (!added[value]) {

                        result.push(value);
                        added[value] = true;
                    }
                }
            }

            addFrom(available);
            addFrom(selected);

            return result;
        }


        function addCondition(
            logicValue,
            columnValue,
            operatorValue,
            conditionValue
        ) {

            var body = document.getElementById("conditionBody");

            var row = document.createElement("tr");

            var cellIndex = document.createElement("td");
            cellIndex.className = "condition-index";

            var cellLogic = document.createElement("td");
            var cellColumn = document.createElement("td");
            var cellOperator = document.createElement("td");
            var cellValue = document.createElement("td");
            var cellRemove = document.createElement("td");


            /* LOGIC */

            var logic = document.createElement("select");
            logic.className = "condition-logic";

            addSelectOption(logic, "AND", "AND");
            addSelectOption(logic, "OR", "OR");

            if (logicValue)
                logic.value = logicValue;

            cellLogic.appendChild(logic);


            /* COLUMN */

            var column = document.createElement("select");
            column.className = "condition-column";

            fillColumnSelect(column, columnValue);

            cellColumn.appendChild(column);


            /* OPERATOR */

            var op = document.createElement("select");
            op.className = "condition-operator";

            var operators = [
                ["=", "Equals"],
                ["<>", "Not Equal"],
                [">", "Greater Than"],
                [">=", "Greater / Equal"],
                ["<", "Less Than"],
                ["<=", "Less / Equal"],
                ["LIKE", "Contains"],
                ["STARTS", "Starts With"],
                ["ENDS", "Ends With"],
                ["NOT LIKE", "Does Not Contain"],
                ["IS NULL", "Is Null"],
                ["IS NOT NULL", "Is Not Null"]
            ];

            for (var i = 0; i < operators.length; i++) {

                addSelectOption(
                    op,
                    operators[i][0],
                    operators[i][1]
                );
            }

            if (operatorValue)
                op.value = operatorValue;

            op.onchange = function () {
                updateConditionValueState(row);
            };

            cellOperator.appendChild(op);


            /* VALUE */

            var input = document.createElement("input");

            input.type = "text";
            input.className = "condition-value";
            input.placeholder = "Condition value";

            if (conditionValue)
                input.value = conditionValue;

            cellValue.appendChild(input);


            /* REMOVE */

            var remove = document.createElement("button");

            remove.type = "button";
            remove.className = "remove-condition";
            remove.innerHTML = "×";

            remove.onclick = function () {

                body.removeChild(row);

                renumberConditions();
                saveConditions();
            };

            cellRemove.appendChild(remove);


            row.appendChild(cellIndex);
            row.appendChild(cellLogic);
            row.appendChild(cellColumn);
            row.appendChild(cellOperator);
            row.appendChild(cellValue);
            row.appendChild(cellRemove);

            body.appendChild(row);

            updateConditionValueState(row);
            renumberConditions();
        }


        function addSelectOption(select, value, text) {

            var option = document.createElement("option");

            option.value = value;
            option.text = text;

            select.appendChild(option);
        }


        function fillColumnSelect(select, selectedValue) {

            var columns = getAllDatabaseColumns();

            select.innerHTML = "";

            addSelectOption(
                select,
                "",
                "-- Select Column --"
            );

            for (var i = 0; i < columns.length; i++) {

                addSelectOption(
                    select,
                    columns[i],
                    columns[i]
                );
            }

            if (selectedValue)
                select.value = selectedValue;
        }


        function refreshConditionColumns() {

            var selects =
                document.getElementsByClassName("condition-column");

            for (var i = 0; i < selects.length; i++) {

                var current = selects[i].value;

                fillColumnSelect(
                    selects[i],
                    current
                );
            }
        }


        function updateConditionValueState(row) {

            var op =
                row.querySelector(".condition-operator").value;

            var value =
                row.querySelector(".condition-value");

            if (
                op === "IS NULL" ||
                op === "IS NOT NULL"
            ) {

                value.disabled = true;
                value.value = "";

            } else {

                value.disabled = false;
            }
        }


        function renumberConditions() {

            var body = document.getElementById("conditionBody");
            var rows = body.rows;

            for (var i = 0; i < rows.length; i++) {

                rows[i].cells[0].innerHTML = (i + 1);

                var logic =
                    rows[i].querySelector(".condition-logic");

                if (i === 0) {

                    logic.style.visibility = "hidden";

                } else {

                    logic.style.visibility = "visible";
                }
            }
        }


        function saveConditions() {

            var rows =
                document.getElementById("conditionBody").rows;

            var result = [];

            for (var i = 0; i < rows.length; i++) {

                var logic =
                    rows[i].querySelector(".condition-logic").value;

                var column =
                    rows[i].querySelector(".condition-column").value;

                var op =
                    rows[i].querySelector(".condition-operator").value;

                var valueInput =
                    rows[i].querySelector(".condition-value");

                var value = "";

                if (!valueInput.disabled)
                    value = valueInput.value;

                if (column !== "") {

                    result.push({
                        Logic: logic,
                        Column: column,
                        Operator: op,
                        Value: value
                    });
                }
            }

            document.getElementById(
                "<%= hfConditions.ClientID %>"
            ).value = JSON.stringify(result);
        }


        function restoreConditions() {

            var hidden =
                document.getElementById(
                    "<%= hfConditions.ClientID %>"
                ).value;

            if (!hidden)
                return;

            try {

                var conditions = JSON.parse(hidden);

                for (var i = 0; i < conditions.length; i++) {

                    addCondition(
                        conditions[i].Logic,
                        conditions[i].Column,
                        conditions[i].Operator,
                        conditions[i].Value
                    );
                }

            } catch (e) {
            }
        }


        /* ===========================================
        SORTING
        =========================================== */

        function refreshSortColumns() {

            var ddl =
                document.getElementById(
                    "<%= ddlSortColumn.ClientID %>"
                );

            if (!ddl)
                return;

            var oldValue = ddl.value;

            ddl.options.length = 0;

            var option = document.createElement("option");

            option.value = "";
            option.text = "-- No Sorting --";

            ddl.add(option);

            var columns = getAllDatabaseColumns();

            for (var i = 0; i < columns.length; i++) {

                option = document.createElement("option");

                option.value = columns[i];
                option.text = columns[i];

                ddl.add(option);
            }

            ddl.value = oldValue;
        }


        /* ===========================================
        SUBMIT
        =========================================== */

        function prepareSubmit() {

            saveSelectedColumns();
            saveConditions();

            return true;
        }


        window.onload = function () {

            restoreSelectedColumns();

            setupDraggableOptions();

            restoreConditions();

            refreshConditionColumns();

            refreshSortColumns();
        };

    </script>

<link rel="stylesheet" href="css/tms-unified.css" />
<script src="js/tms-i18n.js"></script>
</head>

<body>

<form id="form1"
      runat="server"
      onsubmit="return prepareSubmit();">

    <asp:HiddenField
        ID="hfSelectedColumns"
        runat="server" />

    <asp:HiddenField
        ID="hfConditions"
        runat="server" />

    <div class="page">

        <div class="header tms-hide-tab-header">

            <div class="header-title">
                Database Query Builder
            </div>

            <div class="header-subtitle">
                Select a table, choose columns, apply conditions and retrieve data.
            </div>

        </div>


        <!-- TABLE -->

        <div class="card">

            <div class="card-title">
                1. Data Source
            </div>

            <div class="form-row">

                <div class="field wide">

                    <label>
                        Database Table
                    </label>

                    <asp:DropDownList
                        ID="ddlTables"
                        runat="server"
                        AutoPostBack="true"
                        OnSelectedIndexChanged="ddlTables_SelectedIndexChanged">
                    </asp:DropDownList>

                </div>

                <div class="field">

                    <label>
                        Maximum Rows
                    </label>

                    <asp:DropDownList
                        ID="ddlTop"
                        runat="server">

                        <asp:ListItem Value="100">100</asp:ListItem>
                        <asp:ListItem Value="500">500</asp:ListItem>
                        <asp:ListItem Value="1000" Selected="True">1,000</asp:ListItem>
                        <asp:ListItem Value="5000">5,000</asp:ListItem>
                        <asp:ListItem Value="10000">10,000</asp:ListItem>
                        <asp:ListItem Value="ALL">All Rows</asp:ListItem>

                    </asp:DropDownList>

                </div>

            </div>

        </div>


        <!-- COLUMNS -->

        <div class="card">

            <div class="card-title">
                2. Select Columns
            </div>

            <div class="column-area">

                <div class="column-box">

                    <div class="column-title">
                        Available Columns
                    </div>

                    <select
                        id="lstAvailable"
                        class="column-list"
                        multiple="multiple"
                        ondblclick="moveSelected('lstAvailable','lstSelected');"
                        ondrop="dropOption(event,'lstAvailable');"
                        ondragover="allowDrop(event);">

                        <asp:Literal
                            ID="litAvailableColumns"
                            runat="server">
                        </asp:Literal>

                    </select>

                    <div class="hint">
                        Double-click or drag a column to move it.
                    </div>

                </div>


                <div class="move-buttons">

                    <button
                        type="button"
                        class="move-btn"
                        title="Move selected"
                        onclick="moveSelected('lstAvailable','lstSelected');">
                        ›
                    </button>

                    <button
                        type="button"
                        class="move-btn"
                        title="Move all"
                        onclick="moveAll('lstAvailable','lstSelected');">
                        »
                    </button>

                    <button
                        type="button"
                        class="move-btn"
                        title="Remove selected"
                        onclick="moveSelected('lstSelected','lstAvailable');">
                        ‹
                    </button>

                    <button
                        type="button"
                        class="move-btn"
                        title="Remove all"
                        onclick="moveAll('lstSelected','lstAvailable');">
                        «
                    </button>

                </div>


                <div class="column-box">

                    <div class="column-title">
                        Selected Columns
                    </div>

                    <select
                        id="lstSelected"
                        class="column-list"
                        multiple="multiple"
                        ondblclick="moveSelected('lstSelected','lstAvailable');"
                        ondrop="dropOption(event,'lstSelected');"
                        ondragover="allowDrop(event);">
                    </select>

                    <div class="hint">
                        Only these columns will appear in the result.
                    </div>

                </div>

            </div>

        </div>


        <!-- CONDITIONS -->

        <div class="card">

            <div class="card-title">
                3. Conditions
            </div>

            <div class="toolbar">

                <button
                    type="button"
                    class="btn btn-secondary"
                    onclick="addCondition('AND','','=','');">
                    + Add Condition
                </button>

            </div>

            <br />

            <table class="condition-table">

                <thead>

                    <tr>
                        <th style="width:45px;">#</th>
                        <th style="width:90px;">Logic</th>
                        <th>Column</th>
                        <th style="width:180px;">Operator</th>
                        <th>Value</th>
                        <th style="width:50px;"></th>
                    </tr>

                </thead>

                <tbody id="conditionBody">
                </tbody>

            </table>

            <div class="hint">
                Example: GPSNote Contains No Show AND FDate Equals 01/09/2026
            </div>

        </div>


        <!-- SORT -->

        <div class="card">

            <div class="card-title">
                4. Sort Results
            </div>

            <div class="form-row">

                <div class="field wide">

                    <label>
                        Sort By
                    </label>

                    <asp:DropDownList
                        ID="ddlSortColumn"
                        runat="server">
                    </asp:DropDownList>

                </div>

                <div class="field">

                    <label>
                        Direction
                    </label>

                    <asp:DropDownList
                        ID="ddlSortDirection"
                        runat="server">

                        <asp:ListItem Value="ASC">
                            Ascending
                        </asp:ListItem>

                        <asp:ListItem Value="DESC">
                            Descending
                        </asp:ListItem>

                    </asp:DropDownList>

                </div>

            </div>

        </div>


        <!-- EXECUTION -->

        <div class="card">

            <div class="toolbar">

                <asp:Button
                    ID="btnExecute"
                    runat="server"
                    Text="Execute Query"
                    CssClass="btn btn-primary"
                    OnClick="btnExecute_Click" />

                <asp:Button
                    ID="btnExport"
                    runat="server"
                    Text="Export to Excel"
                    CssClass="btn btn-success"
                    OnClick="btnExport_Click" />

                <asp:Button
                    ID="btnClear"
                    runat="server"
                    Text="Clear Results"
                    CssClass="btn btn-secondary"
                    OnClick="btnClear_Click" />

            </div>

            <asp:Label
                ID="lblMsg"
                runat="server"
                CssClass="message">
            </asp:Label>

            <asp:Panel
                ID="pnlSQL"
                runat="server"
                Visible="false">

                <div class="sql-preview">

                    <asp:Literal
                        ID="litSQL"
                        runat="server">
                    </asp:Literal>

                </div>

            </asp:Panel>

        </div>


        <!-- RESULTS -->

        <div class="card">

            <div class="card-title">
                Query Results
            </div>

            <div class="result-info">

                <asp:Label
                    ID="lblRowCount"
                    runat="server">
                </asp:Label>

            </div>

            <div class="result-wrapper">

                <asp:GridView
                    ID="gvData"
                    runat="server"
                    AutoGenerateColumns="true"
                    CssClass="grid"
                    GridLines="None">
                </asp:GridView>

            </div>

        </div>

    </div>

</form>

</body>
</html>