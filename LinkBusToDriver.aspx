<%@ Page Language="VB" AutoEventWireup="false"
    CodeFile="LinkBusToDriver.aspx.vb"
    Inherits="LinkBusToDriver" %>

<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Link Bus to Driver</title>
    <meta http-equiv="X-UA-Compatible" content="IE=edge" />
    <meta charset="utf-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />

    <style type="text/css">
        html,
        body {
            width: 100%;
            height: 100%;
            margin: 0;
            padding: 0;
            overflow: hidden;
            background: #f3f6f8;
            color: #253746;
            font-family: Tahoma, Arial, sans-serif;
            font-size: 13px;
        }

        * {
            box-sizing: border-box;
        }

        .page-shell {
            position: fixed;
            inset: 0;
            overflow: hidden;
            background: #f3f6f8;
        }

        .page-header {
            position: absolute;
            top: 0;
            right: 0;
            left: 0;
            z-index: 100;
            min-height: 126px;
            padding: 16px 20px 13px 20px;
            background: #ffffff;
            border-bottom: 1px solid #d6e0e7;
            box-shadow: 0 2px 10px rgba(31, 70, 103, 0.06);
        }

        .header-top {
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 15px;
            margin-bottom: 13px;
        }

        .title-block {
            min-width: 0;
        }

        .page-title {
            color: #1f4667;
            font-size: 20px;
            font-weight: bold;
        }

        .page-subtitle {
            margin-top: 4px;
            color: #71818d;
            font-size: 12px;
        }

        .refresh-button {
            height: 36px;
            padding: 0 15px;
            border: 1px solid #1f4667;
            border-radius: 8px;
            background: #ffffff;
            color: #1f4667;
            font-family: Tahoma, Arial, sans-serif;
            font-weight: bold;
            cursor: pointer;
        }

        .refresh-button:hover {
            background: #edf5fa;
        }

        .toolbar {
            display: grid;
            grid-template-columns:
                minmax(220px, 1fr)
                170px
                170px
                auto
                auto;
            gap: 10px;
            align-items: center;
        }

        .toolbar-textbox,
        .toolbar-dropdown {
            width: 100%;
            height: 37px;
            padding: 6px 10px;
            border: 1px solid #b9c7d1;
            border-radius: 8px;
            background: #ffffff;
            color: #253746;
            font-family: Tahoma, Arial, sans-serif;
            font-size: 13px;
        }

        .toolbar-textbox:focus,
        .toolbar-dropdown:focus {
            outline: none;
            border-color: #2879b1;
            box-shadow: 0 0 0 2px rgba(40, 121, 177, 0.14);
        }

        .toolbar-button {
            height: 37px;
            min-width: 100px;
            padding: 0 15px;
            border: 0;
            border-radius: 8px;
            background: #1f4667;
            color: #ffffff;
            font-family: Tahoma, Arial, sans-serif;
            font-weight: bold;
            cursor: pointer;
        }

        .toolbar-button:hover {
            background: #15344e;
        }

        .toolbar-button.secondary {
            border: 1px solid #9eacb7;
            background: #ffffff;
            color: #3a4d5d;
        }

        .toolbar-button.secondary:hover {
            background: #edf1f4;
        }

        .summary-bar {
            position: absolute;
            top: 126px;
            right: 0;
            left: 0;
            z-index: 90;
            display: grid;
            grid-template-columns: repeat(3, minmax(120px, 1fr));
            gap: 10px;
            min-height: 74px;
            padding: 10px 20px;
            background: #edf3f7;
            border-bottom: 1px solid #d5dfe6;
        }

        .summary-card {
            min-height: 54px;
            padding: 9px 12px;
            border: 1px solid #d2dde5;
            border-radius: 9px;
            background: #ffffff;
        }

        .summary-label {
            color: #72818c;
            font-size: 11px;
        }

        .summary-value {
            margin-top: 3px;
            color: #1f4667;
            font-size: 18px;
            font-weight: bold;
        }

        .message-panel {
            position: absolute;
            top: 200px;
            right: 0;
            left: 0;
            z-index: 80;
            min-height: 48px;
            padding: 0 20px;
            background: #f3f6f8;
        }

        .message {
            display: block;
            margin-top: 8px;
            padding: 10px 12px;
            border-radius: 8px;
            font-weight: bold;
        }

        .message.success {
            border: 1px solid #a7d6b2;
            background: #eaf7ed;
            color: #176b35;
        }

        .message.error {
            border: 1px solid #e2aaaa;
            background: #fdecec;
            color: #a30000;
        }

        .grid-host {
            position: absolute;
            top: 248px;
            right: 0;
            bottom: 0;
            left: 0;
            min-width: 0;
            min-height: 0;
            padding: 10px 20px 18px 20px;
            overflow: hidden;
        }

        .grid-scroll {
            position: absolute;
            top: 10px;
            right: 20px;
            bottom: 18px;
            left: 20px;
            overflow-x: auto !important;
            overflow-y: scroll !important;
            -webkit-overflow-scrolling: touch;
            border: 1px solid #cad5dd;
            border-radius: 11px;
            background: #ffffff;
            box-shadow: 0 4px 15px rgba(0, 0, 0, 0.05);
        }

        .assignment-grid {
            width: 100%;
            min-width: 980px;
            border-collapse: separate;
            border-spacing: 0;
            table-layout: fixed;
            background: #ffffff;
        }

        .assignment-grid th {
            position: sticky;
            top: 0;
            z-index: 30;
            height: 44px;
            padding: 9px 10px;
            border-right: 1px solid #355d7d;
            border-bottom: 1px solid #355d7d;
            background: #1f4667;
            color: #ffffff;
            text-align: left;
            white-space: nowrap;
            font-weight: bold;
        }

        .assignment-grid th:last-child {
            border-right: 0;
        }

        .assignment-grid td {
            height: 48px;
            padding: 6px 9px;
            border-right: 1px solid #d4dde4;
            border-bottom: 1px solid #d4dde4;
            vertical-align: middle;
            text-align: left;
        }

        .assignment-grid td:last-child {
            border-right: 0;
        }

        .assignment-grid tr:hover td {
            background: #f4f9fc;
        }

        .assignment-grid tr.row-assigned td {
            background: #f0f8f2;
        }

        .assignment-grid tr.row-assigned:hover td {
            background: #e7f4ea;
        }

        .assignment-grid tr.row-unassigned td {
            background: #ffffff;
        }

        .driver-name {
            display: block;
            overflow: hidden;
            color: #1e3343;
            font-weight: bold;
            text-overflow: ellipsis;
            white-space: nowrap;
        }

        .bus-number {
            color: #1f4667;
            font-weight: bold;
        }

        .bus-input {
            width: 100%;
            height: 32px;
            padding: 4px 8px;
            border: 1px solid #aebcc7;
            border-radius: 7px;
            background: #ffffff;
            color: #1f3342;
            font-family: Tahoma, Arial, sans-serif;
            font-size: 13px;
            text-align: center;
        }

        .bus-input:focus {
            outline: none;
            border-color: #2879b1;
            box-shadow: 0 0 0 2px rgba(40, 121, 177, 0.14);
        }

        .status-badge {
            display: inline-block;
            min-width: 86px;
            padding: 5px 9px;
            border-radius: 999px;
            text-align: center;
            font-size: 11px;
            font-weight: bold;
        }

        .status-assigned {
            background: #dff2e4;
            color: #176b35;
        }

        .status-unassigned {
            background: #f3e8e8;
            color: #9a3333;
        }

        .area-badge {
            display: inline-block;
            min-width: 84px;
            padding: 5px 8px;
            border-radius: 999px;
            background: #e8f1f8;
            color: #315b78;
            text-align: center;
            font-size: 11px;
            font-weight: bold;
        }

        .row-button {
            height: 31px;
            min-width: 76px;
            padding: 0 10px;
            border: 0;
            border-radius: 7px;
            font-family: Tahoma, Arial, sans-serif;
            font-size: 12px;
            font-weight: bold;
            cursor: pointer;
        }

        .assign-button {
            background: #1f4667;
            color: #ffffff;
        }

        .assign-button:hover {
            background: #15344e;
        }

        .clear-button {
            border: 1px solid #c69a9a;
            background: #ffffff;
            color: #a13c3c;
        }

        .clear-button:hover {
            background: #fbeeee;
        }

        .button-group {
            display: flex;
            gap: 6px;
            align-items: center;
        }

        .empty-state {
            padding: 30px !important;
            color: #73818c;
            text-align: center !important;
            font-weight: bold;
        }

        /* Confirmation popup */
        .confirm-overlay {
            position: fixed;
            inset: 0;
            z-index: 999990;
            background: rgba(0, 0, 0, 0.46);
        }

        .confirm-window {
            position: absolute;
            top: 50%;
            left: 50%;
            width: 520px;
            max-width: calc(100% - 30px);
            transform: translate(-50%, -50%);
            overflow: hidden;
            border-radius: 12px;
            background: #ffffff;
            box-shadow: 0 15px 40px rgba(0, 0, 0, 0.34);
        }

        .confirm-header {
            padding: 14px 17px;
            background: #1f4667;
            color: #ffffff;
            font-size: 15px;
            font-weight: bold;
        }

        .confirm-body {
            padding: 18px;
            color: #334a5b;
            line-height: 1.7;
        }

        .confirm-highlight {
            display: block;
            margin: 10px 0;
            padding: 10px 12px;
            border: 1px solid #e1c58d;
            border-radius: 8px;
            background: #fff8e8;
            color: #7a5418;
            font-weight: bold;
        }

        .confirm-actions {
            display: flex;
            justify-content: flex-end;
            gap: 9px;
            padding: 0 18px 18px 18px;
        }

        .confirm-button {
            height: 35px;
            min-width: 95px;
            border: 0;
            border-radius: 7px;
            font-family: Tahoma, Arial, sans-serif;
            font-weight: bold;
            cursor: pointer;
        }

        .confirm-yes {
            background: #1f4667;
            color: #ffffff;
        }

        .confirm-no {
            border: 1px solid #aebbc5;
            background: #ffffff;
            color: #344b5c;
        }

        @media (max-width: 980px) {
            .page-header {
                min-height: 174px;
            }

            .summary-bar {
                top: 174px;
            }

            .message-panel {
                top: 248px;
            }

            .grid-host {
                top: 296px;
            }

            .toolbar {
                grid-template-columns: 1fr 1fr;
            }

            .toolbar-button,
            .refresh-button {
                width: 100%;
            }

            .header-top {
                align-items: flex-start;
            }
        }

        @media (max-width: 620px) {
            .page-header {
                min-height: 300px;
            }

            .summary-bar {
                top: 300px;
                min-height: 190px;
            }

            .message-panel {
                top: 490px;
            }

            .grid-host {
                top: 538px;
            }

            .toolbar,
            .summary-bar {
                grid-template-columns: 1fr;
            }

            .page-header,
            .summary-bar,
            .message-panel,
            .grid-host {
                padding-left: 10px;
                padding-right: 10px;
            }

            .grid-scroll {
                right: 10px;
                left: 10px;
            }
        }
    </style>
<link rel="stylesheet" href="css/tms-unified.css" />
<script src="js/tms-i18n.js"></script>
</head>

<body>
<form id="form1" runat="server">

    <asp:ScriptManager ID="ScriptManager1" runat="server"></asp:ScriptManager>

    <div class="page-shell">

        <div class="page-header tms-page-actions">
            <div class="header-top">
                <div class="title-block tms-hide-tab-header">
                    <div class="page-title">Link Bus to Driver</div>
                    <div class="page-subtitle">
                        Enter the last three digits of the bus number to assign it to a driver.
                    </div>
                </div>

                <asp:Button ID="btnRefresh"
                    runat="server"
                    Text="Refresh"
                    CssClass="refresh-button"
                    UseSubmitBehavior="false">
                </asp:Button>
            </div>

            <div class="toolbar">
                <asp:TextBox ID="txtSearch"
                    runat="server"
                    CssClass="toolbar-textbox"
                    placeholder="Search by driver, bus number, or last 3 digits"
                    onkeydown="return searchOnEnter(event);">
                </asp:TextBox>

                <asp:DropDownList ID="ddlArea"
                    runat="server"
                    CssClass="toolbar-dropdown">
                    <asp:ListItem Text="All Areas" Value=""></asp:ListItem>
                    <asp:ListItem Text="Eastern Area" Value="1"></asp:ListItem>
                    <asp:ListItem Text="Western Area" Value="2"></asp:ListItem>
                    <asp:ListItem Text="Alone" Value="3"></asp:ListItem>
                </asp:DropDownList>

                <asp:DropDownList ID="ddlStatus"
                    runat="server"
                    CssClass="toolbar-dropdown">
                    <asp:ListItem Text="All Drivers" Value=""></asp:ListItem>
                    <asp:ListItem Text="Assigned Only" Value="ASSIGNED"></asp:ListItem>
                    <asp:ListItem Text="Unassigned Only" Value="UNASSIGNED"></asp:ListItem>
                </asp:DropDownList>

                <asp:Button ID="btnSearch"
                    runat="server"
                    Text="Search"
                    CssClass="toolbar-button"
                    UseSubmitBehavior="false">
                </asp:Button>

                <asp:Button ID="btnClearSearch"
                    runat="server"
                    Text="Clear"
                    CssClass="toolbar-button secondary"
                    UseSubmitBehavior="false">
                </asp:Button>
            </div>
        </div>

        <asp:UpdatePanel ID="updMain"
            runat="server"
            UpdateMode="Conditional"
            ChildrenAsTriggers="true">

            <ContentTemplate>

                <div class="summary-bar">
                    <div class="summary-card">
                        <div class="summary-label">Total Drivers</div>
                        <asp:Label ID="lblTotalDrivers"
                            runat="server"
                            CssClass="summary-value"
                            Text="0">
                        </asp:Label>
                    </div>

                    <div class="summary-card">
                        <div class="summary-label">Assigned</div>
                        <asp:Label ID="lblAssignedDrivers"
                            runat="server"
                            CssClass="summary-value"
                            Text="0">
                        </asp:Label>
                    </div>

                    <div class="summary-card">
                        <div class="summary-label">Unassigned</div>
                        <asp:Label ID="lblUnassignedDrivers"
                            runat="server"
                            CssClass="summary-value"
                            Text="0">
                        </asp:Label>
                    </div>
                </div>

                <div class="message-panel">
                    <asp:Label ID="lblMessage"
                        runat="server"
                        Visible="false">
                    </asp:Label>
                </div>

                <div class="grid-host">
                    <div id="gridScroll" class="grid-scroll">
                        <asp:GridView ID="gvAssignments"
                            runat="server"
                            AutoGenerateColumns="False"
                            DataKeyNames="DriverName"
                            CssClass="assignment-grid"
                            GridLines="None"
                            EmptyDataText="No matching drivers were found.">

                            <Columns>

                                <asp:TemplateField HeaderText="Driver Name">
                                    <ItemTemplate>
                                        <asp:Label ID="lblDriverName"
                                            runat="server"
                                            CssClass="driver-name"
                                            Text='<%# Eval("DriverName") %>'>
                                        </asp:Label>
                                    </ItemTemplate>
                                    <HeaderStyle Width="31%" />
                                </asp:TemplateField>

                                <asp:TemplateField HeaderText="Assigned Bus">
                                    <ItemTemplate>
                                        <asp:Label ID="lblAssignedBus"
                                            runat="server"
                                            CssClass="bus-number"
                                            Text='<%# Eval("AssignedBus") %>'>
                                        </asp:Label>
                                    </ItemTemplate>
                                    <HeaderStyle Width="16%" />
                                </asp:TemplateField>

                                <asp:TemplateField HeaderText="Last 3 Digits">
                                    <ItemTemplate>
                                        <asp:TextBox ID="txtBusLast3"
                                            runat="server"
                                            CssClass="bus-input"
                                            MaxLength="3"
                                            Text='<%# Eval("AssignedLast3") %>'
                                            onfocus="rememberGridScroll();this.select();"
                                            onkeydown="return assignOnEnter(event, this);">
                                        </asp:TextBox>
                                    </ItemTemplate>
                                    <HeaderStyle Width="14%" />
                                </asp:TemplateField>

                                <asp:TemplateField HeaderText="Area">
                                    <ItemTemplate>
                                        <asp:Label ID="lblArea"
                                            runat="server"
                                            CssClass="area-badge"
                                            Text='<%# Eval("AreaText") %>'>
                                        </asp:Label>
                                    </ItemTemplate>
                                    <HeaderStyle Width="13%" />
                                </asp:TemplateField>

                                <asp:TemplateField HeaderText="Status">
                                    <ItemTemplate>
                                        <asp:Label ID="lblStatus"
                                            runat="server"
                                            CssClass='<%# Eval("StatusCss") %>'
                                            Text='<%# Eval("StatusText") %>'>
                                        </asp:Label>
                                    </ItemTemplate>
                                    <HeaderStyle Width="12%" />
                                </asp:TemplateField>

                                <asp:TemplateField HeaderText="Actions">
                                    <ItemTemplate>
                                        <div class="button-group">
                                            <asp:Button ID="btnAssignRow"
                                                runat="server"
                                                Text="Assign"
                                                CssClass="row-button assign-button"
                                                CommandName="AssignBus"
                                                CommandArgument='<%# Container.DataItemIndex %>'
                                                UseSubmitBehavior="false"
                                                OnClientClick="rememberGridScroll();">
                                            </asp:Button>

                                            <asp:Button ID="btnClearRow"
                                                runat="server"
                                                Text="Clear"
                                                CssClass="row-button clear-button"
                                                CommandName="ClearBus"
                                                CommandArgument='<%# Container.DataItemIndex %>'
                                                UseSubmitBehavior="false"
                                                OnClientClick="rememberGridScroll(); return confirm('Remove this driver bus assignment?');">
                                            </asp:Button>
                                        </div>
                                    </ItemTemplate>
                                    <HeaderStyle Width="14%" />
                                </asp:TemplateField>

                            </Columns>

                            <EmptyDataRowStyle CssClass="empty-state" />

                        </asp:GridView>
                    </div>
                </div>

                <asp:HiddenField ID="hfPendingDriver" runat="server" />
                <asp:HiddenField ID="hfPendingBusLast3" runat="server" />
                <asp:HiddenField ID="hfGridScrollTop" runat="server" Value="0" />
                <asp:HiddenField ID="hfGridScrollLeft" runat="server" Value="0" />

                <asp:Panel ID="pnlMoveConfirmation"
                    runat="server"
                    Visible="false"
                    CssClass="confirm-overlay">

                    <div class="confirm-window">
                        <div class="confirm-header">
                            Confirm Bus Reassignment
                        </div>

                        <div class="confirm-body">
                            The selected bus is already assigned to another driver.

                            <asp:Label ID="lblMoveDetails"
                                runat="server"
                                CssClass="confirm-highlight">
                            </asp:Label>

                            Do you want to move this bus to the selected driver?
                        </div>

                        <div class="confirm-actions">
                            <asp:Button ID="btnConfirmMove"
                                runat="server"
                                Text="Yes, Move Bus"
                                CssClass="confirm-button confirm-yes"
                                UseSubmitBehavior="false">
                            </asp:Button>

                            <asp:Button ID="btnCancelMove"
                                runat="server"
                                Text="Cancel"
                                CssClass="confirm-button confirm-no"
                                UseSubmitBehavior="false">
                            </asp:Button>
                        </div>
                    </div>

                </asp:Panel>

            </ContentTemplate>

            <Triggers>
                <asp:AsyncPostBackTrigger ControlID="btnSearch" EventName="Click" />
                <asp:AsyncPostBackTrigger ControlID="btnClearSearch" EventName="Click" />
                <asp:AsyncPostBackTrigger ControlID="btnRefresh" EventName="Click" />
                <asp:AsyncPostBackTrigger ControlID="btnConfirmMove" EventName="Click" />
                <asp:AsyncPostBackTrigger ControlID="btnCancelMove" EventName="Click" />
            </Triggers>
        </asp:UpdatePanel>

    </div>

</form>

<script type="text/javascript">
    function getGridScroll() {
        return document.getElementById("gridScroll");
    }

    function rememberGridScroll() {
        var scroll = getGridScroll();

        if (!scroll) {
            return;
        }

        var topField =
            document.getElementById("<%= hfGridScrollTop.ClientID %>");

        var leftField =
            document.getElementById("<%= hfGridScrollLeft.ClientID %>");

        if (topField) {
            topField.value = String(scroll.scrollTop || 0);
        }

        if (leftField) {
            leftField.value = String(scroll.scrollLeft || 0);
        }
    }

    function restoreGridScroll() {
        var scroll = getGridScroll();

        if (!scroll) {
            return;
        }

        var topField =
            document.getElementById("<%= hfGridScrollTop.ClientID %>");

        var leftField =
            document.getElementById("<%= hfGridScrollLeft.ClientID %>");

        var topValue = topField ?
            parseInt(topField.value || "0", 10) :
            0;

        var leftValue = leftField ?
            parseInt(leftField.value || "0", 10) :
            0;

        if (isNaN(topValue)) {
            topValue = 0;
        }

        if (isNaN(leftValue)) {
            leftValue = 0;
        }

        scroll.scrollTop = topValue;
        scroll.scrollLeft = leftValue;
    }

    function searchOnEnter(eventObject) {
        eventObject = eventObject || window.event;

        var keyCode =
            eventObject.keyCode || eventObject.which;

        if (keyCode === 13) {
            if (eventObject.preventDefault) {
                eventObject.preventDefault();
            }

            eventObject.returnValue = false;
            __doPostBack("<%= btnSearch.UniqueID %>", "");
            return false;
        }

        return true;
    }

    function assignOnEnter(eventObject, textBox) {
        eventObject = eventObject || window.event;

        var keyCode =
            eventObject.keyCode || eventObject.which;

        if (keyCode !== 13) {
            return true;
        }

        if (eventObject.preventDefault) {
            eventObject.preventDefault();
        }

        eventObject.returnValue = false;
        rememberGridScroll();

        var row = textBox;

        while (row && row.tagName !== "TR") {
            row = row.parentNode;
        }

        if (!row) {
            return false;
        }

        var buttons = row.getElementsByTagName("input");

        for (var i = 0; i < buttons.length; i++) {
            if (buttons[i].type === "submit" &&
                String(buttons[i].value || "") === "Assign") {

                buttons[i].click();
                break;
            }
        }

        return false;
    }

    function initializeLinkBusPage() {
        var scroll = getGridScroll();

        if (scroll) {
            scroll.onscroll = rememberGridScroll;
        }

        window.setTimeout(
            restoreGridScroll,
            80
        );
    }

    function pageLoad(sender, args) {
        initializeLinkBusPage();
    }

    if (window.addEventListener) {
        window.addEventListener(
            "load",
            initializeLinkBusPage,
            false
        );
    } else if (window.attachEvent) {
        window.attachEvent(
            "onload",
            initializeLinkBusPage
        );
    }
</script>

</body>
</html>
