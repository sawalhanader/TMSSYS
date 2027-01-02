<%@ Page Language="VB" AutoEventWireup="false" CodeFile="CityTerminalRegistration.aspx.vb" Inherits="CityTerminalRegistration" %>
<!DOCTYPE html>
<html><head id="Head1" runat="server"><meta charset="utf-8" /><meta name="viewport" content="width=device-width, initial-scale=1" /><title>City Terminal Crew Registration</title>
<style>body{font-family:Segoe UI,Tahoma,Arial;background:#f4f6f9;margin:0;color:#243041}.wrap{max-width:1250px;margin:24px auto;padding:16px}.panel{background:white;border:1px solid #e0e5ee;border-radius:12px;padding:22px}h2{color:#7e1020;margin-top:0}.tools{display:flex;gap:12px;align-items:end;flex-wrap:wrap;margin-bottom:18px}.tools label{display:block;font-size:12px;margin-bottom:6px}.input{padding:9px;border:1px solid #ccd4e0;border-radius:6px}.btn{border:0;padding:10px 18px;border-radius:6px;background:#861326;color:white;cursor:pointer}.btn.alt{background:#334b66}.tbl{border-collapse:collapse;width:100%}.tbl th{background:#f1f3f7;text-align:left;padding:10px}.tbl td{padding:9px;border-bottom:1px solid #e3e6ec}.msg{display:block;padding:8px;margin:8px 0;color:#7e1020}.meta{color:#5c6d7c;font-size:13px;margin-bottom:15px}.scroll{overflow:auto}.manual-entry{border:1px solid #cfdae4;background:#f7fafc;border-radius:8px;padding:12px 14px;margin-bottom:16px}.manual-hint{font-size:12px;color:#5c6d7c;margin-left:14px}

.pending-heading{margin:13px 0 8px;font-size:16px;color:#7e1020;font-weight:700}
.registration-totals{font-size:12px;color:#54677a;margin:5px 0 14px}
.assigned-history{border:1px solid #cfd7df;border-radius:9px;margin-top:23px;background:#fff;overflow:hidden}
.assigned-history>summary{padding:13px 16px;background:#eef2f6;font-weight:bold;color:#25445e;cursor:pointer;user-select:none}
.assigned-history[open]>summary{border-bottom:1px solid #dae1e8}
.history-content{padding:14px}
.order-history-item{border:1px solid #dbe2e9;border-radius:7px;margin-bottom:11px;overflow:hidden}
.order-history-heading{display:flex;align-items:center;justify-content:space-between;gap:15px;flex-wrap:wrap;padding:10px 14px;background:#f6f8fa}
.order-link{color:#07569c;text-decoration:underline;font-weight:bold}
.order-link:hover{color:#8b1023}
.order-history-heading .count{color:#607185;font-size:12px}
.order-history-item .tbl th{background:#eef2f5}
</style>
<script>    setTimeout(function () { if (!document.hidden) { window.location.href = window.location.pathname + window.location.search; } }, 300000);</script>
<script type="text/javascript">
    // Submit only the movement-order creation request to a separate browser window.
    // The current City Terminal tab stays open in TMS.
    var cityTerminalOrderPopup = null;
    var cityTerminalOrderWatch = null;
    function notifyTmsTabCounts() { try { if (window.parent && window.parent !== window) window.parent.postMessage('RJ_TMS_NOTIFICATION_REFRESH', window.location.protocol + '//' + window.location.host); } catch (e) { } }
    // Update the TMS tab badge whenever the registration date is changed.
    window.addEventListener('load', function () {
        var dateBox = document.getElementById('<%= txtDate.ClientID %>');
        if (dateBox) {
            dateBox.addEventListener('change', notifyTmsTabCounts, false);
            dateBox.addEventListener('blur', notifyTmsTabCounts, false);
        }
        notifyTmsTabCounts();
    }, false);

    // Existing orders open in the established AmendMovementOrder page (not order.aspx).
    // Keep the registration tab open and refresh assignment status when editing closes.
    var cityTerminalAmendPopup = null;
    var cityTerminalAmendWatcher = null;
    function openCityTerminalAmendPopup(anchor) {
        var url = anchor.href;
        var popup = window.open(url, 'RJCityTerminalAmendMovementOrder',
        'width=1330,height=890,left=60,top=35,resizable=yes,scrollbars=yes');
        if (!popup) {
            // The normal hyperlink with target=_blank is a fallback when popups are blocked.
            return true;
        }
        cityTerminalAmendPopup = popup;
        popup.focus();
        if (cityTerminalAmendWatcher) window.clearInterval(cityTerminalAmendWatcher);
        cityTerminalAmendWatcher = window.setInterval(function () {
            if (!cityTerminalAmendPopup || cityTerminalAmendPopup.closed) {
                window.clearInterval(cityTerminalAmendWatcher);
                cityTerminalAmendWatcher = null;
                cityTerminalAmendPopup = null;
                var refresh = document.getElementById('<%= btnRefresh.ClientID %>');
                if (refresh) refresh.click();
            }
        }, 1200);
        return false;
    }

    function openCityTerminalOrderPopup(button) {
        var list = document.getElementById('<%= gvCrew.ClientID %>');
        var chosen = 0;
        if (list) {
            var boxes = list.getElementsByTagName('input');
            for (var i = 0; i < boxes.length; i++) {
                if (boxes[i].type === 'checkbox' && boxes[i].checked && !boxes[i].disabled) chosen++;
            }
        }
        if (chosen === 0) {
            alert('Please select at least one crew member.');
            return false;
        }
        if (chosen > 10) {
            alert('A movement order supports a maximum of 10 drop-off crew.');
            return false;
        }
        if (cityTerminalOrderPopup && !cityTerminalOrderPopup.closed) {
            cityTerminalOrderPopup.focus();
            alert('The movement order window is already open. Please finish or close it before preparing another order.');
            return false;
        }
        var popupName = 'RJCityTerminalMovementOrder';
        var features = 'width=1250,height=850,left=70,top=50,resizable=yes,scrollbars=yes';
        var popup = window.open('', popupName, features);
        if (!popup) {
            alert('Please allow pop-up windows for this TMS website.');
            return false;
        }
        cityTerminalOrderPopup = popup;
        popup.focus();

        // Post the selected crew to this page's existing btnTransfer_Click handler.
        // Its server-side redirect to order.aspx then occurs ONLY in the popup.
        var form = button.form;
        if (!form) { popup.close(); return false; }
        var originalTarget = form.target;
        form.target = popupName;
        window.setTimeout(function () { form.target = originalTarget; }, 0);

        // Once the order window is closed, reload assignments and order numbers.
        if (cityTerminalOrderWatch) window.clearInterval(cityTerminalOrderWatch);
        cityTerminalOrderWatch = window.setInterval(function () {
            if (!cityTerminalOrderPopup || cityTerminalOrderPopup.closed) {
                window.clearInterval(cityTerminalOrderWatch);
                cityTerminalOrderWatch = null;
                cityTerminalOrderPopup = null;
                var refresh = document.getElementById('<%= btnRefresh.ClientID %>');
                if (refresh) refresh.click();
            }
        }, 1200);
        return true;
    }
</script>
<link rel="stylesheet" href="css/tms-unified.css" />
<script src="js/tms-i18n.js"></script>
</head><body><form id="form1" runat="server"><div class="wrap"><div class="panel">
<div class="tms-hide-tab-header"><h2>City Terminal | Crew Drop-Off Registration</h2><div class="meta">Microsoft Forms registrations. Local Excel sync may lag up to 5 minutes.</div></div>
<div class="tools"><div><label>Date (dd/MM/yyyy)</label><asp:TextBox ID="txtDate" runat="server" CssClass="input" Width="130" /></div><div><label>Employee ID / name</label><asp:TextBox ID="txtSearch" runat="server" CssClass="input" /></div><asp:Button ID="btnRefresh" runat="server" Text="Refresh" CssClass="btn alt" OnClick="btnRefresh_Click" /><asp:Button ID="btnTransfer" runat="server" Text="Prepare Movement Order (max 10)" CssClass="btn" OnClientClick="return openCityTerminalOrderPopup(this);" OnClick="btnTransfer_Click" /></div>
<div class="manual-entry">
<strong>Add crew manually</strong><span class="manual-hint">Enter the employee ID. The name and home address are retrieved from the TMS crew database.</span>
<div class="tools" style="margin-top:9px;margin-bottom:0"><div><label>Employee ID</label><asp:TextBox ID="txtManualCrewID" runat="server" CssClass="input" MaxLength="50" Width="155" /></div>
<asp:Button ID="btnAddCrew" runat="server" Text="Add Crew" CssClass="btn alt" OnClick="btnAddCrew_Click" /></div>
</div>
<asp:Label ID="lblInfo" runat="server" CssClass="meta"/><asp:Label ID="lblMessage" runat="server" CssClass="msg" />
<div class="pending-heading">Pending Registrations</div>
<div class="scroll"><asp:GridView ID="gvCrew" runat="server" AutoGenerateColumns="false" CssClass="tbl" GridLines="None" DataKeyNames="ResponseId" EmptyDataText="No pending crew for the selected date."><Columns>
<asp:TemplateField HeaderText="Select"><ItemTemplate><asp:CheckBox ID="chkSelect" runat="server" Enabled='<%# Convert.ToBoolean(Eval("ValidCrew")) %>' /></ItemTemplate></asp:TemplateField>
<asp:BoundField DataField="RegisteredAt" HeaderText="Registration Time" DataFormatString="{0:dd/MM/yyyy HH:mm}" HtmlEncode="false"/>
<asp:BoundField DataField="Source" HeaderText="Source"/><asp:BoundField DataField="CrewID" HeaderText="Employee ID"/><asp:BoundField DataField="CrewName" HeaderText="Crew Name"/><asp:BoundField DataField="Address" HeaderText="Home Address"/><asp:BoundField DataField="Status" HeaderText="Status"/>
</Columns></asp:GridView></div>
<details class="assigned-history">
<summary>Assigned Order History (<asp:Label ID="lblAssignedCount" runat="server" Text="0" /> crew) — click to expand</summary>
<div class="history-content">
<asp:Repeater ID="rptOrderHistory" runat="server" OnItemDataBound="rptOrderHistory_ItemDataBound">
<ItemTemplate>
<div class="order-history-item">
<div class="order-history-heading">
<div><strong>Movement Order #</strong> <asp:HyperLink ID="lnkAmendOrder" runat="server"
    CssClass="order-link" NavigateUrl='<%# Eval("EditUrl") %>'
    Text='<%# Eval("OrderNumber") %>' Target="_blank"
    onclick="return openCityTerminalAmendPopup(this);" />
    <span class="count"> — <%# Eval("CrewCount") %> crew</span></div>
<div><asp:HyperLink ID="lnkOpenAmend" runat="server" CssClass="order-link"
    NavigateUrl='<%# Eval("EditUrl") %>' Text="Open / Amend Order"
    Target="_blank" onclick="return openCityTerminalAmendPopup(this);" /></div>
</div>
<div class="scroll"><asp:GridView ID="gvAssignedCrew" runat="server" AutoGenerateColumns="false" CssClass="tbl" GridLines="None"><Columns>
<asp:BoundField DataField="RegisteredAt" HeaderText="Registration Time" DataFormatString="{0:dd/MM/yyyy HH:mm}" HtmlEncode="false" />
<asp:BoundField DataField="Source" HeaderText="Source" />
<asp:BoundField DataField="CrewID" HeaderText="Employee ID" />
<asp:BoundField DataField="CrewName" HeaderText="Crew Name" />
<asp:BoundField DataField="Address" HeaderText="Home Address" />
<asp:BoundField DataField="Status" HeaderText="Status" />
</Columns></asp:GridView></div>
</div>
</ItemTemplate>
</asp:Repeater>
<asp:Label ID="lblNoAssigned" runat="server" CssClass="meta" Text="No assigned orders for this date." />
</div>
</details>
</div></div></form></body></html>

