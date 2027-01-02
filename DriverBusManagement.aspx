<%@ Page Language="VB" AutoEventWireup="false" CodeFile="DriverBusManagement.aspx.vb" Inherits="DriverBusManagement" %>
<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
<meta charset="utf-8" /><meta name="viewport" content="width=device-width, initial-scale=1" />
<title>TMS | Bus &amp; Driver Management</title>
<style type="text/css">
*{box-sizing:border-box}html,body{margin:0;min-height:100%;font:13px Tahoma,Arial,sans-serif;background:#f3f6fa;color:#233849}
.shell{max-width:1480px;margin:auto;padding:18px}.header{background:#1c3f60;color:white;padding:18px 22px;border-radius:12px;margin-bottom:15px}.header h1{margin:0 0 5px;font-size:20px}.header p{margin:0;color:#d4e3ef}
.tabs{display:flex;gap:6px;flex-wrap:wrap;margin-bottom:15px}.tab{padding:11px 19px;border-radius:7px;border:1px solid #bbcbd7;background:#fff;color:#234661;font-weight:bold;text-decoration:none}.tab.active{background:#1e547d;color:white;border-color:#1e547d}
.card{background:#fff;border:1px solid #d7e1e9;border-radius:11px;box-shadow:0 3px 13px rgba(15,38,65,.05);padding:18px;margin-bottom:15px}.card h2{font-size:15px;color:#1d4666;margin:0 0 15px}.layout{display:block}.layout > .card{width:100%}
.field{margin-bottom:13px}.field label{display:block;font-weight:bold;color:#405b71;margin-bottom:6px}.input,.select{width:100%;height:38px;border:1px solid #b7c8d5;border-radius:7px;padding:7px 10px;background:white;font:13px Tahoma,Arial;color:#243949}.input:focus,.select:focus{outline:2px solid #c4e2f5;border-color:#2780b1}.help{font-size:11px;color:#62788b;line-height:1.6;margin-top:5px}.buttons{display:flex;gap:8px;flex-wrap:wrap;margin-top:12px}.btn{height:37px;padding:0 14px;border:1px solid transparent;border-radius:7px;font:bold 12px Tahoma,Arial;cursor:pointer}.primary{color:white;background:#1f587f}.secondary{background:#edf3f7;border-color:#c6d5df;color:#204560}.danger{background:#b33934;color:white}.message{display:block;margin-bottom:14px;padding:11px;border-radius:7px;font-weight:bold}.success{background:#e9f7ee;border:1px solid #9fceb0;color:#24653a}.error{background:#fff0ef;border:1px solid #e1aaa7;color:#a12424}
.search{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:12px}.search .input{flex:1;min-width:160px}.tablewrap{overflow:auto;max-height:580px;border:1px solid #d7e2ea;border-radius:8px}.grid{width:100%;min-width:630px;border-collapse:collapse}.grid th{padding:11px;background:#214968;color:#fff;text-align:left;position:sticky;top:0;z-index:1;white-space:nowrap}.grid td{padding:10px;border-bottom:1px solid #e3eaf0}.grid tr:nth-child(even){background:#f8fafc}.grid tr:hover{background:#ecf5fa}.link{color:#17699d;text-decoration:none;font-weight:bold;margin-right:12px;white-space:nowrap}.link:hover{text-decoration:underline}.link.delete{color:#ad3431}.modal-overlay{position:fixed;inset:0;z-index:12000;background:rgba(13,34,53,.64);display:flex;align-items:center;justify-content:center;padding:20px;overflow:auto}.modal-dialog{position:relative;width:100%;max-width:600px;max-height:calc(100vh - 40px);overflow-y:auto;padding:27px 28px;background:#fff;border-radius:15px;box-shadow:0 18px 60px rgba(0,0,0,.28)}.modal-dialog h2{font-size:20px;margin:0 0 6px;color:#1c4669}.modal-description{font-size:12px;color:#6b7e8e;margin-bottom:23px;line-height:1.6}.modal-close{position:absolute;right:17px;top:14px;width:32px;height:32px;padding:0;border:1px solid #d2dfe8;border-radius:7px;background:#f4f8fb;color:#294c65;font:700 16px Tahoma,Arial,sans-serif;text-align:center;cursor:pointer}.modal-close:hover{background:#e5eef5;border-color:#a9bdcc}.modal-actions{border-top:1px solid #e3eaf0;margin-top:18px;padding-top:16px;display:flex;justify-content:flex-end;gap:8px}.modal-actions .btn{min-width:118px}.modal-alert{margin:0 0 14px;color:#a12424;font-weight:bold}.add-trigger{margin-left:auto}.card-title-row{display:flex;align-items:center;gap:14px;justify-content:space-between;flex-wrap:wrap;margin-bottom:15px}.card-title-row h2{margin:0}.pill{font-size:11px;background:#e8f2f8;color:#315a75;padding:4px 8px;border-radius:20px}.grid{min-width:490px}.grid td{padding:12px 13px}.grid th{padding:13px}.header{padding:20px 23px}.tab{padding:10px 18px}.search{margin:0 0 14px}.tablewrap{max-height:calc(100vh - 310px);min-height:340px}.edit h3{margin:0 0 14px;color:#225579}.cols{display:grid;grid-template-columns:1fr 1fr;gap:12px}.muted{color:#81919e}.counter{color:#60788b;font-size:12px}.locatorrow{display:flex;gap:8px}.locatorrow .input{flex:1}
@media(max-width:1000px){.layout{display:block}}@media(max-width:620px){.shell{padding:9px}.cols{grid-template-columns:1fr}.search .input{min-width:100%}.locatorrow{flex-wrap:wrap}}
.assignment-bar{display:flex;align-items:center;justify-content:flex-end;gap:12px;flex-wrap:wrap;background:#fff;border:1px solid #dbe3eb;border-radius:10px;padding:12px 16px;margin-bottom:13px}.assignment-bar strong{color:#214e70}.assignment-bar .date-input{width:140px;min-width:140px;text-align:center}.assignment-bar .help{margin-top:2px}
</style>
<script type="text/javascript">
function confirmRecordDelete(){return confirm('Delete this selected record? This action cannot be undone.');}
function searchEnter(e){e=e||window.event;if((e.which||e.keyCode)===13){if(e.preventDefault)e.preventDefault();__doPostBack('<%= btnSearch.UniqueID %>','');return false;}return true;}
</script>
<link rel="stylesheet" href="css/tms-unified.css" />
<script src="js/tms-i18n.js"></script>
</head>
<body><form id="form1" runat="server"><div class="shell">
<header class="header tms-hide-tab-header"><h1>Bus &amp; Driver Management</h1><p>Manage buses and GPS locators in one tab, and driver records in a separate tab.</p></header>
<asp:Label ID="lblMsg" runat="server" Visible="false" />
<div class="tabs">
<asp:LinkButton ID="lnkBuses" runat="server" Text="Bus Management" CssClass="tab" OnClick="lnkBuses_Click" CausesValidation="false" />
<asp:LinkButton ID="lnkDrivers" runat="server" Text="Driver Management" CssClass="tab" OnClick="lnkDrivers_Click" CausesValidation="false" />

</div>
<asp:Panel ID="pnlGPS" runat="server" Visible="false" CssClass="card"><h2>Fleet-Wide GPS Locator (reserved key 9999)</h2><div class="locatorrow"><asp:TextBox ID="txtGlobalLocator" runat="server" CssClass="input" placeholder="https://..." /><asp:Button ID="btnSaveGlobalLocator" runat="server" CssClass="btn primary" Text="Save Locator" OnClick="btnSaveGlobalLocator_Click" /><asp:HyperLink ID="lnkGlobalLocator" runat="server" CssClass="btn secondary" Text="Open Locator" Target="_blank" Visible="false" /></div><p class="help">Only administrators can view or edit GPS locator links.</p></asp:Panel>
<div class="assignment-bar"><div><strong>Office Assignment Date</strong><div class="help">Calculated from FullRoster crew assignments. Database assignments are not changed.</div></div><asp:TextBox ID="txtAssignmentDate" runat="server" CssClass="input date-input" MaxLength="10" placeholder="dd/MM/yyyy" AutoPostBack="true" OnTextChanged="txtAssignmentDate_TextChanged" /><asp:Button ID="btnRefreshOffices" runat="server" Text="Refresh Offices" CssClass="btn secondary" OnClick="txtAssignmentDate_TextChanged" CausesValidation="false" /></div>
<div class="layout">
<asp:Panel ID="pnlAdd" runat="server" CssClass="modal-overlay" Visible="false" role="dialog" aria-modal="true">
<div class="modal-dialog">
<asp:Button ID="btnCancelAddTop" runat="server" CssClass="modal-close" Text="X" ToolTip="Close" CausesValidation="false" OnClick="btnCancelAdd_Click" />
<h2><asp:Label ID="lblAddTitle" runat="server" Text="Add New Bus" /></h2>
<div class="modal-description">Enter bus details and, if authorized, the individual GPS locator. Driver details are managed separately.</div>
<asp:Label ID="lblAddError" runat="server" CssClass="modal-alert" Visible="false" />
<asp:Panel ID="pnlBusAdd" runat="server">
<div class="field"><label>Bus Plate</label><asp:TextBox ID="txtBus" runat="server" CssClass="input" MaxLength="20" placeholder="56-30088" /></div>
<div class="field"><label>Bus Number (last 3 digits)</label><asp:TextBox ID="txtBuss" runat="server" CssClass="input" MaxLength="3" placeholder="088" /><div class="help">Stored as an integer in dbo.Bus.Buss. Leading zero is displayed in the form.</div></div>
<asp:Panel ID="pnlMobileAccountAdd" runat="server" Visible="false"><div class="field"><label>Mobile Account (separate from assigned driver)</label><asp:DropDownList ID="ddlMobileAccountAdd" runat="server" CssClass="select" /><div class="help">This account is linked independently of the bus's normal Driver assignment. Only administrators can change this link.</div></div></asp:Panel>

<div class="field"><label>Bus Mobile Number</label><asp:TextBox ID="txtBusMobile" runat="server" CssClass="input" MaxLength="10" placeholder="0771070768" /><div class="help">Optional. Enter 10 digits beginning with 07, or 9 digits beginning with 7; the 9-digit format is stored with the leading 0.</div></div>
<asp:Panel ID="pnlBusLocatorAdd" runat="server" Visible="false"><div class="field"><label>Bus GPS Locator URL (Admin)</label><asp:TextBox ID="txtBusLocator" runat="server" CssClass="input" placeholder="https://..." /></div></asp:Panel>
</asp:Panel>
<asp:Panel ID="pnlDriverAdd" runat="server" Visible="false">
<div class="field"><label>Driver Name</label><asp:TextBox ID="txtDriver" runat="server" CssClass="input" MaxLength="100" /></div>
<div class="field"><label>Area (optional)</label><asp:DropDownList ID="ddlArea" runat="server" CssClass="select"><asp:ListItem Text="Select office (optional)" Value="" /><asp:ListItem Text="City Terminal Office" Value="1" /><asp:ListItem Text="Airport Office" Value="2" /><asp:ListItem Text="Other / legacy area (3)" Value="3" /></asp:DropDownList></div>
<div class="help">New drivers are created without a bus assignment. Existing combined records are preserved.</div>
</asp:Panel>
<div class="modal-actions"><asp:Button ID="btnCancelAdd" runat="server" Text="Cancel" CssClass="btn secondary" CausesValidation="false" OnClick="btnCancelAdd_Click" /><asp:Button ID="btnAdd" runat="server" CssClass="btn primary" Text="Add Bus" OnClick="btnAdd_Click" /></div>
</div></asp:Panel>
<section class="card"><div class="card-title-row"><h2><asp:Label ID="lblListTitle" runat="server" Text="Bus Records" /> <span class="counter">(<asp:Label ID="lblCount" runat="server" Text="0" /> results)</span></h2><asp:Button ID="btnShowAdd" runat="server" CssClass="btn primary add-trigger" Text="+ Add New Bus" CausesValidation="false" OnClick="btnShowAdd_Click" /></div>
<div class="search"><asp:TextBox ID="txtSearch" runat="server" CssClass="input" placeholder="Search by bus plate or bus number" onkeydown="return searchEnter(event);" /><asp:Button ID="btnSearch" runat="server" CssClass="btn primary" Text="Search" OnClick="btnSearch_Click" /><asp:Button ID="btnClearSearch" runat="server" CssClass="btn secondary" Text="Show All" OnClick="btnClearSearch_Click" /></div>
<div class="tablewrap"><asp:GridView ID="gvRecords" runat="server" AutoGenerateColumns="false" DataKeyNames="tdid" CssClass="grid" GridLines="None" EmptyDataText="No records found" OnRowCommand="gvRecords_RowCommand" OnRowDataBound="gvRecords_RowDataBound"><Columns>
<asp:BoundField DataField="Bus" HeaderText="Bus Plate" />
<asp:BoundField DataField="BusNoDisplay" HeaderText="Bus No." />
<asp:BoundField DataField="Driver" HeaderText="Driver Name" />
<asp:BoundField DataField="MobileDriverAccount" HeaderText="Mobile Account" />
<asp:TemplateField HeaderText="Assigned Office"><ItemTemplate><asp:Label ID="lblAssignedOffice" runat="server" Text='<%# Eval("AreaDisplay") %>' ToolTip='<%# Eval("OfficeDetails") %>' /></ItemTemplate></asp:TemplateField>
<asp:BoundField DataField="MobileNumber" HeaderText="Bus Mobile" />
<asp:TemplateField HeaderText="Actions"><ItemTemplate>
<asp:LinkButton ID="lnkEdit" runat="server" Text="Edit" CssClass="link" CommandName="EditRecord" CommandArgument='<%# Eval("tdid") %>' CausesValidation="false" />
<asp:LinkButton ID="lnkDelete" runat="server" Text="Delete" CssClass="link delete" CommandName="DeleteRecord" CommandArgument='<%# Eval("tdid") %>' CausesValidation="false" OnClientClick="return confirmRecordDelete();" />
</ItemTemplate></asp:TemplateField>
</Columns></asp:GridView></div>
<asp:Panel ID="pnlEdit" runat="server" CssClass="modal-overlay" Visible="false" role="dialog" aria-modal="true"><div class="modal-dialog">
<asp:Button ID="btnCancelEditTop" runat="server" Text="X" ToolTip="Close" CssClass="modal-close" CausesValidation="false" OnClick="btnCancelEdit_Click" />
<h2>Edit <asp:Label ID="lblEditEntity" runat="server" Text="Bus" /></h2><asp:Label ID="lblEditRow" runat="server" Visible="false" />
<div class="modal-description">Update this record without changing information belonging to the other management tab.</div>
<asp:Label ID="lblEditError" runat="server" CssClass="modal-alert" Visible="false" />
<asp:HiddenField ID="hfEditID" runat="server" />
<asp:Panel ID="pnlEditBus" runat="server"><div class="cols"><div class="field"><label>Bus Plate</label><asp:TextBox ID="txtEditBus" runat="server" CssClass="input" MaxLength="20" /></div><div class="field"><label>Bus Number</label><asp:TextBox ID="txtEditBuss" runat="server" CssClass="input" MaxLength="3" /></div></div><asp:Panel ID="pnlMobileAccountEdit" runat="server" Visible="false"><div class="field"><label>Mobile Account (separate from assigned driver)</label><asp:DropDownList ID="ddlMobileAccountEdit" runat="server" CssClass="select" /><div class="help">Changing this link does not change the bus's normal Driver assignment. Each mobile driver account can be linked to one bus.</div></div></asp:Panel><div class="field"><label>Bus Mobile Number</label><asp:TextBox ID="txtEditBusMobile" runat="server" CssClass="input" MaxLength="10" placeholder="0771070768" /><div class="help">Optional. Enter 10 digits beginning with 07, or 9 digits beginning with 7; the 9-digit format is stored with the leading 0.</div></div><asp:Panel ID="pnlEditLocator" runat="server" Visible="false"><div class="field"><label>Bus GPS Locator URL (Admin)</label><asp:TextBox ID="txtEditLocator" runat="server" CssClass="input" /></div></asp:Panel></asp:Panel>
<asp:Panel ID="pnlEditDriver" runat="server" Visible="false"><div class="field"><label>Driver Name</label><asp:TextBox ID="txtEditDriver" runat="server" CssClass="input" MaxLength="100" /></div><div class="field"><label>Area (optional)</label><asp:DropDownList ID="ddlEditArea" runat="server" CssClass="select"><asp:ListItem Text="Not assigned" Value="" /><asp:ListItem Text="City Terminal Office" Value="1" /><asp:ListItem Text="Airport Office" Value="2" /><asp:ListItem Text="Other / legacy area (3)" Value="3" /></asp:DropDownList></div><div class="help">For legacy bus-and-driver rows, editing a driver does not change bus information.</div></asp:Panel>
<div class="modal-actions"><asp:Button ID="btnCancelEdit" runat="server" Text="Cancel" CssClass="btn secondary" CausesValidation="false" OnClick="btnCancelEdit_Click" /><asp:Button ID="btnSaveEdit" runat="server" Text="Save Changes" CssClass="btn primary" OnClick="btnSaveEdit_Click" /></div>
</div></asp:Panel>
</section></div>
</div></form></body></html>
