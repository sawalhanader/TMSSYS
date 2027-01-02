<%@ Page Language="VB" AutoEventWireup="false" CodeFile="SmartCrewPlanner.aspx.vb" Inherits="SmartCrewPlanner" ResponseEncoding="utf-8" %>
<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml" lang="en">
<head id="Head1" runat="server">
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>Smart Crew Planner — TMS</title>
<style type="text/css">
*{box-sizing:border-box}body{font-family:'Segoe UI',Tahoma,Arial,sans-serif;color:#233044;background:#f4f6fa;margin:0}main{max-width:1480px;margin:16px auto 40px;padding:0 14px}h1{font-size:22px;color:#7f0000;margin:0 0 8px}h2{font-size:17px;margin:0 0 8px;color:#7f0000}p{line-height:1.6;margin:6px 0}.muted{color:#58667b}.card{background:#fff;border:1px solid #e1e6ed;border-radius:12px;padding:17px;margin-bottom:14px;box-shadow:0 2px 8px rgba(0,0,0,.035)}.intro,.filters,.stats,.draftHead,.depotGrid{display:flex;flex-wrap:wrap;gap:12px}.intro,.draftHead{justify-content:space-between;align-items:center}.flag{background:#f3f5f8;color:#334155;border:1px solid #d8e0e8;border-radius:8px;padding:8px 12px;font-weight:700;font-size:12px}.filters{align-items:end}.field{display:flex;flex-direction:column;gap:5px;min-width:170px}.field label{font-weight:700;font-size:12px;color:#4a5b6b}.field input,.field select{padding:9px;border-radius:8px;border:1px solid #cbd5e1;background:#fff;font:14px 'Segoe UI',Tahoma,Arial}.field input:focus,.field select:focus{outline:2px solid #94a3b8}.btn{padding:10px 17px;background:#7f0000;color:#fff;font-weight:700;border:0;border-radius:9px;cursor:pointer;min-height:40px}.btn:hover{background:#9b0000}.message{color:#991b1b;font-size:13px;font-weight:700}.stats{margin:4px 0 14px}.stat{flex:1 1 160px;background:#fff;border:1px solid #e1e6eb;border-radius:10px;padding:14px}.stat strong{display:block;color:#7f0000;font-size:24px}.stat span{font-size:12px;color:#526173}.depotGrid{margin:8px 0}.depot{flex:1 1 320px;padding:12px;border:1px solid #e0e7ee;border-radius:9px;background:#fafbfe}.depot strong{display:block;color:#7f0000;margin-bottom:7px}.depot span{font-size:12px;color:#42526b;line-height:1.5}.draft{border:1px solid #e1e6ec;border-radius:12px;background:#fff;margin:0 0 14px;overflow:hidden}.draftHead{padding:12px 14px;background:#f8fafc;border-bottom:1px solid #e1e6ec}.draftTitle{font-weight:800;color:#7f0000;font-size:14px}.draftSub{font-size:12px;color:#475569;margin-top:5px}.draftCount{border-radius:7px;background:#e9eff8;color:#263b56;padding:7px 10px;font-weight:700;font-size:13px}.tableBox{overflow:auto;width:100%}table{width:100%;border-collapse:collapse;font-size:12px;min-width:1050px}th,td{text-align:left;padding:8px;border-bottom:1px solid #ecf0f4;vertical-align:top}th{background:#fafbfd;color:#405166;font-weight:700}tbody tr:last-child td{border-bottom:0}.tinyFlag{font-size:11px;background:#fef3c7;color:#854d0e;border:1px solid #f5dc96;border-radius:5px;padding:3px 5px;display:inline-block}.empty{padding:14px;color:#475569}.review{border-left:4px solid #bf8200}.note{background:#f8fafc;border:1px solid #e5e9ef;border-radius:8px;margin:8px;padding:10px 12px;font-size:12px;line-height:1.6;color:#45546c}.explain{font-size:12px;color:#526173}.code{font-family:Consolas,monospace}@media(max-width:700px){.card{padding:12px}.field{min-width:140px;flex:1}.filters .btn{width:100%}}
.dataWarning{display:block;margin-top:8px;color:#92400e;font-size:13px;font-weight:600;line-height:1.5}.dataWarning:empty{display:none}

.prepareDraft{white-space:nowrap;text-decoration:none;font-size:12px;padding:8px 11px;min-height:32px;display:inline-flex;align-items:center}
.draftHead{justify-content:flex-start}.draftHead>div:first-child{flex:1 1 260px}
.plannerCompare{font-size:13px;line-height:1.85;padding:12px 14px;border:1px solid #cbd5e1;background:#f7fafc;border-radius:9px}.plannerCompare strong{color:#7f0000}.compareCaution{color:#92400e;font-weight:650;margin-top:7px}.stage2Note{border-left:4px solid #b45309;background:#fff7ed;color:#92400e}
</style>
<script type="text/javascript">
    function openPlannerDraft(url) {
        if (!window.confirm("Prepare this draft in a NEW movement order? The officer must review times, bus and driver, then save manually. Nothing will be saved yet.")) return false;
        var pop = window.open(url, "SmartCrewMovementOrder", "width=1400,height=900,scrollbars=yes,resizable=yes");
        if (pop) { pop.focus(); }
        else { window.location.href = url; }
        return false;
    }
</script>
<link rel="stylesheet" href="css/tms-unified.css" />
<script src="js/tms-i18n.js"></script>
</head>
<body>
<form id="form1" runat="server">
<main>
<section class="card intro tms-hide-tab-header">
  <div><h1>Smart Crew Transportation Planner</h1><p>Read-only drafts and an optional officer-style consolidation from <strong>FullRoster</strong>, with geographic locations from <strong>mobile</strong>. Creates Area-1 QAIA flight drafts with compatible ground-duty spare-seat pickups, and direct ADJ/Marka approach drafts; avoids incompatible Zarqa, Madaba and Marj Al-Hamam routes. Officers may confirm a draft to prepare, not save, a new movement order.</p></div>
  <div class="flag">PLANNER IS READ-ONLY — confirm a draft to PRE-FILL an order; only the officer can save it.</div>
</section>
<section class="card">
<div class="filters">
  <div class="field"><label for="txtDate">Roster date (dd/MM/yyyy)</label><asp:TextBox ID="txtDate" runat="server" MaxLength="10" placeholder="dd/MM/yyyy" /></div>
  <div class="field"><label for="ddlWindow">Maximum pickup-time span</label><asp:DropDownList ID="ddlWindow" runat="server">
    <asp:ListItem Value="10">10 min</asp:ListItem><asp:ListItem Value="15">15 min</asp:ListItem><asp:ListItem Value="20">20 min</asp:ListItem>
    <asp:ListItem Value="30" Selected="True">30 min</asp:ListItem><asp:ListItem Value="45">45 min</asp:ListItem>
  </asp:DropDownList></div>
  <div class="field"><label for="ddlBase">Operating area</label><asp:DropDownList ID="ddlBase" runat="server">
    <asp:ListItem Value="0" Selected="True">Both areas</asp:ListItem><asp:ListItem Value="1">Area 1 — Airport</asp:ListItem><asp:ListItem Value="2">Area 2 — City Terminal</asp:ListItem>
  </asp:DropDownList></div>
  <div class="field"><label for="ddlGroundCapacity">Ground duty bus capacity</label><asp:DropDownList ID="ddlGroundCapacity" runat="server">
    <asp:ListItem Value="6" Selected="True">6 crew (default)</asp:ListItem><asp:ListItem Value="12">12 passengers</asp:ListItem>
    <asp:ListItem Value="20">20 passengers</asp:ListItem><asp:ListItem Value="30">30 passengers</asp:ListItem>
  </asp:DropDownList></div>
  <div class="field" style="min-width:240px"><label for="chkOfficerStyle">Second-stage planning</label><asp:CheckBox ID="chkOfficerStyle" runat="server" Checked="true" Text=" Officer-style consolidation (Area 1 only)" /></div>
  <asp:Button ID="btnGenerate" runat="server" CssClass="btn" Text="Generate Read-only Drafts" OnClick="btnGenerate_Click" />
</div>
<p class="explain">Capacity above 6 for non-RJ ground duties is an officer-selected <em>planning assumption</em>; a large bus must be verified before dispatch. ADJ duties are always separate from QAIA.</p>
<asp:Label ID="lblError" runat="server" CssClass="message" EnableViewState="false" />
<asp:Label ID="lblDataWarning" runat="server" CssClass="dataWarning" EnableViewState="false" />
</section>
<asp:Panel ID="pnlResults" runat="server" Visible="false">
<div class="stats">
  <div class="stat"><strong><asp:Literal ID="litRows" runat="server" /></strong><span>FullRoster rows read</span></div>
  <div class="stat"><strong><asp:Literal ID="litCrew" runat="server" /></strong><span>Latest duties in drafts</span></div>
  <div class="stat"><strong><asp:Literal ID="litDrafts" runat="server" /></strong><span>Suggested draft groups</span></div>
  <div class="stat"><strong><asp:Literal ID="litReview" runat="server" /></strong><span>Needs review / excluded</span></div>
</div>
<section class="card"><h2>Depots and nominal fleets</h2><asp:Literal ID="litDepots" runat="server" />
  <p class="explain">Crew coordinates come first from <code>mobile.yloc</code> (latitude) and <code>mobile.xloc</code> (longitude), with GeofencePoints as fallback. QAIA/ground drafts use an 8 km same-corridor screening rule. ADJ drafts use a shared route-to-Marka detour estimate, not the 8 km home-to-home limit. These are straight-line estimates, not road travel times.</p>
</section>
<section class="card"><h2>Planning comparison</h2><asp:Literal ID="litOfficerStyle" runat="server" /><p class="explain">Turn off the second-stage option and Generate to inspect the original first-stage drafts. The comparison is read-only and never assigns buses.</p></section>
<section class="card"><h2>Proposed groups</h2><p class="muted"><asp:Literal ID="litSummary" runat="server" /></p><asp:Literal ID="litGroups" runat="server" /></section>
<section class="card review"><h2>Needs Officer Review / Excluded</h2><p class="explain">Only the newest RID per employee is considered; an older replaced duty cannot be reused. Switched duties remain eligible if their current flight is valid. Alone and deleted are excluded.</p><asp:Literal ID="litReviewRows" runat="server" /></section>
<section class="card"><div class="note">Pilot limitations: no vehicle or driver reservation, no verified road-routing times (geographic rules use straight-line estimates), no verified City Terminal departure timetable, and no ADJ depot/fleet allocation. Flight departure-to-pickup checks apply to RJ QAIA flights with a parseable <span class="code">dep HH:mm</span> time. City Terminal transfer assumes 40 minutes to QAIA; it does <strong>not</strong> include home-to-terminal road travel. All groups, including Stage 2 proposals, require officer review.</div></section>
</asp:Panel>
</main>
</form>
</body>
</html>
