<%@ Page CompilerOptions="/r:/site/bin_dotnet/mscorlib.dll /r:/site/bin_dotnet/netstandard.dll" Language="VB" AutoEventWireup="false" CodeFile="rosterwebAPP.aspx.vb" Inherits="rosterwebAPP" %>
<!DOCTYPE html>
<html dir="ltr">
<head id="Head1" runat="server">
    <meta charset="utf-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <title>Create Roster</title>
    <style>
        :root{--bg:#f5f7fb;--card:#fff;--text:#0f172a;--muted:#64748b;--border:#e5e7eb;--brand:#0b3a3f;--brand2:#7f0000;--warn:#b00020;--ok:#0b7a2a;--shadow:0 12px 30px rgba(15,23,42,.08);--radius:18px}
        *{box-sizing:border-box}
        body{margin:0;color:var(--text);font-family:"Segoe UI",Tahoma,Arial,sans-serif;background:radial-gradient(800px 350px at 20% 0%,rgba(255,107,107,.12) 0%,rgba(255,107,107,0) 55%),radial-gradient(800px 350px at 80% 0%,rgba(11,58,63,.12) 0%,rgba(11,58,63,0) 55%),linear-gradient(135deg,rgba(15,23,42,.05) 0%,rgba(15,23,42,0) 60%),var(--bg);background-attachment:fixed}
        body::before{content:"";position:fixed;inset:0;pointer-events:none;z-index:0;opacity:.06;background-image:repeating-linear-gradient(0deg,rgba(15,23,42,1) 0,rgba(15,23,42,1) 1px,transparent 1px,transparent 34px),repeating-linear-gradient(90deg,rgba(15,23,42,1) 0,rgba(15,23,42,1) 1px,transparent 1px,transparent 34px)}
        .wrap,.card{position:relative;z-index:1}.wrap{max-width:1200px;margin:22px auto;padding:0 14px 28px}
        .topbar{display:flex;justify-content:space-between;align-items:flex-end;gap:14px;margin-bottom:14px}.title h1{margin:0;font-size:22px;font-weight:900;color:var(--brand2)}.title .sub{margin-top:6px;font-size:12.5px;color:var(--muted)}
        .card{background:var(--card);border:1px solid var(--border);border-radius:var(--radius);box-shadow:var(--shadow);padding:18px;margin-bottom:16px}.grid{display:grid;grid-template-columns:1fr 1fr;gap:14px}
        @media(max-width:860px){.grid{grid-template-columns:1fr}.topbar{align-items:flex-start;flex-direction:column}.full-width{grid-column:auto!important}}
        .field{border:1px solid var(--border);border-radius:14px;padding:12px 12px 10px;background:linear-gradient(180deg,#fff 0%,#fbfcff 100%)}.label{display:flex;justify-content:space-between;align-items:center;gap:10px;margin-bottom:8px}.label .name{font-size:12px;font-weight:900;color:#ff6b6b;letter-spacing:.6px;text-transform:uppercase}.label .hint{font-size:12px;color:var(--muted);white-space:nowrap}
        input[type=file]{width:100%;padding:9px 10px;border-radius:12px;border:1px solid var(--border);background:#fff;outline:none}input[type=file]::-webkit-file-upload-button{border:0;border-radius:10px;padding:8px 12px;margin-right:10px;background:#eef2ff;color:#1f2937;font-weight:800;cursor:pointer}
        .tzbox{display:flex;gap:16px;align-items:center;padding:10px 12px;border:1px dashed #cbd5e1;border-radius:14px;background:#fbfdff}.tzbox label{font-weight:800;color:#334155;font-size:13px}
        .actions{display:flex;gap:10px;flex-wrap:wrap;justify-content:flex-end;margin-top:14px}.btn{background:var(--brand);color:#fff;border:none;padding:10px 16px;border-radius:14px;font-weight:900;letter-spacing:.3px;cursor:pointer;box-shadow:0 10px 18px rgba(11,58,63,.18)}.btn:hover{opacity:.92}.btn:disabled{opacity:.55;cursor:not-allowed}.btn-secondary{background:#fff!important;color:var(--brand)!important;border:2px solid var(--brand)!important;box-shadow:none!important}
        .msg{margin-top:14px;display:flex;gap:12px;align-items:flex-start;justify-content:space-between;flex-wrap:wrap;padding:12px 14px;border-radius:14px;border:1px solid var(--border);background:#fbfbff}.tiny,.foot{font-size:12px;color:var(--muted)}.foot{margin-top:10px}
        .preview-top{display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:12px}.preview-top h2{margin:0;color:var(--brand2);font-size:18px}.preview-count{font-size:13px;font-weight:700;color:var(--brand)}
        .grid-scroll{width:100%;overflow-x:auto;border:1px solid var(--border);border-radius:12px}.roster-grid{width:100%;min-width:1030px;border-collapse:collapse;font-size:13px}.roster-grid th{background:#0b3a3f;color:#fff;text-align:left;padding:11px 9px;white-space:nowrap;position:sticky;top:0}.roster-grid td{padding:8px 9px;border-bottom:1px solid #e9edf3;vertical-align:top}.roster-grid tr:nth-child(even) td{background:#f8fafc}.roster-grid tr:hover td{background:#edf7f5}.roster-grid td:nth-child(1),.roster-grid td:nth-child(2),.roster-grid td:nth-child(4),.roster-grid td:nth-child(5),.roster-grid td:nth-child(6){white-space:nowrap}.roster-grid .pager td{background:#fff!important;text-align:center;padding:14px}.roster-grid .pager a,.roster-grid .pager span{display:inline-block;margin:2px;padding:6px 9px;border:1px solid var(--border);border-radius:6px;text-decoration:none}.roster-grid .pager span{background:var(--brand);color:#fff}
    </style>
<script type="text/javascript">
    function clearRosterPreviewAfterDownload() {
        var preview = document.getElementById('<%= pnlRosterPreview.ClientID %>');
        if (preview) { preview.style.display = 'none'; }
    }
    </script>
<link rel="stylesheet" href="css/tms-unified.css" />
<script src="js/tms-i18n.js"></script>
</head>
<body>
<form id="form1" runat="server">
<div class="wrap">
    <div class="topbar tms-hide-tab-header"><div class="title"><h1>Create Roster</h1><div class="sub">Choose one of the two roster methods below. Each RUN button works independently.</div></div></div>
    <div class="card" style="border-left:5px solid #0b3a3f;">
        <h2 style="margin:0 0 5px;color:#0b3a3f;font-size:19px;">Option 1: Original Transportation Roster</h2>
        <div class="foot" style="margin:0 0 14px;">Uses the existing Roster Excel and daily Fleet / Aircraft text files. Original processing remains unchanged.</div>
        <div class="grid">
            <div class="field"><div class="label"><div class="name">FLEET (Text)</div><div class="hint">Upload .txt</div></div><asp:FileUpload ID="fuFleet" runat="server" /></div>
            <div class="field"><div class="label"><div class="name">AIRCRAFT (Text)</div><div class="hint">Upload .txt</div></div><asp:FileUpload ID="fuAircraft" runat="server" /></div>
            <div class="field full-width" style="grid-column:1/-1;"><div class="label"><div class="name">ROSTER (Excel)</div><div class="hint">Upload .xlsx</div></div><asp:FileUpload ID="fuRoster" runat="server" /><div style="margin-top:8px;padding:9px 12px;border:1px solid #f2c178;border-radius:10px;background:#fff8e8;color:#92400e;font-size:13px;font-weight:700;">Important: The uploaded Roster Excel times must be in UTC. The system converts them to Jordan local time (UTC+3).</div></div>
        </div>
        <div class="actions"><asp:Button ID="btnRun" runat="server" CssClass="btn" Text="RUN Original Roster" /></div>
    </div>
    <div class="card" style="border-left:5px solid #7f0000;background:#fffdfd;">
        <h2 style="margin:0 0 5px;color:#7f0000;font-size:19px;">Option 2: All Crew Duties (TEST)</h2>
        <div class="foot" style="margin:0 0 14px;">Upload the separate Duty Sheet covering all crew duties. This creates a separate test roster and does not merge with Option 1.</div>
        <div class="field"><div class="label"><div class="name">ALL CREW DUTIES (Excel)</div><div class="hint">Upload .xlsx</div></div><asp:FileUpload ID="fuAllDuties" runat="server" />
            <div style="margin-top:12px;padding:12px;border:1px solid #cbd5e1;border-radius:10px;background:#f8fafc;">
                <div style="font-weight:700;margin-bottom:8px;">Time in uploaded All Crew Duties report</div>
                <asp:RadioButton ID="rbDutiesLocal" runat="server" GroupName="dutiesTimeMode" Text=" LOCAL TIME (Jordan)" Checked="true" />
                &nbsp;&nbsp;&nbsp;
                <asp:RadioButton ID="rbDutiesUTC" runat="server" GroupName="dutiesTimeMode" Text=" UTC (+3 hours to Jordan time)" />
                <div style="margin-top:7px;color:#64748b;font-size:12px;">Select the timezone of the uploaded duty sheet before clicking RUN. Pickup rules always use Jordan local time.</div>
            </div></div>
        <div class="actions"><asp:Button ID="btnRunAllDuties" runat="server" CssClass="btn" Text="RUN All Crew Duties (Test)" style="background:#7f0000;" /></div>
    </div>
    <div class="card">
        <div class="field"><div class="label"><div class="name">Timezone</div><div class="hint">Jordan local time (UTC+3)</div></div><div class="tzbox"><asp:RadioButton ID="rbGMT3" runat="server" GroupName="tz" Text=" GMT+3 " Checked="true" /><asp:RadioButton ID="rbGMT2" runat="server" GroupName="tz" Text=" GMT+2 " /></div></div>
        <div class="actions"><asp:Button ID="btnClear" runat="server" CssClass="btn btn-secondary" Text="CLEAR" CausesValidation="false" /><asp:Button ID="btnDownload" runat="server" CssClass="btn" Text="Download Output" Enabled="false" CausesValidation="false" OnClientClick="clearRosterPreviewAfterDownload();" /></div>
        <div class="msg"><div><asp:Label ID="lblMsg" runat="server" /><div class="foot">The preview and download show the most recently generated roster.</div></div></div>
    </div>
    <asp:Panel ID="pnlRosterPreview" runat="server" CssClass="card" Visible="false">
        <div class="preview-top"><h2>Generated roster preview</h2><asp:Label ID="lblPreviewCount" runat="server" CssClass="preview-count" /></div>
        <div class="grid-scroll">
            <asp:GridView ID="gvRoster" runat="server" AutoGenerateColumns="false" CssClass="roster-grid" GridLines="None" AllowPaging="true" PageSize="50" PagerSettings-Mode="NumericFirstLast" PagerStyle-CssClass="pager" EmptyDataText="No records to display">
                <Columns>
                    <asp:BoundField DataField="DATE" HeaderText="DATE" HtmlEncode="true" />
                    <asp:BoundField DataField="Time" HeaderText="Time" HtmlEncode="true" />
                    <asp:BoundField DataField="Flight" HeaderText="Flight" HtmlEncode="true" />
                    <asp:BoundField DataField="#" HeaderText="#" HtmlEncode="true" />
                    <asp:BoundField DataField="Pos" HeaderText="Pos" HtmlEncode="true" />
                    <asp:BoundField DataField="ID" HeaderText="ID" HtmlEncode="true" />
                    <asp:BoundField DataField="NAME" HeaderText="NAME" HtmlEncode="true" />
                    <asp:BoundField DataField="Transport Company" HeaderText="Transport Company" HtmlEncode="true" />
                </Columns>
            </asp:GridView>
        </div>
        <div class="foot">Preview uses the same merged records as the Excel output. Page size: 50 crew records.</div>
    </asp:Panel>
</div>
</form>
</body>
</html>
