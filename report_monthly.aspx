<%@ Page Language="VB" AutoEventWireup="false" CodeFile="report_monthly.aspx.vb" Inherits="report_monthly" ResponseEncoding="utf-8" %>
<!DOCTYPE html>
<html dir="rtl" lang="ar">
<head id="Head1" runat="server">
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>التقرير الشهري</title>
<style>
*{box-sizing:border-box}body{font-family:Tahoma,Arial;background:#f4f5f7;margin:0}.wrap{max-width:1400px;margin:16px auto;padding:0 12px}.card{background:#fff;border:1px solid #e6e6e6;border-radius:14px;padding:14px;margin-bottom:12px}.title{font-size:18px;font-weight:800;color:#7f0000;margin-bottom:10px}.grid-4,.dashboard{display:grid;grid-template-columns:repeat(4,1fr);gap:12px}.inp{width:100%;padding:9px;border:1px solid #ccc;border-radius:10px}.btn{padding:8px 16px;border-radius:999px;border:0;cursor:pointer;font-weight:700}.btn-primary{background:#7f0000;color:#fff}.btn-secondary{background:#555;color:#fff}.dashboard{margin-bottom:15px}.stat{background:linear-gradient(135deg,#7f0000,#b30000);color:#fff;padding:18px;border-radius:14px;text-align:center}.stat-title{font-size:13px}.stat-value{font-size:26px;font-weight:800}.gv{width:100%;table-layout:auto;border-collapse:collapse;font-size:13px}.gv th,.gv td{white-space:nowrap;width:1%;vertical-align:middle}.gv th.notes-column,.gv td.notes-column{width:100%;min-width:180px;white-space:normal;overflow-wrap:anywhere;word-wrap:break-word;text-align:right}.gv th.notes-column{text-align:center}.gv th{background:#7f0000;color:#fff;padding:7px 5px}.gv td{border:1px solid #eee;padding:5px}.creator-badge{font-weight:bold;color:#7f0000}.grid-wrap{overflow:auto}.message{color:#7f0000;font-size:13px}.order-link{color:#0055bb;font-weight:bold}.num{direction:ltr;text-align:center;white-space:nowrap}@media(max-width:800px){.grid-4,.dashboard{grid-template-columns:repeat(2,1fr)}}@media print{.noPrint{display:none}}
.gv .report-pager td{width:auto;text-align:center;padding:9px}.gv .report-pager table{margin:auto}.gv .report-pager a,.gv .report-pager span{display:inline-block;padding:5px 9px;border-radius:5px}.gv .report-pager span{background:#7f0000;color:#fff}.gv .report-pager a{color:#7f0000}
.bus-combo{position:relative;min-width:0}.bus-combo-row{display:flex;direction:ltr;align-items:stretch}.bus-combo .inp{direction:ltr;text-align:center;min-width:0;flex:1;border-radius:10px 0 0 10px}.bus-combo-toggle{background:#fff;color:#7f0000;border:1px solid #ccc;border-left:0;border-radius:0 10px 10px 0;width:36px;flex:none;cursor:pointer;font-size:17px}.bus-combo-list{display:none;position:absolute;left:0;right:0;top:calc(100% + 4px);z-index:5000;background:white;border:1px solid #ddd;border-radius:10px;max-height:245px;overflow:auto;box-shadow:0 5px 18px rgba(0,0,0,.12);padding:4px}.bus-combo-list.open{display:block}.bus-combo-item{display:block;width:100%;background:#fff;border:0;border-radius:5px;text-align:center;direction:ltr;padding:8px;cursor:pointer;font-family:Tahoma,Arial}.bus-combo-item:hover,.bus-combo-item.active{background:#f9e7e7;color:#7f0000}.bus-combo-empty{padding:9px;text-align:center;font-size:12px;color:#666}
</style>
<link rel="stylesheet" href="css/tms-unified.css" />
<script src="js/tms-i18n.js"></script>
</head>
<body>
<form id="form1" runat="server">
<div class="wrap">
<div class="card noPrint">
<div class="title tms-hide-tab-header">التقرير الشهري</div>
<div class="grid-4">
<div>
<label>الشهر</label>
<asp:TextBox ID="txtDate" runat="server" type="month" CssClass="inp" />
</div>
<div>
<label>السائق</label>
<asp:TextBox ID="txtDriver" runat="server" CssClass="inp" />
</div>
<div>
<label for="<%= txtBus.ClientID %>">الباص</label>
<div class="bus-combo" id="monthlyBusCombo">
<div class="bus-combo-row">
<asp:TextBox ID="txtBus" runat="server" CssClass="inp" autocomplete="off" placeholder="رقم المركبة أو آخر 3 أرقام" />
<button type="button" class="bus-combo-toggle" id="monthlyBusToggle" aria-label="عرض المركبات" aria-expanded="false">&#8964;</button>
</div>
<div class="bus-combo-list" id="monthlyBusList" role="listbox"></div>
</div>
<asp:HiddenField ID="hfBusOptions" runat="server" />
</div>
<div>
<label>اسم الطاقم / الرقم الوظيفي</label>
<asp:TextBox ID="txtCrewName" runat="server" CssClass="inp" />
</div>
</div>
<br />
<asp:Button ID="btnSearch" runat="server" Text="بحث" CssClass="btn btn-primary" OnClick="btnSearch_Click" /> <asp:Button ID="btnExcel" runat="server" Text="تصدير إلى Excel" CssClass="btn btn-secondary" OnClick="btnExcel_Click" /> <asp:Label ID="lblMessage" runat="server" CssClass="message" />
</div>
<div class="dashboard">
<div class="stat">
<div class="stat-title">عدد الأوامر</div>
<div class="stat-value"><asp:Label ID="lblTotalOrders" runat="server" /></div>
</div>
<div class="stat">
<div class="stat-title">إجمالي الكيلومترات</div>
<div class="stat-value"><asp:Label ID="lblTotalKM" runat="server" /></div>
</div>
<div class="stat">
<div class="stat-title">عدد المغادرين (Pickups)</div>
<div class="stat-value"><asp:Label ID="lblTotalPickups" runat="server" /></div>
</div>
<div class="stat">
<div class="stat-title">عدد القادمين (Arrivals)</div>
<div class="stat-value"><asp:Label ID="lblTotalArrivals" runat="server" /></div>
</div>
</div>
<div class="card grid-wrap">
<asp:GridView ID="gvReport" runat="server" CssClass="gv" AutoGenerateColumns="False" AllowPaging="True" PageSize="100" EmptyDataText="لا توجد بيانات.">
<Columns>
<asp:TemplateField HeaderText="رقم الأمر">
<ItemTemplate><asp:HyperLink ID="hlOrder" runat="server" CssClass="order-link" /></ItemTemplate>
</asp:TemplateField>
<asp:BoundField DataField="DATE" HeaderText="التاريخ" DataFormatString="{0:dd/MM/yyyy}" />
<asp:BoundField DataField="DriverName" HeaderText="السائق" />
<asp:BoundField DataField="Bus" HeaderText="الباص" />
<asp:BoundField DataField="StartTime" HeaderText="وقت التحرك" />
<asp:BoundField DataField="EndTime" HeaderText="وقت العودة" />
<asp:BoundField DataField="StartKM" HeaderText="كم البداية" DataFormatString="{0:0}" />
<asp:BoundField DataField="EndKM" HeaderText="كم النهاية" DataFormatString="{0:0}" />
<asp:BoundField DataField="TotalKM" HeaderText="كم الأمر" NullDisplayText="&#8212;" DataFormatString="{0:0}" />
<asp:BoundField DataField="Pickups" HeaderText="عدد المغادرين" />
<asp:BoundField DataField="Arrivals" HeaderText="عدد القادمين" />
<asp:BoundField DataField="Notes" HeaderText="الملاحظات">
<HeaderStyle CssClass="notes-column" /><ItemStyle CssClass="notes-column" />
</asp:BoundField>
<asp:BoundField DataField="CreatorID" HeaderText="مأمور النقليات"><ItemStyle CssClass="creator-badge" /></asp:BoundField>
</Columns>
<PagerSettings Mode="NumericFirstLast" PageButtonCount="10" FirstPageText="&amp;laquo;" LastPageText="&amp;raquo;" />
<PagerStyle CssClass="report-pager" />
</asp:GridView>
</div>
</div>
<script type="text/javascript">
(function () {
    var input = document.getElementById('<%= txtBus.ClientID %>');
    var source = document.getElementById('<%= hfBusOptions.ClientID %>');
    var search = document.getElementById('<%= btnSearch.ClientID %>');
    var combo = document.getElementById('monthlyBusCombo');
    var toggle = document.getElementById('monthlyBusToggle');
    var list = document.getElementById('monthlyBusList');
    if (!input || !source || !search || !combo || !toggle || !list) return;
    var buses = [], matches = [], active = -1, submitting = false;
    try { buses = JSON.parse(source.value || '[]'); } catch (e) { buses = []; }
    input.setAttribute('role', 'combobox');
    input.setAttribute('aria-autocomplete', 'list');
    input.setAttribute('aria-controls', list.id);
    input.setAttribute('aria-expanded', 'false');
    function close() {
        list.classList.remove('open');
        input.setAttribute('aria-expanded', 'false');
        toggle.setAttribute('aria-expanded', 'false');
        input.removeAttribute('aria-activedescendant');
        active = -1;
    }
    function selectBus(bus) {
        if (submitting) return;
        input.value = bus;
        close();
        submitting = true;
        search.click();
    }
    function suffix(bus) { return String(bus).replace(/\D/g, '').slice(-3); }
    function find(q) {
        q = String(q || '').trim().toLowerCase();
        if (!q) return buses.slice();
        if (/^\d{3}$/.test(q)) return buses.filter(function (b) { return suffix(b) === q; });
        return buses.filter(function (b) { return String(b).toLowerCase().indexOf(q) !== -1; });
    }
    function render(values) {
        matches = values;
        active = -1;
        input.removeAttribute('aria-activedescendant');
        list.textContent = '';
        if (!matches.length) {
            var empty = document.createElement('div');
            empty.className = 'bus-combo-empty';
            empty.textContent = 'لا توجد مركبات مطابقة';
            list.appendChild(empty);
        }
        matches.forEach(function (bus, index) {
            var item = document.createElement('button');
            item.type = 'button';
            item.className = 'bus-combo-item';
            item.id = 'monthlyBusOption' + index;
            item.setAttribute('role', 'option');
            item.setAttribute('aria-selected', 'false');
            item.textContent = bus;
            item.addEventListener('mousedown', function (e) { e.preventDefault(); });
            item.addEventListener('click', function () { selectBus(bus); });
            list.appendChild(item);
        });
        list.classList.add('open');
        input.setAttribute('aria-expanded', 'true');
        toggle.setAttribute('aria-expanded', 'true');
    }
    function highlight() {
        var items = list.querySelectorAll('.bus-combo-item');
        for (var i = 0; i < items.length; i++) {
            items[i].classList.toggle('active', i === active);
            items[i].setAttribute('aria-selected', i === active ? 'true' : 'false');
        }
        if (active >= 0 && items[active]) {
            input.setAttribute('aria-activedescendant', items[active].id);
            items[active].scrollIntoView({block:'nearest'});
        }
    }
    input.addEventListener('input', function () {
        var q = input.value.trim();
        var found = find(q);
        if (/^\d{3}$/.test(q) && found.length === 1) { selectBus(found[0]); return; }
        render(found);
    });
    toggle.addEventListener('click', function () {
        if (list.classList.contains('open')) close();
        else { input.focus(); render(buses.slice()); }
    });
    input.addEventListener('keydown', function (e) {
        var key = e.key || '';
        if (key === 'Escape' || e.keyCode === 27) { close(); return; }
        if (key === 'ArrowDown' || e.keyCode === 40 || key === 'ArrowUp' || e.keyCode === 38) {
            e.preventDefault();
            if (!list.classList.contains('open')) render(find(input.value));
            if (matches.length) {
                active = (key === 'ArrowUp' || e.keyCode === 38) ? (active <= 0 ? matches.length - 1 : active - 1) : (active + 1) % matches.length;
                highlight();
            }
        } else if (key === 'Enter' || e.keyCode === 13) {
            e.preventDefault();
            if (active >= 0 && list.classList.contains('open')) selectBus(matches[active]);
            else if (!submitting) { submitting = true; close(); search.click(); }
        }
    });
    document.addEventListener('click', function (e) { if (!combo.contains(e.target)) close(); });
}());
</script>
</form>
</body>
</html>
