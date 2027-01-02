<%@ Page Language="VB" AutoEventWireup="false" CodeFile="DailyReport.aspx.vb" Inherits="DailyReport" ResponseEncoding="utf-8" MaintainScrollPositionOnPostback="true" %>

<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml" dir="rtl" lang="ar">
<head id="Head1" runat="server">
    <meta charset="utf-8" />
    <title>التقرير اليومي</title>
    <meta name="viewport" content="width=device-width, initial-scale=1" />

    <style>
        body { margin:0; font-family:Tahoma,Arial; background:#f6f7fb; }
        .page { padding:14px; }
        .card { background:#fff; border:1px solid #e6e6e6; border-radius:14px; padding:14px; box-shadow:0 2px 12px rgba(0,0,0,.04); }
        .titleRow { display:flex; align-items:center; justify-content:space-between; gap:10px; margin-bottom:12px; }
        .title { font-size:18px; font-weight:700; color:#7f0000; }
        .filters { display:grid; grid-template-columns:1fr 1fr 1fr 1fr; gap:10px; align-items:end; }
        .field label { display:block; font-size:12px; color:#666; margin-bottom:4px; }
        .field input { width:70%; padding:9px 10px; border-radius:10px; border:1px solid #ddd; background:#fff; font-size:14px; }
        .btns { display:flex; gap:8px; justify-content:flex-start; flex-wrap:wrap; }
        .btn { border:none; border-radius:10px; padding:9px 14px; cursor:pointer; font-weight:700; font-size:14px; }
        .btn-primary { background:#7f0000; color:#fff; }
        .btn-light { background:#f0f0f0; color:#333; }
        .btn-delete { display:inline-block; background:#b91c1c; color:#fff !important; border-radius:8px; padding:6px 11px; text-decoration:none; font-weight:700; }
        .btn-delete:hover { background:#991b1b; }
        .summary { margin-top:12px; display:flex; gap:10px; flex-wrap:wrap; }
        .pill { border:1px solid #eee; background:#fafafa; border-radius:999px; padding:8px 12px; font-weight:700; color:#333; font-size:13px; }
        .gridWrap { margin-top:12px; overflow:auto; border:1px solid #eee; border-radius:12px; }
        .grid { width:100%; border-collapse:collapse; min-width:1100px; }
        .grid th { position:sticky; top:0; background:#fff2f2; color:#7f0000; text-align:right; padding:10px; border-bottom:1px solid #eee; font-size:13px; }
        .grid td { padding:10px; border-bottom:1px solid #f1f1f1; font-size:13px; color:#333; vertical-align:top; }
        .grid tr:hover td { background:#fcfcfc; }
        .ltr { direction:ltr !important; unicode-bidi:plaintext !important; text-align:left !important; font-variant-numeric:tabular-nums; }
        .creator-badge { background:#f1f5f9; color:#0f172a; padding:4px 10px; border-radius:10px; font-size:12px; font-weight:bold; display:inline-block; }
        .km-editor { width:78px; padding:6px 7px; border:1px solid #cbd5e1; border-radius:7px; background:#fff; font-family:Tahoma,Arial; font-size:13px; text-align:center; }
        .km-editor:focus { border-color:#7f0000; outline:none; box-shadow:0 0 0 2px rgba(127,0,0,.08); }
        .km-editor[readonly] { background:#f3f4f6; color:#555; border-color:#e2e5e9; cursor:pointer; }
        .daily-selected-row td { background:#fff7cf !important; }
        .daily-selected-row { outline:2px solid #d5a522; outline-offset:-2px; }
        .km-message { display:inline-block; margin-top:8px; font-size:12px; font-weight:700; color:#166534; }
        .daily-km-modal { position:fixed; inset:0; z-index:1000000; background:rgba(0,0,0,.48); display:none; align-items:center; justify-content:center; padding:16px; }
        .daily-km-modal.show { display:flex; }
        .daily-km-dialog { width:520px; max-width:96vw; background:#fff; border-radius:14px; padding:25px; text-align:center; box-shadow:0 20px 55px rgba(0,0,0,.25); border-top:5px solid #a40000; }
        .daily-km-dialog h2 { color:#9b0000; margin:0 0 12px; font-size:19px; }
        .daily-km-dialog p { color:#242424; font-size:15px; line-height:1.9; margin:0 0 18px; white-space:pre-line; }
        .daily-km-buttons { display:flex; gap:10px; justify-content:center; flex-wrap:wrap; }
        .daily-km-buttons button { cursor:pointer; border:0; border-radius:9px; padding:10px 20px; background:#7f0000; color:#fff; font-family:Tahoma,Arial; font-size:14px; font-weight:bold; }
        .daily-km-buttons button.secondary { background:#f2f2f2; color:#333; border:1px solid #ccc; }

        @media (max-width:980px) { .filters { grid-template-columns:1fr 1fr; } }
    </style>

    <script type="text/javascript">
        // After an AutoPostBack, keep the edited ORDER, not its former grid row index.
        // Validation errors defer input focus until the officer closes the popup.
        var dailyKmPendingEndInputId = '';

        function dailyKmFindRow(element) {
            while (element && element.tagName && element.tagName.toUpperCase() !== 'TR') {
                element = element.parentNode;
            }
            return element;
        }

        function focusDailyKmEndField() {
            var input = document.getElementById(dailyKmPendingEndInputId);
            if (!input) return;
            var row = dailyKmFindRow(input);
            if (row) selectDailyReportRow(row); // Unlock ONLY this order's KM fields.
            try { input.focus(); input.select(); } catch (ignored) { }
        }

        function restoreDailyReportKmRow(endKmClientId, waitForPopup) {
            if (!endKmClientId) return;
            dailyKmPendingEndInputId = endKmClientId;
            var input = document.getElementById(endKmClientId);
            if (!input) return;
            var row = dailyKmFindRow(input);
            if (row) {
                selectDailyReportRow(row);
                try { row.scrollIntoView({ block: 'center', inline: 'nearest' }); }
                catch (ignored) { row.scrollIntoView(false); }
            }
            if (!waitForPopup) {
                // Run after lockDailyReportKmFields() on window.load.
                var activate = function () { window.setTimeout(focusDailyKmEndField, 30); };
                if (document.readyState === 'complete') activate();
                else if (window.addEventListener) window.addEventListener('load', activate, false);
                else if (window.attachEvent) window.attachEvent('onload', activate);
                else window.setTimeout(activate, 80);
            }
        }

        function showDailyKmError(message, orderID, showOrderButton) {
            var overlay = document.getElementById('dailyKmModal');
            var detail = document.getElementById('dailyKmErrorText');
            var openButton = document.getElementById('dailyKmOpenOrder');
            if (!overlay || !detail) { alert(message); return; }
            if ('textContent' in detail) detail.textContent = message;
            else detail.innerText = message;
            overlay.className = 'daily-km-modal show';
            openButton.style.display = (showOrderButton && orderID > 0) ? '' : 'none';
            openButton.setAttribute('data-order', String(orderID || 0));
            var closeButton = document.getElementById('dailyKmClose');
            if (closeButton) closeButton.focus();
        }
        function closeDailyKmError(returnToEndKm) {
            var overlay = document.getElementById('dailyKmModal');
            if (overlay) overlay.className = 'daily-km-modal';
            // Only the "Correct Data" action restores focus to End KM.
            if (returnToEndKm !== false && dailyKmPendingEndInputId) {
                window.setTimeout(focusDailyKmEndField, 30);
            }
        }
        function openDailyKmMovementOrder() {
            var btn = document.getElementById('dailyKmOpenOrder');
            var orderID = btn ? parseInt(btn.getAttribute('data-order'), 10) : 0;
            if (!orderID || orderID < 1) return;
            var url = 'AmendMovementOrder.aspx?orderID=' + encodeURIComponent(String(orderID)) + '&src=DailyReport';
            window.open(url, 'orderPopup', 'width=1200,height=800,scrollbars=yes,resizable=yes');
            closeDailyKmError(false);
        }


        // No per-row Save button: save the pair automatically when the officer
        // leaves the selected order's KM row, or presses Enter.
        // Never commit midway when moving between Start KM and End KM.
        var dailyKmAutoSaveTimer = null;
        var dailyKmAutoSaveBusy = false;

        function dailyKmEditors(row) {
            if (!row) return null;
            var inputs = row.getElementsByTagName('input');
            var pair = [];
            var action = null;
            for (var i = 0; i < inputs.length; i++) {
                var current = inputs[i];
                if (current.className && current.className.indexOf('km-editor') !== -1) {
                    pair.push(current);
                }
            }
            var links = row.getElementsByTagName('a');
            for (var j = 0; j < links.length; j++) {
                if (links[j].getAttribute('data-autokm') === '1') {
                    action = links[j];
                    break;
                }
            }
            return pair.length === 2 ? { start: pair[0], end: pair[1], submit: action } : null;
        }

        function dailyKmHasChanges(pair) {
            if (!pair) return false;
            return pair.start.value !== pair.start.defaultValue ||
                   pair.end.value !== pair.end.defaultValue;
        }

        function dailyKmMarkEdited(input) {
            var row = dailyKmFindRow(input);
            if (row) selectDailyReportRow(row);
            if (dailyKmAutoSaveTimer) {
                window.clearTimeout(dailyKmAutoSaveTimer);
                dailyKmAutoSaveTimer = null;
            }
        }

        function dailyKmCommitRow(row) {
            if (!row || dailyKmAutoSaveBusy) return;
            var pair = dailyKmEditors(row);
            if (!pair || !pair.submit || !dailyKmHasChanges(pair)) return;
            // Do not submit a half-typed value. On next blur / Enter we try again.
            dailyKmAutoSaveBusy = true;
            pair.start.readOnly = false;
            pair.end.readOnly = false;
            pair.submit.click();
        }

        function dailyKmLeaveField(input) {
            var row = dailyKmFindRow(input);
            if (dailyKmAutoSaveTimer) window.clearTimeout(dailyKmAutoSaveTimer);
            dailyKmAutoSaveTimer = window.setTimeout(function () {
                dailyKmAutoSaveTimer = null;
                var active = document.activeElement;
                // The officer is still editing the OTHER KM field in this row.
                if (active && dailyKmFindRow(active) === row) return;
                dailyKmCommitRow(row);
            }, 220);
        }

        function dailyKmEditorKeyDown(ev, input) {
            ev = ev || window.event;
            var key = ev.key || ev.keyCode;
            if (key === 'Enter' || key === 13) {
                if (ev.preventDefault) ev.preventDefault();
                ev.returnValue = false;
                if (dailyKmAutoSaveTimer) window.clearTimeout(dailyKmAutoSaveTimer);
                dailyKmAutoSaveTimer = null;
                dailyKmCommitRow(dailyKmFindRow(input));
                return false;
            }
            return true;
        }

        // Selects a Daily Report row on the client only.
        // This avoids a full page postback/blink just to enable KM editing.
        function selectDailyReportRow(row) {
            if (!row) {
                return;
            }

            var table = row.parentNode;
            if (table) {
                var rows = table.getElementsByTagName("tr");
                for (var i = 0; i < rows.length; i++) {
                    rows[i].className = rows[i].className.replace(/\s*daily-selected-row\b/g, "");
                }
            }

            row.className += " daily-selected-row";

            var grid = document.getElementById("<%= gvDaily.ClientID %>");
            if (!grid) {
                return;
            }

            var inputs = grid.getElementsByTagName("input");
            for (var j = 0; j < inputs.length; j++) {
                if (inputs[j].className &&
                    inputs[j].className.indexOf("km-editor") >= 0) {
                    inputs[j].readOnly = true;
                }
            }

            var rowInputs = row.getElementsByTagName("input");
            for (var k = 0; k < rowInputs.length; k++) {
                if (rowInputs[k].className &&
                    rowInputs[k].className.indexOf("km-editor") >= 0) {
                    rowInputs[k].readOnly = false;
                }
            }
        }

        // Locks all KM fields only in the browser.
        // The ASP.NET TextBox itself remains editable server-side so its changed
        // value is posted and can be saved to the database.
        function lockDailyReportKmFields() {
            var grid = document.getElementById("<%= gvDaily.ClientID %>");
            if (!grid) {
                return;
            }

            var inputs = grid.getElementsByTagName("input");
            for (var i = 0; i < inputs.length; i++) {
                if (inputs[i].className &&
                    inputs[i].className.indexOf("km-editor") >= 0) {
                    inputs[i].readOnly = true;
                }
            }
        }

        if (window.addEventListener) {
            window.addEventListener("load", lockDailyReportKmFields, false);
        } else if (window.attachEvent) {
            window.attachEvent("onload", lockDailyReportKmFields);
        }

        // Prevent clicking inside a KM textbox from re-triggering the row handler.
        function stopDailyReportRowClick(evt) {
            evt = evt || window.event;
            if (evt.stopPropagation) {
                evt.stopPropagation();
            }
            evt.cancelBubble = true;
        }
    </script>

<link rel="stylesheet" href="css/tms-unified.css" />
<script src="js/tms-i18n.js"></script>
</head>

<body>
<form id="form1" runat="server">
    <div class="page">
        <div class="card">
            <div class="titleRow">
                <div class="title tms-hide-tab-header">التقرير اليومي</div>
                <div class="btns no-print">
                    <asp:Button ID="btnSearch" runat="server" Text="بحث" CssClass="btn btn-primary" />
                    <asp:Button ID="btnToday" runat="server" Text="اليوم" CssClass="btn btn-light" />
                    <asp:Button ID="btnExportExcel" runat="server" Text="تصدير إلى Excel" CssClass="btn btn-light" OnClick="btnExportExcel_Click" />
                </div>
            </div>

            <div class="filters no-print">
                <div class="field">
                    <label>التاريخ</label>
                    <asp:TextBox ID="txtDate" runat="server" CssClass="ltr" TextMode="SingleLine" placeholder="yyyy-mm-dd" />
                </div>

                <div class="field">
                    <label>السائق (اختياري)</label>
                    <asp:TextBox ID="txtDriver" runat="server" placeholder="اسم السائق" />
                </div>

                <div class="field">
                    <label>الباص / المركبة (اختياري)</label>
                    <asp:TextBox ID="txtBus" runat="server" placeholder="Bus" />
                </div>

                <div class="field">
                    <label>رقم الأمر (اختياري)</label>
                    <asp:TextBox ID="txtOrderID" runat="server" placeholder="Order ID" CssClass="ltr" />
                </div>
            </div>

            <div class="summary">
                <asp:Label ID="lblTotal" runat="server" CssClass="pill" />
                <asp:Label ID="lblDate" runat="server" CssClass="pill ltr" />
                <asp:Label ID="lblKmMessage" runat="server" CssClass="km-message" />
            </div>

            <div class="gridWrap">
                <asp:GridView ID="gvDaily" runat="server"
                    CssClass="grid"
                    AutoGenerateColumns="False"
                    GridLines="None"
                    DataKeyNames="orderID"
                    EmptyDataText="لا توجد بيانات لهذا اليوم."
                    OnSelectedIndexChanged="gvDaily_SelectedIndexChanged"
                    OnRowCommand="gvDaily_RowCommand"
                    OnRowDataBound="gvDaily_RowDataBound">

                    <Columns>
                        <asp:CommandField ShowSelectButton="True" SelectText="تفاصيل" />

                        <asp:TemplateField HeaderText="رقم الأمر">
                            <ItemTemplate>
                                <asp:HyperLink ID="hlOrder" runat="server"
                                    Text='<%# Eval("orderID") %>'
                                    NavigateUrl='<%# "AmendMovementOrder.aspx?orderID=" & Eval("orderID") & "&src=DailyReport" %>'
                                    onclick="window.open(this.href,'orderPopup','width=1200,height=800,scrollbars=yes,resizable=yes'); return false;" />
                            </ItemTemplate>
                        </asp:TemplateField>

                        <asp:BoundField DataField="OrderDate" HeaderText="التاريخ" />
                        <asp:BoundField DataField="DriverName" HeaderText="السائق" />
                        <asp:BoundField DataField="Bus" HeaderText="الباص" />
                        <asp:BoundField DataField="StartTimeHHMM" HeaderText="بداية" />
                        <asp:BoundField DataField="EndTimeHHMM" HeaderText="نهاية" />
                        <asp:TemplateField HeaderText="كم بداية">
                            <ItemTemplate>
                                <asp:TextBox ID="txtStartKmGrid" runat="server"
                                    CssClass="km-editor ltr"
                                    Text='<%# Eval("startkm") %>'
                                    MaxLength="10"
                                    AutoPostBack="False"
                                    onclick="selectDailyReportRow(this.parentNode.parentNode);"
                                    oninput="dailyKmMarkEdited(this);"
                                    onblur="dailyKmLeaveField(this);"
                                    onkeydown="return dailyKmEditorKeyDown(event,this);"
                                    />
                            </ItemTemplate>
                        </asp:TemplateField>

                        <asp:TemplateField HeaderText="كم نهاية">
                            <ItemTemplate>
                                <asp:TextBox ID="txtEndKmGrid" runat="server"
                                    CssClass="km-editor ltr"
                                    Text='<%# Eval("endkm") %>'
                                    MaxLength="10"
                                    AutoPostBack="False"
                                    onclick="selectDailyReportRow(this.parentNode.parentNode);"
                                    oninput="dailyKmMarkEdited(this);"
                                    onblur="dailyKmLeaveField(this);"
                                    onkeydown="return dailyKmEditorKeyDown(event,this);"
                                    />
                                <asp:LinkButton ID="btnAutoKmPair" runat="server"
                                    Text="" CommandName="SaveKmPair"
                                    CommandArgument='<%# Eval("orderID") %>'
                                    CausesValidation="false"
                                    Style="display:none;" data-autokm="1" />
                            </ItemTemplate>
                        </asp:TemplateField>
                        <asp:BoundField DataField="PickupCount" HeaderText="عدد Pickups" />
                        <asp:BoundField DataField="ArrivalCount" HeaderText="عدد Arrivals" />
                        <asp:BoundField DataField="FirstPickupHHMM" HeaderText="أول Pickup" />
                        <asp:BoundField DataField="LastArrivalHHMM" HeaderText="آخر Arrival" />

                        <asp:TemplateField HeaderText="مأمور النقليات">
                            <ItemTemplate>
                                <span class="creator-badge"><%# Eval("CreatorID") %></span>
                            </ItemTemplate>
                        </asp:TemplateField>

                        <asp:TemplateField HeaderText="حذف">
                            <ItemTemplate>
                                <asp:LinkButton ID="btnDeleteOrder" runat="server"
                                    Text="حذف"
                                    CssClass="btn-delete"
                                    CommandName="DeleteOrder"
                                    CommandArgument='<%# Eval("orderID") %>'
                                    CausesValidation="False"
                                    OnClientClick="return confirm('هل أنت متأكد من حذف أمر الحركة وجميع تفاصيله؟');" />
                            </ItemTemplate>
                        </asp:TemplateField>
                    </Columns>
                </asp:GridView>
            </div>

            <div class="gridWrap" style="margin-top:14px;">
                <asp:Label ID="lblDetailsTitle" runat="server" CssClass="pill" Text="تفاصيل الأمر (Pickups / Arrivals)" />
                <asp:GridView ID="gvDetails" runat="server"
                    CssClass="grid"
                    AutoGenerateColumns="False"
                    GridLines="None"
                    EmptyDataText="اختر أمر حركة لعرض التفاصيل.">
                    <Columns>
                        <asp:BoundField DataField="Type" HeaderText="النوع" />
                        <asp:BoundField DataField="ID" HeaderText="ID" />
                        <asp:BoundField DataField="NAME" HeaderText="الاسم" />
                        <asp:BoundField DataField="ADDR" HeaderText="العنوان" />
                        <asp:BoundField DataField="TimeHHMM" HeaderText="الوقت" />
                    </Columns>
                </asp:GridView>
            </div>
        </div>
    </div>
    <div id="dailyKmModal" class="daily-km-modal" role="alertdialog" aria-modal="true" aria-labelledby="dailyKmDialogTitle" aria-describedby="dailyKmErrorText">
        <div class="daily-km-dialog">
            <h2 id="dailyKmDialogTitle">⚠ بيانات حركة غير صحيحة</h2>
            <p id="dailyKmErrorText"></p>
            <div class="daily-km-buttons">
                <button type="button" id="dailyKmClose" onclick="closeDailyKmError();">تصحيح القراءتين</button>
                <button type="button" class="secondary" id="dailyKmOpenOrder" onclick="openDailyKmMovementOrder();" style="display:none;">فتح أمر الحركة لتسجيل وقت النهاية</button>
            </div>
        </div>
    </div>

    <!-- Smart KM review: VB.NET controls are inside the existing server form. -->
    <asp:Panel ID="pnlSmartDailyKm" runat="server" Visible="false" CssClass="daily-km-modal show"
               Style="direction:rtl;">
      <div class="daily-km-dialog" role="dialog" aria-modal="true" aria-label="التحقق الذكي من الكيلومترات">
        <h2>⚠ التحقق الذكي من الكيلومترات</h2>
        <asp:Label ID="lblSmartDailyKm" runat="server" Style="display:block;white-space:pre-line;line-height:1.9;margin:12px 0;" />
        <asp:Panel ID="pnlDailyKmReason" runat="server">
            <label for="txtDailyKmReason">سبب الاستثناء (إلزامي في حالة الخطأ المرتفع جداً)</label>
            <asp:TextBox ID="txtDailyKmReason" runat="server" TextMode="MultiLine" Rows="3"
                         Style="display:block;width:100%;box-sizing:border-box;border:1px solid #bbb;border-radius:8px;padding:8px;" />
        </asp:Panel>
        <div class="daily-km-buttons" style="margin-top:15px;">
          <asp:Button ID="btnSmartDailyConfirm" runat="server" Text="تأكيد القراءة وحفظها" CausesValidation="false"
                      OnClick="btnSmartDailyConfirm_Click" />
          <asp:Button ID="btnSmartDailyCancel" runat="server" Text="تصحيح قراءات العداد" CssClass="secondary" CausesValidation="false"
                      OnClick="btnSmartDailyCancel_Click" />
        </div>
      </div>
    </asp:Panel>

</form>
</body>
</html>



