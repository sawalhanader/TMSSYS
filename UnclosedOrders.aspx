<%@ Page Language="VB"
    AutoEventWireup="false"
    CodeFile="UnclosedOrders.aspx.vb"
    Inherits="UnclosedOrders"
    ResponseEncoding="utf-8" %>

<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml" dir="rtl" lang="ar">
<head id="Head1" runat="server">
    <meta charset="utf-8" />
    <title>مركز مراقبة جودة البيانات</title>
    <meta name="viewport" content="width=device-width, initial-scale=1" />

    <style>
        * { box-sizing: border-box; }

        body {
            margin: 0;
            font-family: Tahoma, Arial, sans-serif;
            background: #eef2f7;
            color: #1f2937;
        }

        .topbar {
            background: linear-gradient(135deg,#5b0000,#8b0000 55%,#a40000);
            color: #fff;
            padding: 18px 22px;
            box-shadow: 0 3px 16px rgba(0,0,0,.18);
        }

        .topbar-flex {
            display: flex;
            justify-content: space-between;
            align-items: center;
            gap: 14px;
            flex-wrap: wrap;
        }

        .top-title {
            font-size: 28px;
            font-weight: 800;
            letter-spacing: .2px;
        }

        .top-sub {
            margin-top: 4px;
            font-size: 13px;
            opacity: .9;
        }

        .live-badge {
            background: rgba(255,255,255,.14);
            border: 1px solid rgba(255,255,255,.18);
            border-radius: 999px;
            padding: 8px 14px;
            font-size: 13px;
            font-weight: 700;
            white-space: nowrap;
        }

        .page { padding: 16px; }

        .container {
            max-width: 1600px;
            margin: 0 auto;
        }

        .panel {
            background: #fff;
            border: 1px solid #e5e7eb;
            border-radius: 18px;
            padding: 16px;
            box-shadow: 0 4px 18px rgba(15,23,42,.05);
            margin-bottom: 14px;
        }

        .filters {
            display: grid;
            grid-template-columns: 1.1fr 1.1fr 1fr 1fr auto auto;
            gap: 10px;
            align-items: end;
        }

        .field label {
            display: block;
            margin-bottom: 6px;
            font-size: 12px;
            color: #6b7280;
            font-weight: 700;
        }

        .field input {
            width: 100%;
            height: 42px;
            border: 1px solid #d1d5db;
            border-radius: 12px;
            padding: 0 12px;
            font-family: inherit;
            font-size: 14px;
            background: #fff;
        }

        .btn {
            height: 42px;
            border: none;
            border-radius: 12px;
            padding: 0 18px;
            cursor: pointer;
            font-family: inherit;
            font-size: 14px;
            font-weight: 700;
            transition: .2s ease;
            white-space: nowrap;
        }

        .btn:hover { transform: translateY(-1px); }

        .btn-main {
            background: linear-gradient(135deg,#7f0000,#b30000);
            color: #fff;
        }

        .btn-light {
            background: #f3f4f6;
            color: #111827;
            border: 1px solid #e5e7eb;
        }

        .kpis {
            display: grid;
            grid-template-columns: repeat(5,1fr);
            gap: 12px;
        }

        .kpi {
            border-radius: 18px;
            padding: 16px;
            background: linear-gradient(180deg,#ffffff,#f8fafc);
            border: 1px solid #e5e7eb;
            min-height: 102px;
            position: relative;
            overflow: hidden;
        }

        .kpi:before {
            content: "";
            position: absolute;
            top: 0;
            right: 0;
            width: 6px;
            height: 100%;
            background: #d1d5db;
        }

        .kpi.total:before { background: #7f0000; }
        .kpi.invalid:before { background: #b91c1c; }
        .kpi.critical:before { background: #dc2626; }
        .kpi.warning:before { background: #f59e0b; }
        .kpi.percent:before { background: #2563eb; }

        .kpi-label {
            font-size: 12px;
            color: #6b7280;
            font-weight: 700;
            margin-bottom: 8px;
        }

        .kpi-value {
            font-size: 30px;
            font-weight: 800;
            color: #111827;
            line-height: 1.1;
        }

        .kpi-sub {
            margin-top: 8px;
            font-size: 12px;
            color: #6b7280;
        }

        .section-title {
            font-size: 16px;
            font-weight: 800;
            color: #7f0000;
            margin-bottom: 12px;
        }

        .status-bar {
            display: flex;
            gap: 10px;
            flex-wrap: wrap;
            align-items: center;
        }

        .mini-chip {
            padding: 8px 14px;
            border-radius: 999px;
            font-size: 12px;
            font-weight: bold;
            cursor: pointer;
            display: inline-block;
            border: 1px solid #e5e7eb;
            background: #f9fafb;
        }

        .mini-chip:hover { transform: scale(1.05); }

        .mini-chip.red {
            color: #b91c1c;
            background: #fff1f2;
            border-color: #fecdd3;
        }

        .mini-chip.orange {
            color: #b45309;
            background: #fff7ed;
            border-color: #fed7aa;
        }

        .mini-chip.blue {
            color: #1d4ed8;
            background: #eff6ff;
            border-color: #bfdbfe;
        }

        .table-wrap {
            overflow: auto;
            border-radius: 16px;
            border: 1px solid #e5e7eb;
            background: #fff;
        }

        .grid {
            width: 100%;
            border-collapse: separate;
            border-spacing: 0;
            min-width: 1300px;
        }

        .grid th {
            position: sticky;
            top: 0;
            z-index: 2;
            background: #111827;
            color: #fff;
            text-align: right;
            padding: 12px 10px;
            font-size: 13px;
            font-weight: 800;
            border-bottom: 1px solid #1f2937;
        }

        .grid td {
            padding: 11px 10px;
            border-bottom: 1px solid #eef2f7;
            font-size: 14px;
            vertical-align: middle;
        }

        .grid tr:nth-child(even) td { background: #fbfcfe; }
        .grid tr:hover td { background: #f5f8fc; }
        .row-critical td { background: #fff1f2 !important; }
        .row-warning td { background: #fff7ed !important; }

        .badge {
            display: inline-block;
            border-radius: 999px;
            padding: 5px 10px;
            font-size: 12px;
            font-weight: 800;
            min-width: 88px;
            text-align: center;
        }

        .badge-critical {
            color: #b91c1c;
            background: #fee2e2;
            border: 1px solid #fecaca;
        }

        .badge-warning {
            color: #b45309;
            background: #ffedd5;
            border: 1px solid #fed7aa;
        }

        .reason-critical { color: #dc2626; font-weight: 800; }
        .reason-warning { color: #d97706; font-weight: 800; }

        .ltr {
            direction: ltr !important;
            unicode-bidi: plaintext !important;
            text-align: left !important;
            font-variant-numeric: tabular-nums;
        }

        .order-link,
        .bus-report-link {
            color: #1d4ed8;
            font-weight: 800;
            text-decoration: none;
        }

        .order-link:hover,
        .bus-report-link:hover { text-decoration: underline; }

        .creator-badge {
            background: #f1f5f9;
            color: #0f172a;
            padding: 4px 10px;
            border-radius: 10px;
            font-size: 12px;
            font-weight: bold;
            display: inline-block;
        }

        .footer-note {
            margin-top: 10px;
            font-size: 12px;
            color: #6b7280;
            text-align: left;
            direction: ltr;
        }

        @media (max-width: 1200px) {
            .filters { grid-template-columns: 1fr 1fr; }
            .kpis { grid-template-columns: repeat(2,1fr); }
        }

        @media (max-width: 700px) {
            .filters { grid-template-columns: 1fr; }
            .kpis { grid-template-columns: 1fr; }
            .top-title { font-size: 22px; }
        }
    </style>
<link rel="stylesheet" href="css/tms-unified.css" />
<script src="js/tms-i18n.js"></script>
</head>

<body>
<form id="form1" runat="server">
    <div class="topbar tms-hide-tab-header">
        <div class="topbar-flex">
            <div>
                <div class="top-title">مركز مراقبة جودة البيانات</div>
                <div class="top-sub">Unclosed Orders &amp; Data Quality Monitoring Screen</div>
            </div>
            <div class="live-badge">
                LIVE • آخر تحديث: <asp:Label ID="lblLastRefresh" runat="server" Text="-" />
            </div>
        </div>
    </div>

    <div class="page">
        <div class="container">
            <div class="panel">
                <div class="filters">
                    <div class="field">
                        <label>من تاريخ</label>
                        <asp:TextBox ID="txtFrom" runat="server" CssClass="ltr" type="date" placeholder="yyyy-mm-dd" />
                    </div>

                    <div class="field">
                        <label>إلى تاريخ</label>
                        <asp:TextBox ID="txtTo" runat="server" CssClass="ltr" type="date" placeholder="yyyy-mm-dd" />
                    </div>

                    <div class="field">
                        <label>السائق</label>
                        <asp:TextBox ID="txtDriver" runat="server" placeholder="اسم السائق" />
                    </div>

                    <div class="field">
                        <label>الباص</label>
                        <asp:TextBox ID="txtBus" runat="server" placeholder="رقم أو رمز الباص" />
                    </div>

                    <asp:Button ID="btnSearch" runat="server" Text="بحث" CssClass="btn btn-main" />
                    <asp:Button ID="btnExportExcel" runat="server" Text="Export Excel" CssClass="btn btn-light" />
                </div>
            </div>

            <div class="kpis">
                <div class="kpi total">
                    <div class="kpi-label">إجمالي النتائج</div>
                    <div class="kpi-value"><asp:Label ID="lblAll" runat="server" Text="0" /></div>
                    <div class="kpi-sub">Orders in current result set</div>
                </div>

                <div class="kpi invalid">
                    <div class="kpi-label">إجمالي المخالفات</div>
                    <div class="kpi-value"><asp:Label ID="lblInvalid" runat="server" Text="0" /></div>
                    <div class="kpi-sub">Critical + Warning</div>
                </div>

                <div class="kpi critical">
                    <div class="kpi-label">حرج</div>
                    <div class="kpi-value"><asp:Label ID="lblCritical" runat="server" Text="0" /></div>
                    <div class="kpi-sub">Missing or negative values</div>
                </div>

                <div class="kpi warning">
                    <div class="kpi-label">تحذير</div>
                    <div class="kpi-value"><asp:Label ID="lblWarning" runat="server" Text="0" /></div>
                    <div class="kpi-sub">High KM anomalies</div>
                </div>

                <div class="kpi percent">
                    <div class="kpi-label">نسبة الخطأ</div>
                    <div class="kpi-value"><asp:Label ID="lblPercent" runat="server" Text="0%" /></div>
                    <div class="kpi-sub">Within displayed results</div>
                </div>
            </div>

            <div class="panel">
                <div class="section-title">حالة النظام</div>
                <div class="status-bar">
                    <asp:LinkButton ID="btnAll" runat="server" CssClass="mini-chip blue"
                        CommandArgument="ALL" OnClick="Filter_Click" />
                    <asp:LinkButton ID="btnCritical" runat="server" CssClass="mini-chip red"
                        CommandArgument="CRITICAL" OnClick="Filter_Click" />
                    <asp:LinkButton ID="btnWarning" runat="server" CssClass="mini-chip orange"
                        CommandArgument="WARNING" OnClick="Filter_Click" />
                </div>
            </div>

            <div class="panel">
                <div class="section-title">شاشة المراقبة المباشرة</div>
                <div class="table-wrap">
                    <asp:GridView ID="gvOpen" runat="server" CssClass="grid"
                        AutoGenerateColumns="False"
                        GridLines="None"
                        EmptyDataText="لا توجد أوامر ضمن الشروط المحددة."
                        OnRowDataBound="gvOpen_RowDataBound">

                        <Columns>
                            <asp:TemplateField HeaderText="رقم">
                                <ItemTemplate>
                                    <asp:HyperLink ID="hlOrder" runat="server"
                                        CssClass="order-link"
                                        Text='<%# Eval("orderID") %>'
                                        NavigateUrl='<%# ResolveUrl("~/AmendMovementOrder.aspx?orderID=" & Eval("orderID") & "&src=DailyReport") %>'
                                        onclick="window.open(this.href,'orderPopup','width=1200,height=800,scrollbars=yes,resizable=yes'); return false;" />
                                </ItemTemplate>
                            </asp:TemplateField>

                            <asp:BoundField DataField="OrderDate" HeaderText="التاريخ" />
                            <asp:BoundField DataField="DriverName" HeaderText="السائق" />

                            <asp:TemplateField HeaderText="الباص">
                                <ItemTemplate>
                                    <asp:HyperLink ID="hlBusReport" runat="server"
                                        CssClass="bus-report-link"
                                        Text='<%# Eval("Bus") %>'
                                        NavigateUrl='<%# "DailyReport.aspx?date=" & Server.UrlEncode(Eval("OrderDate").ToString()) & "&bus=" & Server.UrlEncode(Eval("Bus").ToString()) %>'
                                        Target="_blank"
                                        ToolTip="فتح التقرير اليومي لنفس التاريخ والباص" />
                                </ItemTemplate>
                            </asp:TemplateField>

                            <asp:BoundField DataField="StartHHMM" HeaderText="بداية" />
                            <asp:BoundField DataField="EndHHMM" HeaderText="نهاية" />
                            <asp:BoundField DataField="startkm" HeaderText="كم بداية" />
                            <asp:BoundField DataField="endkm" HeaderText="كم نهاية" />
                            <asp:BoundField DataField="KM" HeaderText="KM" />

                            <asp:TemplateField HeaderText="ضابط النقليات">
                                <ItemTemplate>
                                    <span class="creator-badge"><%# Eval("CreatorID") %></span>
                                </ItemTemplate>
                            </asp:TemplateField>

                            <asp:TemplateField HeaderText="المستوى">
                                <ItemTemplate>
                                    <asp:Label ID="lblSeverity" runat="server" />
                                </ItemTemplate>
                            </asp:TemplateField>

                            <asp:TemplateField HeaderText="السبب">
                                <ItemTemplate>
                                    <asp:Label ID="lblReason" runat="server" />
                                </ItemTemplate>
                            </asp:TemplateField>
                        </Columns>
                    </asp:GridView>
                </div>

                <div class="footer-note">Auto refresh active</div>
            </div>
        </div>
    </div>
</form>

<script type="text/javascript">
    setTimeout(function () {
        var btn = document.getElementById('<%= btnSearch.ClientID %>');
        if (btn) btn.click();
    }, 30000);
</script>
</body>
</html>
