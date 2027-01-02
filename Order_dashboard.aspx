<%@ Page Language="VB" AutoEventWireup="false" CodeFile="Order_dashboard.aspx.vb" Inherits="Order_dashboard" %>

<!DOCTYPE html>
<html dir="rtl">
<head id="Head1" runat="server">
    <meta charset="utf-8" />
    <title>Operations Dashboard Pro</title>
    <meta name="viewport" content="width=device-width, initial-scale=1" />

    <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>

    <style>
        * { box-sizing: border-box; }

        body {
            margin: 0;
            font-family: Tahoma, Arial, sans-serif;
            background: #f4f6f9;
            color: #222;
        }

        .topbar {
            background: linear-gradient(135deg,#6f0000,#b00000);
            color: #fff;
            padding: 18px 24px;
            box-shadow: 0 3px 12px rgba(0,0,0,.15);
        }

        .topbar h1 {
            margin: 0;
            font-size: 24px;
            font-weight: 800;
        }

        .topbar .sub {
            margin-top: 6px;
            opacity: .9;
            font-size: 13px;
        }

        .wrap {
            max-width: 1500px;
            margin: 18px auto;
            padding: 0 12px 30px 12px;
        }

        .card {
            background: #fff;
            border-radius: 18px;
            padding: 16px;
            margin-bottom: 14px;
            border: 1px solid #e7e7e7;
            box-shadow: 0 4px 14px rgba(0,0,0,.05);
        }

        .title {
            font-size: 17px;
            font-weight: 800;
            color: #7f0000;
            margin-bottom: 12px;
            text-align: center;
        }

        .filters {
            display: grid;
            grid-template-columns: 1.2fr .7fr .7fr .8fr;
            gap: 12px;
            align-items: end;
        }

        .lbl {
            display: block;
            margin-bottom: 6px;
            font-size: 13px;
            font-weight: 700;
            color: #444;
        }

        .inp {
            width: 100%;
            padding: 11px 12px;
            border: 1px solid #d3d7de;
            border-radius: 12px;
            background: #fff;
            font-family: inherit;
            font-size: 14px;
        }

        .btn {
            width: 100%;
            padding: 11px 12px;
            border: none;
            border-radius: 12px;
            background: linear-gradient(135deg,#7f0000,#c40000);
            color: #fff;
            font-family: inherit;
            font-size: 14px;
            font-weight: 700;
            cursor: pointer;
        }

        .btn:hover {
            opacity: .94;
        }

        .dashboard {
            display: grid;
            grid-template-columns: repeat(6, 1fr);
            gap: 12px;
            margin-bottom: 14px;
        }

        .stat {
            background: linear-gradient(135deg,#7f0000,#b40000);
            color: #fff;
            padding: 18px 16px;
            border-radius: 18px;
            text-align: center;
            box-shadow: 0 8px 20px rgba(127,0,0,.18);
        }

        .stat-title {
            font-size: 13px;
            opacity: .95;
            margin-bottom: 8px;
        }

        .stat-value {
            font-size: 26px;
            font-weight: 800;
            line-height: 1.2;
        }

        .stat-sub {
            margin-top: 7px;
            font-size: 12px;
        }

        .up { color: #7CFF7C; font-weight: bold; }
        .down { color: #FFE56D; font-weight: bold; }

        .grid-3 {
            display: grid;
            grid-template-columns: repeat(3, 1fr);
            gap: 12px;
        }

        .grid-2 {
            display: grid;
            grid-template-columns: 2fr 1fr;
            gap: 12px;
        }

        .grid-2-even {
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 12px;
        }

        .chart-wrap {
            position: relative;
            height: 320px;
        }

        .live-table-wrap {
            overflow: auto;
            max-height: 460px;
            border: 1px solid #ececec;
            border-radius: 14px;
        }

        table {
            width: 100%;
            border-collapse: collapse;
            min-width: 850px;
            background: #fff;
        }

        th {
            background: #7f0000;
            color: #fff;
            padding: 10px;
            font-size: 13px;
            position: sticky;
            top: 0;
            z-index: 1;
        }

        td {
            padding: 10px;
            border-bottom: 1px solid #f0f0f0;
            font-size: 13px;
            text-align: center;
        }

        tr:hover td {
            background: #fafafa;
        }

        .badge {
            display: inline-block;
            padding: 5px 10px;
            border-radius: 999px;
            font-size: 12px;
            font-weight: 700;
        }

        .badge-ok {
            background: #e8f8eb;
            color: #1f7a35;
        }

        .badge-delay {
            background: #fff1f1;
            color: #b00000;
        }

        .alert-item {
            background: #fff4f4;
            border: 1px solid #ffd2d2;
            color: #8f0000;
            padding: 12px;
            margin-bottom: 10px;
            border-radius: 12px;
            font-size: 13px;
            line-height: 1.6;
        }

        .empty-box {
            padding: 20px;
            text-align: center;
            color: #1d7f2a;
            background: #effbef;
            border: 1px solid #caeecf;
            border-radius: 12px;
            font-weight: 700;
        }

        .footer-note {
            text-align: center;
            color: #777;
            font-size: 12px;
            margin-top: 8px;
        }

        @media (max-width: 1200px) {
            .dashboard { grid-template-columns: repeat(3, 1fr); }
            .grid-3 { grid-template-columns: 1fr; }
            .grid-2, .grid-2-even { grid-template-columns: 1fr; }
            .filters { grid-template-columns: 1fr; }
        }

        @media (max-width: 700px) {
            .dashboard { grid-template-columns: repeat(2, 1fr); }
        }
    </style>
<link rel="stylesheet" href="css/tms-unified.css" />
<script src="js/tms-i18n.js"></script>
</head>
<body>
    <form id="form1" runat="server">
        <div class="topbar tms-hide-tab-header">
            <h1>Operations Dashboard Pro</h1>
            <div class="sub">
                Real-Time Transportation Monitoring | Royal Jordanian Transportation
            </div>
        </div>

        <div class="wrap">

            <!-- FILTERS -->
            <div class="card">
                <div class="filters">
                    <div>
                        <label class="lbl">اختر الشهر</label>
                      <asp:TextBox ID="txtDate" runat="server" CssClass="inp" type="month"></asp:TextBox>
                    </div>

                    <div>
                        <label class="lbl">آخر تحديث</label>
                        <input type="text" id="txtLastRefresh" class="inp" readonly="readonly" />
                    </div>

                    <div>
                        <label class="lbl">التحديث التلقائي</label>
                        <input type="text" id="txtAuto" class="inp" readonly="readonly" value="كل 15 ثانية" />
                    </div>

                    <div>
                        <asp:Button ID="btnRefresh" runat="server" Text="تحديث البيانات" CssClass="btn" UseSubmitBehavior="false" OnClientClick="loadAll(); return false;" />
                    </div>
                </div>
            </div>

            <!-- KPI -->
            <div class="dashboard">
                <div class="stat">
                    <div class="stat-title">Total Trips</div>
                    <div class="stat-value" id="kpiTrips"><%= totalTrips %></div>
                    <div class="stat-sub" id="kpiTripsGrowth">
                        <span class="<%= If(growthTrips >= 0, "up", "down") %>">
                            <%= Math.Round(growthTrips, 1) %>% <%= If(growthTrips >= 0, "▲", "▼") %>
                        </span>
                    </div>
                </div>

                <div class="stat">
                    <div class="stat-title">Total KM</div>
                    <div class="stat-value" id="kpiKM"><%= totalKM.ToString("N0") %></div>
                    <div class="stat-sub" id="kpiKMGrowth">
                        <span class="<%= If(growthKM >= 0, "up", "down") %>">
                            <%= Math.Round(growthKM, 1) %>% <%= If(growthKM >= 0, "▲", "▼") %>
                        </span>
                    </div>
                </div>

                <div class="stat">
                    <div class="stat-title">Drivers</div>
                    <div class="stat-value" id="kpiDrivers"><%= totalDrivers %></div>
                    <div class="stat-sub">Active in selected month</div>
                </div>

                <div class="stat">
                    <div class="stat-title">Buses</div>
                    <div class="stat-value" id="kpiBuses"><%= totalBuses %></div>
                    <div class="stat-sub">Utilized in selected month</div>
                </div>

                <div class="stat">
                    <div class="stat-title">Top Driver</div>
                    <div class="stat-value" id="kpiTopDriver" style="font-size:18px;"><%= topDriver %></div>
                    <div class="stat-sub" id="kpiTopDriverKM"><%= topDriverKM.ToString("N0") %> KM</div>
                </div>

                <div class="stat">
                    <div class="stat-title">Delayed Trips</div>
                    <div class="stat-value" id="kpiAlerts">0</div>
                    <div class="stat-sub">Live alert count</div>
                </div>
            </div>

            <!-- ROW 1 -->
            <div class="grid-3">
                <div class="card">
                    <div class="title">Daily Trips</div>
                    <div class="chart-wrap"><canvas id="dailyChart"></canvas></div>
                </div>

                <div class="card">
                    <div class="title">Monthly Trips</div>
                    <div class="chart-wrap"><canvas id="monthlyChart"></canvas></div>
                </div>

                <div class="card">
                    <div class="title">Yearly Trips</div>
                    <div class="chart-wrap"><canvas id="yearlyChart"></canvas></div>
                </div>
            </div>

            <!-- ROW 2 -->
            <div class="grid-3">
                <div class="card">
                    <div class="title">Daily KM</div>
                    <div class="chart-wrap"><canvas id="dailyKMChart"></canvas></div>
                </div>

                <div class="card">
                    <div class="title">Monthly KM</div>
                    <div class="chart-wrap"><canvas id="monthlyKMChart"></canvas></div>
                </div>

                <div class="card">
                    <div class="title">Driver Performance</div>
                    <div class="chart-wrap"><canvas id="driverChart"></canvas></div>
                </div>
            </div>

            <!-- ROW 3 -->
            <div class="grid-2-even">
                <div class="card">
                    <div class="title">Bus Utilization</div>
                    <div class="chart-wrap"><canvas id="busChart"></canvas></div>
                </div>

                <div class="card">
                    <div class="title">⚠ Alerts</div>
                    <div id="alertsBox"></div>
                </div>
            </div>

            <!-- LIVE TABLE -->
            <div class="card">
                <div class="title">Live Active Trips</div>
                <div class="live-table-wrap">
                    <table>
                        <thead>
                            <tr>
                                <th>Order ID</th>
                                <th>Date</th>
                                <th>Driver</th>
                                <th>Bus</th>
                                <th>KM</th>
                                <th>Status</th>
                                <th>Delay (Min)</th>
                            </tr>
                        </thead>
                        <tbody id="liveBody">
                        </tbody>
                    </table>
                </div>
                <div class="footer-note">Dashboard refreshes automatically every 15 seconds</div>
            </div>

        </div>
    </form>

    <script>
        var dailyChart, monthlyChart, yearlyChart;
        var dailyKMChart, monthlyKMChart, driverChart, busChart;

        function getDefaultMonth() {
            var tb = document.getElementById('<%= txtDate.ClientID %>');
            if (!tb.value) {
                var d = new Date();
                var m = String(d.getMonth() + 1).padStart(2, '0');
                tb.value = d.getFullYear() + "-" + m;
            }
        }

        function setLastRefresh() {
            var now = new Date();
            var txt = now.toLocaleString();
            document.getElementById("txtLastRefresh").value = txt;
        }

        function chartOptions() {
            return {
                responsive: true,
                maintainAspectRatio: false,
                plugins: {
                    legend: {
                        labels: {
                            font: { family: 'Tahoma' }
                        }
                    }
                },
                scales: {
                    x: {
                        ticks: {
                            font: { family: 'Tahoma' }
                        }
                    },
                    y: {
                        beginAtZero: true,
                        ticks: {
                            font: { family: 'Tahoma' }
                        }
                    }
                }
            };
        }

        function initCharts() {
            dailyChart = new Chart(document.getElementById("dailyChart"), {
                type: 'bar',
                data: { labels: [], datasets: [{ label: 'Trips', data: [], borderWidth: 1 }] },
                options: chartOptions()
            });

            monthlyChart = new Chart(document.getElementById("monthlyChart"), {
                type: 'bar',
                data: { labels: [], datasets: [{ label: 'Trips', data: [], borderWidth: 1 }] },
                options: chartOptions()
            });

            yearlyChart = new Chart(document.getElementById("yearlyChart"), {
                type: 'line',
                data: { labels: [], datasets: [{ label: 'Trips', data: [], tension: .35, fill: false, borderWidth: 2 }] },
                options: chartOptions()
            });

            dailyKMChart = new Chart(document.getElementById("dailyKMChart"), {
                type: 'line',
                data: { labels: [], datasets: [{ label: 'KM', data: [], tension: .35, fill: false, borderWidth: 2 }] },
                options: chartOptions()
            });

            monthlyKMChart = new Chart(document.getElementById("monthlyKMChart"), {
                type: 'bar',
                data: { labels: [], datasets: [{ label: 'KM', data: [], borderWidth: 1 }] },
                options: chartOptions()
            });

            driverChart = new Chart(document.getElementById("driverChart"), {
                type: 'bar',
                data: { labels: [], datasets: [{ label: 'KM', data: [], borderWidth: 1 }] },
                options: chartOptions()
            });

            busChart = new Chart(document.getElementById("busChart"), {
                type: 'bar',
                data: { labels: [], datasets: [{ label: 'KM', data: [], borderWidth: 1 }] },
                options: chartOptions()
            });
        }

        function updateChart(chart, dataObj) {
            if (!chart || !dataObj) return;
            chart.data.labels = dataObj.labels || [];
            chart.data.datasets[0].data = dataObj.values || [];
            chart.update();
        }

        function updateKPI(d) {
            document.getElementById("kpiTrips").innerText = d.totalTrips || 0;
            document.getElementById("kpiKM").innerText = formatNumber(d.totalKM || 0);
            document.getElementById("kpiDrivers").innerText = d.totalDrivers || 0;
            document.getElementById("kpiBuses").innerText = d.totalBuses || 0;
            document.getElementById("kpiTopDriver").innerText = d.topDriver || "-";
            document.getElementById("kpiTopDriverKM").innerText = formatNumber(d.topDriverKM || 0) + " KM";
            document.getElementById("kpiAlerts").innerText = (d.alerts || []).length;

            document.getElementById("kpiTripsGrowth").innerHTML =
                '<span class="' + ((d.growthTrips || 0) >= 0 ? 'up' : 'down') + '">' +
                round1(d.growthTrips || 0) + '% ' + ((d.growthTrips || 0) >= 0 ? '▲' : '▼') + '</span>';

            document.getElementById("kpiKMGrowth").innerHTML =
                '<span class="' + ((d.growthKM || 0) >= 0 ? 'up' : 'down') + '">' +
                round1(d.growthKM || 0) + '% ' + ((d.growthKM || 0) >= 0 ? '▲' : '▼') + '</span>';
        }

        function updateAlerts(data) {
            var box = document.getElementById("alertsBox");

            if (!data || data.length === 0) {
                box.innerHTML = '<div class="empty-box">No alerts ✔</div>';
                return;
            }

            var html = "";
            data.forEach(function (a) {
                html += '<div class="alert-item">' +
                    '⚠ <b>Order:</b> ' + safe(a.OrderID) + '<br/>' +
                    '<b>Driver:</b> ' + safe(a.DriverName) + '<br/>' +
                    '<b>Bus:</b> ' + safe(a.BusNo) + '<br/>' +
                    '<b>Delay:</b> ' + safe(a.DelayMinutes) + ' min' +
                    '</div>';
            });

            box.innerHTML = html;
        }

        function updateLiveTable(data) {
            var tbody = document.getElementById("liveBody");
            tbody.innerHTML = "";

            if (!data || data.length === 0) {
                tbody.innerHTML = '<tr><td colspan="7">No active trips found</td></tr>';
                return;
            }

            var html = "";
            data.forEach(function (r) {
                var statusClass = (String(r.Status || '').toLowerCase().indexOf('delay') >= 0 || Number(r.DelayMinutes || 0) > 0)
                    ? 'badge badge-delay'
                    : 'badge badge-ok';

                html += '<tr>' +
                    '<td>' + safe(r.OrderID) + '</td>' +
                    '<td>' + safe(r.TripDate) + '</td>' +
                    '<td>' + safe(r.DriverName) + '</td>' +
                    '<td>' + safe(r.BusNo) + '</td>' +
                    '<td>' + formatNumber(r.KM || 0) + '</td>' +
                    '<td><span class="' + statusClass + '">' + safe(r.Status) + '</span></td>' +
                    '<td>' + safe(r.DelayMinutes) + '</td>' +
                    '</tr>';
            });

            tbody.innerHTML = html;
        }

        function safe(v) {
            if (v === null || v === undefined) return '';
            return String(v)
                .replace(/&/g, '&amp;')
                .replace(/</g, '&lt;')
                .replace(/>/g, '&gt;');
        }

        function round1(n) {
            return Math.round((Number(n) || 0) * 10) / 10;
        }

        function formatNumber(n) {
            return Number(n || 0).toLocaleString();
        }

        function loadAll() {
            var val = document.getElementById('<%= txtDate.ClientID %>').value;
            if (!val) return;

            var p = val.split("-");
            var year = parseInt(p[0], 10);
            var month = parseInt(p[1], 10);

            fetch("Order_dashboard.aspx/GetFullDashboard", {
                method: "POST",
                headers: { "Content-Type": "application/json; charset=utf-8" },
                body: JSON.stringify({ month: month, year: year })
            })
            .then(function (r) { return r.json(); })
            .then(function (res) {
                var d = res.d;
                if (typeof d === "string") d = JSON.parse(d);

                updateKPI(d);

                updateChart(dailyChart, d.daily);
                updateChart(monthlyChart, d.monthly);
                updateChart(yearlyChart, d.yearly);

                updateChart(dailyKMChart, d.dailyKM);
                updateChart(monthlyKMChart, d.monthlyKM);

                updateChart(driverChart, d.driver);
                updateChart(busChart, d.bus);

                updateLiveTable(d.live);
                updateAlerts(d.alerts);

                setLastRefresh();
            })
            .catch(function (err) {
                console.log(err);
            });
        }

        window.onload = function () {
            getDefaultMonth();
            initCharts();
            loadAll();
            setInterval(loadAll, 15000);
        };
    </script>
</body>
</html>