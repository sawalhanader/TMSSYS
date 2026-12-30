
<%@ Page Language="VB" AutoEventWireup="false" %>

<!DOCTYPE html>
<html>
<head id="Head1" runat="server">
    <title>Royal Jordanian Arrival Schedule</title>

    <meta name="viewport"
          content="width=device-width, initial-scale=1" />

    <style>
        * {
            box-sizing: border-box;
        }

        body {
            margin: 0;
            font-family: Tahoma, Arial, sans-serif;
            background: #f4f5f7;
        }

        .header {
            background: #7f0000;
            color: white;
            padding: 15px 25px;
            display: flex;
            justify-content: space-between;
            align-items: center;
            flex-wrap: wrap;
            gap: 15px;
        }

        .title {
            font-size: 21px;
            font-weight: bold;
        }

        .subtitle {
            font-size: 12px;
            margin-top: 6px;
        }

        .actions {
            display: flex;
            align-items: center;
            gap: 8px;
            flex-wrap: wrap;
        }

        .search-box {
            padding: 11px 14px;
            border: 1px solid #ddd;
            border-radius: 8px;
            font-size: 14px;
            width: 170px;
            text-transform: uppercase;
        }

        .btn {
            background: white;
            color: #7f0000;
            border: none;
            border-radius: 8px;
            padding: 11px 18px;
            cursor: pointer;
            font-weight: bold;
        }

        .btn:hover {
            background: #f1f1f1;
        }

        .frame {
            width: 100%;
            height: calc(100vh - 95px);
            border: none;
            display: block;
            background: white;
        }

        @media (max-width: 700px) {
            .header {
                padding: 12px;
            }

            .title {
                font-size: 18px;
            }

            .search-box {
                width: 130px;
            }

            .frame {
                height: calc(100vh - 150px);
            }
        }
    </style>

    <script type="text/javascript">

        var arrivalURL = "https://fly.rj.com/arrivals/";
        var refreshInterval = 10 * 60 * 1000;

        function refreshArrivals() {
            var frame = document.getElementById("arrivalFrame");

            frame.src = arrivalURL;

            updateRefreshTime();
        }

        function updateRefreshTime() {
            var now = new Date();

            document.getElementById("lastRefresh").textContent =
                "Last refreshed: " + now.toLocaleTimeString();
        }

     
function searchFlight() {
    var flight = document.getElementById("txtFlight")
        .value.trim().toUpperCase();

    if (flight === "") {
        alert("Please enter a flight number.");
        return;
    }

    // Copy the flight number so it can be pasted
    // into the browser's Find box.
    if (navigator.clipboard && window.isSecureContext) {
        navigator.clipboard.writeText(flight).catch(function () {});
    }

    alert(
        "Flight: " + flight + "\n\n" +
        "Press Ctrl + F, then search for this flight number."
    );
}


        window.onload = function () {

            updateRefreshTime();

            document.getElementById("txtFlight")
                .addEventListener("keydown", function (event) {
                    if (event.key === "Enter") {
                        event.preventDefault();
                        searchFlight();
                    }
                });

            setInterval(function () {
                refreshArrivals();
            }, refreshInterval);
        };

    </script>
</head>

<body>

    <div class="header">

        <div>
            <div class="title">
                Royal Jordanian Arrival Schedule
            </div>

            <div class="subtitle">
                <span id="lastRefresh"></span>
                &nbsp; | &nbsp;
                Auto refresh every 10 minutes
            </div>
        </div>

        <div class="actions">

            <input
                type="text"
                id="txtFlight"
                class="search-box"
                placeholder="Flight No. RJ123"
                autocomplete="off" />

            <button
                type="button"
                class="btn"
                onclick="searchFlight()">
                Search Flight
            </button>

            <button
                type="button"
                class="btn"
                onclick="refreshArrivals()">
                &#8635; Refresh Now
            </button>

        </div>

    </div>

    <iframe
        id="arrivalFrame"
        class="frame"
        src="https://fly.rj.com/arrivals/"
        title="Royal Jordanian Arrivals">
    </iframe>

</body>
</html>
