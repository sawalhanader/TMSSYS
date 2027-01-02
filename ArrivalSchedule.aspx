<%@ Page Language="VB" AutoEventWireup="false" %>

<!DOCTYPE html>
<html>
<head id="Head1" runat="server">
    <title>Royal Jordanian Arrival Schedule</title>
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <link rel="stylesheet" href="css/tms-unified.css" />
    <style>
        * { box-sizing: border-box; }
        html, body {
            margin: 0;
            padding: 0;
            width: 100%;
            height: 100%;
            overflow: hidden;
            background: #f4f5f7;
        }
        .frame {
            width: 100%;
            height: 100vh;
            border: none;
            display: block;
            background: white;
        }
    </style>
    <script type="text/javascript">
        var arrivalURL = "https://fly.rj.com/arrivals/";
        var refreshInterval = 10 * 60 * 1000;
        window.onload = function () {
            setInterval(function () {
                var frame = document.getElementById("arrivalFrame");
                if (frame) frame.src = arrivalURL;
            }, refreshInterval);
        };
    </script>
<script src="js/tms-i18n.js"></script>
</head>
<body>
    <iframe
        id="arrivalFrame"
        class="frame"
        src="https://fly.rj.com/arrivals/"
        title="Royal Jordanian Arrivals">
    </iframe>
</body>
</html>
