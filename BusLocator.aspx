<%@ Page Language="VB" AutoEventWireup="false" CodeFile="BusLocator.aspx.vb" Inherits="BusLocator" %>
<!DOCTYPE html>
<html>
<head id="Head1" runat="server">
    <title>TMS - Bus Locator</title>
    <meta http-equiv="X-UA-Compatible" content="IE=edge" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <style type="text/css">
        body {
            margin: 0;
            padding: 28px;
            background: #f3f5f7;
            color: #203d5e;
            font-family: Tahoma, Arial, sans-serif;
        }
        .panel {
            max-width: 680px;
            margin: 40px auto;
            padding: 24px;
            background: #ffffff;
            border: 1px solid #cbd3da;
        }
        .title {
            font-size: 20px;
            font-weight: bold;
            margin-bottom: 10px;
        }
        .message {
            line-height: 1.7;
            color: #7f0000;
        }
    </style>
<link rel="stylesheet" href="css/tms-unified.css" />
<script src="js/tms-i18n.js"></script>
</head>
<body>
<form id="form1" runat="server">
    <div class="panel">
        <div class="title tms-hide-tab-header">Bus Locator</div>
        <asp:Label ID="lblMessage"
            runat="server"
            CssClass="message"
            Text="Opening the live fleet locator..."></asp:Label>
    </div>
</form>
</body>
</html>
