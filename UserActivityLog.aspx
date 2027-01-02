<%@ Page Language="VB" AutoEventWireup="false" CodeFile="UserActivityLog.aspx.vb" Inherits="UserActivityLog" %>

<!DOCTYPE html>
<html dir="rtl">
<head id="Head1" runat="server">
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <title>سجل المستخدمين</title>
    <link rel="stylesheet" href="css/tms-unified.css" />

    <style>
        body {
            font-family: Tahoma;
            background: #f4f6f8;
            margin: 0;
            padding: 20px;
        }

        .card {
            background: white;
            border-radius: 12px;
            padding: 18px;
            border: 1px solid #ddd;
        }

        h2 {
            display: none;
        }

        .filters {
            display: grid;
            grid-template-columns: repeat(5, 1fr);
            gap: 10px;
            margin-bottom: 15px;
        }

        .inp {
            padding: 8px;
            border: 1px solid #bbb;
            border-radius: 8px;
            font-family: Tahoma;
        }

        .btn {
            background: #7f0000;
            color: white;
            border: 0;
            padding: 9px 16px;
            border-radius: 8px;
            cursor: pointer;
            font-family: Tahoma;
            font-weight: bold;
        }

        .btn2 {
            background: #444;
        }

        .msg {
            color: #7f0000;
            font-weight: bold;
            margin-bottom: 10px;
        }

        .grid {
            width: 100%;
            border-collapse: collapse;
            background: white;
            font-size: 13px;
        }

        .grid th {
            background: #7f0000;
            color: white;
            padding: 8px;
            border: 1px solid #ccc;
        }

        .grid td {
            padding: 7px;
            border: 1px solid #ccc;
            text-align: center;
        }

        .details {
            text-align: right !important;
            max-width: 350px;
            white-space: normal;
        }
    </style>
<script src="js/tms-i18n.js"></script>
</head>

<body>
<form id="form1" runat="server">

    <div class="card">

        <h2 class="tms-hide-tab-header">سجل المستخدمين</h2>

        <asp:Label ID="lblMsg" runat="server" CssClass="msg"></asp:Label>

        <div class="filters">

            <asp:TextBox ID="txtFromDate" runat="server"
    CssClass="inp"></asp:TextBox>

<asp:TextBox ID="txtToDate" runat="server"
    CssClass="inp"></asp:TextBox>


            <asp:TextBox ID="txtUser" runat="server" CssClass="inp" placeholder="اسم المستخدم"></asp:TextBox>

            <asp:DropDownList ID="ddlAction" runat="server" CssClass="inp">
                <asp:ListItem Text="جميع الحركات" Value=""></asp:ListItem>
                <asp:ListItem Text="Login" Value="Login"></asp:ListItem>
                <asp:ListItem Text="Logout" Value="Logout"></asp:ListItem>
                <asp:ListItem Text="Create Order" Value="Create Order"></asp:ListItem>
                <asp:ListItem Text="Edit Order" Value="Edit Order"></asp:ListItem>
                <asp:ListItem Text="Delete POI" Value="Delete POI"></asp:ListItem>
                <asp:ListItem Text="Add POI" Value="Add POI"></asp:ListItem>
                <asp:ListItem Text="Edit POI" Value="Edit POI"></asp:ListItem>
                <asp:ListItem Text="Read Announcement" Value="Read Announcement"></asp:ListItem>
            </asp:DropDownList>

            <div>
                <asp:Button ID="btnSearch" runat="server" Text="بحث" CssClass="btn" />
                <asp:Button ID="btnExport" runat="server" Text="Excel" CssClass="btn btn2" />
            </div>

        </div>

        <asp:GridView ID="gvLogs" runat="server"
            CssClass="grid"
            AutoGenerateColumns="False"
            AllowPaging="True"
            PageSize="30"
            OnPageIndexChanging="gvLogs_PageIndexChanging">

            <Columns>

                <asp:BoundField DataField="LogID" HeaderText="#" />

                <asp:BoundField DataField="LogDate" HeaderText="التاريخ والوقت"
                    DataFormatString="{0:yyyy-MM-dd HH:mm:ss}" />

                <asp:BoundField DataField="UserName" HeaderText="المستخدم" />

                <asp:BoundField DataField="ActionType" HeaderText="الحركة" />

                <asp:BoundField DataField="PageName" HeaderText="الصفحة" />

                <asp:BoundField DataField="RecordID" HeaderText="رقم السجل" />

                <asp:BoundField DataField="Details" HeaderText="التفاصيل">
                    <ItemStyle CssClass="details" />
                </asp:BoundField>

                <asp:BoundField DataField="IPAddress" HeaderText="IP Address" />

            </Columns>

        </asp:GridView>

    </div>

</form>
</body>
</html>