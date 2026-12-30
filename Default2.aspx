<%@ Page Language="VB"    AutoEventWireup="false"    CodeFile="Default2.aspx.vb"    Inherits="_Default2"%>

<%@ Register Assembly="AjaxControlToolkit"
    Namespace="AjaxControlToolkit"
    TagPrefix="ajaxToolkit"
%>

<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <title>Bespoke ASP.NET Calendar (not using asp:calendar)</title>

    <style type="text/css">
        * {
            font-family: Arial, Gadget, sans-serif;
        }

        h1 {
            font-size: 10pt;
        }

        .calendar {
            margin: 1em;
            padding: 1em;
            border: 2px outset #cccccc;
            background-color: #eeeeee;
        }

        .calendarMonthSelector {
            padding: 0.25em;
            border: 1px solid #999999;
            background-color: #aa0000;
        }

        .calendarMonthSelector a {
            color: white;
            font-weight: bold;
        }

        .calendarDay {
            float: left;
            width: 200px;
            height: 200px;
            margin: 0.2em;
            padding: 0.1em;
            border: 1px solid #999999;
            background-color: white;
            font-size: x-small;
        }

        .event {
            display: block;
            margin: 0.25em auto 0.25em 1em;
            padding: 0.1em;
            cursor: pointer;
        }

        .eventDeleteCheck {
            margin: 0 5px 0 0;
            vertical-align: middle;
            cursor: pointer;
        }

        .eventText {
            vertical-align: middle;
        }

        .deleteSelectedLink {
            display: inline-block;
            margin-left: 12px;
            padding: 3px 8px;
            border: 1px solid white;
            background-color: white;
            color: #aa0000 !important;
            font-weight: bold;
            text-decoration: none;
        }

        .important {
            color: #990000;
            font-weight: bold;
        }

        .handlecss {
            width: 10px;
            height: 10px;
            background-color: red;
        }

        .resizablecss {
            padding: 0;
            border: 2px solid green;
            cursor: se-resize;
        }

        #overlay {
            position: fixed;
            top: 0;
            left: 0;
            z-index: 100;
            display: none;
            width: 100%;
            height: 100%;
            -moz-opacity: 0.7;
            -khtml-opacity: 0.7;
        }

        .content a {
            text-decoration: none;
        }

        .popup {
            position: fixed;
            z-index: 101;
            width: 100%;
            margin: 0 auto;
        }

        .content {
            position: relative;
            z-index: 103;
            width: 600px;
            min-width: 600px;
            min-height: 150px;
            margin: 100px auto;
            padding: 10px;
            background: #f3f3f3;
        }

        .content p {
            clear: both;
            color: #555555;
            text-align: justify;
        }

        .content p a {
            color: #d91900;
            font-weight: bold;
        }

        .content .x {
            position: relative;
            top: -25px;
            left: 22px;
            float: right;
            width: 34px;
            height: 35px;
        }

        .content .x:hover {
            cursor: pointer;
        }
    </style>

    <script type="text/javascript" src="https://code.jquery.com/jquery-1.8.2.js"></script>
    <script type="text/javascript">
        function myFunction() {
            document.getElementById("overlay").style.display = "block";
        }

        function off() {
            document.getElementById("overlay").style.display = "none";
        }
    </script>
</head>

<body>
    <form id="form1" runat="server">
        <div id="overlay">
            <div class="content">
                <table>
                    <tr>
                        <td>
                            <asp:Label ID="Label1" runat="server" Text="Date"></asp:Label>
                        </td>
                        <td>
                            <asp:TextBox ID="TextBox1" runat="server"></asp:TextBox>
                        </td>
                    </tr>
                    <tr>
                        <td>
                            <asp:Label ID="Label2" runat="server" Text="MyEvent"></asp:Label>
                        </td>
                        <td>
                            <asp:TextBox ID="TextBox2" runat="server"
                                TextMode="MultiLine" Width="500px"></asp:TextBox>
                        </td>
                    </tr>
                    <tr>
                        <td>
                            <asp:Label ID="Label3" runat="server" Text="Important"></asp:Label>
                        </td>
                        <td>
                            <asp:DropDownList ID="DropDownList1" runat="server">
                                <asp:ListItem>True</asp:ListItem>
                                <asp:ListItem>False</asp:ListItem>
                            </asp:DropDownList>
                        </td>
                    </tr>
                </table>

                <br />
                <br />

                <table>
                    <tr>
                        <td></td>
                        <td></td>
                        <td width="30">
                            <asp:LinkButton ID="LinkButton2" runat="server"
                                Text="close" ForeColor="Red"
                                OnClientClick="off()"></asp:LinkButton>
                        </td>
                        <td width="15"></td>
                        <td width="30">
                            <asp:LinkButton ID="LinkButton1" runat="server"
                                Text="Submit" ForeColor="Blue"></asp:LinkButton>
                        </td>
                    </tr>
                </table>
            </div>
        </div>

        <asp:ScriptManager ID="ScriptManager1" runat="server"></asp:ScriptManager>
        <asp:Literal runat="server" ID="ltl_output" />

        <asp:Panel ID="pnl_calendar" runat="server" CssClass="calendar">
            <asp:Panel ID="pnl_monthSelector" runat="server" CssClass="calendarMonthSelector">
                <asp:DropDownList ID="ddl_month" runat="server" />
                <asp:DropDownList ID="ddl_year" runat="server" />
                <asp:LinkButton ID="lnk_loadCalendar" runat="server" Text="Go" />
                <asp:LinkButton ID="btnDeleteSelected" runat="server"
                    Text="Delete Selected"
                    CssClass="deleteSelectedLink"
                    CausesValidation="false"
                    OnClientClick="return confirm('Delete the selected note(s) permanently?');" />
            </asp:Panel>

            <asp:Repeater ID="rpt_calendar" runat="server">
                <ItemTemplate>
                    <ajaxToolkit:ResizableControlExtender
                        ID="ResizableControlExtender1"
                        runat="server"
                        TargetControlID="pnl_calendarDay"
                        HandleCssClass="handlecss"
                        ResizableCssClass="resizablecss"
                        MaximumHeight="700"
                        MaximumWidth="700"
                        MinimumHeight="200"
                        MinimumWidth="200"
                        HandleOffsetX="2"
                        HandleOffsetY="2" />

                    <asp:Panel ID="pnl_calendarDay" runat="server" CssClass="calendarDay">
                        <asp:LinkButton ID="lnk_dayLink" runat="server" />
                        <asp:Literal ID="ltl_dayEvents" runat="server" />
                    </asp:Panel>
                </ItemTemplate>
            </asp:Repeater>

            <div style="clear: both; height: 0; overflow: hidden;">&nbsp;</div>
        </asp:Panel>
    </form>
</body>
</html>
