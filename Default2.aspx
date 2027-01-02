<%@ Page Language="VB"    AutoEventWireup="false"    CodeFile="Default2.aspx.vb"    Inherits="_Default2"%>

<%@ Register Assembly="AjaxControlToolkit"
    Namespace="AjaxControlToolkit"
    TagPrefix="ajaxToolkit"
%>

<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <meta charset="utf-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <title>Notes Calendar | TMS</title>
    <link rel="stylesheet" href="css/tms-unified.css" />

    <style type="text/css">
        :root {
            color-scheme: light;
            --notes-ink: #172235;
            --notes-muted: #65748b;
            --notes-line: #e2e8f0;
            --notes-brand: #1d4e78;
            --notes-brand-dark: #123452;
            --notes-error: #b42318;
            --notes-surface: #ffffff;
            --notes-background: #f2f5f9;
        }

        * { box-sizing: border-box; }

        body {
            margin: 0;
            padding: 8px 12px;
            height: 100vh;
            overflow: hidden;
            display: flex;
            flex-direction: column;
            background: var(--notes-background);
            color: var(--notes-ink);
            font-family: "Segoe UI", Tahoma, Arial, sans-serif;
        }

        body.modal-open { overflow: hidden; }
        #form1 { width: 100%; max-width: 1600px; height: 100%; min-height: 0; margin: 0 auto; display: flex; flex-direction: column; }

        .calendar {
            margin: 0;
            padding: 12px 14px;
            flex: 1;
            min-height: 0;
            display: flex;
            flex-direction: column;
            border: 1px solid var(--notes-line);
            border-radius: 16px;
            background: var(--notes-surface);
            box-shadow: 0 8px 24px rgba(27, 44, 71, .06);
        }

        .calendar-heading { display: none; }

        .calendarMonthSelector {
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 10px;
            flex-wrap: wrap;
            flex: none;
            margin-bottom: 8px;
            padding: 8px 12px;
            border: 1px solid var(--notes-line);
            border-radius: 12px;
            background: #f8fafc;
        }

        .calendarFilters, .calendarActions { display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }
        .calendar-filter { display: inline-flex; align-items: center; gap: 6px; color: var(--notes-muted); font-size: 12px; font-weight: 700; }
        .calendar-select {
            min-width: 120px;
            height: 34px;
            padding: 0 10px;
            border: 1px solid #cbd5e1;
            border-radius: 8px;
            background: #fff;
            color: var(--notes-ink);
            font: inherit;
        }

        .calendar-select:focus-visible, .eventDeleteCheck:focus-visible, .dayLink:focus-visible {
            outline: 3px solid #94b9f5;
            outline-offset: 2px;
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

        .calendarWeekdays, .calendarGrid {
            display: grid;
            grid-template-columns: repeat(7, minmax(0, 1fr));
            gap: 6px;
        }

        .calendarWeekdays { flex: none; margin-bottom: 4px; }
        .calendarWeekdays div { padding: 4px 2px; color: var(--notes-muted); font-size: 12px; font-weight: 800; text-align: center; }

        .calendarGrid {
            flex: 1;
            min-height: 0;
            grid-auto-rows: minmax(0, 1fr);
        }

        .calendarDay {
            display: flex;
            min-width: 0;
            min-height: 0;
            height: 100%;
            flex-direction: column;
            padding: 6px;
            overflow-y: auto;
            overflow-x: hidden;
            border: 1px solid var(--notes-line);
            border-radius: 10px;
            background: #fff;
            box-shadow: 0 1px 4px rgba(27, 44, 71, .03);
            font-size: 12px;
        }

        .calendarGrid > .calendarDay {
            position: relative !important;
            inset: auto !important;
        }

        .calendarDay.today { border-color: var(--tms-brand-accent); box-shadow: inset 0 0 0 1px var(--tms-brand-accent); }
        .calendarDay a.dayLink {
            display: flex;
            min-height: 22px;
            flex: none;
            align-items: center;
            justify-content: space-between;
            gap: 4px;
            margin: 0 0 4px;
            padding: 2px 6px;
            border-radius: 6px;
            color: var(--notes-ink);
            font-size: 12px;
            font-weight: 800;
            text-decoration: none;
        }

        .calendarDay a.dayLink:hover { background: var(--tms-brand-soft); color: var(--notes-brand-dark); }
        .dayEvents { display: grid; align-content: start; gap: 5px; }

        .event {
            display: flex;
            min-width: 0;
            align-items: flex-start;
            gap: 7px;
            margin: 0;
            padding: 7px 8px;
            border: 1px solid #dce5ef;
            border-radius: 8px;
            background: #f6f9fc;
            color: #33445b;
            cursor: pointer;
        }

        .event.important { border-color: var(--tms-brand-border); background: var(--tms-brand-soft); color: var(--notes-brand-dark); font-weight: 700; }
        .eventDeleteCheck { flex: 0 0 auto; width: 16px; height: 16px; margin: 1px 0 0; accent-color: var(--notes-brand); cursor: pointer; }
        .eventText { min-width: 0; overflow-wrap: anywhere; line-height: 1.45; }

        .handlecss { width: 12px; height: 12px; border-radius: 3px; background: var(--notes-brand); }
        .resizablecss { border: 2px solid var(--notes-brand); cursor: se-resize; }

        .status {
            margin: 0 0 14px;
            padding: 10px 13px;
            border: 1px solid var(--notes-line);
            border-radius: 10px;
            background: #f8fafc;
            color: #34445a;
            font-size: 14px;
        }

        .status:empty { display: none; }
        .error-message { color: var(--notes-error); font-weight: 700; }

        .modal-backdrop {
            position: fixed;
            z-index: 10000;
            inset: 0;
            display: grid;
            place-items: center;
            padding: 18px;
            overflow-y: auto;
            background: rgba(15, 23, 42, .62);
            backdrop-filter: blur(5px);
        }

        .modal-backdrop[hidden] { display: none; }
        .modal-card {
            width: min(100%, 560px);
            max-height: min(90vh, 760px);
            overflow-y: auto;
            border: 1px solid rgba(255,255,255,.55);
            border-radius: 18px;
            background: #fff;
            box-shadow: 0 24px 70px rgba(0,0,0,.26);
        }

        .modal-header { display: flex; align-items: flex-start; justify-content: space-between; gap: 14px; padding: 22px 24px 16px; border-bottom: 1px solid var(--notes-line); }
        .modal-header h2 { margin: 0 0 4px; font-size: 21px; }
        .modal-header p { margin: 0; color: var(--notes-muted); font-size: 13px; }
        .modal-close {
            display: grid;
            width: 38px;
            height: 38px;
            flex: 0 0 auto;
            place-items: center;
            border: 1px solid var(--notes-line);
            border-radius: 10px;
            background: #fff;
            color: var(--notes-muted);
            font-size: 23px;
            line-height: 1;
            cursor: pointer;
        }

        .modal-close:hover { background: #f8fafc; color: var(--notes-ink); }
        .modal-body { display: grid; gap: 16px; padding: 20px 24px; }
        .modal-field { display: grid; gap: 7px; color: #34445a; font-size: 13px; font-weight: 700; }
        .modal-input {
            width: 100%;
            min-height: 43px;
            padding: 10px 12px;
            border: 1px solid #cbd5e1;
            border-radius: 9px;
            background: #fff;
            color: var(--notes-ink);
            font: inherit;
            font-size: 14px;
        }

        textarea.modal-input { min-height: 150px; resize: vertical; line-height: 1.5; }
        .modal-input:focus { border-color: var(--tms-brand-accent); outline: 3px solid rgba(47,116,173,.16); }
        .modal-footer { display: flex; justify-content: flex-end; gap: 9px; padding: 0 24px 22px; }

        @media (max-width: 1100px) {
            .calendarWeekdays, .calendarGrid { grid-template-columns: repeat(4, minmax(0, 1fr)); }
            .calendarWeekdays { display: none; }
            .calendarDay { grid-column-start: auto !important; }
            body { height: auto; min-height: 100vh; overflow-x: hidden; overflow-y: auto; }
            #form1 { height: auto; min-height: 100vh; }
            .calendar { flex: none; min-height: calc(100vh - 16px); }
            .calendarGrid {
                display: grid;
                flex: none;
                grid-auto-flow: row;
                grid-auto-rows: minmax(150px, auto);
            }
            .calendarDay { min-height: 150px; height: auto; }
        }

        @media (max-width: 760px) {
            body { padding: 10px; }
            .calendar { min-height: calc(100vh - 20px); }
            .calendarWeekdays { display: none; }
            .calendarGrid { grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 8px; }
            .calendarDay { min-height: 170px; }
            .calendarMonthSelector { align-items: stretch; }
            .calendarFilters, .calendarActions { width: 100%; }
            .calendarFilters > *, .calendarActions > * { flex: 1 1 120px; }
            .calendar-select { width: 100%; min-width: 0; }
            .notes-button { width: 100%; }
        }

        @media (max-width: 480px) {
            .calendar { padding: 14px; border-radius: 14px; }
            .calendarGrid { grid-template-columns: minmax(0, 1fr); }
            .calendarGrid { grid-auto-rows: minmax(130px, auto); }
            .calendarDay { min-height: 130px; }
            .calendar-heading { margin-bottom: 16px; }
            .calendarMonthSelector { padding: 10px; }
            .calendarFilters { display: grid; grid-template-columns: 1fr 1fr; }
            .modal-header { padding: 18px 18px 14px; }
            .modal-body { padding: 18px; }
            .modal-footer { padding: 0 18px 18px; }
        }

        @media (prefers-reduced-motion: reduce) {
            *, *::before, *::after { scroll-behavior: auto !important; transition-duration: .01ms !important; }
        }
    </style>

    <script type="text/javascript">
        function myFunction() {
            var overlay = document.getElementById("overlay");
            if (!overlay) return;
            overlay.hidden = false;
            overlay.setAttribute("aria-hidden", "false");
            document.body.classList.add("modal-open");
            var note = overlay.querySelector("textarea, input, select");
            if (note) note.focus();
        }

        function off() {
            var overlay = document.getElementById("overlay");
            if (!overlay) return;
            overlay.hidden = true;
            overlay.setAttribute("aria-hidden", "true");
            document.body.classList.remove("modal-open");
        }

        document.addEventListener("keydown", function (event) {
            var overlay = document.getElementById("overlay");
            if (!overlay || overlay.hidden) return;
            if (event.key === "Escape") {
                off();
                return;
            }
            if (event.key === "Tab") {
                var focusable = overlay.querySelectorAll("a[href], button:not([disabled]), input:not([disabled]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex='-1'])");
                if (!focusable.length) return;
                var first = focusable[0];
                var last = focusable[focusable.length - 1];
                if (event.shiftKey && document.activeElement === first) {
                    event.preventDefault();
                    last.focus();
                } else if (!event.shiftKey && document.activeElement === last) {
                    event.preventDefault();
                    first.focus();
                }
            }
        });

        document.addEventListener("click", function (event) {
            if (event.target && event.target.id === "overlay") off();
        });

        document.addEventListener("DOMContentLoaded", function () {
            var overlay = document.getElementById("overlay");
            if (overlay) overlay.setAttribute("aria-hidden", overlay.hidden ? "true" : "false");
        });
    </script>
<script src="js/tms-i18n.js"></script>
</head>

<body>
    <form id="form1" runat="server">
        <div id="overlay" class="modal-backdrop" role="dialog" aria-modal="true" aria-labelledby="modalTitle" aria-describedby="modalDescription" aria-hidden="true" hidden="hidden">
            <section class="modal-card">
                <header class="modal-header">
                    <div>
                        <h2 id="modalTitle">Add a note</h2>
                        <p id="modalDescription">Choose a date, add a note, and mark it important if needed.</p>
                    </div>
                    <asp:LinkButton ID="LinkButton2" runat="server" CssClass="modal-close" Text="×" ToolTip="Close dialog" aria-label="Close dialog" OnClientClick="off(); return false;" />
                </header>
                <div class="modal-body">
                    <div class="modal-field">
                        <asp:Label ID="Label1" runat="server" AssociatedControlID="TextBox1" Text="Date (DD/MM/YYYY)" />
                        <asp:TextBox ID="TextBox1" runat="server" CssClass="modal-input" />
                    </div>
                    <div class="modal-field">
                        <asp:Label ID="Label2" runat="server" AssociatedControlID="TextBox2" Text="Note" />
                        <asp:TextBox ID="TextBox2" runat="server" CssClass="modal-input" TextMode="MultiLine" />
                    </div>
                    <div class="modal-field">
                        <asp:Label ID="Label3" runat="server" AssociatedControlID="DropDownList1" Text="Importance" />
                        <asp:DropDownList ID="DropDownList1" runat="server" CssClass="modal-input">
                            <asp:ListItem>True</asp:ListItem>
                            <asp:ListItem>False</asp:ListItem>
                        </asp:DropDownList>
                    </div>
                </div>
                <footer class="modal-footer">
                    <asp:LinkButton ID="LinkButton1" runat="server" CssClass="notes-button primary" Text="Save note" />
                </footer>
            </section>
        </div>

        <asp:ScriptManager ID="ScriptManager1" runat="server"></asp:ScriptManager>
        <div class="status" role="status" aria-live="polite"><asp:Literal runat="server" ID="ltl_output" /></div>

        <asp:Panel ID="pnl_calendar" runat="server" CssClass="calendar">
            <header class="calendar-heading">
                <h1>Notes calendar</h1>
                <p>Select a day to add a note. Mark notes for deletion using their checkboxes.</p>
            </header>
            <asp:Panel ID="pnl_monthSelector" runat="server" CssClass="calendarMonthSelector">
                <div class="calendarFilters">
                    <label class="calendar-filter">Month
                        <asp:DropDownList ID="ddl_month" runat="server" CssClass="calendar-select" />
                    </label>
                    <label class="calendar-filter">Year
                        <asp:DropDownList ID="ddl_year" runat="server" CssClass="calendar-select" />
                    </label>
                    <asp:LinkButton ID="lnk_loadCalendar" runat="server" Text="Show month" CssClass="notes-button" />
                </div>
                <div class="calendarActions">
                    <asp:LinkButton ID="btnDeleteSelected" runat="server"
                        Text="Delete selected"
                        CssClass="notes-button deleteSelectedLink"
                        CausesValidation="false"
                        OnClientClick="return confirm('Delete the selected note(s) permanently?');" />
                </div>
            </asp:Panel>

            <div class="calendarWeekdays" aria-hidden="true">
                <div>Sun</div><div>Mon</div><div>Tue</div><div>Wed</div><div>Thu</div><div>Fri</div><div>Sat</div>
            </div>
            <div class="calendarGrid">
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
                        MinimumHeight="160"
                        MinimumWidth="180"
                        HandleOffsetX="2"
                        HandleOffsetY="2" />

                    <asp:Panel ID="pnl_calendarDay" runat="server" CssClass="calendarDay">
                        <asp:LinkButton ID="lnk_dayLink" runat="server" />
                        <div class="dayEvents"><asp:Literal ID="ltl_dayEvents" runat="server" /></div>
                    </asp:Panel>
                </ItemTemplate>
            </asp:Repeater>
            </div>
        </asp:Panel>
    </form>
</body>
</html>
