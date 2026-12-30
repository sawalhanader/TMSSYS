<%@ Page CompilerOptions="/r:/site/bin_dotnet/mscorlib.dll /r:/site/bin_dotnet/netstandard.dll" Language="VB" AutoEventWireup="false" CodeFile="TMS.aspx.vb" Inherits="TMS" MaintainScrollPositionOnPostBack="false" ResponseEncoding="utf-8" %>
<script runat="server">
Private Function V30Grant(ByVal column As String) As Boolean
    Dim uid As Integer
    If Not Integer.TryParse(Convert.ToString(Session("UserID")), uid) OrElse uid <= 0 Then Return False
    Dim allowed As String() = {"SpeedAlarmAccess","SpeedAlarmCallAccess","SpeedAlarmLogAccess","SpeedAlarmCloseAccess","SpeedAlarmSettingsAccess","CrewGPSHoverAccess","CrewGPSNavigationAccess","BusDriverManagementAccess","CrewModificationAccess","CityTerminalShuttleAccess","CityTerminalRegistrationAccess"}
    If Array.IndexOf(allowed, column) < 0 Then Return False
    Try
        Dim cacheKey As String = "V30Grant." & column
        If Context.Items(cacheKey) IsNot Nothing Then Return CBool(Context.Items(cacheKey))
        Dim result As Boolean = False
        Using con As New Microsoft.Data.SqlClient.SqlConnection(System.Configuration.ConfigurationManager.ConnectionStrings("constr").ConnectionString)
            Using cmd As New Microsoft.Data.SqlClient.SqlCommand("SELECT CASE WHEN per=3 THEN 1 WHEN per IN (2,4,5) THEN CONVERT(int,ISNULL([" & column & "],0)) ELSE 0 END FROM dbo.userr WHERE ID=@ID AND per=@Role", con)
                cmd.Parameters.Add("@ID", System.Data.SqlDbType.Int).Value = uid
                cmd.Parameters.Add("@Role", System.Data.SqlDbType.Int).Value = Convert.ToInt32(Session("per"))
                con.Open()
                Dim v As Object = cmd.ExecuteScalar()
                result = v IsNot Nothing AndAlso v IsNot DBNull.Value AndAlso Convert.ToInt32(v)=1
            End Using
        End Using
        Context.Items(cacheKey)=result
        Return result
    Catch
        Return False
    End Try
End Function
Private Function V30Gps(ByVal column As String) As Boolean
 Return String.Equals(System.Configuration.ConfigurationManager.AppSettings("TmsGpsLiveEnabled"), "true", StringComparison.OrdinalIgnoreCase) AndAlso V30Grant(column)
End Function
</script>
<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
<title>Transportation Roster</title>
<meta http-equiv="X-UA-Compatible" content="IE=edge" />
<script type="text/javascript">
    /* Apply saved DM Note width before the grid paints; no measuring/reflow on load. */
    (function () {
        var w = 340;
        try {
            var saved = parseInt(localStorage.getItem('tmsRosterDMNoteWidth'), 10);
            if (!isNaN(saved)) w = Math.max(160, Math.min(1400, saved));
        } catch (ignore) { }
        window.tmsManualDmWidth = w;
        if (document.documentElement.style.setProperty) {
            document.documentElement.style.setProperty('--tmsDmWidth', w + 'px');
        }
    })();
</script>
<!-- jQuery + jQuery UI + Timepicker: same setup used by order.aspx -->
<script src="https://ajax.googleapis.com/ajax/libs/jquery/1.12.4/jquery.min.js" type="text/javascript"></script>
<script src="https://ajax.googleapis.com/ajax/libs/jqueryui/1.12.1/jquery-ui.min.js" type="text/javascript"></script>
<link rel="stylesheet" href="https://ajax.googleapis.com/ajax/libs/jqueryui/1.12.1/themes/smoothness/jquery-ui.css" />
<script src="js/Timepicker.js" type="text/javascript"></script>
<link rel="stylesheet" href="css/timepicker-addon.css" />
<style type="text/css">
html,
body {
height: 100%;
margin: 0;
padding: 0;
overflow: hidden;
}
body {
background: #f3f5f7;
font-family: Tahoma, Arial, sans-serif;
font-size: 13px;
color: #222222;
}
.roster-cell-input {
width: 100%;
min-width: 65px;
height: 24px;
padding: 2px 4px;
margin: 0;
border: 1px solid transparent;
background-color: transparent;
color: #222222;
font-family: Tahoma, Arial, sans-serif;
font-size: 12px;
text-align: center;
box-sizing: border-box;
}
.roster-cell-input:hover {
background-color: #fffde8;
border-color: #d6c875;
}
.roster-cell-input:focus {
background-color: #ffffff;
border: 1px solid #3578b8;
outline: none;
}
.roster-cell-note {
min-width: 160px;
text-align: left;
}
.roster-cell-bus {
width: 80px;
min-width: 80px;
font-weight: bold;
}
.roster-cell-id {
width: 70px;
min-width: 70px;
}
.roster-driver-display {
display: block;
min-width: 130px;
padding: 3px 5px;
white-space: nowrap;
}
.roster-fixed-header {
position: fixed;
top: 50px;
right: 0;
left: 0;
z-index: 10000;
padding: 8px 12px;
background: #f3f5f7;
border-bottom: 1px solid #aab5bf;
}
.page-title {
margin-bottom: 6px;
padding: 9px 12px;
background: #203d5e;
color: #ffffff;
font-size: 17px;
font-weight: bold;
border-radius: 4px;
}
.toolbar
{
display: flex;
flex-wrap: wrap;
align-items: center;
gap: 7px;
padding: 9px 10px;
background: #ffffff;
border: 1px solid #d5dce3;
border-radius: 8px;
box-shadow: 0 2px 7px rgba(32, 61, 94, 0.08);
white-space: normal;
overflow: visible;
box-sizing: border-box;
}
.toolbar-label
{
display: inline-flex;
align-items: center;
margin: 0;
font-weight: bold;
color: #203d5e;
vertical-align: middle;
}
.toolbar-textbox
{
width: 180px;
height: 32px;
padding: 4px 9px;
border: 1px solid #b8c3ce;
border-radius: 6px;
background: #ffffff;
font-family: Tahoma, Arial, sans-serif;
vertical-align: middle;
box-sizing: border-box;
transition: border-color 0.15s ease, box-shadow 0.15s ease;
}
.toolbar-textbox:focus
{
border-color: #2f6fa8;
box-shadow: 0 0 0 3px rgba(47, 111, 168, 0.13);
outline: none;
}
.roster-date-textbox {
width: 110px;
color: #ce3000;
background: #ffffff;
cursor: pointer;
}
.toolbar-button
{
height: 32px;
margin: 0;
padding: 0 14px;
border: 1px solid #203d5e;
border-radius: 6px;
background: linear-gradient(to bottom, #2e5b86 0%, #203d5e 100%);
color: #ffffff;
font-family: Tahoma, Arial, sans-serif;
font-weight: bold;
cursor: pointer;
vertical-align: middle;
box-shadow: 0 2px 4px rgba(32, 61, 94, 0.16);
transition: transform 0.12s ease, box-shadow 0.12s ease;
}
.toolbar-button:hover
{
background: linear-gradient(to bottom, #356b9f 0%, #274d72 100%);
transform: translateY(-1px);
box-shadow: 0 3px 7px rgba(32, 61, 94, 0.23);
}
.toolbar-separator
{
display: inline-block;
width: 1px;
height: 28px;
margin: 0 5px;
background: #d4dce3;
vertical-align: middle;
}
.status-label {
display: inline-block;
margin-left: 15px;
color: #4d5d6c;
font-size: 12px;
vertical-align: middle;
}
.error-message {
display: block;
margin-top: 6px;
padding: 7px;
background: #fdecec;
color: #a30000;
border: 1px solid #e5aaaa;
border-radius: 3px;
}
.success-message {
display: block;
margin-top: 6px;
padding: 7px;
background: #eaf7ed;
color: #176b35;
border: 1px solid #a8d6b1;
border-radius: 3px;
}
.grid-container {
position: fixed;
right: 8px;
bottom: 8px;
left: 8px;
overflow-x: scroll;
overflow-y: scroll;
background: #ffffff;
border: 1px solid #9faeba;
}
.roster-grid {
width: auto !important;
min-width: 2850px;
border-collapse: collapse;
background: #ffffff;
table-layout: auto;
}
.roster-grid th {
position: relative;
padding: 9px 7px;
background: #203d5e;
color: #ffffff;
border: 1px solid #405a75;
text-align: center;
white-space: nowrap;
font-weight: bold;
}
.roster-grid td {
padding: 7px;
border: 1px solid #d7dde2;
vertical-align: middle;
text-align: center;
white-space: nowrap;
}
.roster-grid tr:hover td {
background-color: #eef5fb;
}
.flight-group-even td {
background-color: #ffffff;
}
.flight-group-odd td {
background-color: #f7f9fb;
}
.first-flight-row td {
border-top: 2px solid #71869b;
}
.mobile-link {
color: #0066cc;
font-weight: bold;
cursor: pointer;
text-decoration: underline;
}
.call-time {
display: inline-block;
min-width: 45px;
color: #176b35;
font-weight: bold;
}
.search-focused-row td {
background-color: #fff3a6 !important;
border-top: 2px solid #d79b00 !important;
border-bottom: 2px solid #d79b00 !important;
font-weight: bold;
}
.status-called td,
.status-called:hover td {
background-color: #add8e6 !important;
}
.status-deleted td,
.status-deleted:hover td {
background-color: #ff8c00 !important;
}
.status-switched td,
.status-switched:hover td,
.status-inserted td,
.status-inserted:hover td {
background-color: #ee82ee !important;
}
.status-alone td,
.status-alone:hover td {
background-color: #d2b48c !important;
}
.status-late td,
.status-late:hover td {
background-color: #ffcccc !important;
}
.roster-context-menu {
position: fixed;
display: none;
width: 210px;
padding: 5px 0;
background: #ffffff;
border: 1px solid #777777;
box-shadow: 2px 2px 6px #777777;
z-index: 999999;
font-family: Tahoma, Arial, sans-serif;
font-size: 18px;
text-align: center;
}
.roster-context-menu-item {
display: block;
width: 100%;
padding: 7px 10px;
border: 0;
background: #ffffff;
color: #111111;
font-family: Tahoma, Arial, sans-serif;
font-size: 18px;
text-align: center;
cursor: pointer;
}
.roster-context-menu-item:hover {
background: #203d5e;
color: #ffffff;
}
.roster-context-menu-separator {
height: 1px;
margin: 3px 0;
background: #d5d5d5;
}
.context-selected-row td {
outline: 2px solid #174d87;
}
.insert-popup-overlay {
position: fixed;
display: none;
top: 0;
right: 0;
bottom: 0;
left: 0;
background: #777777;
filter: alpha(opacity=60);
opacity: 0.60;
z-index: 999990;
}
.insert-popup-window {
position: fixed;
display: none;
width: 720px;
max-height: 80%;
left: 50%;
top: 50%;
margin-left: -360px;
margin-top: -260px;
background: #f5f5f5;
border: 1px solid #6383a3;
z-index: 999999;
font-family: Tahoma, Arial, sans-serif;
font-size: 13px;
box-shadow: 0 0 12px #333333;
overflow: auto;
}
.insert-popup-header {
height: 34px;
line-height: 34px;
padding-left: 12px;
background: #d7e7f5;
border-bottom: 1px solid #9bb3c9;
font-size: 14px;
font-weight: bold;
color: #222222;
}
.insert-popup-close {
float: right;
width: 34px;
height: 26px;
margin: 4px;
border: 1px solid #993333;
background: #d9534f;
color: #ffffff;
font-size: 16px;
font-weight: bold;
cursor: pointer;
}
.insert-popup-body {
padding: 16px;
}
.insert-popup-row {
clear: both;
min-height: 37px;
margin-bottom: 7px;
}
.insert-popup-label {
display: inline-block;
width: 105px;
font-weight: bold;
}
.insert-popup-value {
display: inline-block;
min-width: 230px;
color: #174d87;
font-weight: bold;
}
.insert-id-textbox {
width: 145px;
height: 26px;
padding: 2px 5px;
border: 1px solid #999999;
}
.insert-popup-button {
min-width: 85px;
height: 30px;
margin-left: 6px;
border: 1px solid #506d89;
background: #e5e5e5;
color: #111111;
cursor: pointer;
font-family: Tahoma, Arial, sans-serif;
}
.insert-popup-button:hover {
background: #d3e5f3;
}
.insert-popup-message {
display: block;
min-height: 22px;
margin: 8px 0;
font-weight: bold;
}
.insert-switch-box {
margin: 12px 0;
padding: 12px;
border: 2px solid #d39b2a;
background: #fff8e6;
}
.insert-switch-title {
font-size: 14px;
font-weight: bold;
color: #8a5a00;
margin-bottom: 8px;
}
.insert-switch-history {
white-space: normal;
line-height: 1.6;
color: #222222;
}
.insert-switch-current {
margin-top: 10px;
padding: 8px;
border: 1px solid #d39b2a;
background: #ffffff;
font-weight: bold;
}
.insert-switch-history {
overflow-x: auto;
}
.insert-switch-table {
width: 100%;
border-collapse: collapse;
background: #ffffff;
font-size: 12px;
margin-top: 8px;
}
.insert-switch-table th,
.insert-switch-table td {
border: 1px solid #c7c7c7;
padding: 6px 7px;
text-align: left;
vertical-align: top;
white-space: nowrap;
}
.insert-switch-table th {
background: #e7eef5;
font-weight: bold;
}
.insert-switch-active-row td {
background: #fff0c7;
font-weight: bold;
}
.insert-switch-new-duty {
margin-top: 12px;
padding: 9px;
border: 1px solid #7fa1c2;
background: #eef6ff;
font-weight: bold;
}
.insert-switch-confirm-text {
margin-top: 10px;
font-weight: bold;
color: #8a5a00;
}
.insert-preview-grid {
width: 100%;
margin-top: 12px;
border-collapse: collapse;
background: #ffffff;
}
.insert-preview-grid th {
padding: 7px;
border: 1px solid #777777;
background: #e6edf4;
color: #111111;
}
.insert-preview-grid td {
padding: 7px;
border: 1px solid #999999;
text-align: center;
}
.refresh-overlay {
position: fixed;
right: 15px;
bottom: 28px;
display: none;
padding: 7px 12px;
background: #203d5e;
color: #ffffff;
border-radius: 4px;
font-size: 12px;
z-index: 1000000;
}
.ui-datepicker {
z-index: 1000001 !important;
}
/* Three-level sliding hover menu:
Level 1: Alone
Level 2: SMS / CALL / EMAIL
Level 3: Pickup_Drop-off / Drop-off / Pickup */
.roster-context-menu
{
position: fixed;
display: none;
width: 106px;
padding: 0;
background: #f4f4f4;
border: 1px solid #777777;
box-shadow: none;
z-index: 999999;
font-family: Tahoma, Arial, sans-serif;
font-size: 14px;
text-align: left;
overflow: visible;
}
.roster-context-holder
{
position: relative;
overflow: visible;
}
.roster-context-root-item,
.roster-context-menu-item
{
position: relative;
display: block;
width: 100%;
height: 28px;
line-height: 28px;
padding: 0 28px 0 10px;
margin: 0;
border: 0;
border-bottom: 1px solid #cccccc;
background: #f4f4f4;
color: #111111;
font-family: Tahoma, Arial, sans-serif;
font-size: 14px;
text-align: left;
white-space: nowrap;
cursor: pointer;
box-sizing: border-box;
}
.roster-context-root-item
{
background: #0078d7;
color: #ffffff;
text-align: center;
padding: 0 10px;
}
.roster-context-root-item:hover,
.roster-context-menu-item:hover
{
background: #d9ecff;
color: #111111;
}
.roster-context-level
{
position: absolute;
display: none;
top: -1px;
left: 100%;
width: 190px;
padding: 0;
background: #f4f4f4;
border: 1px solid #777777;
box-shadow: none;
z-index: 1000001;
overflow: visible;
}
.roster-context-holder:hover > .roster-context-level
{
display: block;
}
.roster-context-level .roster-context-level
{
width: 182px;
}
.roster-context-arrow
{
position: absolute;
right: 8px;
top: 0;
line-height: 28px;
font-size: 11px;
}
.roster-context-type-here
{
height: 27px;
padding: 3px 12px;
background: #f4f4f4;
border-bottom: 1px solid #cccccc;
box-sizing: border-box;
}
.roster-context-type-here input
{
display: block;
width: 116px;
height: 20px;
margin: 0 auto;
border: 1px solid #aaaaaa;
background: #ffffff;
color: #bbbbbb;
font-size: 12px;
text-align: center;
box-sizing: border-box;
}
.roster-context-add-flight
{
display: block;
width: 106px;
height: 31px;
margin: 0;
padding: 0;
border: 0;
border-top: 1px solid #777777;
background: #f4f4f4;
color: #111111;
font-family: Tahoma, Arial, sans-serif;
font-size: 14px;
text-align: center;
cursor: pointer;
}
.roster-context-add-flight:hover
{
background: #d9ecff;
}
/* Add/Edit Flight popup must appear above the fade overlay. */
.flight-popup-window
{
position: fixed !important;
display: none;
width: 760px;
max-height: 82%;
left: 50%;
top: 50%;
margin-left: -380px;
margin-top: -270px;
background: #f5f5f5;
border: 1px solid #6383a3;
z-index: 1000005 !important;
font-family: Tahoma, Arial, sans-serif;
font-size: 13px;
box-shadow: 0 0 12px #333333;
overflow: auto;
}
.flight-popup-grid
{
width: 100%;
margin-top: 12px;
border-collapse: collapse;
background: #ffffff;
}
.flight-popup-grid th,
.flight-popup-grid td
{
padding: 7px;
border: 1px solid #999999;
text-align: center;
}
.flight-popup-textbox
{
width: 165px;
height: 27px;
padding: 2px 5px;
border: 1px solid #999999;
box-sizing: border-box;
}
.flight-popup-wide
{
width: 270px;
}
.flight-popup-actions
{
margin-top: 17px;
text-align: right;
}
#<%= pnlAddFlightOverlay.ClientID %>,
#<%= pnlEditFlightOverlay.ClientID %>
{
z-index: 1000000 !important;
}
/* Final Windows-style right-click menu. */
.roster-context-menu
{
position: fixed;
display: none;
width: 190px;
padding: 0;
background: #f4f4f4;
border: 1px solid #777777;
box-shadow: none;
z-index: 999999;
font-family: Tahoma, Arial, sans-serif;
font-size: 14px;
text-align: left;
overflow: visible;
}
.roster-context-holder
{
position: relative;
overflow: visible;
}
.roster-context-root-item,
.roster-context-menu-item,
.roster-context-normal-item
{
position: relative;
display: block;
width: 100%;
height: 28px;
line-height: 28px;
margin: 0;
padding: 0 28px 0 12px;
border: 0;
border-bottom: 1px solid #cccccc;
background: #f4f4f4;
color: #111111;
font-family: Tahoma, Arial, sans-serif;
font-size: 14px;
text-align: left;
white-space: nowrap;
cursor: pointer;
box-sizing: border-box;
}
.roster-context-root-item
{
background: #0078d7;
color: #ffffff;
text-align: center;
padding: 0 28px 0 12px;
}
.roster-context-root-item:hover,
.roster-context-menu-item:hover,
.roster-context-normal-item:hover
{
background: #d9ecff;
color: #111111;
}
.roster-context-level
{
position: absolute;
display: none;
top: -1px;
left: 100%;
width: 190px;
padding: 0;
background: #f4f4f4;
border: 1px solid #777777;
box-shadow: none;
z-index: 1000001;
overflow: visible;
}
.roster-context-holder:hover > .roster-context-level
{
display: block;
}
.roster-context-level .roster-context-level
{
width: 182px;
}
.roster-context-arrow
{
position: absolute;
right: 8px;
top: 0;
line-height: 28px;
font-size: 11px;
}
.roster-context-type-here
{
height: 27px;
padding: 3px 12px;
background: #f4f4f4;
border-bottom: 1px solid #cccccc;
box-sizing: border-box;
}
.roster-context-type-here input
{
display: block;
width: 116px;
height: 20px;
margin: 0 auto;
border: 1px solid #aaaaaa;
background: #ffffff;
color: #bbbbbb;
font-size: 12px;
text-align: center;
box-sizing: border-box;
}
.status-no-show td,
.status-no-show:hover td
{
background-color: #f4cccc !important;
}
.status-cancel td,
.status-cancel:hover td
{
background-color: #fff2cc !important;
}
/* Keep the roster table aligned left and sized according to its content. */
.grid-container
{
text-align: left;
}
.roster-grid
{
width: auto !important;
min-width: 100%;
margin-left: 0 !important;
margin-right: auto !important;
table-layout: auto !important;
}
.roster-grid td
{
text-align: left;
}
.roster-grid th
{
text-align: left;
}
/* Keep jQuery UI date/time picker above TMS popups. */
#ui-datepicker-div
{
z-index: 2000005 !important;
}
.ui-timepicker-div
{
direction: ltr;
}
/* =====================================================
ROSTER GRID - FIXED / STICKY COLUMN HEADER
===================================================== */
.tms-grid-scroll
{
position: relative;
width: 100%;
min-width: 100%;
height: auto;
max-height: none;
overflow: visible;
border: 0;
background: #ffffff;
}
.tms-grid-scroll table
{
border-collapse: separate !important;
border-spacing: 0 !important;
}
.tms-grid-scroll .gv th,
.tms-grid-scroll table th
{
position: -webkit-sticky;
position: sticky;
top: 0;
z-index: 1200;
background: #7f0000 !important;
color: #ffffff !important;
box-shadow: 0 2px 0 rgba(0, 0, 0, 0.15);
}
.tms-grid-scroll .gv td,
.tms-grid-scroll table td
{
background: #ffffff;
}
/* Preserve sticky header while the GridView is refreshed by UpdatePanel. */
.tms-grid-scroll .gv tr:first-child th
{
top: 0;
}
/* Double-click actions for crew email and bus locator. */
.crew-email-cell,
.roster-cell-bus
{
cursor: pointer;
}
.crew-email-cell:hover
{
text-decoration: underline;
color: #7f0000;
}
/* =====================================================
CREW DIRECTORY SEARCH POPUP
===================================================== */
.crew-search-modal
{
display: none;
position: fixed;
z-index: 3000000;
left: 0;
top: 0;
width: 100%;
height: 100%;
background: rgba(0, 0, 0, 0.35);
}
.crew-search-window
{
position: absolute;
left: 50%;
top: 110px;
transform: translateX(-50%);
width: 720px;
max-width: calc(100% - 30px);
background: #eef5fb;
border: 1px solid #7d9db9;
box-shadow: 0 8px 24px rgba(0, 0, 0, 0.30);
}
.crew-search-titlebar
{
height: 34px;
line-height: 34px;
padding: 0 10px;
background: #c7ddf0;
border-bottom: 1px solid #8eabc3;
font-weight: bold;
color: #1f2d38;
}
.crew-search-close
{
float: right;
width: 28px;
height: 24px;
margin-top: 5px;
border: 1px solid #a64c4c;
background: #d9534f;
color: #fff;
font-weight: bold;
cursor: pointer;
}
.crew-search-body
{
padding: 16px 14px 18px 14px;
}
.crew-search-fields
{
display: grid;
grid-template-columns: 90px 1fr 130px 1.35fr;
gap: 8px;
align-items: center;
}
.crew-search-result
{
width: 100%;
box-sizing: border-box;
height: 30px;
border: 1px solid #aab5bf;
background: #fff;
padding: 4px 7px;
}
.crew-search-clickable
{
cursor: pointer;
}
.crew-search-clickable:hover
{
border-color: #7f0000;
background: #fff8f8;
}
.crew-search-note
{
margin-top: 10px;
color: #555;
font-size: 12px;
}
.crew-directory-search-box
{
width: 180px;
}
/* =====================================================
MAIN APPLICATION TABS
Tabs are switched on the client without reloading pages.
External pages are lazy-loaded once inside iframes.
===================================================== */
.main-tabs-bar
{
position: fixed;
top: 0;
right: 0;
left: 0;
z-index: 20000;
height: 50px;
padding: 8px 12px 0 12px;
background: linear-gradient(135deg, #17324d 0%, #244f73 100%);
border-bottom: 1px solid #10283d;
box-shadow: 0 3px 12px rgba(0, 0, 0, 0.22);
white-space: nowrap;
overflow: hidden;
box-sizing: border-box;
}
.main-tab-button
{
display: inline-block;
height: 36px;
margin: 0 5px 0 0;
padding: 0 18px;
border: 1px solid rgba(255, 255, 255, 0.18);
border-bottom: 0;
border-radius: 9px 9px 0 0;
background: rgba(255, 255, 255, 0.09);
color: #edf4fa;
font-family: Tahoma, Arial, sans-serif;
font-size: 12px;
line-height: 35px;
cursor: pointer;
vertical-align: top;
box-sizing: border-box;
transition: background-color 0.15s ease,
color 0.15s ease,
transform 0.15s ease,
box-shadow 0.15s ease;
}
.main-tab-button:hover
{
background: rgba(255, 255, 255, 0.19);
color: #ffffff;
transform: translateY(-1px);
}
.main-tab-button.active
{
height: 42px;
background: #f3f5f7;
color: #203d5e;
border-color: #f3f5f7;
box-shadow: 0 -2px 9px rgba(0, 0, 0, 0.17);
font-weight: bold;
line-height: 36px;
transform: none;
}
.main-tab-page
{
display: none;
position: fixed;
top: 50px;
right: 0;
bottom: 0;
left: 0;
background: #ffffff;
}
.main-tab-page.active
{
display: block;
}
.main-tab-frame
{
width: 100%;
height: 100%;
border: 0;
background: #ffffff;
}
.tab-loading-message
{
position: absolute;
top: 50%;
left: 50%;
transform: translate(-50%, -50%);
color: #5e6b76;
font-size: 14px;
}
/* Prevent any scrollbar in the roster search/date toolbar. */
@media screen and (max-width: 1180px)
{
.toolbar
{
gap: 6px;
}
.toolbar-textbox
{
width: 155px;
}
.crew-directory-search-box
{
width: 155px;
}
.toolbar-separator
{
display: none;
}
}
@media screen and (max-width: 850px)
{
.toolbar
{
align-items: stretch;
}
.toolbar-label,
.toolbar-textbox,
.toolbar-button,
.status-label
{
flex: 0 0 auto;
}
}
/*
=====================================================
MODERN ROSTER GRIDVIEW
Subtle borders, rounded rows, sticky modern header,
and clean editable cells.
===================================================== */
.grid-container
{
border: 0 !important;
border-radius: 10px;
background: #eef2f6;
box-shadow: 0 3px 12px rgba(32, 61, 94, 0.12);
padding: 8px;
box-sizing: border-box;
}
.tms-grid-scroll
{
border: 0 !important;
border-radius: 8px;
background: transparent !important;
}
.roster-grid
{
width: auto !important;
min-width: 100% !important;
margin: 0 !important;
border-collapse: separate !important;
border-spacing: 0 6px !important;
background: transparent !important;
table-layout: auto !important;
}
.roster-grid th
{
position: sticky !important;
top: 0 !important;
z-index: 1200 !important;
padding: 11px 9px !important;
background: linear-gradient(to bottom, #2b5277 0%, #203d5e 100%) !important;
color: #ffffff !important;
border: 0 !important;
border-right: 1px solid rgba(255, 255, 255, 0.12) !important;
font-weight: bold !important;
text-align: left !important;
white-space: nowrap !important;
box-shadow: 0 3px 7px rgba(0, 0, 0, 0.13) !important;
}
.roster-grid th:first-child
{
border-radius: 8px 0 0 8px !important;
}
.roster-grid th:last-child
{
border-right: 0 !important;
border-radius: 0 8px 8px 0 !important;
}
.roster-grid td
{
padding: 7px 8px !important;
background: #ffffff;
border-top: 1px solid #e3e9ef !important;
border-bottom: 1px solid #e3e9ef !important;
border-left: 0 !important;
border-right: 0 !important;
text-align: left !important;
vertical-align: middle !important;
white-space: nowrap !important;
transition: background-color 0.15s ease,
border-color 0.15s ease,
box-shadow 0.15s ease;
}
.roster-grid tr td:first-child
{
border-left: 1px solid #e3e9ef !important;
border-radius: 8px 0 0 8px !important;
}
.roster-grid tr td:last-child
{
border-right: 1px solid #e3e9ef !important;
border-radius: 0 8px 8px 0 !important;
}
.roster-grid tr:hover td
{
background: #f3f8fd !important;
border-color: #c8dbea !important;
}
.flight-group-even td
{
background: #ffffff;
}
.flight-group-odd td
{
background: #fafbfd;
}
.first-flight-row td
{
border-top: 2px solid #8ba6bd !important;
}
.roster-cell-input
{
width: 100%;
min-width: 65px;
height: 28px;
margin: 0;
padding: 4px 7px;
border: 1px solid transparent;
border-radius: 6px;
background: transparent;
color: #222222;
font-family: Tahoma, Arial, sans-serif;
font-size: 12px;
text-align: left;
box-sizing: border-box;
transition: background-color 0.15s ease,
border-color 0.15s ease,
box-shadow 0.15s ease;
}
.roster-cell-input:hover
{
background: #f8fbfe;
border-color: #cfd9e3;
}
.roster-cell-input:focus
{
background: #ffffff;
border-color: #3578b8;
box-shadow: 0 0 0 3px rgba(53, 120, 184, 0.13);
outline: none;
}
.roster-driver-display
{
display: block;
min-width: 130px;
padding: 5px 7px;
border-radius: 6px;
background: #f7f9fb;
white-space: nowrap;
}
.context-selected-row td
{
outline: none !important;
box-shadow: inset 0 0 0 2px #3578b8;
}
.search-focused-row td
{
background: #fff7cf !important;
border-color: #e1b544 !important;
box-shadow: inset 0 2px 0 #d79b00,
inset 0 -2px 0 #d79b00;
font-weight: bold;
}
.status-called td,
.status-called:hover td
{
background: #e5f4fc !important;
border-color: #bddcea !important;
}
.status-deleted td,
.status-deleted:hover td
{
background: #ffe8dc !important;
border-color: #efb08b !important;
}
.status-switched td,
.status-switched:hover td,
.status-inserted td,
.status-inserted:hover td
{
background: #f3e9fa !important;
border-color: #d2b4e5 !important;
}
.status-alone td,
.status-alone:hover td
{
background: #f5eddc !important;
border-color: #d8c29a !important;
}
.status-late td,
.status-late:hover td,
.status-no-show td,
.status-no-show:hover td
{
background: #fde8e8 !important;
border-color: #e4b7b7 !important;
}
.status-cancel td,
.status-cancel:hover td
{
background: #fff4d8 !important;
border-color: #e7d19d !important;
}
/*
=====================================================
MODERN GRIDVIEW WITH FLIGHT-CREW GROUPING PRESERVED
Rows belonging to one flight remain visually connected.
===================================================== */
.roster-grid
{
border-collapse: separate !important;
border-spacing: 0 !important;
}
/* Do not draw a separate rounded card for every crew member. */
.roster-grid td
{
border-top: 0 !important;
border-bottom: 1px solid #e7ecf1 !important;
border-left: 0 !important;
border-right: 0 !important;
border-radius: 0 !important;
box-shadow: none !important;
}
.roster-grid tr td:first-child
{
border-left: 1px solid #dce4eb !important;
border-radius: 0 !important;
}
.roster-grid tr td:last-child
{
border-right: 1px solid #dce4eb !important;
border-radius: 0 !important;
}
/* Keep each complete flight group in one shared background. */
.roster-grid tr.flight-group-even td
{
background-color: #ffffff !important;
}
.roster-grid tr.flight-group-odd td
{
background-color: #f5f8fb !important;
}
/* Strong modern separator and rounded top for each new flight. */
.roster-grid tr.first-flight-row td
{
border-top: 3px solid #8da6bc !important;
}
.roster-grid tr.first-flight-row td:first-child
{
border-top-left-radius: 8px !important;
}
.roster-grid tr.first-flight-row td:last-child
{
border-top-right-radius: 8px !important;
}
/* Hover applies to the selected crew row without losing group identity. */
.roster-grid tr.flight-group-even:hover td
{
background-color: #eef6fd !important;
}
.roster-grid tr.flight-group-odd:hover td
{
background-color: #eaf3fb !important;
}
/*
Status colors remain stronger than the normal group background.
This preserves desktop status highlighting.
*/
.roster-grid tr.status-called td,
.roster-grid tr.status-called:hover td
{
background: #e5f4fc !important;
border-color: #bddcea !important;
}
.roster-grid tr.status-deleted td,
.roster-grid tr.status-deleted:hover td
{
background: #ffe8dc !important;
border-color: #efb08b !important;
}
.roster-grid tr.status-switched td,
.roster-grid tr.status-switched:hover td,
.roster-grid tr.status-inserted td,
.roster-grid tr.status-inserted:hover td
{
background: #f3e9fa !important;
border-color: #d2b4e5 !important;
}
.roster-grid tr.status-alone td,
.roster-grid tr.status-alone:hover td
{
background: #f5eddc !important;
border-color: #d8c29a !important;
}
.roster-grid tr.status-late td,
.roster-grid tr.status-late:hover td,
.roster-grid tr.status-no-show td,
.roster-grid tr.status-no-show:hover td
{
background: #fde8e8 !important;
border-color: #e4b7b7 !important;
}
.roster-grid tr.status-cancel td,
.roster-grid tr.status-cancel:hover td
{
background: #fff4d8 !important;
border-color: #e7d19d !important;
}
/*
=====================================================
ALTERNATIVE MODERN GRIDVIEW DESIGN
- Flight crew grouping preserved
- Vertical column lines preserved
- Cleaner flat professional appearance
===================================================== */
.grid-container
{
border: 1px solid #cfd8e1 !important;
border-radius: 8px !important;
background: #ffffff !important;
box-shadow: 0 2px 8px rgba(32, 61, 94, 0.10) !important;
padding: 0 !important;
overflow: hidden !important;
}
.tms-grid-scroll
{
border: 0 !important;
border-radius: 8px !important;
background: #ffffff !important;
}
.roster-grid
{
width: auto !important;
min-width: 100% !important;
margin: 0 !important;
border-collapse: collapse !important;
border-spacing: 0 !important;
background: #ffffff !important;
table-layout: auto !important;
}
/* Modern header with clear vertical separators */
.roster-grid th
{
position: sticky !important;
top: 0 !important;
z-index: 1200 !important;
padding: 11px 9px !important;
background: #244b6b !important;
color: #ffffff !important;
border-top: 0 !important;
border-bottom: 2px solid #17354d !important;
border-left: 0 !important;
border-right: 1px solid #5f7890 !important;
font-weight: bold !important;
text-align: left !important;
white-space: nowrap !important;
box-shadow: 0 2px 5px rgba(0, 0, 0, 0.12) !important;
}
.roster-grid th:last-child
{
border-right: 0 !important;
}
/* Keep all vertical lines visible */
.roster-grid td
{
padding: 7px 8px !important;
border-top: 0 !important;
border-bottom: 1px solid #dde4ea !important;
border-left: 0 !important;
border-right: 1px solid #d3dce4 !important;
border-radius: 0 !important;
background: #ffffff;
color: #263746;
text-align: left !important;
vertical-align: middle !important;
white-space: nowrap !important;
transition: background-color 0.12s ease;
}
.roster-grid td:last-child
{
border-right: 0 !important;
}
/* Entire flight group shares one background */
.roster-grid tr.flight-group-even td
{
background-color: #ffffff !important;
}
.roster-grid tr.flight-group-odd td
{
background-color: #f5f8fb !important;
}
/*
Strong separator at the beginning of each flight group.
This keeps crew rows visibly connected under the same flight.
*/
.roster-grid tr.first-flight-row td
{
border-top: 3px solid #6f8da5 !important;
}
/* Highlight the flight-identification cells */
.roster-grid tr.first-flight-row td:nth-child(1),
.roster-grid tr.first-flight-row td:nth-child(2),
.roster-grid tr.first-flight-row td:nth-child(3)
{
background-color: #e8f0f7 !important;
color: #173f5f !important;
font-weight: bold !important;
}
/* Hover keeps the group structure visible */
.roster-grid tr.flight-group-even:hover td
{
background-color: #edf6fc !important;
}
.roster-grid tr.flight-group-odd:hover td
{
background-color: #e8f2f9 !important;
}
.roster-grid tr.first-flight-row:hover td:nth-child(1),
.roster-grid tr.first-flight-row:hover td:nth-child(2),
.roster-grid tr.first-flight-row:hover td:nth-child(3)
{
background-color: #dceaf5 !important;
}
/* Modern cell editor */
.roster-cell-input
{
width: 100%;
min-width: 65px;
height: 28px;
margin: 0;
padding: 4px 6px;
border: 1px solid transparent;
border-radius: 4px;
background: transparent;
color: #263746;
font-family: Tahoma, Arial, sans-serif;
font-size: 12px;
text-align: left;
box-sizing: border-box;
transition: background-color 0.12s ease,
border-color 0.12s ease,
box-shadow 0.12s ease;
}
.roster-cell-input:hover
{
background: #ffffff;
border-color: #b9c8d5;
}
.roster-cell-input:focus
{
background: #ffffff;
border-color: #2d6f9f;
box-shadow: 0 0 0 2px rgba(45, 111, 159, 0.14);
outline: none;
}
.roster-driver-display
{
display: block;
min-width: 130px;
padding: 5px 7px;
border: 1px solid #d8e0e7;
border-radius: 4px;
background: #f7f9fb;
white-space: nowrap;
}
/* Selected row */
.context-selected-row td
{
box-shadow: inset 0 2px 0 #2d6f9f,
inset 0 -2px 0 #2d6f9f !important;
}
.context-selected-row td:first-child
{
border-left: 2px solid #2d6f9f !important;
}
.context-selected-row td:last-child
{
border-right: 2px solid #2d6f9f !important;
}
/* Search result */
.search-focused-row td
{
background: #fff7cf !important;
border-top: 2px solid #d5a522 !important;
border-bottom: 2px solid #d5a522 !important;
font-weight: bold;
}
/*
Status colors remain higher priority than flight backgrounds.
*/
.roster-grid tr.status-called td,
.roster-grid tr.status-called:hover td
{
background: #e5f4fc !important;
border-color: #bddcea !important;
}
.roster-grid tr.status-deleted td,
.roster-grid tr.status-deleted:hover td
{
background: #ffe8dc !important;
border-color: #efb08b !important;
}
.roster-grid tr.status-switched td,
.roster-grid tr.status-switched:hover td,
.roster-grid tr.status-inserted td,
.roster-grid tr.status-inserted:hover td
{
background: #f3e9fa !important;
border-color: #d2b4e5 !important;
}
.roster-grid tr.status-alone td,
.roster-grid tr.status-alone:hover td
{
background: #f5eddc !important;
border-color: #d8c29a !important;
}
.roster-grid tr.status-late td,
.roster-grid tr.status-late:hover td,
.roster-grid tr.status-no-show td,
.roster-grid tr.status-no-show:hover td
{
background: #fde8e8 !important;
border-color: #e4b7b7 !important;
}
.roster-grid tr.status-cancel td,
.roster-grid tr.status-cancel:hover td
{
background: #fff4d8 !important;
border-color: #e7d19d !important;
}
/*
=====================================================
FINAL GRIDVIEW SCROLLING
Keeps the GridView visible and restores horizontal
and vertical scrolling inside the roster area.
===================================================== */
/*
The JavaScript sets the top position below the tabs
and roster search toolbar. Right, bottom and left keep
the GridView viewport within the visible browser area.
*/
#rosterGridViewport.grid-container
{
position: fixed !important;
right: 8px !important;
bottom: 8px !important;
left: 8px !important;
width: auto !important;
height: auto !important;
min-height: 120px !important;
padding: 0 !important;
overflow: hidden !important;
background: #ffffff !important;
border: 1px solid #c7d1da !important;
border-radius: 8px !important;
box-shadow: 0 3px 10px rgba(32, 61, 94, 0.12) !important;
box-sizing: border-box !important;
}
/*
This inner container performs the actual scrolling.
It remains in the normal document flow, preventing
the GridView from appearing empty.
*/
#rosterGridViewport > .tms-grid-scroll
{
position: relative !important;
top: auto !important;
right: auto !important;
bottom: auto !important;
left: auto !important;
display: block !important;
width: 100% !important;
height: 100% !important;
min-width: 0 !important;
max-height: none !important;
overflow-x: scroll !important;
overflow-y: scroll !important;
background: #ffffff !important;
border: 0 !important;
border-radius: 7px !important;
box-sizing: border-box !important;
-webkit-overflow-scrolling: touch;
}
/*
Keep the table wide enough for every roster column.
This creates the horizontal scrollbar when required.
*/
#rosterGridViewport .roster-grid
{
display: table !important;
width: auto !important;
min-width: 2850px !important;
max-width: none !important;
margin: 0 !important;
border-collapse: collapse !important;
border-spacing: 0 !important;
table-layout: auto !important;
visibility: visible !important;
}
/*
Sticky header remains visible during vertical scrolling.
*/
#rosterGridViewport .roster-grid th
{
position: sticky !important;
top: 0 !important;
z-index: 1300 !important;
}
/*
Preserve vertical column lines.
*/
#rosterGridViewport .roster-grid th,
#rosterGridViewport .roster-grid td
{
border-right: 1px solid #d3dce4 !important;
}
#rosterGridViewport .roster-grid th:last-child,
#rosterGridViewport .roster-grid td:last-child
{
border-right: 0 !important;
}
/*
Modern visible scrollbars.
*/
#rosterGridViewport > .tms-grid-scroll::-webkit-scrollbar
{
width: 12px;
height: 12px;
}
#rosterGridViewport > .tms-grid-scroll::-webkit-scrollbar-track
{
background: #edf1f5;
}
#rosterGridViewport > .tms-grid-scroll::-webkit-scrollbar-thumb
{
background: #91a3b2;
border: 3px solid #edf1f5;
border-radius: 8px;
}
#rosterGridViewport > .tms-grid-scroll::-webkit-scrollbar-thumb:hover
{
background: #687f92;
}
#rosterGridViewport > .tms-grid-scroll::-webkit-scrollbar-corner
{
background: #edf1f5;
}
/* Final roster scrolling and upload toolbar rules. */
#rosterGridViewport.grid-container {
overflow: hidden !important;
}
#rosterGridViewport > .tms-grid-scroll {
position: absolute !important;
top: 0 !important;
right: 0 !important;
bottom: 0 !important;
left: 0 !important;
width: auto !important;
height: auto !important;
max-height: none !important;
overflow-x: auto !important;
overflow-y: scroll !important;
scrollbar-gutter: stable;
}
#rosterGridViewport .roster-grid {
min-width: 2850px !important;
width: max-content !important;
}
/* A row with no recognized GPS note and no call remains white. */
#rosterGridViewport .roster-grid tr.flight-group-even > td,
#rosterGridViewport .roster-grid tr.flight-group-odd > td {
background-color: #ffffff;
}
.upload-roster-wrap {
display: inline-flex;
align-items: center;
gap: 5px;
vertical-align: middle;
}
.upload-roster-file {
width: 210px;
height: 28px;
padding: 3px;
border: 1px solid #b9c2ca;
border-radius: 4px;
background: #ffffff;
box-sizing: border-box;
font-family: Tahoma, Arial, sans-serif;
font-size: 11px;
}
/* Full-row selection for mouse click and roster search. */
.roster-row-selected td,
.roster-row-selected:hover td {
box-shadow: inset 0 2px 0 #1f5f8b, inset 0 -2px 0 #1f5f8b !important;
}
.roster-row-selected td:first-child {
box-shadow: inset 3px 0 0 #1f5f8b, inset 0 2px 0 #1f5f8b, inset 0 -2px 0 #1f5f8b !important;
}
.roster-row-selected td:last-child {
box-shadow: inset -3px 0 0 #1f5f8b, inset 0 2px 0 #1f5f8b, inset 0 -2px 0 #1f5f8b !important;
}

/* City Terminal and pending-approval notification counts */
.tms-notification-tab{position:relative;display:inline-block;height:42px;vertical-align:top}
.tms-notification-tab .main-tab-button{margin-right:5px}
.tms-count-badge{position:absolute;z-index:4;right:1px;top:-6px;min-width:18px;height:18px;padding:1px 5px;border:2px solid #17324d;border-radius:14px;background:#d50024;color:#fff;font:bold 11px/14px Tahoma,Arial,sans-serif;text-align:center;box-sizing:content-box;pointer-events:none}
</style>
<style type="text/css">
/*
=====================================================
FINAL ROSTER GROUP AND STATUS COLOR RULES
These rules intentionally appear last so older
experimental styles cannot override the VB classes.
===================================================== */
#rosterGridViewport .roster-grid td
{
border-right: 1px solid #cfd8e1 !important;
border-bottom: 1px solid #dce3e9 !important;
border-radius: 0 !important;
}
#rosterGridViewport .roster-grid th
{
border-right: 1px solid #6f879a !important;
}
#rosterGridViewport .roster-grid th:last-child,
#rosterGridViewport .roster-grid td:last-child
{
border-right: 0 !important;
}
/* Flight grouping colors. */
#rosterGridViewport .roster-grid tr.flight-group-even td
{
background-color: #ffffff !important;
}
#rosterGridViewport .roster-grid tr.flight-group-odd td
{
background-color: #f2f6f9 !important;
}
/* Clear separator at the beginning of every flight group. */
#rosterGridViewport .roster-grid tr.first-flight-row td
{
border-top: 3px solid #6f8da5 !important;
}
/* Only the grouped flight identity cells receive a stronger shade. */
#rosterGridViewport .roster-grid tr.first-flight-row td:nth-child(1),
#rosterGridViewport .roster-grid tr.first-flight-row td:nth-child(2),
#rosterGridViewport .roster-grid tr.first-flight-row td:nth-child(3)
{
background-color: #dfeaf2 !important;
color: #173f5f !important;
font-weight: bold !important;
}
#rosterGridViewport .roster-grid tr.flight-group-even:hover td,
#rosterGridViewport .roster-grid tr.flight-group-odd:hover td
{
background-color: #eaf4fa !important;
}
#rosterGridViewport .roster-grid tr.first-flight-row:hover td:nth-child(1),
#rosterGridViewport .roster-grid tr.first-flight-row:hover td:nth-child(2),
#rosterGridViewport .roster-grid tr.first-flight-row:hover td:nth-child(3)
{
background-color: #d5e5f0 !important;
}
/*
Status colors have priority over group colors.
These follow the status classes added in TMS.aspx.vb.
*/
#rosterGridViewport .roster-grid tr.status-called td,
#rosterGridViewport .roster-grid tr.status-called:hover td
{
background-color: #d9eef9 !important;
border-color: #aed3e6 !important;
}
#rosterGridViewport .roster-grid tr.status-deleted td,
#rosterGridViewport .roster-grid tr.status-deleted:hover td
{
background-color: #f8c7a8 !important;
border-color: #e39a6a !important;
color: #5e2f16 !important;
}
#rosterGridViewport .roster-grid tr.status-switched td,
#rosterGridViewport .roster-grid tr.status-switched:hover td,
#rosterGridViewport .roster-grid tr.status-inserted td,
#rosterGridViewport .roster-grid tr.status-inserted:hover td
{
background-color: #eadcf4 !important;
border-color: #c9a8df !important;
}
#rosterGridViewport .roster-grid tr.status-alone td,
#rosterGridViewport .roster-grid tr.status-alone:hover td
{
background-color: #eee3c8 !important;
border-color: #d3bd89 !important;
}
#rosterGridViewport .roster-grid tr.status-late td,
#rosterGridViewport .roster-grid tr.status-late:hover td,
#rosterGridViewport .roster-grid tr.status-no-show td,
#rosterGridViewport .roster-grid tr.status-no-show:hover td
{
background-color: #f5caca !important;
border-color: #df9d9d !important;
}
#rosterGridViewport .roster-grid tr.status-cancel td,
#rosterGridViewport .roster-grid tr.status-cancel:hover td
{
background-color: #f8e5ad !important;
border-color: #dec36c !important;
}
/*
Snapshot shown during an UpdatePanel refresh.
It keeps the previous roster view visible until
the new GridView is rendered and positioned.
*/
.roster-refresh-snapshot
{
position: fixed !important;
z-index: 50000 !important;
overflow: hidden !important;
background: #ffffff !important;
border: 1px solid #c7d1da !important;
border-radius: 8px !important;
box-shadow: 0 3px 10px rgba(32, 61, 94, 0.12) !important;
pointer-events: none !important;
}
.roster-refresh-snapshot .tms-grid-scroll
{
width: 100% !important;
height: 100% !important;
overflow: hidden !important;
}
</style>
<style >
/*
=========================================================
WINDOWS APPLICATION ROSTER DESIGN
Matches the supplied desktop application screenshots.
=========================================================
*/
/* Reserve space for the fixed news ticker. */
#rosterGridViewport.grid-container
{
bottom: 42px !important;
}
#rosterGridViewport .roster-grid
{
min-width: 2850px !important;
border-collapse: separate !important;
border-spacing: 0 !important;
font-family: Arial, Tahoma, sans-serif !important;
font-size: 12px !important;
}
#rosterGridViewport .roster-grid th
{
height: 34px !important;
padding: 7px 6px !important;
background: #315f7d !important;
color: #ffffff !important;
border-right: 1px solid #7691a3 !important;
border-bottom: 2px solid #24485f !important;
white-space: nowrap !important;
text-align: left !important;
z-index: 1300 !important;
}
#rosterGridViewport .roster-grid td
{
height: 27px !important;
padding: 3px 5px !important;
color: #111111 !important;
border-right: 1px solid #8fa7b2 !important;
border-bottom: 1px solid #8fa7b2 !important;
white-space: nowrap !important;
vertical-align: middle !important;
border-radius: 0 !important;
}
#rosterGridViewport .roster-grid th:last-child,
#rosterGridViewport .roster-grid td:last-child
{
border-right: 0 !important;
}
/* Normal Windows roster group colors. */
#rosterGridViewport .roster-grid tr.flight-group-even td
{
background-color: #acd5e3 !important;
}
#rosterGridViewport .roster-grid tr.flight-group-odd td
{
background-color: #d8ba8e !important;
}
/*
The desktop application does not use a thick separator.
A slightly darker upper line keeps each flight group clear.
*/
#rosterGridViewport .roster-grid tr.first-flight-row td
{
border-top: 1px solid #738f9b !important;
}
#rosterGridViewport .roster-grid tr.first-flight-row td:nth-child(1),
#rosterGridViewport .roster-grid tr.first-flight-row td:nth-child(2),
#rosterGridViewport .roster-grid tr.first-flight-row td:nth-child(3)
{
color: #111111 !important;
font-weight: normal !important;
}
/* Status colors copied from the supplied Windows application view. */
#rosterGridViewport .roster-grid tr.status-deleted td,
#rosterGridViewport .roster-grid tr.status-deleted:hover td
{
background-color: #ff8708 !important;
border-color: #9e7b52 !important;
color: #111111 !important;
}
#rosterGridViewport .roster-grid tr.status-switched td,
#rosterGridViewport .roster-grid tr.status-switched:hover td
{
background-color: #df6cdf !important;
border-color: #9d679d !important;
color: #111111 !important;
}
#rosterGridViewport .roster-grid tr.status-inserted td,
#rosterGridViewport .roster-grid tr.status-inserted:hover td
{
background-color: #f3b8c3 !important;
border-color: #b98f96 !important;
color: #111111 !important;
}
#rosterGridViewport .roster-grid tr.status-no-show td,
#rosterGridViewport .roster-grid tr.status-no-show:hover td
{
background-color: #7ee27b !important;
border-color: #659b63 !important;
color: #111111 !important;
}
#rosterGridViewport .roster-grid tr.status-alone td,
#rosterGridViewport .roster-grid tr.status-alone:hover td
{
background-color: #d8ba8e !important;
border-color: #9e8666 !important;
color: #111111 !important;
}
#rosterGridViewport .roster-grid tr.status-called td,
#rosterGridViewport .roster-grid tr.status-called:hover td
{
background-color: #acd5e3 !important;
border-color: #789da9 !important;
color: #111111 !important;
}
#rosterGridViewport .roster-grid tr.status-late td,
#rosterGridViewport .roster-grid tr.status-late:hover td
{
background-color: #ef9d9d !important;
border-color: #b87979 !important;
color: #111111 !important;
}
#rosterGridViewport .roster-grid tr.status-cancel td,
#rosterGridViewport .roster-grid tr.status-cancel:hover td
{
background-color: #f2df79 !important;
border-color: #ad9c55 !important;
color: #111111 !important;
}
/* Keep the Windows colors stable on hover. */
#rosterGridViewport .roster-grid tr.flight-group-even:hover td
{
background-color: #b8deea !important;
}
#rosterGridViewport .roster-grid tr.flight-group-odd:hover td
{
background-color: #e1c79f !important;
}
/* Inputs inherit the row color instead of showing white blocks. */
#rosterGridViewport .roster-cell-input,
#rosterGridViewport .roster-driver-display
{
background: transparent !important;
border: 1px solid transparent !important;
border-radius: 0 !important;
color: #111111 !important;
height: 24px !important;
padding: 2px 4px !important;
box-shadow: none !important;
}
#rosterGridViewport .roster-cell-input:hover,
#rosterGridViewport .roster-cell-input:focus
{
background: rgba(255,255,255,0.62) !important;
border-color: #557d91 !important;
outline: none !important;
}
/*
Frozen first three columns.
Widths are fixed so the left offsets remain reliable.
*/
#rosterGridViewport .roster-grid th:nth-child(1),
#rosterGridViewport .roster-grid td:nth-child(1)
{
position: sticky !important;
left: 0 !important;
min-width: 80px !important;
width: 80px !important;
max-width: 80px !important;
z-index: 1250 !important;
}
#rosterGridViewport .roster-grid th:nth-child(2),
#rosterGridViewport .roster-grid td:nth-child(2)
{
position: sticky !important;
left: 80px !important;
min-width: 86px !important;
width: 86px !important;
max-width: 86px !important;
z-index: 1250 !important;
}
#rosterGridViewport .roster-grid th:nth-child(3),
#rosterGridViewport .roster-grid td:nth-child(3)
{
position: sticky !important;
left: 166px !important;
min-width: 275px !important;
width: 275px !important;
max-width: 275px !important;
z-index: 1250 !important;
box-shadow: 3px 0 4px rgba(50, 75, 90, 0.18) !important;
}
#rosterGridViewport .roster-grid th:nth-child(1),
#rosterGridViewport .roster-grid th:nth-child(2),
#rosterGridViewport .roster-grid th:nth-child(3)
{
z-index: 1500 !important;
background: #315f7d !important;
}
/* Fixed moving news bar below the GridView. */
.tms-news-bar
{
position: fixed;
left: 8px;
right: 8px;
bottom: 6px;
height: 31px;
z-index: 16000;
display: flex;
align-items: center;
overflow: hidden;
background: linear-gradient(180deg, #254f6c 0%, #173b54 100%);
border: 1px solid #0f2d41;
border-radius: 6px;
box-shadow: 0 2px 8px rgba(0,0,0,0.20);
color: #ffffff;
font-family: Tahoma, Arial, sans-serif;
}
.tms-news-title
{
position: relative;
z-index: 2;
flex: 0 0 auto;
height: 100%;
display: flex;
align-items: center;
padding: 0 13px;
background: #ff8708;
color: #111111;
border-right: 1px solid #b75c00;
font-weight: bold;
white-space: nowrap;
}
.tms-news-window
{
position: relative;
flex: 1 1 auto;
height: 100%;
overflow: hidden;
}
.tms-news-track
{
position: absolute;
top: 0;
left: 100%;
height: 100%;
display: flex;
align-items: center;
width: max-content;
min-width: 100%;
padding-left: 30px;
white-space: nowrap;
font-size: 13px;
font-weight: bold;
animation: tmsNewsMove 35s linear infinite;
will-change: transform;
}
.tms-news-bar:hover .tms-news-track
{
animation-play-state: paused;
}
@keyframes tmsNewsMove{from { transform: translateX(0); }to   { transform: translateX(-200%); }}
@media (max-width: 900px)
{
.tms-news-title
{
padding: 0 8px;
}
.tms-news-track
{
animation-duration: 28s;
}
}
</style>
<style type="text/css">
/*
=========================================================
STATUS COLOR PRIORITY FIX
Status colors must override flight-group and frozen-cell
colors, including the first three sticky columns.
=========================================================
*/
#rosterGridViewport .roster-grid tr.status-deleted > td,
#rosterGridViewport .roster-grid tr.status-deleted:hover > td,
#rosterGridViewport .roster-grid tr.status-deleted.first-flight-row > td
{
background-color: #ff8708 !important;
}
#rosterGridViewport .roster-grid tr.status-switched > td,
#rosterGridViewport .roster-grid tr.status-switched:hover > td,
#rosterGridViewport .roster-grid tr.status-switched.first-flight-row > td
{
background-color: #df6cdf !important;
}
#rosterGridViewport .roster-grid tr.status-inserted > td,
#rosterGridViewport .roster-grid tr.status-inserted:hover > td,
#rosterGridViewport .roster-grid tr.status-inserted.first-flight-row > td
{
background-color: #f3b8c3 !important;
}
#rosterGridViewport .roster-grid tr.status-no-show > td,
#rosterGridViewport .roster-grid tr.status-no-show:hover > td,
#rosterGridViewport .roster-grid tr.status-no-show.first-flight-row > td
{
background-color: #7ee27b !important;
}
#rosterGridViewport .roster-grid tr.status-cancel > td,
#rosterGridViewport .roster-grid tr.status-cancel:hover > td,
#rosterGridViewport .roster-grid tr.status-cancel.first-flight-row > td
{
background-color: #f2df79 !important;
}
#rosterGridViewport .roster-grid tr.status-late > td,
#rosterGridViewport .roster-grid tr.status-late:hover > td,
#rosterGridViewport .roster-grid tr.status-late.first-flight-row > td
{
background-color: #ef9d9d !important;
}
#rosterGridViewport .roster-grid tr.status-alone > td,
#rosterGridViewport .roster-grid tr.status-alone:hover > td,
#rosterGridViewport .roster-grid tr.status-alone.first-flight-row > td
{
background-color: #d8ba8e !important;
}
#rosterGridViewport .roster-grid tr.status-called > td,
#rosterGridViewport .roster-grid tr.status-called:hover > td,
#rosterGridViewport .roster-grid tr.status-called.first-flight-row > td
{
background-color: #acd5e3 !important;
}
</style>
<style type="text/css">
/*
=========================================================
UNIFIED ROW COLOR FIX
Every cell, including Date, Pickup Time, Flight and all
frozen columns, now uses exactly the same row color.
=========================================================
*/
/* Normal alternating flight-group colors are applied to the row itself. */
#rosterGridViewport .roster-grid tr.flight-group-even
{
background-color: #acd5e3 !important;
}
#rosterGridViewport .roster-grid tr.flight-group-odd
{
background-color: #d8ba8e !important;
}
/* Called has the highest color priority. */
#rosterGridViewport .roster-grid tr.status-called
{
background-color: #acd5e3 !important;
}
#rosterGridViewport .roster-grid tr.status-deleted
{
background-color: #ff8708 !important;
}
#rosterGridViewport .roster-grid tr.status-switched
{
background-color: #df6cdf !important;
}
#rosterGridViewport .roster-grid tr.status-inserted
{
background-color: #f3b8c3 !important;
}
#rosterGridViewport .roster-grid tr.status-no-show
{
background-color: #7ee27b !important;
}
#rosterGridViewport .roster-grid tr.status-cancel
{
background-color: #f2df79 !important;
}
#rosterGridViewport .roster-grid tr.status-late
{
background-color: #ef9d9d !important;
}
#rosterGridViewport .roster-grid tr.status-alone
{
background-color: #d8ba8e !important;
}
/*
Force every data cell to inherit from the row.
This fixes the Date, Time and Flight cells showing blue
while the remainder of the same row was beige.
*/
#rosterGridViewport .roster-grid tbody tr > td,
#rosterGridViewport .roster-grid tbody tr:hover > td,
#rosterGridViewport .roster-grid tbody tr.first-flight-row > td,
#rosterGridViewport .roster-grid tbody tr.first-flight-row:hover > td,
#rosterGridViewport .roster-grid tbody tr > td:nth-child(1),
#rosterGridViewport .roster-grid tbody tr > td:nth-child(2),
#rosterGridViewport .roster-grid tbody tr > td:nth-child(3)
{
background-color: inherit !important;
}
/* Inputs and driver labels also follow the complete row color. */
#rosterGridViewport .roster-grid tbody tr > td .roster-cell-input,
#rosterGridViewport .roster-grid tbody tr > td .roster-driver-display
{
background-color: transparent !important;
}
/* Keep a small hover indication without changing the row color. */
#rosterGridViewport .roster-grid tbody tr:hover > td
{
filter: brightness(1.035);
}
</style>
<style type="text/css">
/* FINAL WINDOWS-APP COLOR AND REFRESH RULES */
#rosterGridViewport,
#rosterGridViewport .tms-grid-scroll,
#rosterGridViewport .roster-grid,
#rosterGridViewport .roster-grid *
{
overflow-anchor: none !important;
scroll-behavior: auto !important;
transition: none !important;
animation: none !important;
}
#refreshOverlay
{
display: none !important;
}
/* Normal flight-group colors, including the Flight Date/Time/Flight cells. */
#rosterGridViewport table.roster-grid tbody tr.flight-group-even > td,
#rosterGridViewport table.roster-grid tbody tr.flight-group-even:hover > td,
#rosterGridViewport table.roster-grid tbody tr.flight-group-even.first-flight-row > td
{
background: #ADD8E6 !important;
background-color: #ADD8E6 !important;
}
#rosterGridViewport table.roster-grid tbody tr.flight-group-odd > td,
#rosterGridViewport table.roster-grid tbody tr.flight-group-odd:hover > td,
#rosterGridViewport table.roster-grid tbody tr.flight-group-odd.first-flight-row > td
{
background: #D2B48C !important;
background-color: #D2B48C !important;
}
/* Exact Windows status colors. */
#rosterGridViewport table.roster-grid tbody tr.status-deleted > td,
#rosterGridViewport table.roster-grid tbody tr.status-deleted:hover > td,
#rosterGridViewport table.roster-grid tbody tr.status-deleted.first-flight-row > td
{
background: #FF8C00 !important;
background-color: #FF8C00 !important;
}
#rosterGridViewport table.roster-grid tbody tr.status-no-show > td,
#rosterGridViewport table.roster-grid tbody tr.status-no-show:hover > td,
#rosterGridViewport table.roster-grid tbody tr.status-no-show.first-flight-row > td
{
background: #90EE90 !important;
background-color: #90EE90 !important;
}
/* CANCEL ON CALL must be yellow. */
#rosterGridViewport table.roster-grid tbody tr.status-cancel > td,
#rosterGridViewport table.roster-grid tbody tr.status-cancel:hover > td,
#rosterGridViewport table.roster-grid tbody tr.status-cancel.first-flight-row > td
{
background: #FFFF00 !important;
background-color: #FFFF00 !important;
}
#rosterGridViewport table.roster-grid tbody tr.status-alone > td,
#rosterGridViewport table.roster-grid tbody tr.status-alone:hover > td,
#rosterGridViewport table.roster-grid tbody tr.status-alone.first-flight-row > td
{
background: #D2B48C !important;
background-color: #D2B48C !important;
}
#rosterGridViewport table.roster-grid tbody tr.status-inserted > td,
#rosterGridViewport table.roster-grid tbody tr.status-inserted:hover > td,
#rosterGridViewport table.roster-grid tbody tr.status-inserted.first-flight-row > td
{
background: #FFC0CB !important;
background-color: #FFC0CB !important;
}
#rosterGridViewport table.roster-grid tbody tr.status-switched > td,
#rosterGridViewport table.roster-grid tbody tr.status-switched:hover > td,
#rosterGridViewport table.roster-grid tbody tr.status-switched.first-flight-row > td
{
background: #EE82EE !important;
background-color: #EE82EE !important;
}
/* GPS call color is applied last and overrides every note color. */
#rosterGridViewport table.roster-grid tbody tr.status-called > td,
#rosterGridViewport table.roster-grid tbody tr.status-called:hover > td,
#rosterGridViewport table.roster-grid tbody tr.status-called.first-flight-row > td,
#rosterGridViewport table.roster-grid tbody tr.status-called.status-deleted > td,
#rosterGridViewport table.roster-grid tbody tr.status-called.status-no-show > td,
#rosterGridViewport table.roster-grid tbody tr.status-called.status-cancel > td,
#rosterGridViewport table.roster-grid tbody tr.status-called.status-alone > td,
#rosterGridViewport table.roster-grid tbody tr.status-called.status-inserted > td,
#rosterGridViewport table.roster-grid tbody tr.status-called.status-switched > td
{
background: #ADD8E6 !important;
background-color: #ADD8E6 !important;
}
/* Do not allow controls or sticky cells to cover the row background. */
#rosterGridViewport table.roster-grid tbody tr > td input.roster-cell-input,
#rosterGridViewport table.roster-grid tbody tr > td .roster-driver-display,
#rosterGridViewport table.roster-grid tbody tr > td .mobile-link,
#rosterGridViewport table.roster-grid tbody tr > td .call-time
{
background: transparent !important;
background-color: transparent !important;
}
#rosterGridViewport table.roster-grid tbody tr.first-flight-row > td:nth-child(1),
#rosterGridViewport table.roster-grid tbody tr.first-flight-row > td:nth-child(2),
#rosterGridViewport table.roster-grid tbody tr.first-flight-row > td:nth-child(3)
{
box-shadow: none !important;
}
</style>
<style type="text/css">
/* FINAL FIX: WHITE NORMAL ROWS + VERTICAL/HORIZONTAL GRID SCROLLING */
#rosterGridViewport.grid-container {
position: fixed !important;
right: 8px !important;
left: 8px !important;
bottom: 42px !important;
overflow: hidden !important;
min-height: 120px !important;
}
#rosterGridViewport > .tms-grid-scroll {
position: absolute !important;
top: 0 !important;
right: 0 !important;
bottom: 0 !important;
left: 0 !important;
width: auto !important;
height: auto !important;
max-height: none !important;
overflow-x: auto !important;
overflow-y: scroll !important;
}
/* Normal roster rows are white. Flight grouping remains only for labels/separators. */
#rosterGridViewport table.roster-grid tbody tr.flight-group-even > td,
#rosterGridViewport table.roster-grid tbody tr.flight-group-even:hover > td,
#rosterGridViewport table.roster-grid tbody tr.flight-group-odd > td,
#rosterGridViewport table.roster-grid tbody tr.flight-group-odd:hover > td {
background: #ffffff !important;
background-color: #ffffff !important;
}
#rosterGridViewport table.roster-grid tbody tr.status-deleted > td,
#rosterGridViewport table.roster-grid tbody tr.status-deleted:hover > td { background:#FF8C00 !important; }
#rosterGridViewport table.roster-grid tbody tr.status-no-show > td,
#rosterGridViewport table.roster-grid tbody tr.status-no-show:hover > td { background:#90EE90 !important; }
#rosterGridViewport table.roster-grid tbody tr.status-cancel > td,
#rosterGridViewport table.roster-grid tbody tr.status-cancel:hover > td { background:#FFFF00 !important; }
#rosterGridViewport table.roster-grid tbody tr.status-alone > td,
#rosterGridViewport table.roster-grid tbody tr.status-alone:hover > td { background:#D2B48C !important; }
#rosterGridViewport table.roster-grid tbody tr.status-inserted > td,
#rosterGridViewport table.roster-grid tbody tr.status-inserted:hover > td { background:#FFC0CB !important; }
#rosterGridViewport table.roster-grid tbody tr.status-switched > td,
#rosterGridViewport table.roster-grid tbody tr.status-switched:hover > td { background:#EE82EE !important; }
/* Call status always wins. */
#rosterGridViewport table.roster-grid tbody tr.status-called > td,
#rosterGridViewport table.roster-grid tbody tr.status-called:hover > td,
#rosterGridViewport table.roster-grid tbody tr.status-called.status-deleted > td,
#rosterGridViewport table.roster-grid tbody tr.status-called.status-no-show > td,
#rosterGridViewport table.roster-grid tbody tr.status-called.status-cancel > td,
#rosterGridViewport table.roster-grid tbody tr.status-called.status-alone > td,
#rosterGridViewport table.roster-grid tbody tr.status-called.status-inserted > td,
#rosterGridViewport table.roster-grid tbody tr.status-called.status-switched > td { background:#ADD8E6 !important; }
/* Modern upload control shown first in the roster toolbar. */
.modern-upload-group
{
display: inline-flex;
align-items: center;
gap: 6px;
flex: 0 0 auto;
max-width: 420px;
}
.modern-upload-file
{
position: absolute !important;
width: 1px !important;
height: 1px !important;
opacity: 0 !important;
overflow: hidden !important;
pointer-events: none !important;
}
.modern-upload-picker,
.modern-upload-submit
{
height: 32px;
display: inline-flex;
align-items: center;
justify-content: center;
gap: 7px;
padding: 0 12px;
border-radius: 9px;
box-sizing: border-box;
font-family: Tahoma, Arial, sans-serif;
font-size: 12px;
font-weight: bold;
text-decoration: none;
cursor: pointer;
white-space: nowrap;
transition: transform .12s ease, box-shadow .12s ease, background .12s ease;
}
.modern-upload-picker
{
border: 1px solid #b7c7d5;
background: #ffffff;
color: #23445e;
box-shadow: 0 2px 6px rgba(32,61,94,.10);
}
.modern-upload-submit
{
border: 1px solid #1a536f;
background: linear-gradient(180deg, #2d789c 0%, #1f5e7d 100%);
color: #ffffff !important;
box-shadow: 0 3px 8px rgba(31,94,125,.22);
}
.modern-upload-picker:hover,
.modern-upload-submit:hover
{
transform: translateY(-1px);
box-shadow: 0 5px 12px rgba(32,61,94,.20);
}
.modern-upload-icon,
.modern-upload-arrow
{
font-size: 17px;
line-height: 1;
}
.modern-upload-file-name
{
display: inline-block;
max-width: 145px;
overflow: hidden;
text-overflow: ellipsis;
color: #60717f;
font-size: 11px;
white-space: nowrap;
vertical-align: middle;
}
/* Ctrl+F style roster finder. */
.roster-find-wrap
{
display: inline-flex;
align-items: center;
height: 32px;
min-width: 330px;
padding: 0 4px 0 9px;
border: 1px solid #b7c7d5;
border-radius: 9px;
background: #ffffff;
box-shadow: inset 0 1px 2px rgba(0,0,0,.04);
box-sizing: border-box;
vertical-align: middle;
}
.roster-find-wrap:focus-within
{
border-color: #2d789c;
box-shadow: 0 0 0 3px rgba(45,120,156,.14);
}
.roster-find-icon
{
margin-right: 5px;
color: #48677d;
font-size: 14px;
}
.roster-find-input
{
width: 190px !important;
height: 28px !important;
padding: 2px 5px !important;
border: 0 !important;
outline: 0 !important;
box-shadow: none !important;
background: transparent !important;
}
.roster-find-count
{
min-width: 42px;
padding: 0 5px;
color: #657786;
font-size: 11px;
text-align: center;
white-space: nowrap;
}
.roster-find-nav,
.roster-find-close
{
width: 27px;
height: 27px;
margin: 0;
padding: 0;
border: 0;
border-radius: 6px;
background: transparent;
color: #36566d;
cursor: pointer;
line-height: 27px;
}
.roster-find-nav:hover,
.roster-find-close:hover
{
background: #e8f1f6;
}
</style>
<style type="text/css">
/* FINAL SEARCH AND STABLE GRID VIEW FIX */
#rosterGridViewport.grid-container {
overflow: hidden !important;
}
#rosterGridViewport > .tms-grid-scroll {
position: absolute !important;
inset: 0 !important;
width: auto !important;
height: auto !important;
min-height: 0 !important;
max-height: none !important;
overflow-x: auto !important;
overflow-y: auto !important;
scrollbar-gutter: stable;
}
#rosterGridViewport table.roster-grid {
min-width: max-content !important;
width: max-content !important;
}
#rosterGridViewport table.roster-grid tbody tr.search-focused-row > td,
#rosterGridViewport table.roster-grid tbody tr.search-focused-row:hover > td {
box-shadow: inset 0 2px 0 #d79b00, inset 0 -2px 0 #d79b00 !important;
outline: none !important;
}
/* Full-row roster search highlighting.  Background-image overlays are visual only:
   do not replace status background-color or saved GPS Note values. */
#rosterGridViewport table.roster-grid tbody tr.roster-search-match-row > td,
#rosterGridViewport table.roster-grid tbody tr.roster-search-match-row:hover > td {
    box-shadow: inset 0 0 0 999px rgba(255, 214, 30, .17), inset 0 1px 0 #d9a900, inset 0 -1px 0 #d9a900 !important;
}
#rosterGridViewport table.roster-grid tbody tr.search-focused-row > td,
#rosterGridViewport table.roster-grid tbody tr.search-focused-row:hover > td {
    box-shadow: inset 0 0 0 999px rgba(255, 224, 40, .38), inset 0 3px 0 #b16c00, inset 0 -3px 0 #b16c00 !important;
    font-weight: bold !important;
}
#rosterGridViewport table.roster-grid tbody tr.search-focused-row > td:first-child { border-left: 4px solid #b16c00 !important; }
#rosterGridViewport table.roster-grid tbody tr.search-focused-row > td:last-child { border-right: 4px solid #b16c00 !important; }

</style>
<style type="text/css">
/* FINAL ROSTER STATUS COLORS â€” GPS Note has priority over call time. */
#rosterGridViewport table.roster-grid tbody tr.status-deleted > td,
#rosterGridViewport table.roster-grid tbody tr.status-deleted:hover > td,
#rosterGridViewport table.roster-grid tbody tr.status-deleted.first-flight-row > td {
background-color:#FF8C00 !important;
}
#rosterGridViewport table.roster-grid tbody tr.status-no-show > td,
#rosterGridViewport table.roster-grid tbody tr.status-no-show:hover > td,
#rosterGridViewport table.roster-grid tbody tr.status-no-show.first-flight-row > td {
background-color:#90EE90 !important;
}
#rosterGridViewport table.roster-grid tbody tr.status-cancel > td,
#rosterGridViewport table.roster-grid tbody tr.status-cancel:hover > td,
#rosterGridViewport table.roster-grid tbody tr.status-cancel.first-flight-row > td {
background-color:#FFF2CC !important;
}
#rosterGridViewport table.roster-grid tbody tr.status-alone > td,
#rosterGridViewport table.roster-grid tbody tr.status-alone:hover > td,
#rosterGridViewport table.roster-grid tbody tr.status-alone.first-flight-row > td {
background-color:#D2B48C !important;
}
#rosterGridViewport table.roster-grid tbody tr.status-inserted > td,
#rosterGridViewport table.roster-grid tbody tr.status-inserted:hover > td,
#rosterGridViewport table.roster-grid tbody tr.status-inserted.first-flight-row > td {
background-color:#FFC0CB !important;
}
#rosterGridViewport table.roster-grid tbody tr.status-switched > td,
#rosterGridViewport table.roster-grid tbody tr.status-switched:hover > td,
#rosterGridViewport table.roster-grid tbody tr.status-switched.first-flight-row > td {
background-color:#EE82EE !important;
}
#rosterGridViewport table.roster-grid tbody tr.status-called > td,
#rosterGridViewport table.roster-grid tbody tr.status-called:hover > td,
#rosterGridViewport table.roster-grid tbody tr.status-called.first-flight-row > td {
background-color:#ADD8E6 !important;
}
/* A status class always wins if an old status-called class remains in markup. */
#rosterGridViewport table.roster-grid tbody tr.status-called.status-deleted > td { background-color:#FF8C00 !important; }
#rosterGridViewport table.roster-grid tbody tr.status-called.status-no-show > td { background-color:#90EE90 !important; }
#rosterGridViewport table.roster-grid tbody tr.status-called.status-cancel > td { background-color:#FFF2CC !important; }
#rosterGridViewport table.roster-grid tbody tr.status-called.status-alone > td { background-color:#D2B48C !important; }
#rosterGridViewport table.roster-grid tbody tr.status-called.status-inserted > td { background-color:#FFC0CB !important; }
#rosterGridViewport table.roster-grid tbody tr.status-called.status-switched > td { background-color:#EE82EE !important; }
</style>
<style type="text/css">
/* Final hover behavior: server-assigned inline row colors remain unchanged. */
#rosterGridViewport .roster-grid tbody tr:hover > td {
filter: none !important;
}
/* Inputs stay transparent so the authoritative cell color remains visible. */
#rosterGridViewport .roster-grid tbody td input.roster-cell-input,
#rosterGridViewport .roster-grid tbody td .roster-driver-display,
#rosterGridViewport .roster-grid tbody td .mobile-link,
#rosterGridViewport .roster-grid tbody td .call-time {
background-color: transparent !important;
}
</style>
<style type="text/css">
/* SAFE ROSTER STAGING / REPLACEMENT */
.stage-review-button {
display: inline-flex;
align-items: center;
justify-content: center;
height: 30px;
margin-left: 4px;
padding: 0 12px;
border: 1px solid #9a742f;
border-radius: 5px;
background: #fff7e7;
color: #72521b;
font-family: Tahoma, Arial, sans-serif;
font-size: 12px;
font-weight: bold;
text-decoration: none;
vertical-align: middle;
}
.stage-review-button:hover {
background: #f8e9c9;
}
.stage-modal {
position: fixed;
inset: 0;
z-index: 4000000;
display: flex;
align-items: center;
justify-content: center;
padding: 22px;
background: rgba(17, 24, 31, .58);
}
.stage-window {
width: min(1180px, 97vw);
max-height: 90vh;
display: flex;
flex-direction: column;
overflow: hidden;
border: 1px solid #9eaab5;
border-radius: 16px;
background: #f6f8fa;
box-shadow: 0 22px 65px rgba(0,0,0,.35);
}
.stage-header {
display: flex;
align-items: center;
justify-content: space-between;
gap: 16px;
padding: 15px 18px;
background: #203d5e;
color: #fff;
}
.stage-title {
font-size: 17px;
font-weight: bold;
}
.stage-subtitle {
margin-top: 3px;
color: #dce8f2;
font-size: 11px;
}
.stage-close {
width: 34px;
height: 30px;
border: 1px solid rgba(255,255,255,.35);
border-radius: 7px;
background: rgba(255,255,255,.10);
color: #fff;
font-size: 16px;
font-weight: bold;
cursor: pointer;
}
.stage-close:hover {
background: rgba(255,255,255,.20);
}
.stage-body {
padding: 16px;
overflow: auto;
}
.stage-summary-grid {
display: grid;
grid-template-columns: repeat(6, minmax(120px, 1fr));
gap: 10px;
margin-bottom: 13px;
}
.stage-summary-card {
padding: 11px 12px;
border: 1px solid #d5dde4;
border-radius: 10px;
background: #fff;
}
.stage-summary-label {
display: block;
margin-bottom: 5px;
color: #6d7883;
font-size: 10px;
text-transform: uppercase;
letter-spacing: .4px;
}
.stage-summary-value {
display: block;
color: #203d5e;
font-size: 19px;
font-weight: bold;
}
.stage-file-line {
margin-bottom: 10px;
padding: 8px 11px;
border: 1px solid #d6dde3;
border-radius: 8px;
background: #fff;
color: #485966;
font-size: 12px;
}
.stage-replace-notice {
display: block;
margin-bottom: 12px;
padding: 10px 12px;
border-radius: 9px;
font-size: 12px;
font-weight: bold;
}
.stage-replace-warning {
border: 1px solid #e0b96c;
background: #fff3d8;
color: #805915;
}
.stage-replace-safe {
border: 1px solid #9dccaa;
background: #edf8f0;
color: #267040;
}
.stage-grid-wrap {
max-height: 47vh;
overflow: auto;
border: 1px solid #aeb9c3;
border-radius: 8px;
background: #fff;
}
.stage-grid {
width: 100%;
min-width: 1050px;
border-collapse: separate;
border-spacing: 0;
font-size: 11px;
}
.stage-grid th {
position: sticky;
top: 0;
z-index: 2;
padding: 8px 7px;
border-right: 1px solid #45627e;
border-bottom: 1px solid #45627e;
background: #203d5e;
color: #fff;
text-align: left;
white-space: nowrap;
}
.stage-grid td {
padding: 7px;
border-right: 1px solid #e2e6e9;
border-bottom: 1px solid #e2e6e9;
background: #fff;
text-align: left;
white-space: nowrap;
}
.stage-grid tr:hover td {
background: #f5f9fc;
}
.stage-actions {
display: flex;
justify-content: flex-end;
gap: 9px;
margin-top: 14px;
padding-top: 13px;
border-top: 1px solid #d5dde4;
}
.stage-action {
min-height: 34px;
padding: 0 15px;
border-radius: 7px;
font-family: Tahoma, Arial, sans-serif;
font-size: 12px;
font-weight: bold;
cursor: pointer;
}
.stage-action-secondary {
border: 1px solid #9da9b4;
background: #fff;
color: #354a5b;
}
.stage-action-danger {
border: 1px solid #b65353;
background: #fff0f0;
color: #9b2626;
}
.stage-action-publish {
border: 1px solid #173650;
background: #203d5e;
color: #fff;
}
.stage-action-publish:disabled {
border-color: #a7adb3;
background: #b7bcc1;
color: #f2f2f2;
cursor: not-allowed;
}
@media (max-width: 900px) {
.stage-summary-grid {
grid-template-columns: repeat(2, minmax(120px, 1fr));
}
}
</style>
<style type="text/css">
/* =========================================================
FINAL COMPACT ROSTER GRID
========================================================= */
#rosterGridViewport .tms-grid-scroll {
overflow-x: auto !important;
overflow-y: auto !important;
}
#rosterGridViewport table.roster-grid {
width: auto !important;
min-width: 0 !important;
max-width: none !important;
table-layout: auto !important;
margin: 0 !important;
}
#rosterGridViewport table.roster-grid th {
padding: 6px 5px !important;
font-size: 11px !important;
line-height: 16px !important;
white-space: nowrap !important;
}
#rosterGridViewport table.roster-grid td {
width: auto !important;
padding: 3px 5px !important;
font-size: 11px !important;
line-height: 18px !important;
white-space: nowrap !important;
}
#rosterGridViewport input.roster-cell-input {
width: 72px !important;
min-width: 0 !important;
max-width: 72px !important;
height: 22px !important;
padding: 1px 3px !important;
font-size: 11px !important;
line-height: 18px !important;
}
#rosterGridViewport input.roster-cell-id {
width: 58px !important;
max-width: 58px !important;
}
#rosterGridViewport input.roster-cell-bus {
width: 56px !important;
max-width: 56px !important;
}
#rosterGridViewport input.roster-cell-note {
width: 120px !important;
max-width: 120px !important;
text-align: left !important;
}
#rosterGridViewport .roster-driver-display {
min-width: 0 !important;
width: auto !important;
padding: 1px 2px !important;
}
/* Compact frozen group columns while preserving sticky behavior. */
#rosterGridViewport .roster-grid th:nth-child(1),
#rosterGridViewport .roster-grid td:nth-child(1) {
min-width: 78px !important;
width: 78px !important;
max-width: 78px !important;
left: 0 !important;
}
#rosterGridViewport .roster-grid th:nth-child(2),
#rosterGridViewport .roster-grid td:nth-child(2) {
min-width: 78px !important;
width: 78px !important;
max-width: 78px !important;
left: 78px !important;
}
#rosterGridViewport .roster-grid th:nth-child(3),
#rosterGridViewport .roster-grid td:nth-child(3) {
min-width: 185px !important;
width: 185px !important;
max-width: 185px !important;
left: 156px !important;
}
/* Never repaint a row merely because the mouse is over it. */
#rosterGridViewport .roster-grid tbody tr:hover > td {
filter: none !important;
}
#<%= txtSearch.ClientID %>:focus {
border-color: #3578b8 !important;
background: #ffffff !important;
box-shadow: 0 0 0 2px rgba(53,120,184,.14) !important;
}
</style>
<style type="text/css">
/* =========================================================
FINAL CLEAR / READABLE ROSTER GRID
This overrides the previous extra-compact settings.
The objective is readable text while still keeping the
GridView reasonably compact and scrollable.
========================================================= */
#rosterGridViewport .tms-grid-scroll {
overflow-x: auto !important;
overflow-y: auto !important;
}
#rosterGridViewport table.roster-grid {
width: max-content !important;
min-width: 100% !important;
max-width: none !important;
table-layout: auto !important;
margin: 0 !important;
border-collapse: separate !important;
border-spacing: 0 !important;
}
/* Clearer header text */
#rosterGridViewport table.roster-grid th {
padding: 8px 8px !important;
font-family: Tahoma, Arial, sans-serif !important;
font-size: 12px !important;
font-weight: bold !important;
line-height: 18px !important;
white-space: nowrap !important;
vertical-align: middle !important;
}
/* Clearer data text */
#rosterGridViewport table.roster-grid td {
padding: 6px 8px !important;
font-family: Tahoma, Arial, sans-serif !important;
font-size: 12px !important;
line-height: 20px !important;
white-space: nowrap !important;
vertical-align: middle !important;
}
/* General editable cells */
#rosterGridViewport input.roster-cell-input {
width: 90px !important;
min-width: 90px !important;
max-width: none !important;
height: 27px !important;
padding: 2px 5px !important;
border-radius: 4px !important;
font-family: Tahoma, Arial, sans-serif !important;
font-size: 12px !important;
line-height: 21px !important;
}
/* Crew ID */
#rosterGridViewport input.roster-cell-id {
width: 72px !important;
min-width: 72px !important;
}
/* Bus number must show the complete value, e.g. 56-30393 */
#rosterGridViewport input.roster-cell-bus {
width: 86px !important;
min-width: 86px !important;
max-width: 86px !important;
font-weight: bold !important;
text-align: center !important;
}
/* GPS Note / DM Note */
#rosterGridViewport input.roster-cell-note {
width: 150px !important;
min-width: 150px !important;
max-width: 150px !important;
text-align: left !important;
}
/* Driver name should follow content without forcing a huge column */
#rosterGridViewport .roster-driver-display {
min-width: 105px !important;
width: auto !important;
padding: 2px 3px !important;
font-size: 12px !important;
}
/* Mobile number */
#rosterGridViewport .mobile-link {
font-size: 13px !important;
font-weight: bold !important;
}
/* GPS Call Time */
#rosterGridViewport .call-time {
min-width: 72px !important;
font-size: 12px !important;
font-weight: bold !important;
}
/* =========================================================
First three grouped columns
========================================================= */
/* Flight Date */
#rosterGridViewport .roster-grid th:nth-child(1),
#rosterGridViewport .roster-grid td:nth-child(1) {
min-width: 105px !important;
width: 105px !important;
max-width: 105px !important;
left: 0 !important;
}
/* Pickup Time
Wider so values such as 04:30 / 11:25 PM are never squeezed. */
#rosterGridViewport .roster-grid th:nth-child(2),
#rosterGridViewport .roster-grid td:nth-child(2) {
min-width: 112px !important;
width: 112px !important;
max-width: 112px !important;
left: 105px !important;
}
/* Flight */
#rosterGridViewport .roster-grid th:nth-child(3),
#rosterGridViewport .roster-grid td:nth-child(3) {
min-width: 245px !important;
width: 245px !important;
max-width: 245px !important;
left: 217px !important;
}
/* Crew ID column */
#rosterGridViewport .roster-grid th:nth-child(4),
#rosterGridViewport .roster-grid td:nth-child(4) {
min-width: 82px !important;
}
/* English Name */
#rosterGridViewport .roster-grid th:nth-child(5),
#rosterGridViewport .roster-grid td:nth-child(5) {
min-width: 220px !important;
}
/* Mobile */
#rosterGridViewport .roster-grid th:nth-child(6),
#rosterGridViewport .roster-grid td:nth-child(6) {
min-width: 100px !important;
}
/* Arabic Name */
#rosterGridViewport .roster-grid th:nth-child(7),
#rosterGridViewport .roster-grid td:nth-child(7) {
min-width: 130px !important;
}
/* Address */
#rosterGridViewport .roster-grid th:nth-child(8),
#rosterGridViewport .roster-grid td:nth-child(8) {
min-width: 150px !important;
}
/* GPS Call */
#rosterGridViewport .roster-grid th:nth-child(9),
#rosterGridViewport .roster-grid td:nth-child(9) {
min-width: 98px !important;
}
/* Bus */
#rosterGridViewport .roster-grid th:nth-child(10),
#rosterGridViewport .roster-grid td:nth-child(10) {
min-width: 98px !important;
width: 98px !important;
}
/* Driver */
#rosterGridViewport .roster-grid th:nth-child(11),
#rosterGridViewport .roster-grid td:nth-child(11) {
min-width: 125px !important;
}
/* GPS Note */
#rosterGridViewport .roster-grid th:nth-child(12),
#rosterGridViewport .roster-grid td:nth-child(12) {
min-width: 165px !important;
}
/* Area */
#rosterGridViewport .roster-grid th:nth-child(13),
#rosterGridViewport .roster-grid td:nth-child(13) {
min-width: 58px !important;
text-align: center !important;
}
/* Briefing / Arrival */
#rosterGridViewport .roster-grid th:nth-child(14),
#rosterGridViewport .roster-grid td:nth-child(14),
#rosterGridViewport .roster-grid th:nth-child(15),
#rosterGridViewport .roster-grid td:nth-child(15) {
min-width: 105px !important;
}
/* DM Note */
#rosterGridViewport .roster-grid th:nth-child(16),
#rosterGridViewport .roster-grid td:nth-child(16) {
min-width: 165px !important;
}
/* Keep status color unchanged during mouse hover */
#rosterGridViewport .roster-grid tbody tr:hover > td {
filter: none !important;
}
/* Better textbox contrast without changing status row color */
#rosterGridViewport input.roster-cell-input:focus {
border: 1px solid #3578b8 !important;
outline: none !important;
box-shadow: 0 0 0 2px rgba(53,120,184,.14) !important;
}
</style>
<style type="text/css">
/* =========================================================
WINDOWS-APP STYLE ROSTER GRID
Clear text, practical column widths, compact but readable.
========================================================= */
#rosterGridViewport .tms-grid-scroll {
overflow-x: auto !important;
overflow-y: auto !important;
}
#rosterGridViewport table.roster-grid {
width: max-content !important;
min-width: 100% !important;
max-width: none !important;
table-layout: auto !important;
margin: 0 !important;
border-collapse: separate !important;
border-spacing: 0 !important;
}
/* Header */
#rosterGridViewport table.roster-grid th {
padding: 6px 6px !important;
font-family: Tahoma, Arial, sans-serif !important;
font-size: 12px !important;
font-weight: bold !important;
line-height: 18px !important;
white-space: nowrap !important;
vertical-align: middle !important;
}
/* Data cells */
#rosterGridViewport table.roster-grid td {
padding: 3px 6px !important;
font-family: Tahoma, Arial, sans-serif !important;
font-size: 13px !important;
line-height: 22px !important;
white-space: nowrap !important;
vertical-align: middle !important;
}
/* Editable cells */
#rosterGridViewport input.roster-cell-input {
height: 25px !important;
padding: 1px 4px !important;
font-family: Tahoma, Arial, sans-serif !important;
font-size: 13px !important;
line-height: 21px !important;
border-radius: 3px !important;
}
/* CID */
#rosterGridViewport input.roster-cell-id {
width: 72px !important;
min-width: 72px !important;
max-width: 72px !important;
}
/* Bus: wide enough for 70-85117 / 56-30393 */
#rosterGridViewport input.roster-cell-bus {
width: 92px !important;
min-width: 92px !important;
max-width: 92px !important;
font-weight: bold !important;
text-align: center !important;
}
/* Notes */
#rosterGridViewport input.roster-cell-note {
width: 135px !important;
min-width: 135px !important;
max-width: 135px !important;
text-align: left !important;
}
/* Mobile like Windows app */
#rosterGridViewport .mobile-link {
font-size: 17px !important;
line-height: 22px !important;
font-weight: bold !important;
}
/* Arabic names */
#rosterGridViewport .roster-grid td:nth-child(7) {
font-size: 14px !important;
font-weight: bold !important;
}
/* Driver */
#rosterGridViewport .roster-driver-display {
min-width: 110px !important;
width: auto !important;
padding: 1px 2px !important;
font-size: 13px !important;
}
/* GPS call */
#rosterGridViewport .call-time {
min-width: 78px !important;
font-size: 13px !important;
font-weight: bold !important;
}
/* Flight Date */
#rosterGridViewport .roster-grid th:nth-child(1),
#rosterGridViewport .roster-grid td:nth-child(1) {
min-width: 100px !important;
width: 100px !important;
max-width: 100px !important;
left: 0 !important;
}
/* Pickup Time */
#rosterGridViewport .roster-grid th:nth-child(2),
#rosterGridViewport .roster-grid td:nth-child(2) {
min-width: 92px !important;
width: 92px !important;
max-width: 92px !important;
left: 100px !important;
}
/* Flight */
#rosterGridViewport .roster-grid th:nth-child(3),
#rosterGridViewport .roster-grid td:nth-child(3) {
min-width: 310px !important;
width: 310px !important;
max-width: 310px !important;
left: 192px !important;
}
/* Crew ID */
#rosterGridViewport .roster-grid th:nth-child(4),
#rosterGridViewport .roster-grid td:nth-child(4) {
min-width: 78px !important;
}
/* English Name */
#rosterGridViewport .roster-grid th:nth-child(5),
#rosterGridViewport .roster-grid td:nth-child(5) {
min-width: 270px !important;
}
/* Mobile */
#rosterGridViewport .roster-grid th:nth-child(6),
#rosterGridViewport .roster-grid td:nth-child(6) {
min-width: 120px !important;
}
/* Arabic Name */
#rosterGridViewport .roster-grid th:nth-child(7),
#rosterGridViewport .roster-grid td:nth-child(7) {
min-width: 150px !important;
}
/* Address */
#rosterGridViewport .roster-grid th:nth-child(8),
#rosterGridViewport .roster-grid td:nth-child(8) {
min-width: 195px !important;
}
/* GPS Call */
#rosterGridViewport .roster-grid th:nth-child(9),
#rosterGridViewport .roster-grid td:nth-child(9) {
min-width: 105px !important;
}
/* Bus */
#rosterGridViewport .roster-grid th:nth-child(10),
#rosterGridViewport .roster-grid td:nth-child(10) {
min-width: 102px !important;
width: 102px !important;
}
/* Driver */
#rosterGridViewport .roster-grid th:nth-child(11),
#rosterGridViewport .roster-grid td:nth-child(11) {
min-width: 130px !important;
}
/* GPS Note */
#rosterGridViewport .roster-grid th:nth-child(12),
#rosterGridViewport .roster-grid td:nth-child(12) {
min-width: 145px !important;
}
/* Area */
#rosterGridViewport .roster-grid th:nth-child(13),
#rosterGridViewport .roster-grid td:nth-child(13) {
min-width: 56px !important;
text-align: center !important;
}
/* BRF / Arrival */
#rosterGridViewport .roster-grid th:nth-child(14),
#rosterGridViewport .roster-grid td:nth-child(14),
#rosterGridViewport .roster-grid th:nth-child(15),
#rosterGridViewport .roster-grid td:nth-child(15) {
min-width: 95px !important;
}
/* DM Note */
#rosterGridViewport .roster-grid th:nth-child(16),
#rosterGridViewport .roster-grid td:nth-child(16) {
min-width: 150px !important;
}
/* Mail icon added after pickup-email action */
.roster-mail-icon {
display: inline-block;
margin-left: 6px;
color: #003f73;
font-size: 15px;
font-weight: bold;
vertical-align: middle;
cursor: default;
}
/* Never change status color because of hover */
#rosterGridViewport .roster-grid tbody tr:hover > td {
filter: none !important;
}
</style>
<style type="text/css">
/* =========================================================
FINAL AUTO-FIT GRID
- All roster columns fit their REAL content.
- Trailing spaces are ignored.
- No percentage/screen-width sizing.
- Compatible with older IE/VB WebBrowser controls.
========================================================= */
#rosterGridViewport .tms-grid-scroll {
width: 100% !important;
max-width: 100% !important;
overflow-x: auto !important;
overflow-y: auto !important;
}
#rosterGridViewport table.roster-grid {
width: auto !important;
min-width: 0 !important;
max-width: none !important;
table-layout: fixed !important;
margin: 0 !important;
border-collapse: separate !important;
border-spacing: 0 !important;
}
#rosterGridViewport table.roster-grid th {
padding: 6px 6px !important;
font-family: Tahoma, Arial, sans-serif !important;
font-size: 12px !important;
font-weight: bold !important;
line-height: 18px !important;
white-space: nowrap !important;
overflow: hidden !important;
text-overflow: clip !important;
}
#rosterGridViewport table.roster-grid td {
padding: 3px 6px !important;
font-family: Tahoma, Arial, sans-serif !important;
font-size: 12px !important;
line-height: 21px !important;
white-space: nowrap !important;
overflow: hidden !important;
text-overflow: clip !important;
}
/* Textboxes follow the measured column width instead of forcing a wider cell. */
#rosterGridViewport input.roster-cell-input {
width: 100% !important;
min-width: 0 !important;
max-width: none !important;
height: 24px !important;
padding: 1px 3px !important;
box-sizing: border-box !important;
font-family: Tahoma, Arial, sans-serif !important;
font-size: 12px !important;
line-height: 20px !important;
}
#rosterGridViewport .mobile-link {
font-size: 15px !important;
font-weight: bold !important;
}
#rosterGridViewport .roster-grid td:nth-child(7) {
font-size: 14px !important;
font-weight: bold !important;
}
#rosterGridViewport .roster-grid tbody tr:hover > td {
filter: none !important;
}
</style>
<style type="text/css">
.uncalled-crew-badge {
height: 32px;
margin-left: 8px;
padding: 0 11px;
border: 1px solid #a40000;
border-radius: 6px;
background: #fff0f0;
color: #a40000;
font-family: Tahoma, Arial, sans-serif;
font-size: 12px;
font-weight: bold;
cursor: pointer;
vertical-align: middle;
}
.uncalled-crew-badge:hover {
background: #ffdede;
}
.uncalled-overdue-row td {
border-top: 2px solid #d10000 !important;
border-bottom: 2px solid #d10000 !important;
}
.uncalled-overdue-row td:first-child {
border-left: 5px solid #d10000 !important;
}
.call-timing-popup {
position: fixed;
z-index: 4000000;
width: 300px;
right: 20px;
top: 120px;
padding: 0;
background: #ffffff;
border: 1px solid #6687a5;
border-radius: 8px;
box-shadow: 0 6px 20px rgba(0,0,0,0.28);
font-family: Tahoma, Arial, sans-serif;
}
.call-timing-title {
padding: 9px 10px;
background: #203d5e;
color: #ffffff;
font-weight: bold;
border-radius: 7px 7px 0 0;
}
.call-timing-close {
float: right;
border: 0;
background: transparent;
color: #ffffff;
font-size: 15px;
cursor: pointer;
}
.call-timing-subtitle {
padding: 10px 10px 4px 10px;
color: #34495e;
font-size: 12px;
}
.call-timing-buttons {
padding: 8px 10px 12px 10px;
text-align: center;
}
.call-timing-buttons button {
width: 42px;
height: 31px;
margin: 3px;
border: 1px solid #8096aa;
border-radius: 5px;
background: #f5f8fb;
color: #203d5e;
font-weight: bold;
cursor: pointer;
}
.call-timing-buttons button:hover {
background: #dceafa;
}
.uncalled-popup {
position: fixed;
z-index: 4000001;
width: 330px;
right: 20px;
bottom: 46px;
background: #ffffff;
border: 2px solid #c40000;
border-radius: 8px;
box-shadow: 0 6px 20px rgba(0,0,0,0.28);
font-family: Tahoma, Arial, sans-serif;
}
.uncalled-popup-title {
padding: 9px 10px;
background: #c40000;
color: #ffffff;
font-weight: bold;
}
.uncalled-popup-text {
padding: 11px;
color: #222222;
line-height: 1.55;
}
.uncalled-popup-actions {
padding: 0 10px 10px 10px;
text-align: right;
}
.uncalled-popup-actions button {
height: 29px;
margin-left: 5px;
padding: 0 10px;
border: 1px solid #7e8d9b;
border-radius: 4px;
background: #f3f5f7;
cursor: pointer;
font-family: Tahoma, Arial, sans-serif;
}
</style>
<style type="text/css">
/* Immediate status color remains visible through editable roster cells. */
#rosterGridViewport .roster-grid td input.roster-cell-input,
#rosterGridViewport .roster-grid td input.roster-cell-input:hover,
#rosterGridViewport .roster-grid td input.roster-cell-input:focus {
background-color: transparent !important;
}
</style>
<style type="text/css">
/* =========================================================
AUTHORITATIVE LIVE ROSTER STATUS COLORS
These are intentionally the final page CSS rules.
They override flight-group row colors immediately in both
Chrome and the older IE engine used by the Windows app.
========================================================= */
#rosterGridViewport table.roster-grid tbody tr.status-called > td,
#rosterGridViewport table.roster-grid tbody tr.status-called:hover > td {
background: #ADD8E6 !important;
background-color: #ADD8E6 !important;
}
#rosterGridViewport table.roster-grid tbody tr.status-alone > td,
#rosterGridViewport table.roster-grid tbody tr.status-alone:hover > td {
background: #D2B48C !important;
background-color: #D2B48C !important;
}
#rosterGridViewport table.roster-grid tbody tr.status-deleted > td,
#rosterGridViewport table.roster-grid tbody tr.status-deleted:hover > td {
background: #FF8C00 !important;
background-color: #FF8C00 !important;
}
#rosterGridViewport table.roster-grid tbody tr.status-switched > td,
#rosterGridViewport table.roster-grid tbody tr.status-switched:hover > td {
background: #EE82EE !important;
background-color: #EE82EE !important;
}
#rosterGridViewport table.roster-grid tbody tr.status-no-show > td,
#rosterGridViewport table.roster-grid tbody tr.status-no-show:hover > td {
background: #90EE90 !important;
background-color: #90EE90 !important;
}
#rosterGridViewport table.roster-grid tbody tr.status-cancel > td,
#rosterGridViewport table.roster-grid tbody tr.status-cancel:hover > td {
background: #FFF2CC !important;
background-color: #FFF2CC !important;
}
/* Editable controls must not hide the live row color. */
#rosterGridViewport table.roster-grid tbody tr > td input.roster-cell-input,
#rosterGridViewport table.roster-grid tbody tr > td input.roster-cell-input:hover,
#rosterGridViewport table.roster-grid tbody tr > td input.roster-cell-input:focus {
background: transparent !important;
background-color: transparent !important;
}
</style>
<style type="text/css">
/* TMS logout button - kept independent from the tab JavaScript. */
#mainTabsBar {
position: relative;
}
#mainTabsBar .tms-logout-button {
float: right;
display: inline-block;
margin: 7px 9px 0 8px;
padding: 7px 13px;
border: 1px solid #8f1f28;
border-radius: 5px;
background: #9d2029;
color: #ffffff !important;
font-family: Tahoma, Arial, sans-serif;
font-size: 12px;
font-weight: bold;
line-height: 18px;
text-decoration: none !important;
cursor: pointer;
}
#mainTabsBar .tms-logout-button:hover {
background: #7f1820;
color: #ffffff !important;
}
</style>
<style type="text/css">
.permission-role-badge {
display:inline-block;
margin-left:8px;
padding:5px 9px;
border:1px solid #8796a4;
border-radius:12px;
background:#eef2f5;
color:#30475b;
font-size:11px;
font-weight:bold;
vertical-align:middle;
}
#rosterGridViewport .roster-readonly {
border-color:transparent !important;
background:transparent !important;
color:#263746 !important;
cursor:default !important;
}
</style>
<style type="text/css">
.pickup-email-popup,
.bus-crew-popup {
position: fixed;
z-index: 5000000;
width: 390px;
background: #ffffff;
border: 1px solid #647f98;
border-radius: 8px;
box-shadow: 0 7px 24px rgba(0,0,0,0.30);
font-family: Tahoma, Arial, sans-serif;
}
.pickup-email-popup {
top: 120px;
left: 50%;
margin-left: -195px;
}
.pickup-email-title,
.bus-crew-title {
padding: 10px 11px;
border-radius: 7px 7px 0 0;
background: #203d5e;
color: #ffffff;
font-size: 13px;
font-weight: bold;
}
.pickup-email-close,
.bus-crew-close {
float: right;
border: 0;
background: transparent;
color: #ffffff;
cursor: pointer;
font-size: 15px;
}
.pickup-email-body {
padding: 12px;
}
.pickup-email-line {
margin-bottom: 12px;
padding: 8px;
background: #f4f7f9;
border: 1px solid #d4dde5;
border-radius: 5px;
}
.pickup-email-cc-title {
margin-bottom: 6px;
color: #203d5e;
font-weight: bold;
}
.pickup-email-check {
display: block;
padding: 6px 4px;
cursor: pointer;
}
.pickup-email-check.all {
margin-bottom: 3px;
border-bottom: 1px solid #e1e6ea;
font-weight: bold;
}
.pickup-email-actions {
margin-top: 12px;
text-align: right;
}
.pickup-email-actions button,
.bus-crew-search-button {
height: 31px;
margin-left: 5px;
padding: 0 12px;
border: 1px solid #788a99;
border-radius: 4px;
background: #eef2f5;
color: #203d5e;
font-family: Tahoma, Arial, sans-serif;
font-weight: bold;
cursor: pointer;
}
.pickup-email-actions button.primary,
.bus-crew-search-button {
border-color: #203d5e;
background: #203d5e;
color: #ffffff;
}
.bus-crew-popup {
width: 620px;
top: 95px;
left: 50%;
margin-left: -310px;
}
.bus-crew-search-row {
padding: 10px;
background: #f4f7f9;
border-bottom: 1px solid #d4dde5;
}
.bus-crew-input {
width: 230px;
height: 31px;
padding: 4px 7px;
border: 1px solid #aebbc6;
border-radius: 4px;
font-family: Tahoma, Arial, sans-serif;
}
.bus-crew-summary {
min-height: 18px;
padding: 8px 10px;
color: #455d70;
font-weight: bold;
}
.bus-crew-results-wrap {
max-height: 380px;
overflow: auto;
padding: 0 10px 10px 10px;
}
.bus-crew-results {
width: 100%;
border-collapse: collapse;
}
.bus-crew-results th {
padding: 7px 6px;
border: 1px solid #71889b;
background: #203d5e;
color: #ffffff;
text-align: left;
white-space: nowrap;
}
.bus-crew-results td {
padding: 7px 6px;
border: 1px solid #d4dde5;
white-space: nowrap;
}
.bus-crew-results tr {
cursor: pointer;
}
.bus-crew-results tr:hover td {
background: #eef5fb;
}
</style>
<style type="text/css">
.pickup-email-other {
margin-top: 8px;
padding-top: 9px;
border-top: 1px solid #e1e6ea;
}
.pickup-email-other-input {
width: 100%;
height: 31px;
margin-top: 5px;
padding: 4px 7px;
border: 1px solid #aebbc6;
border-radius: 4px;
font-family: Tahoma, Arial, sans-serif;
font-size: 12px;
}
.pickup-email-other-note {
margin-top: 4px;
color: #71808d;
font-size: 10px;
}
.bus-crew-popup {
width: 760px;
margin-left: -380px;
}
.bus-call-called {
font-weight: bold;
color: #236b37;
}
.bus-call-not-called {
font-weight: bold;
color: #a21e1e;
}
</style>
<style type="text/css">
.bus-crew-bus-match-hint { color:#8a3c00; font:12px Tahoma,Arial,sans-serif; margin-left:5px; }
.bus-crew-driver-select {
width: 210px;
height: 31px;
margin-left: 5px;
padding: 4px 6px;
border: 1px solid #aebbc6;
border-radius: 4px;
background: #ffffff;
color: #263746;
font-family: Tahoma, Arial, sans-serif;
font-size: 12px;
vertical-align: middle;
}
</style>
<style type="text/css">
.bus-crew-popup {
width: 1040px;
margin-left: -520px;
}
.bus-crew-results-wrap {
max-height: 430px;
overflow: auto;
}
.bus-crew-results {
min-width: 1000px;
}
.bus-crew-note-cell {
max-width: 180px;
overflow: hidden;
text-overflow: ellipsis;
}
.bus-crew-mobile-call {
color: #1d5f98;
font-weight: bold;
cursor: pointer;
text-decoration: underline;
}
.bus-crew-call-button {
min-width: 66px;
height: 27px;
padding: 0 8px;
border: 1px solid #203d5e;
border-radius: 4px;
background: #203d5e;
color: #ffffff;
font-family: Tahoma, Arial, sans-serif;
font-size: 11px;
font-weight: bold;
cursor: pointer;
}
.bus-crew-call-button:hover {
background: #315d84;
}
</style>
<style type="text/css">
/* FINAL Bus Crew popup sizing: use almost the entire available screen. */
.bus-crew-popup {
width: calc(100vw - 20px) !important;
max-width: 1900px !important;
min-width: 0 !important;
left: 10px !important;
right: 10px !important;
top: 45px !important;
margin-left: 0 !important;
box-sizing: border-box !important;
}
.bus-crew-results-wrap {
width: 100% !important;
max-height: calc(100vh - 205px) !important;
overflow: auto !important;
box-sizing: border-box !important;
padding: 0 7px 8px 7px !important;
}
.bus-crew-results {
width: 100% !important;
min-width: 1500px !important;
table-layout: auto !important;
border-collapse: collapse !important;
font-size: 10.5px !important;
}
.bus-crew-results th,
.bus-crew-results td {
padding: 4px 4px !important;
line-height: 15px !important;
vertical-align: middle !important;
white-space: nowrap !important;
}
.bus-crew-results th {
position: sticky;
top: 0;
z-index: 3;
}
.bus-crew-arabic-cell {
direction: rtl;
text-align: right !important;
min-width: 105px;
max-width: 155px;
overflow: hidden;
text-overflow: ellipsis;
}
.bus-crew-address-cell {
direction: rtl;
text-align: right !important;
min-width: 115px;
max-width: 175px;
overflow: hidden;
text-overflow: ellipsis;
}
.bus-crew-note-cell {
min-width: 85px;
max-width: 135px !important;
overflow: hidden;
text-overflow: ellipsis;
}
.bus-crew-search-row {
white-space: nowrap !important;
overflow-x: auto !important;
}
@media screen and (max-width: 1100px) {
.bus-crew-popup {
width: calc(100vw - 8px) !important;
left: 4px !important;
right: 4px !important;
top: 12px !important;
}
.bus-crew-results-wrap {
max-height: calc(100vh - 165px) !important;
}
.bus-crew-results {
font-size: 9.5px !important;
}
.bus-crew-results th,
.bus-crew-results td {
padding: 3px !important;
}
}
</style>
<style type="text/css">
.crew-search-window {
width: 720px !important;
max-width: calc(100vw - 24px) !important;
}
.crew-search-matches-panel {
margin-bottom: 10px;
padding: 8px;
border: 1px solid #d4dde5;
border-radius: 6px;
background: #f7f9fb;
}
.crew-search-match-title {
margin-bottom: 7px;
color: #203d5e;
font-weight: bold;
}
.crew-search-match-grid-wrap {
width: 100%;
max-height: 280px;
overflow: auto;
}
.crew-search-match-grid {
width: 100%;
border-collapse: collapse;
background: #ffffff;
}
.crew-search-match-grid th {
padding: 7px 6px;
border: 1px solid #71889b;
background: #203d5e;
color: #ffffff;
text-align: left;
white-space: nowrap;
}
.crew-search-match-grid td {
padding: 6px;
border: 1px solid #d5dde4;
white-space: nowrap;
}
.crew-search-select-button {
display: inline-block;
padding: 4px 9px;
border: 1px solid #203d5e;
border-radius: 4px;
background: #203d5e;
color: #ffffff !important;
text-decoration: none !important;
font-weight: bold;
}
.crew-search-select-button:hover {
background: #315d84;
}
</style>
<style type="text/css">
/* =========================================================
SELECTED ROSTER ROW
Red text + red frame, while preserving status background
colors such as Called / Alone / Deleted / Switched.
========================================================= */
#rosterGridViewport table.roster-grid tbody tr.roster-row-selected > td,
#rosterGridViewport table.roster-grid tbody tr.roster-row-selected:hover > td {
color: #b00020 !important;
font-weight: bold !important;
box-shadow:
inset 0 2px 0 #d00020,
inset 0 -2px 0 #d00020 !important;
}
#rosterGridViewport table.roster-grid tbody tr.roster-row-selected > td:first-child {
box-shadow:
inset 4px 0 0 #d00020,
inset 0 2px 0 #d00020,
inset 0 -2px 0 #d00020 !important;
}
#rosterGridViewport table.roster-grid tbody tr.roster-row-selected > td:last-child {
box-shadow:
inset -4px 0 0 #d00020,
inset 0 2px 0 #d00020,
inset 0 -2px 0 #d00020 !important;
}
/* Editable values in the selected row must also become red. */
#rosterGridViewport table.roster-grid tbody tr.roster-row-selected > td input,
#rosterGridViewport table.roster-grid tbody tr.roster-row-selected > td span,
#rosterGridViewport table.roster-grid tbody tr.roster-row-selected > td a,
#rosterGridViewport table.roster-grid tbody tr.roster-row-selected > td label {
color: #b00020 !important;
font-weight: bold !important;
}
</style>
<style type="text/css">
/* Admin-only permanent delete action. */
.roster-context-permanent-delete,
.roster-context-permanent-delete:hover {
color: #a40000 !important;
font-weight: bold !important;
}
.roster-context-permanent-delete:hover {
background: #ffeaea !important;
}
</style>
<style type="text/css">
/* Full-row focus indicator used when navigating the Bus column by keyboard. */
#<%= gvRoster.ClientID %> tr.roster-keyboard-focused-row > td {
border-top: 2px solid #cc0000 !important;
border-bottom: 2px solid #cc0000 !important;
}
#<%= gvRoster.ClientID %> tr.roster-keyboard-focused-row > td:first-child {
border-left: 2px solid #cc0000 !important;
}
#<%= gvRoster.ClientID %> tr.roster-keyboard-focused-row > td:last-child {
border-right: 2px solid #cc0000 !important;
}
</style>
<style type="text/css">
/* Report tab internal navigation. */
.report-main-page
{
padding-top: 42px;
box-sizing: border-box;
}
.report-subtabs-bar
{
position: absolute;
top: 0;
right: 0;
left: 0;
height: 42px;
padding: 5px 10px 0 10px;
background: #eef2f6;
border-bottom: 1px solid #c7d1da;
box-sizing: border-box;
white-space: nowrap;
}
.report-subtab-button
{
display: inline-block;
height: 32px;
margin: 0 5px 0 0;
padding: 0 18px;
border: 1px solid #aebbc6;
background: #ffffff;
color: #203d5e;
font-family: Tahoma, Arial, sans-serif;
font-size: 12px;
font-weight: bold;
cursor: pointer;
}
.report-subtab-button:hover
{
background: #e1e8ee;
}
.report-subtab-button.active
{
background: #203d5e;
color: #ffffff;
border-color: #203d5e;
}
.report-subtab-page
{
display: none;
position: absolute;
top: 42px;
right: 0;
bottom: 0;
left: 0;
background: #ffffff;
}
.report-subtab-page.active
{
display: block;
}
.report-subtab-page iframe
{
width: 100%;
height: 100%;
border: 0;
background: #ffffff;
}
</style>
<style type="text/css">
.roster-double-click-action,
.mobile-link,
.roster-address-link
{
cursor: pointer;
}
</style>
<link rel="stylesheet" type="text/css" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css" />
<script type="text/javascript" src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
<style type="text/css">
.crew-roster-map-overlay
{
position: fixed;
z-index: 99999;
left: 0;
top: 0;
width: 100%;
height: 100%;
background: #333333;
background: rgba(0,0,0,0.60);
}
.crew-roster-map-window
{
position: absolute;
left: 5%;
top: 5%;
width: 90%;
height: 90%;
background: #ffffff;
border: 1px solid #777777;
}
.crew-roster-map-header
{
height: 46px;
line-height: 46px;
padding-left: 14px;
padding-right: 10px;
background: #f3f5f7;
border-bottom: 1px solid #cccccc;
font-family: Tahoma, Arial, sans-serif;
font-size: 15px;
font-weight: bold;
color: #203d5e;
}
.crew-roster-map-close
{
float: right;
margin-top: 8px;
padding: 6px 16px;
border: 1px solid #8a0000;
background: #a40000;
color: #ffffff;
font-family: Tahoma, Arial, sans-serif;
font-weight: bold;
cursor: pointer;
}
#crewRosterMap
{
width: 100%;
height: 90%;
height: calc(100% - 47px);
}
.crew-location-popup
{
min-width: 230px;
font-family: Tahoma, Arial, sans-serif;
line-height: 1.6;
}
.crew-location-popup-title
{
font-size: 14px;
font-weight: bold;
color: #7f0000;
margin-bottom: 5px;
}
</style>
<style type="text/css">
/* Small non-blocking roster refresh indicator. */
#tmsRosterRefreshBadge {
display: none;
position: fixed;
z-index: 25000;
padding: 4px 8px;
border: 1px solid #999999;
background-color: #ffffff;
color: #333333;
font-family: Arial;
font-size: 11px;
font-weight: bold;
white-space: nowrap;
}
/* Never cover the roster with the old large refresh overlay. */
#refreshOverlay {
display: none !important;
}
</style>

<style type="text/css">
/* Crew ID hover card */
.crew-hover-card {
    position: fixed;
    display: none;
    width: 350px;
    z-index: 1000000;
    border: 1px solid #9fb2c1;
    border-radius: 7px;
    background: #ffffff;
    box-shadow: 0 6px 20px rgba(0,0,0,0.24);
    font-family: Tahoma, Arial, sans-serif;
    color: #263746;
}
.crew-hover-card-header {
    padding: 10px 12px;
    background: #1f4667;
    color: #ffffff;
    font-weight: bold;
    font-size: 13px;
    border-radius: 6px 6px 0 0;
}
.crew-hover-card-body {
    display: table;
    width: 100%;
    padding: 12px;
}
.crew-hover-card-details {
    display: table-cell;
    vertical-align: top;
    padding-right: 12px;
}
.crew-hover-card-photo-cell {
    display: table-cell;
    width: 92px;
    vertical-align: top;
}
.crew-hover-card-photo {
    width: 82px;
    height: 100px;
    display: block;
    border: 1px solid #b9c7d1;
    border-radius: 5px;
    background: #f2f4f6;
}
.crew-hover-card-no-photo {
    width: 82px;
    height: 100px;
    line-height: 100px;
    border: 1px dashed #aebbc5;
    border-radius: 5px;
    background: #edf1f4;
    color: #71808b;
    text-align: center;
    font-size: 10px;
}
.crew-hover-card-name {
    margin-bottom: 8px;
    color: #1f4667;
    font-size: 15px;
    font-weight: bold;
}
.crew-hover-card-row {
    margin-bottom: 5px;
    line-height: 18px;
}
.crew-hover-card-label {
    display: inline-block;
    width: 72px;
    color: #6a7b88;
    font-weight: bold;
}
.crew-hover-card-location {
    display: inline-block;
    margin-top: 8px;
    padding: 5px 9px;
    border: 1px solid #2879b1;
    border-radius: 4px;
    background: #e8f4fb;
    color: #155d82;
    text-decoration: none;
    font-weight: bold;
}
.crew-hover-card-loading {
    padding: 16px;
    color: #667783;
}

.crew-hover-card-share {
    display: inline-block;
    width: 30px;
    height: 30px;
    line-height: 28px;
    margin: 9px 6px 0 0;
    border: 1px solid #b7c5cf;
    border-radius: 50%;
    background: #f7f9fb;
    color: #1f4667;
    text-decoration: none;
    text-align: center;
    font-size: 17px;
    cursor: pointer;
    vertical-align: middle;
}
.crew-hover-card-share:hover {
    background: #e9f1f7;
    border-color: #7895aa;
}
.crew-hover-card-share img {
    width: 18px;
    height: 18px;
    vertical-align: middle;
    border: 0;
}
</style>

<style type="text/css">
/* FINAL FLIGHT GROUP BORDER - uses the GridView cell borders only. */
#rosterGridViewport table.roster-grid tbody tr.first-flight-row > td {
    border-top-width: 5px !important;
    border-top-style: solid !important;
    border-top-color: #34495e !important;
}
</style>

<style type="text/css">
.crew-whatsapp-mobile-option {
    display:inline-flex;
    align-items:center;
    gap:3px;
    margin-right:5px;
    font-size:10px;
    color:#425466;
    white-space:nowrap;
    vertical-align:middle;
}
.crew-whatsapp-mobile-option input { margin:0; }
</style>

<style type="text/css">
/* FINAL DM NOTE VISIBILITY FIX, 25/10/2026.
   Earlier CSS used 135/150px widths with !important.  The wider DM Note
   must win, without modifying GPSNote, other columns, or roster row colors. */
/* DM Note: fixed user-adjustable width; do NOT fit to content. */
#rosterGridViewport table.roster-grid th:nth-child(16),
#rosterGridViewport table.roster-grid td:nth-child(16) {
    width: var(--tmsDmWidth, 340px) !important;
    min-width: var(--tmsDmWidth, 340px) !important;
    max-width: var(--tmsDmWidth, 340px) !important;
}
#rosterGridViewport table.roster-grid th:nth-child(16) {
    /* Preserve existing sticky header position (if enabled by the grid). */
    overflow: visible !important;
}
#rosterGridViewport .tms-dm-resize-grip {
    position: absolute;
    right: 0;
    top: 0;
    bottom: 0;
    width: 13px;
    z-index: 12;
    cursor: col-resize !important;
    background: rgba(255,255,255,.06);
    border-right: 3px solid rgba(255,255,255,.60);
    box-sizing: border-box;
    user-select: none;
    -webkit-user-select: none;
    -ms-user-select: none;
    touch-action: none;
}
#rosterGridViewport .tms-dm-resize-grip:hover {
    background: rgba(255,255,255,.28);
}
#rosterGridViewport table.roster-grid td:nth-child(16) input.roster-cell-note {
    width: 100% !important;
    min-width: 0 !important;
    max-width: none !important;
    box-sizing: border-box !important;
    text-overflow: clip !important;
}
</style>
<style type="text/css">
/* GPS Note uses stable CSS widths; the input follows its cell,
   never a delayed content-width pass. Saved GPS Note text is untouched. */
#rosterGridViewport table.roster-grid th:nth-child(12),
#rosterGridViewport table.roster-grid td:nth-child(12) {
    min-width: 100px !important;
    max-width: none !important;
}
#rosterGridViewport table.roster-grid td:nth-child(12) input.roster-cell-note {
    width: 100% !important;
    min-width: 0 !important;
    max-width: none !important;
    box-sizing: border-box !important;
}
</style>
<style type="text/css">
/* SOLID FULL-ROW ROSTER SEARCH HIGHLIGHT — 27/10/2026.
   Intentionally placed LAST to win over the existing selected-row box-shadow.
   A fully opaque inset shadow paints every cell, even when operational status
   colors were set with inline !important. No saved note or data is changed.
   Removing the search CSS classes instantly reveals original status colors. */
#rosterGridViewport table.roster-grid tbody tr.roster-search-match-row > td,
#rosterGridViewport table.roster-grid tbody tr.roster-search-match-row:hover > td {
    box-shadow: inset 0 0 0 10000px #ffefa1, inset 0 1px 0 #c39519, inset 0 -1px 0 #c39519 !important;
}
#rosterGridViewport table.roster-grid tbody tr.search-focused-row > td,
#rosterGridViewport table.roster-grid tbody tr.search-focused-row:hover > td,
#rosterGridViewport table.roster-grid tbody tr.roster-row-selected.search-focused-row > td {
    box-shadow: inset 0 0 0 10000px #ffce52, inset 0 3px 0 #a95c00, inset 0 -3px 0 #a95c00 !important;
    font-weight: bold !important;
}
#rosterGridViewport table.roster-grid tbody tr.search-focused-row > td:first-child {
    border-left: 4px solid #a95c00 !important;
}
#rosterGridViewport table.roster-grid tbody tr.search-focused-row > td:last-child {
    border-right: 4px solid #a95c00 !important;
}
/* Editable cells should not cover the highlighted cell background. */
#rosterGridViewport table.roster-grid tbody tr.roster-search-match-row > td input.roster-cell-input,
#rosterGridViewport table.roster-grid tbody tr.search-focused-row > td input.roster-cell-input {
    background-color: transparent !important;
}
</style>

<!-- TMS top-navigation redesign, 23/11/2026: visual-only changes -->
<style type="text/css">
/* Keep the original 30-second auto-refresh, edit handling, and modules intact. */
#mainTabsBar.main-tabs-bar {
  height: 143px !important;
  padding: 99px 16px 0 !important;
  background: linear-gradient(#123955,#143b5a) !important;
  border-bottom: 1px solid #14344d !important;
  overflow: visible !important;
  box-shadow: 0 2px 9px rgba(14,45,70,.16) !important;
}
#tmsBrandBanner.tms-brand-banner {
  position: absolute; top: 0; left: 0; right: 0;
  height: 94px;
  /* One continuous header image. Wider sizing places the original cloud
     region behind the account area without a repeated-image seam. */
  background-color: #123b5b;
  background-image: url('Images/tms_header_banner.jpg');
  background-repeat: no-repeat;
  background-position: left top;
  background-size: 125% 100%;
  border-bottom: 1px solid rgba(255,255,255,.12);
  pointer-events:none;
}

#mainTabsBar .main-tab-button {
  height: 39px !important; line-height: 37px !important;
  margin: 0 4px 0 0 !important; padding: 0 12px !important;
  border: 1px solid rgba(255,255,255,.14) !important;
  border-radius: 7px 7px 0 0 !important;
  background: linear-gradient(#315d80,#21496a) !important;
  color: #f6f9fb !important; font: bold 11px Tahoma,Arial,sans-serif !important;
  cursor:pointer;
}
#mainTabsBar .main-tab-button:hover {background:linear-gradient(#3a7095,#285878) !important;transform:none !important;}
#mainTabsBar .main-tab-button.active {
  height: 43px !important; color:#143a5c !important;
  background:#f6f9fc !important; border-color:#f6f9fc !important;
  box-shadow:0 -2px 10px rgba(0,0,0,.09) !important;
}
#mainTabsBar .tms-logout-button {
  float:right !important; margin: 2px 0 0 2px !important;
  height:34px !important; line-height:20px !important; padding:7px 13px !important;
  border-radius:6px !important; background:linear-gradient(#c52a34,#a41823) !important;
}
.main-tab-page { top: 143px !important; }
.roster-fixed-header {top:143px !important;padding: 10px 15px 8px !important;background:#f2f6fa !important;}
.roster-fixed-header .page-title {
  display:flex;align-items:center;gap:17px;
  min-height:69px;margin-bottom:8px;padding:10px 23px !important;
  border-radius:11px !important; border:1px solid #1e5a80;
  background:linear-gradient(90deg,#113d62 0%,#1d5078 57%,rgba(25,76,111,.7) 100%),url('Images/tms_airport_banner.jpg') right center / auto 100% no-repeat !important;
  box-shadow: 0 3px 10px rgba(17,49,79,.12);
  color:#fff !important;font-size:23px !important;font-weight:700 !important;
}
.tms-title-bus {display:inline-flex;align-items:center;justify-content:center; width:48px;height:47px; flex:none;border:1px solid rgba(255,255,255,.16);border-radius:9px;background:rgba(255,255,255,.06);}
.tms-title-divider {width:2px;height:40px;background:rgba(255,255,255,.48);flex:none;}
/* Older CSS has a fixed 50px page offset; preserve dynamic grid positioning using the new bar height. */
@media(max-width:1100px){#mainTabsBar.main-tabs-bar{overflow:visible !important;white-space:nowrap !important;}#mainTabsBar .main-tab-button{padding:0 9px !important;}}
</style>

<style type="text/css">
#tmsBrandBanner{pointer-events:none;}
#tmsHeaderTools.tms-header-tools{position:absolute;top:0;right:14px;height:94px;display:flex;align-items:center;gap:10px;z-index:20010;color:#fff;}
.tms-header-menu-wrap{position:relative;display:flex;align-items:center;}
#tmsHeaderTools button{font-family:Tahoma,Arial,sans-serif;cursor:pointer;}
#tmsHeaderTools .tms-header-icon{width:43px;height:42px;color:white;background:transparent;border:0;border-radius:7px;display:flex;align-items:center;justify-content:center;position:relative;}
#tmsHeaderTools .tms-header-icon:hover,#tmsHeaderTools .tms-header-account:hover{background:rgba(255,255,255,.14);}
#tmsHeaderTools .tms-header-separator{height:31px;width:1px;background:rgba(255,255,255,.35);}
#tmsHeaderTools .tms-header-account{display:flex;gap:11px;align-items:center;min-width:148px;max-width:250px;padding:10px 13px;background:rgba(8,39,67,.56);border:1px solid rgba(255,255,255,.05);border-radius:8px;color:#fff;font:bold 12px Tahoma,Arial,sans-serif;}
#tmsHeaderTools .tms-header-login-name{max-width:170px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;}
#tmsHeaderTools .tms-header-counter{position:absolute;top:0;right:0;border-radius:15px;background:#c22735;color:#fff;font:bold 10px Tahoma,Arial;min-width:18px;padding:3px;text-align:center;}
#tmsHeaderTools .tms-header-dropdown{position:absolute;right:0;top:calc(100% + 10px);width:305px;background:#fff;color:#1b3a56;border:1px solid #cbd7e1;border-radius:10px;box-shadow:0 12px 30px rgba(0,0,0,.25);padding:8px;white-space:normal;z-index:20020;}
#tmsHeaderTools .tms-account-dropdown{width:235px;}
#tmsHeaderTools .tms-header-dropdown-heading{padding:11px 13px;font-size:12px;border-bottom:1px solid #e3eaf1;margin-bottom:5px;line-height:1.7;}
#tmsHeaderTools .tms-dropdown-action{display:flex;align-items:center;gap:10px;text-align:left;width:100%;border:0;border-radius:7px;padding:12px 9px;background:#fff;color:#1b3a56;}
#tmsHeaderTools .tms-dropdown-action:hover{background:#edf5fb;}
#tmsHeaderTools .tms-dropdown-action strong{font-size:12px;display:block;}
#tmsHeaderTools .tms-dropdown-action small{font-size:11px;color:#64798b;display:block;margin-top:4px;}
#tmsHeaderTools .tms-notification-symbol{font-size:19px;}
#tmsHeaderTools .tms-dropdown-count{margin-left:auto;background:#b71f2b;color:#fff;border-radius:12px;padding:3px 8px;font-size:11px;}
#tmsHeaderTools .tms-dropdown-logout{display:block !important;float:none !important;width:100% !important;margin:2px 0 !important;box-sizing:border-box !important;text-align:left !important;height:auto !important;background:#fff !important;border:0 !important;border-radius:7px !important;padding:12px 13px !important;color:#a82129 !important;text-decoration:none !important;font:bold 12px Tahoma,Arial,sans-serif !important;}
#tmsHeaderTools .tms-dropdown-logout:hover{background:#fff0f0 !important;}
/* The redundant Transportation Roster title banner is hidden; remaining toolbar and grid stay in place. */
#tabRoster #rosterFixedHeader .page-title { display:none !important; }

/* Login-as popup stays within the account dropdown, not beneath the navigation. */
#tmsHeaderTools .tms-account-dropdown{width:275px;max-width:calc(100vw - 22px);overflow:visible;}
#tmsHeaderTools .tms-switch-section{position:relative;border-top:1px solid #e3eaf1;padding-top:5px;}
#tmsHeaderTools .tms-switch-panel{position:absolute;right:100%;top:0;width:286px;max-width:calc(100vw - 24px);background:#fff;border:1px solid #cbd7e1;border-radius:9px;box-shadow:0 12px 30px rgba(0,0,0,.24);padding:12px;z-index:20050;color:#1b3a56;}
#tmsHeaderTools .tms-switch-title{font-weight:bold;font-size:12px;margin:0 0 8px;}
#tmsHeaderTools .tms-switch-search{width:100%;padding:9px;border:1px solid #b6c8d8;border-radius:6px;font:12px Tahoma,Arial;}
#tmsHeaderTools .tms-switch-users{max-height:260px;overflow-y:auto;margin-top:8px;font-size:12px;}
#tmsHeaderTools .tms-switch-user{display:block;width:100%;padding:9px 8px;margin:2px 0;border:0;border-radius:6px;text-align:left;background:#fff;color:#193d5b;cursor:pointer;}
#tmsHeaderTools .tms-switch-user:hover,#tmsHeaderTools .tms-switch-user:focus{background:#e7f2fb;}
#tmsHeaderTools .tms-switch-user small{color:#6d8192;margin-left:4px;}
#tmsHeaderTools .tms-switch-error{font-size:11px;color:#a02025;margin-top:7px;}
#tmsHeaderTools .tms-restore-admin{color:#086146;}
@media(max-width:720px){#tmsHeaderTools .tms-switch-panel{right:0;top:100%;}}

</style>
<style type="text/css">

/* Crew Search popup: fixed within viewport with visible title and Close button.
   CSS belongs in the document HEAD, not a JavaScript-generated locator window. */
#crewSearchModal.crew-search-modal {
    z-index: 3000000 !important;
    overflow-y: auto !important;
}
#crewSearchModal .crew-search-window {
    top: 166px !important;
    max-height: calc(100vh - 184px) !important;
    overflow-y: auto !important;
    border-radius: 9px !important;
}
#crewSearchModal .crew-search-titlebar {
    position: sticky !important;
    top: 0 !important;
    z-index: 5 !important;
    height: 40px !important;
    line-height: 40px !important;
    padding: 0 12px !important;
    box-sizing: border-box !important;
    background: #1c4669 !important;
    color: #fff !important;
    border-bottom: 1px solid #123855 !important;
}
#crewSearchModal .crew-search-close {
    float: right !important;
    width: 29px !important;
    height: 29px !important;
    line-height: 25px !important;
    margin-top: 5px !important;
    border: 1px solid rgba(255,255,255,.5) !important;
    border-radius: 5px !important;
    background: #b52c30 !important;
    color: #fff !important;
    cursor: pointer !important;
}
#crewSearchModal .crew-search-close:hover { background: #922429 !important; }
@media (max-height: 480px) {
  #crewSearchModal .crew-search-window {
    top: 16px !important;
    max-height: calc(100vh - 32px) !important;
  }
}
</style>

<style type="text/css">
/* TMS 2026: notifications, account-state clarity, roster toolbar & popup consistency. */
#tmsHeaderTools .tms-notifications-dropdown{width:325px;max-width:calc(100vw - 24px);padding:0;overflow:hidden;}
#tmsHeaderTools .tms-notif-topline{display:flex;align-items:center;justify-content:space-between;padding:13px 15px 11px;border-bottom:1px solid #e1e9f0;background:#f7fafc;}
#tmsHeaderTools .tms-notif-topline strong{display:block;font-size:13px;color:#183e5d;}
#tmsHeaderTools .tms-notif-topline small{display:block;font-size:11px;color:#647b8e;margin-top:3px;}
#tmsHeaderTools .tms-notif-refresh{width:29px;height:29px;border:1px solid #ccdae4;border-radius:7px;background:#fff;color:#174b70;font-size:18px;}
#tmsHeaderTools .tms-notif-refresh:hover{background:#eaf3f9;}
#tmsHeaderTools .tms-notif-approval-action{padding:14px 13px;margin:3px 0;gap:11px;}
#tmsHeaderTools .tms-notif-text{flex:1;min-width:0;}
#tmsHeaderTools .tms-notif-footer{display:flex;align-items:center;gap:7px;border-top:1px solid #e1e9f0;padding:9px 14px;font-size:10px;color:#667c8d;background:#fafcfe;}
#tmsHeaderTools .tms-notif-live-dot{height:7px;width:7px;border-radius:100%;background:#2b9970;}
#tmsHeaderTools .tms-header-identity{display:flex;flex-direction:column;min-width:0;align-items:flex-start;line-height:1.3;}
#tmsHeaderTools .tms-acting-label{color:#ffd88e;font-size:10px;font-weight:700;letter-spacing:.1px;}
#tmsHeaderTools .tms-header-account[data-impersonating="true"]{border-color:rgba(255,204,105,.68);background:rgba(10,42,67,.80);}
#tmsHeaderTools .tms-impersonation-notice{margin:6px 8px 9px;padding:10px 11px;background:#fff7e8;border:1px solid #efdeb5;border-radius:7px;color:#755014;font-size:11px;line-height:1.6;}
#tmsHeaderTools .tms-impersonation-dot{display:inline-block;width:8px;height:8px;border-radius:50%;background:#db992f;margin-right:6px;}
#tmsHeaderTools .tms-switch-title{display:flex;flex-direction:column;gap:3px;}
#tmsHeaderTools .tms-switch-title small{font-size:10px;font-weight:normal;color:#6a8195;}
#tmsHeaderTools .tms-switch-panel{border-radius:11px;padding:13px;}
#tmsHeaderTools .tms-switch-search:focus{outline:2px solid rgba(38,121,174,.2);border-color:#367aa3;}
#tmsHeaderTools .tms-restore-admin{background:#e9f6ef;color:#086146;border:1px solid #c4e4d1;}
#tmsHeaderTools .tms-restore-admin:hover{background:#d7ecdf;}
/* Toolbar groups are visual only. They do not replace postback controls or form IDs. */
#rosterFixedHeader .tms-toolbar-refined{display:flex;align-items:center;gap:9px;padding:10px 12px;border:1px solid #cfdae5;border-radius:11px;background:#fff;box-shadow:0 3px 12px rgba(16,57,88,.08);flex-wrap:wrap;}
#rosterFixedHeader .tms-toolbar-group{display:inline-flex;align-items:center;gap:7px;min-height:38px;min-width:0;}
#rosterFixedHeader .tms-toolbar-group + .tms-toolbar-group{padding-left:10px;border-left:1px solid #e1e8ef;}
#rosterFixedHeader .tms-toolbar-upload{flex:0 1 auto;}
#rosterFixedHeader .tms-toolbar-date,#rosterFixedHeader .tms-toolbar-crew{flex:0 0 auto;}
#rosterFixedHeader .tms-toolbar-find{flex:1 1 320px;}
#rosterFixedHeader .tms-toolbar-actions{flex:0 0 auto;}
#rosterFixedHeader .tms-toolbar-status{flex:0 0 auto;gap:7px;}
#rosterFixedHeader .tms-toolbar-caption{font-size:11px;color:#31526c;font-weight:700;white-space:nowrap;}
#rosterFixedHeader .tms-toolbar-group .toolbar-textbox,#rosterFixedHeader .tms-toolbar-group .toolbar-button{height:35px;border-radius:7px;}
#rosterFixedHeader .tms-toolbar-crew .crew-directory-search-box{width:143px;}
#rosterFixedHeader .tms-toolbar-find .roster-find-wrap{min-width:230px;flex:1;max-width:480px;height:35px;}
#rosterFixedHeader .tms-toolbar-find .roster-find-input{flex:1;min-width:65px;width:auto!important;}
#rosterFixedHeader .tms-toolbar-status .status-label{margin-left:0;font-size:11px;white-space:nowrap;}
#rosterFixedHeader .tms-auto-refresh-pill{display:inline-flex;align-items:center;gap:6px;white-space:nowrap;border:1px solid #d8e9df;background:#ecf7ef;border-radius:15px;color:#237247;font-size:10px;font-weight:700;padding:6px 9px;}
#rosterFixedHeader .tms-status-dot{height:7px;width:7px;border-radius:50%;background:#23985c;}
#rosterFixedHeader .tms-auto-refresh-pill.paused{background:#fff8e7;color:#936011;border-color:#f2dfb4;}
#rosterFixedHeader .tms-auto-refresh-pill.paused .tms-status-dot{background:#d49a31;}
#rosterFixedHeader .tms-auto-refresh-pill.refreshing{background:#e9f2fb;color:#276ca5;border-color:#ccdff2;}
#rosterFixedHeader .tms-auto-refresh-pill.refreshing .tms-status-dot{background:#3b87b8;}
#rosterFixedHeader .tms-toolbar-status .permission-role-badge{white-space:nowrap;}
@media(max-width:1440px){#rosterFixedHeader .tms-toolbar-group{flex-wrap:nowrap;}#rosterFixedHeader .tms-toolbar-find{flex:1 1 260px;}}
@media(max-width:1050px){#rosterFixedHeader .tms-toolbar-group + .tms-toolbar-group{border:0;padding-left:0;}#rosterFixedHeader .tms-toolbar-refined{column-gap:14px;row-gap:7px;}#rosterFixedHeader .tms-toolbar-find{flex:1 1 300px;}}
@media(max-width:660px){#rosterFixedHeader .tms-toolbar-refined{align-items:flex-start;}#rosterFixedHeader .tms-toolbar-group{flex-wrap:wrap;}#rosterFixedHeader .tms-toolbar-find{flex:1 1 100%;}#rosterFixedHeader .tms-toolbar-find .roster-find-wrap{max-width:none;}#rosterFixedHeader .tms-toolbar-status{flex:1 1 100%;}}
/* Shared colors, title bars and close affordances; original popup mechanics intact. */
#crewSearchModal .crew-search-window,
.insert-popup-window,.flight-popup-window,.pickup-email-popup,.bus-crew-popup,
.call-timing-popup,.crew-roster-map-window,.stage-window,.tms-bus-actions-box{border:1px solid #b9cad9;border-radius:11px;box-shadow:0 16px 42px rgba(10,37,61,.24);background:#fff;}
#crewSearchModal .crew-search-titlebar,
.insert-popup-header,.pickup-email-title,.bus-crew-title,.call-timing-title,.crew-roster-map-header,.stage-header,.tms-bus-actions-heading{background:#1d4b70!important;color:#fff!important;border-bottom:1px solid #163b5a!important;border-radius:10px 10px 0 0;font-size:13px;font-weight:bold;}
#crewSearchModal .crew-search-close,.insert-popup-close,.pickup-email-close,.bus-crew-close,.call-timing-close,.crew-roster-map-close,.tms-bus-actions-x{background:rgba(255,255,255,.13)!important;border:1px solid rgba(255,255,255,.44)!important;color:#fff!important;border-radius:6px!important;cursor:pointer;}
#crewSearchModal .crew-search-close:hover,.insert-popup-close:hover,.pickup-email-close:hover,.bus-crew-close:hover,.call-timing-close:hover,.crew-roster-map-close:hover,.tms-bus-actions-x:hover{background:#b6313c!important;}
.insert-popup-window,.flight-popup-window{width:min(760px,calc(100vw - 30px))!important;max-height:calc(100vh - 38px)!important;top:50%!important;left:50%!important;transform:translate(-50%,-50%)!important;margin:0!important;}
.pickup-email-popup{top:max(18px,calc(50vh - 170px))!important;left:50%!important;transform:translateX(-50%)!important;margin-left:0!important;width:min(390px,calc(100vw - 28px))!important;max-height:calc(100vh - 35px);overflow-y:auto;}
@media(min-width:1101px){.bus-crew-popup{top:165px!important;left:50%!important;transform:translateX(-50%)!important;margin-left:0!important;max-height:calc(100vh - 190px);overflow-y:auto;}}
@media(max-width:1100px){.bus-crew-popup{max-height:calc(100vh - 30px);overflow-y:auto;}}
.call-timing-popup{top:165px!important;max-width:calc(100vw - 26px);}
.crew-roster-map-window{overflow:hidden;}
.tms-bus-actions-heading{padding:12px 15px;}
.tms-bus-actions-x{width:27px;height:27px;display:inline-flex;align-items:center;justify-content:center;font-size:19px!important;}
</style>

<style type="text/css">
/* =========================================================
   TMS OPERATIONS NOTICES — 25/11/2026
   Redesigned event bar with continuous right-to-left scrolling notices.
   Does not change the SQL [event] source or other TMS controls.
   ========================================================= */
.tms-event-data-source {display:none !important;}
#rosterGridViewport.grid-container {bottom:55px !important;}
html.tms-events-minimized #rosterGridViewport.grid-container {bottom:8px !important;}
#tmsNewsBar.tms-operations-bar {
    position:fixed;left:8px;right:8px;bottom:6px;z-index:16000;
    height:43px;display:flex;align-items:center;gap:10px;
    box-sizing:border-box;padding:0 9px 0 0;
    border:1px solid #153b58;border-radius:9px;
    background:linear-gradient(110deg,#163d5e 0%,#1e5175 55%,#183c59 100%);
    box-shadow:0 4px 14px rgba(10,29,49,.19);
    color:#fff;font:12px Tahoma,Arial,sans-serif;
}
#tmsNewsBar .tms-operations-brand {
    height:100%;padding:0 15px;flex:0 0 auto;
    display:flex;gap:9px;align-items:center;
    color:#fff;border-right:1px solid rgba(255,255,255,.17);
    font-size:11px;font-weight:bold;letter-spacing:.2px;white-space:nowrap;
}
#tmsNewsBar .tms-operations-brand svg {color:#ffc674;flex:none;}
#tmsNewsBar .tms-event-level,
#tmsEventItems .tms-event-item-level {
    display:inline-flex;align-items:center;justify-content:center;
    border-radius:5px;padding:4px 7px;line-height:14px;
    font:bold 10px Tahoma,Arial,sans-serif;letter-spacing:.3px;white-space:nowrap;
}
#tmsNewsBar .tms-event-level.info {background:#e0effe;color:#245b88;}
#tmsNewsBar .tms-event-level.warning {background:#fff0ce;color:#805014;}
#tmsNewsBar .tms-event-level.critical {background:#ffe1e3;color:#9c1523;}
#tmsNewsBar .tms-event-message-button {
    position:relative;display:block;flex:1 1 0;min-width:0;height:100%;overflow:hidden;
    border:0;padding:0 3px;background:transparent;color:#fff;
    font:600 12px Tahoma,Arial,sans-serif;
    text-align:left;white-space:nowrap;cursor:pointer;
}
/* Traditional TMS ticker: one uninterrupted events line, rather than individual slides. */
#tmsNewsBar #tmsEventMessage {
    position:absolute;display:inline-flex;align-items:center;gap:0;
    top:50%;left:0;width:max-content;max-width:none;min-width:0;
    white-space:nowrap;pointer-events:none;
    transform:translate3d(0,-50%,0);will-change:transform;
}
#tmsNewsBar .tms-ticker-notice {display:inline-block;color:#fff;white-space:nowrap;}
#tmsNewsBar .tms-ticker-notice.critical {color:#ffd4d4;font-weight:800;}
#tmsNewsBar .tms-ticker-notice.warning {color:#ffe1a2;font-weight:800;}
#tmsNewsBar .tms-ticker-divider {display:inline-block;margin:0 34px;color:#ffba4a;font-weight:800;}
@keyframes tmsEventScroll {
    from {transform:translate3d(var(--tms-marquee-from, 500px),-50%,0);}
    to {transform:translate3d(var(--tms-marquee-to, -500px),-50%,0);}
}
#tmsNewsBar .tms-event-message-button:hover {text-decoration:underline;}
#tmsNewsBar .tms-event-message-button:focus-visible,
#tmsNewsBar .tms-event-icon-button:focus-visible {outline:2px solid #ffcb7a;outline-offset:1px;}
#tmsNewsBar .tms-event-date {font-size:10px;color:#c6deef;white-space:nowrap;}
#tmsNewsBar .tms-event-count {font:11px Tahoma,Arial;color:#d6e7f3;white-space:nowrap;}
#tmsNewsBar .tms-event-actions {display:flex;align-items:center;gap:3px;flex:0 0 auto;}
#tmsNewsBar .tms-event-icon-button {
    display:inline-flex;align-items:center;justify-content:center;
    min-width:28px;height:28px;border:1px solid rgba(255,255,255,.12);border-radius:6px;
    background:rgba(255,255,255,.055);color:#fff;font-size:12px;cursor:pointer;
}
#tmsNewsBar .tms-event-icon-button:hover {background:rgba(255,255,255,.18);}
#tmsNewsBar .tms-event-icon-button:disabled {opacity:.3;cursor:default;}
#tmsEventRestore.tms-event-restore {
    position:fixed;bottom:6px;right:9px;z-index:16000;
    height:39px;min-width:62px;padding:0 12px;
    align-items:center;justify-content:center;gap:8px;
    border:1px solid #214c70;border-radius:9px;background:#173e5e;color:#fff;
    box-shadow:0 4px 13px rgba(0,0,0,.18);cursor:pointer;font-size:15px;
}
#tmsEventRestore .tms-event-restore-count {font:bold 11px Tahoma,Arial,sans-serif;color:#fff;}
#tmsEventPanel.tms-event-panel {
    position:fixed;right:8px;bottom:56px;z-index:16002;
    width:min(620px,calc(100vw - 16px));max-height:min(420px,calc(100vh - 130px));
    box-sizing:border-box;overflow:hidden;
    background:#fff;color:#183d5b;border:1px solid #c9d8e5;border-radius:12px;
    box-shadow:0 12px 32px rgba(12,32,54,.25);
    font:12px Tahoma,Arial,sans-serif;
}
#tmsEventPanel .tms-event-panel-header {
    padding:13px 15px;background:#204e70;color:#fff;
    display:flex;align-items:center;justify-content:space-between;gap:15px;
}
#tmsEventPanel .tms-event-panel-header strong {font-size:14px;}
#tmsEventPanel .tms-event-panel-subtitle {font-size:11px;color:#d5e5ef;margin-top:5px;}
#tmsEventPanel .tms-event-panel-close {
    flex:none;width:28px;height:28px;border-radius:6px;border:1px solid rgba(255,255,255,.35);
    background:rgba(255,255,255,.08);color:#fff;cursor:pointer;
}
#tmsEventPanel .tms-event-panel-close:hover {background:#b63243;}
#tmsEventPanel .tms-event-panel-items {overflow-y:auto;max-height:min(290px,calc(100vh - 265px));padding:12px;}
#tmsEventItems .tms-event-item {
    display:flex;align-items:flex-start;gap:12px;width:100%;margin:0 0 8px;
    padding:12px;text-align:left;white-space:normal;
    border:1px solid #dbe5ee;border-left-width:4px;border-radius:8px;
    background:#f9fcfe;color:#223e53;cursor:pointer;
}
#tmsEventItems .tms-event-item:last-child {margin-bottom:0;}
#tmsEventItems .tms-event-item:hover,
#tmsEventItems .tms-event-item.is-active {background:#edf5fc;border-color:#91b6d2;}
#tmsEventItems .tms-event-item.critical {border-left-color:#c12b3c;}
#tmsEventItems .tms-event-item.warning {border-left-color:#dfa33c;}
#tmsEventItems .tms-event-item.info {border-left-color:#4b90bc;}
#tmsEventItems .tms-event-item-level.info {background:#e0effe;color:#245b88;}
#tmsEventItems .tms-event-item-level.warning {background:#fff0ce;color:#805014;}
#tmsEventItems .tms-event-item-level.critical {background:#ffe1e3;color:#9c1523;}
#tmsEventItems .tms-event-item-body {flex:1;min-width:0;line-height:1.6;overflow-wrap:anywhere;}
#tmsEventItems .tms-event-empty {padding:18px 8px;color:#60798d;text-align:center;}
/* Clicking a note locates the associated crew ID on the loaded roster. */
#tmsEventPanel .tms-event-navigation-feedback {
    margin:0 12px 10px;padding:9px 12px;border:1px solid #e6c6a2;
    border-radius:6px;background:#fff6e9;color:#784716;
    font:12px/1.45 Tahoma,Arial,sans-serif;
}
#tmsEventItems .tms-event-item:focus-visible {outline:2px solid #2677ae;outline-offset:2px;}

#tmsEventPanel .tms-event-panel-footer {
    display:flex;align-items:center;justify-content:space-between;gap:8px;
    border-top:1px solid #e5edf3;padding:10px 14px;font-size:10px;color:#6b8192;
}
#tmsEventPanel .tms-event-note-link {
    border:0;background:transparent;color:#155b8a;font:bold 11px Tahoma,Arial,sans-serif;cursor:pointer;
}
#tmsEventPanel .tms-event-note-link:hover {text-decoration:underline;}
@media(max-width:860px){
 #tmsNewsBar .tms-operations-brand span {display:none;}
 #tmsNewsBar .tms-operations-brand {padding:0 10px;}
 #tmsNewsBar .tms-event-date {display:none;}
 #tmsNewsBar.tms-operations-bar {gap:6px;}
 #tmsNewsBar .tms-event-actions {gap:1px;}
 #tmsNewsBar .tms-event-icon-button {min-width:25px;}
}
@media(prefers-reduced-motion:reduce){#tmsNewsBar *,#tmsEventPanel *{animation:none!important;transition:none!important;}}
</style>
<style type="text/css">
/* Crew Search -> Roster Record navigation, without changing crew search save behavior. */
.tms-crew-roster-jump-wrap{display:flex;align-items:center;gap:10px;flex-wrap:wrap;margin-top:12px;}
.tms-crew-roster-jump-button{border:1px solid #1c496d;background:#1f557f;color:#fff;border-radius:6px;padding:8px 14px;font:bold 12px Tahoma,Arial,sans-serif;cursor:pointer;}
.tms-crew-roster-jump-button:hover,.tms-crew-roster-jump-button:focus{background:#153c5a;}
.tms-crew-roster-jump-message{color:#7e4218;font:12px Tahoma,Arial,sans-serif;}
</style>
<style type="text/css">
/* TMS roster right-click: direct status action and separate method submenu. */
#rosterContextMenu .tms-roster-alone-direct {
    background: #e5f3eb !important;
    color: #1b5839 !important;
    text-align: left !important;
    padding-left: 12px !important;
    font-weight: bold !important;
    border-left: 3px solid #3c9a6b !important;
}
#rosterContextMenu .tms-roster-alone-direct:hover,
#rosterContextMenu .tms-roster-alone-direct:focus {
    background: #d1e9dd !important;
}
#rosterContextMenu .tms-direct-alone-hint {
    float: right;
    font-size: 10px;
    font-weight: normal;
    color: #286245;
}
#rosterContextMenu .tms-roster-alone-method {
    background: #eaf1f8 !important;
    color: #1c476b !important;
    text-align: left !important;
    padding-left: 12px !important;
    font-size: 13px !important;
}
#rosterContextMenu .tms-roster-alone-method:hover,
#rosterContextMenu .tms-roster-alone-method:focus {
    background: #d4e5f5 !important;
}
/* Keep the exportable Unicode envelope visible in the English Name column. */
#rosterGridViewport table.roster-grid td:nth-child(5) {
    font-family: Tahoma, "Segoe UI Symbol", Arial, sans-serif;
}
</style>

<style type="text/css">
/* Crew Actions 2026: confined to the roster context menu; no grid, popup, or status changes. */
#rosterContextMenu.tms-crew-context-modern {
  position:fixed;display:none;width:270px;min-width:270px;
  box-sizing:border-box;padding:0;
  background:#fff;border:1px solid #ccd9e4;border-radius:11px;
  box-shadow:0 14px 36px rgba(18,39,61,.24),0 3px 9px rgba(18,39,61,.09);
  color:#203b50;text-align:left;font:12px Tahoma,Arial,sans-serif;
  overflow:visible;z-index:999999;
}
#rosterContextMenu .tms-ctx-header {
  display:flex;align-items:center;gap:10px;min-height:52px;
  padding:8px 10px 8px 13px;background:#194461;color:#fff;
  border-radius:10px 10px 0 0;
}
#rosterContextMenu .tms-ctx-header-icon {
  display:flex;align-items:center;justify-content:center;
  flex:0 0 32px;height:32px;border-radius:8px;background:rgba(255,255,255,.14);
}
#rosterContextMenu .tms-ctx-header-info {flex:1 1 auto;min-width:0;line-height:1.3}
#rosterContextMenu .tms-ctx-header-info strong {display:block;font-size:13px;color:#fff;}
#rosterContextMenu .tms-ctx-header-info small {display:block;margin-top:3px;color:#d1e5f2;font-size:10px;font-weight:normal;}
#rosterContextMenu .tms-ctx-close {
 display:flex;align-items:center;justify-content:center;flex:0 0 27px;
 width:27px;height:27px;border:1px solid rgba(255,255,255,.25);
 border-radius:6px;color:#fff;background:rgba(255,255,255,.08);cursor:pointer;padding:0;
}
#rosterContextMenu .tms-ctx-close:hover,#rosterContextMenu .tms-ctx-close:focus {background:rgba(255,255,255,.23)}
#rosterContextMenu .tms-ctx-icon {width:17px;height:17px;flex:0 0 17px;vertical-align:middle;}
#rosterContextMenu .tms-ctx-menu-body {padding:6px;overflow:visible;}
#rosterContextMenu .tms-ctx-section-label {
 color:#8393a3;letter-spacing:.6px;font:700 9px Tahoma,Arial,sans-serif;
 padding:8px 9px 5px;
}
#rosterContextMenu .tms-ctx-divider {height:1px;background:#e2e9ee;margin:6px 6px 3px;}
#rosterContextMenu .roster-context-holder.tms-ctx-holder {position:relative;overflow:visible;}
#rosterContextMenu .tms-ctx-action,
#rosterContextMenu .roster-context-menu-item.tms-ctx-action,
#rosterContextMenu .roster-context-normal-item.tms-ctx-action {
 display:flex;align-items:center;gap:10px;box-sizing:border-box;
 position:relative;width:100%;min-width:0;height:35px;line-height:normal;
 padding:0 10px;margin:1px 0;border:0;border-radius:6px;
 background:transparent;color:#28435a;
 font:500 12px Tahoma,Arial,sans-serif;text-align:left;white-space:nowrap;
 cursor:pointer;
}
#rosterContextMenu .tms-ctx-action-text {min-width:0;flex:1 1 auto;overflow:hidden;text-overflow:ellipsis;}
#rosterContextMenu .tms-ctx-action:hover,
#rosterContextMenu .tms-ctx-action:focus,
#rosterContextMenu .tms-ctx-holder:hover > .tms-ctx-action,
#rosterContextMenu .tms-ctx-holder:focus-within > .tms-ctx-action {
 background:#eaf2f9;color:#154b74;outline:none;
}
#rosterContextMenu .tms-ctx-alone,
#rosterContextMenu .roster-context-normal-item.tms-ctx-alone {
 color:#196340;background:#e7f4ec;font-weight:bold;
}
#rosterContextMenu .tms-ctx-alone:hover,#rosterContextMenu .tms-ctx-alone:focus {background:#d6ebdf;color:#145934;}
#rosterContextMenu .tms-ctx-chevron {display:flex;align-items:center;justify-content:center;color:#7892a6;}
#rosterContextMenu .tms-ctx-chevron .tms-ctx-icon {width:14px;height:14px;}
#rosterContextMenu .roster-context-level.tms-ctx-flyout {
 position:absolute;display:none;left:calc(100% - 2px);right:auto;top:-6px;
 width:218px;min-width:218px;box-sizing:border-box;z-index:1000001;
 padding:6px;border:1px solid #cfdae3;border-radius:9px;
 background:#fff;box-shadow:0 12px 30px rgba(16,40,60,.20);
}
#rosterContextMenu.tms-context-flip .roster-context-level.tms-ctx-flyout {
 left:auto;right:calc(100% - 2px);
}
#rosterContextMenu .tms-ctx-holder:hover > .tms-ctx-flyout,
#rosterContextMenu .tms-ctx-holder:focus-within > .tms-ctx-flyout {display:block;}
#rosterContextMenu .tms-ctx-flyout-heading {
 padding:7px 10px 8px;color:#183f5d;border-bottom:1px solid #e3ebf1;
 font:bold 12px Tahoma,Arial,sans-serif;margin-bottom:5px;
}
#rosterContextMenu .roster-context-menu-item.tms-ctx-subitem {
 width:100%;display:block;position:relative;height:34px;line-height:34px;
 border:0;border-radius:5px;padding:0 10px;margin:1px 0;
 background:#fff;color:#2a4761;text-align:left;font:12px Tahoma,Arial,sans-serif;
 white-space:nowrap;cursor:pointer;
}
#rosterContextMenu .tms-ctx-subitem:hover,#rosterContextMenu .tms-ctx-subitem:focus {background:#eaf2f9;color:#154b74;outline:none;}
#rosterContextMenu .roster-context-normal-item.tms-ctx-delete {color:#955249;}
#rosterContextMenu .roster-context-normal-item.tms-ctx-danger {color:#bd2433;font-weight:bold;}
#rosterContextMenu .tms-ctx-danger:hover,#rosterContextMenu .tms-ctx-danger:focus {background:#fff0f1;color:#a31627;}
@media(max-height:580px){
 #rosterContextMenu .tms-ctx-header {min-height:39px;padding-top:4px;padding-bottom:4px;}
 #rosterContextMenu .tms-ctx-section-label{padding-top:5px;padding-bottom:3px;}
 #rosterContextMenu .roster-context-normal-item.tms-ctx-action,
 #rosterContextMenu .roster-context-menu-item.tms-ctx-action{height:29px;}
 #rosterContextMenu .tms-ctx-divider{margin-top:3px;margin-bottom:2px;}
}
</style>
<style type="text/css">
/* SMART OPERATIONAL ALERTS | 25/11/2026 | roster-only, no changes to row status colors */
#tmsSmartAlertsOpen.tms-smart-open {
    height:31px;display:inline-flex;align-items:center;gap:7px;max-width:170px;
    border:1px solid #b6ccd9;border-radius:7px;background:#f0f6fa;
    color:#174361;font:700 11px Tahoma,Arial,sans-serif;cursor:pointer;
    padding:0 9px;white-space:nowrap;vertical-align:middle;
}
#tmsSmartAlertsOpen.tms-smart-open:hover,
#tmsSmartAlertsOpen.tms-smart-open[aria-expanded="true"] {background:#e1eff8;border-color:#6c9aba;}
#tmsSmartAlertsOpen .tms-smart-dot {width:8px;height:8px;flex:none;border-radius:50%;background:#589a84;}
#tmsSmartAlertsOpen.has-alerts .tms-smart-dot {background:#db992c;box-shadow:0 0 0 3px rgba(219,153,44,.13);}
#tmsSmartAlertsOpen.has-critical .tms-smart-dot {background:#d43a45;box-shadow:0 0 0 3px rgba(212,58,69,.15);}
#tmsSmartAlertsCount {min-width:18px;height:19px;line-height:19px;padding:0 5px;
    border-radius:10px;background:#dce9f2;color:#184364;text-align:center;font-weight:bold;}
#tmsSmartAlertsOpen.has-alerts #tmsSmartAlertsCount {background:#fff0d0;color:#825311;}
#tmsSmartAlertsOpen.has-critical #tmsSmartAlertsCount {background:#fce0e4;color:#a82032;}
#tmsSmartAlertsPanel.tms-smart-panel {
    position:fixed;z-index:22020;right:15px;top:111px;width:425px;
    max-width:calc(100vw - 24px);max-height:calc(100vh - 132px);
    display:none;flex-direction:column;box-sizing:border-box;
    background:#fff;border:1px solid #cddbe6;border-radius:12px;
    box-shadow:0 13px 42px rgba(14,38,59,.25);color:#20384b;
    font:12px Tahoma,Arial,sans-serif;overflow:hidden;
}
#tmsSmartAlertsPanel.is-open{display:flex;}
#tmsSmartAlertsPanel .tms-smart-panel-head{padding:14px 15px;background:#183e5c;color:#fff;display:flex;gap:8px;justify-content:space-between;align-items:center;}
#tmsSmartAlertsPanel .tms-smart-panel-head strong{font-size:14px;}
#tmsSmartAlertsPanel .tms-smart-panel-head small{display:block;margin-top:4px;color:#b9d2e6;font-size:10px;}
#tmsSmartAlertsPanel .tms-smart-close{border:1px solid #66819a;border-radius:7px;color:#fff;background:#355a77;cursor:pointer;min-width:28px;height:28px;font-size:17px;}
#tmsSmartAlertsPanel .tms-smart-stats{padding:11px 12px;display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:7px;background:#f5f8fb;}
#tmsSmartAlertsPanel .tms-smart-stat{background:#fff;padding:10px;border:1px solid #dfe7ed;border-radius:8px;min-width:0;}
#tmsSmartAlertsPanel .tms-smart-stat span{color:#61768a;font-size:10px;display:block;}
#tmsSmartAlertsPanel .tms-smart-stat b{display:block;margin-top:3px;color:#173d5e;font-size:20px;}
#tmsSmartAlertsPanel .tms-smart-filters{display:flex;align-items:center;gap:5px;padding:11px 12px;border-bottom:1px solid #e1e8ef;flex-wrap:wrap;}
#tmsSmartAlertsPanel .tms-smart-filter{border:1px solid #cedbe6;background:#fff;border-radius:15px;padding:5px 9px;color:#46637c;cursor:pointer;font:600 11px Tahoma,Arial,sans-serif;}
#tmsSmartAlertsPanel .tms-smart-filter.active{background:#1b4a70;color:#fff;border-color:#1b4a70;}
#tmsSmartAlertsList{padding:9px 11px;overflow-y:auto;min-height:90px;max-height:350px;flex:1 1 auto;}
#tmsSmartAlertsList .tms-smart-item{display:block;width:100%;text-align:left;margin:0 0 7px;
    padding:10px 11px;border:1px solid #dce6ef;border-left:4px solid #638aa7;
    border-radius:8px;background:#f8fbfe;cursor:pointer;color:#1f394e;
    font:12px Tahoma,Arial,sans-serif;line-height:1.4;}
#tmsSmartAlertsList .tms-smart-item:hover,#tmsSmartAlertsList .tms-smart-item:focus{background:#eaf4fb;outline:1px solid #78a3c2;}
#tmsSmartAlertsList .tms-smart-item.critical{border-left-color:#d6414e;background:#fff8f9;}
#tmsSmartAlertsList .tms-smart-item.warning{border-left-color:#e0a03a;background:#fffcf5;}
#tmsSmartAlertsList .tms-smart-item.info{border-left-color:#508cb0;}
#tmsSmartAlertsList .tms-smart-item-line{display:flex;align-items:center;gap:7px;margin-bottom:4px;}
#tmsSmartAlertsList .tms-smart-tag{display:inline-block;border-radius:4px;padding:3px 6px;font-size:10px;font-weight:bold;background:#e4eef7;color:#205778;}
#tmsSmartAlertsList .critical .tms-smart-tag{background:#ffe3e6;color:#9c2432;}
#tmsSmartAlertsList .warning .tms-smart-tag{background:#fff0d2;color:#875c19;}
#tmsSmartAlertsList .tms-smart-item .tms-smart-item-meta{display:block;font-size:11px;color:#647a8c;margin-top:4px;}
#tmsSmartAlertsList .tms-smart-empty{padding:28px 12px;text-align:center;color:#647c90;line-height:1.7;}
#tmsSmartAlertsPanel .tms-smart-panel-foot{border-top:1px solid #dfe9ef;padding:10px 12px;color:#65798a;background:#f8fafb;font-size:10px;line-height:1.5;}
#tmsSmartAlertsStatus{color:#a13b3b;min-height:0;display:none;}
@media(max-width:650px){
 #tmsSmartAlertsPanel.tms-smart-panel{right:8px;top:80px;max-height:calc(100vh - 96px);}
 #tmsSmartAlertsOpen.tms-smart-open{height:30px;}
}
</style>


<style type="text/css">
/* 26/11/2026: compact icon actions, two independently dated rosters */
#rosterFixedHeader .tms-icon-action, #rosterFixedHeader .tms-dual-toggle{
 box-sizing:border-box;display:inline-flex;align-items:center;justify-content:center;
 height:34px;min-width:36px;padding:4px 8px;border:1px solid #b0c5d6;border-radius:7px;
 background:#f8fbfe;color:#17496c;font:700 19px Tahoma,Arial,sans-serif;
 text-align:center;cursor:pointer;vertical-align:middle;line-height:1;box-shadow:0 1px 3px rgba(20,48,77,.09);
}
#rosterFixedHeader .tms-icon-action:hover {background:#e5f2fc;border-color:#699cbc}
#rosterFixedHeader .tms-dual-toggle.is-active{background:#205579;color:#fff;border-color:#205579}
#rosterFixedHeader .tms-upload-icon-only {min-width:36px;height:34px;padding:5px 10px}
#rosterFixedHeader .tms-icon-label {position:absolute!important;clip:rect(0,0,0,0)!important;clip-path:inset(50%)!important;height:1px!important;width:1px!important;overflow:hidden!important;white-space:nowrap!important}
#rosterFixedHeader .modern-upload-picker{min-width:36px;width:38px;justify-content:center;padding:3px 7px}
#rosterFixedHeader .tms-smart-open{min-width:52px;gap:5px;padding:4px 7px}
#rosterGridViewport .tms-dual-controls,#rosterGridViewport .tms-dual-right-grid {display:none}
#rosterGridViewport.tms-dual-on{display:grid!important;grid-template-columns:minmax(0,1fr) minmax(0,1fr);
 grid-template-rows:44px minmax(0,1fr);gap:0 5px;padding:0!important;background:#eaf1f6!important;}
#rosterGridViewport.tms-dual-on>.tms-dual-controls{display:grid!important;grid-column:1 / 3;grid-row:1;grid-template-columns:1fr 1fr;gap:5px}
#rosterGridViewport .tms-dual-side-title{background:#eaf1f6;border-bottom:1px solid #c3d5e3;padding:7px 10px;
 display:flex;align-items:center;gap:8px;font:700 11px Tahoma,Arial,sans-serif;color:#194668;min-width:0}
#rosterGridViewport .tms-dual-side-title small{color:#687e90;font-weight:400}
#rosterGridViewport .tms-dual-right-date{justify-content:flex-start}
#rosterGridViewport .tms-dual-right-date label{white-space:nowrap}
#rosterGridViewport .tms-dual-date-input{height:29px;width:118px;max-width:46%;padding:4px 7px;border:1px solid #94b0c7;
 border-radius:5px;background:white;color:#1f415e;font:12px Tahoma,Arial,sans-serif}
#rosterGridViewport .tms-dual-date-load{height:29px;min-width:29px;border-radius:5px;background:#214e72;
 color:white;border:0;cursor:pointer;font-size:15px;padding:0 6px}
#rosterGridViewport.tms-dual-on>.tms-dual-left-grid{display:block!important;grid-column:1;grid-row:2;
 min-width:0;width:100%!important;height:100%!important;min-height:0!important;overflow:auto!important}
#rosterGridViewport.tms-dual-on>.tms-dual-right-grid{display:block!important;grid-column:2;grid-row:2;
 min-width:0;width:100%!important;height:100%!important;min-height:0!important;overflow:auto!important;border-left:1px solid #afc6d8}
#rosterGridViewport .tms-dual-right-grid .roster-grid{min-width:2850px}
#rosterGridViewport .roster-grid .tms-flight-toggle {display:inline-flex;align-items:center;justify-content:center;
 width:19px;height:20px;margin:0 7px 0 0;padding:0;vertical-align:middle;
 border:1px solid #9ebfd7;border-radius:4px;background:#eff7fc;color:#16466d;
 font:700 13px Tahoma,Arial,sans-serif;cursor:pointer}
#rosterGridViewport .roster-grid .tms-flight-toggle:hover{background:#cce8fa}
#rosterGridViewport .roster-grid .tms-flight-count{display:inline-block;margin-left:4px;padding:2px 5px;
 background:#eaf3f8;border-radius:8px;color:#436681;font:10px Tahoma,Arial,sans-serif}
#rosterGridViewport .roster-grid tr.tms-flight-collapsed{display:none!important}
.tms-address-hover{position:fixed;z-index:9100000;box-sizing:border-box;width:355px;max-width:calc(100vw - 16px);
 background:white;color:#183b57;border:1px solid #a8bfd2;border-radius:10px;overflow:hidden;
 box-shadow:0 12px 32px rgba(12,35,55,.27);font-family:Tahoma,Arial,sans-serif}
.tms-address-hover-head{background:#204e72;color:white;display:flex;justify-content:space-between;align-items:center;padding:10px 12px;font-size:12px;font-weight:700}
.tms-address-hover-tag{color:#bed9ed;font-size:10px;letter-spacing:.4px}
.tms-address-mini-map{width:100%;height:218px;background:#d7e0e7}
.tms-address-hover-status{padding:7px 10px;font-size:11px;color:#5e778d}
.tms-address-hover-bottom{display:flex;align-items:center;justify-content:space-between;gap:8px;padding:9px 10px;border-top:1px solid #dce4eb;font-size:11px}
.tms-address-hover-bottom span{max-height:40px;overflow:hidden;overflow-wrap:anywhere}
.tms-address-hover-bottom button{flex:0 0 auto;border:1px solid #9cb8cb;background:#eaf4fb;color:#194b70;
 padding:6px 9px;border-radius:5px;font:700 11px Tahoma,Arial,sans-serif;cursor:pointer}
.tms-address-hover .leaflet-control-attribution{font-size:8px}
</style>
<!-- TMS Dual-Date split layout hotfix: keep the second editable grid off-screen until enabled. -->
<style type="text/css">
/* In normal mode the empty second grid must NOT overlay the original GridView.
   Earlier .tms-grid-scroll {display:block!important;position:absolute!important}
   rules accidentally overrode the less-specific display:none rule. */
#rosterGridViewport:not(.tms-dual-on) > .tms-dual-right-grid,
#rosterGridViewport:not(.tms-dual-on) > .tms-dual-controls {
    display: none !important;
}
#rosterGridViewport:not(.tms-dual-on) > .tms-dual-left-grid {
    display: block !important;
    position: absolute !important;
    top: 0 !important;
    right: 0 !important;
    bottom: 0 !important;
    left: 0 !important;
    width: auto !important;
    height: auto !important;
    overflow: auto !important;
}
/* When Split View is active, BOTH grid panes participate in the layout
   instead of being absolutely positioned on top of each other. */
#rosterGridViewport.tms-dual-on > .tms-dual-controls {
    display: grid !important;
    position: relative !important;
    grid-column: 1 / 3;
    grid-row: 1;
    min-width: 0;
}
#rosterGridViewport.tms-dual-on > .tms-dual-left-grid,
#rosterGridViewport.tms-dual-on > .tms-dual-right-grid {
    display: block !important;
    position: relative !important;
    top: auto !important;
    right: auto !important;
    bottom: auto !important;
    left: auto !important;
    grid-row: 2;
    min-width: 0 !important;
    width: 100% !important;
    height: 100% !important;
    min-height: 0 !important;
    overflow: auto !important;
    z-index: auto !important;
}
#rosterGridViewport.tms-dual-on > .tms-dual-left-grid { grid-column: 1; }
#rosterGridViewport.tms-dual-on > .tms-dual-right-grid {
    grid-column: 2;
    border-left: 1px solid #afc6d8;
}
</style>
<!-- TMS roster column visibility controls: presentation-only, never remove server controls -->
<style type="text/css">
#rosterFixedHeader .tms-column-toggle.is-active{background:#214e72!important;color:#fff!important;border-color:#214e72!important}
#rosterGridViewport .roster-grid th.tms-column-hidden,
#rosterGridViewport .roster-grid td.tms-column-hidden{display:none!important}
#tmsColumnChooser{position:fixed;display:none;z-index:9750000;width:330px;max-width:calc(100vw - 20px);
 max-height:calc(100vh - 96px);overflow:hidden;border:1px solid #a9c1d2;border-radius:11px;background:#fff;
 box-shadow:0 14px 42px rgba(10,34,56,.27);font-family:Tahoma,Arial,sans-serif;color:#203f58;font-size:12px}
#tmsColumnChooser.tms-column-open{display:block}
#tmsColumnChooser .tms-column-head{display:flex;align-items:center;justify-content:space-between;gap:8px;padding:11px 13px;
 background:#1e486a;color:#fff}
#tmsColumnChooser .tms-column-head strong{font-size:13px}
#tmsColumnChooser .tms-column-x{background:transparent;color:white;border:1px solid #7693aa;border-radius:5px;cursor:pointer;font-size:17px;min-width:25px;height:25px}
#tmsColumnChooser .tms-column-mode{display:flex;gap:7px;padding:10px 12px 6px;background:#f6f9fc}
#tmsColumnChooser .tms-column-mode button{flex:1;border:1px solid #b2c8d8;border-radius:6px;padding:7px 8px;
 background:#fff;color:#244964;font:700 11px Tahoma,Arial,sans-serif;cursor:pointer}
#tmsColumnChooser .tms-column-mode button[aria-pressed="true"]{background:#235479;border-color:#235479;color:#fff}
#tmsColumnChooser .tms-column-mode button:disabled{opacity:.4;cursor:default}
#tmsColumnChooser .tms-column-info{margin:0;padding:7px 12px;color:#607487;font-size:11px;background:#f6f9fc}
#tmsColumnChooser .tms-column-search{box-sizing:border-box;display:block;width:calc(100% - 24px);margin:8px 12px;padding:8px 9px;
 border:1px solid #b5c8d6;border-radius:6px;font:12px Tahoma,Arial,sans-serif;outline-offset:2px}
#tmsColumnChooser .tms-column-list{overflow-y:auto;max-height:min(390px,43vh);padding:3px 10px 7px;display:grid;grid-template-columns:1fr 1fr;gap:3px 5px}
#tmsColumnChooser .tms-column-option{display:flex;align-items:center;gap:6px;padding:7px 6px;border-radius:5px;
 border:1px solid transparent;cursor:pointer;min-width:0;font-size:11px}
#tmsColumnChooser .tms-column-option:hover{background:#eaf3fa;border-color:#d1e1ed}
#tmsColumnChooser .tms-column-option input{accent-color:#245579;margin:0;flex:0 0 auto}
#tmsColumnChooser .tms-column-option span{min-width:0;overflow-wrap:anywhere}
#tmsColumnChooser .tms-column-option.tms-fixed{color:#697b89;background:#f7f9fb;cursor:default}
#tmsColumnChooser .tms-column-actions{display:flex;align-items:center;justify-content:space-between;gap:7px;padding:9px 12px 11px;
 border-top:1px solid #e1e8ef;background:#f7f9fb}
#tmsColumnChooser .tms-column-actions button{background:#fff;border:1px solid #acc4d5;color:#234c6b;border-radius:6px;
 font:700 11px Tahoma,Arial,sans-serif;cursor:pointer;padding:7px 8px}
#tmsColumnChooser .tms-column-actions button:hover{background:#eaf3fa}
#tmsColumnChooser .tms-column-actions button:disabled{opacity:.4;cursor:default}
#tmsColumnChooser .tms-column-foot{border-top:1px solid #e0e8ed;padding:7px 12px;color:#597185;font-size:10px}
@media(max-width:500px){#tmsColumnChooser .tms-column-list{grid-template-columns:1fr 1fr}}
</style>

<style type="text/css">
/* Font-independent vector icons and reliable column chooser layering. */
.tms-glyph-load{background-image:url("data:image/svg+xml,%3Csvg%20xmlns%3D%22http%3A%2F%2Fwww.w3.org%2F2000%2Fsvg%22%20viewBox%3D%220%200%2024%2024%22%20fill%3D%22none%22%3E%3Cpath%20d%3D%22M8%205l9%207-9%207z%22%20fill%3D%22%231b4d70%22%2F%3E%3C%2Fsvg%3E")!important;background-position:center center!important;background-size:19px 19px!important;background-repeat:no-repeat!important;font-size:0!important;min-width:34px;cursor:pointer}
.tms-glyph-load-second{background-image:url("data:image/svg+xml,%3Csvg%20xmlns%3D%22http%3A%2F%2Fwww.w3.org%2F2000%2Fsvg%22%20viewBox%3D%220%200%2024%2024%22%20fill%3D%22none%22%3E%3Cpath%20d%3D%22M8%205l9%207-9%207z%22%20fill%3D%22white%22%2F%3E%3C%2Fsvg%3E")!important;background-position:center center!important;background-size:19px 19px!important;background-repeat:no-repeat!important;font-size:0!important;min-width:34px;cursor:pointer}
.tms-glyph-search{background-image:url("data:image/svg+xml,%3Csvg%20xmlns%3D%22http%3A%2F%2Fwww.w3.org%2F2000%2Fsvg%22%20viewBox%3D%220%200%2024%2024%22%20fill%3D%22none%22%20stroke%3D%22%231b4d70%22%20stroke-width%3D%222.5%22%20stroke-linecap%3D%22round%22%3E%3Ccircle%20cx%3D%2210.5%22%20cy%3D%2210.5%22%20r%3D%226.5%22%2F%3E%3Cpath%20d%3D%22M16%2016l5%205%22%2F%3E%3C%2Fsvg%3E")!important;background-position:center center!important;background-size:19px 19px!important;background-repeat:no-repeat!important;font-size:0!important;min-width:34px;cursor:pointer}
.tms-glyph-refresh{background-image:url("data:image/svg+xml,%3Csvg%20xmlns%3D%22http%3A%2F%2Fwww.w3.org%2F2000%2Fsvg%22%20viewBox%3D%220%200%2024%2024%22%20fill%3D%22none%22%20stroke%3D%22%231b4d70%22%20stroke-width%3D%222.1%22%20stroke-linecap%3D%22round%22%20stroke-linejoin%3D%22round%22%3E%3Cpath%20d%3D%22M20%2011a8%208%200%201%200-2.3%205.7%22%2F%3E%3Cpath%20d%3D%22M20%204v7h-7%22%2F%3E%3C%2Fsvg%3E")!important;background-position:center center!important;background-size:19px 19px!important;background-repeat:no-repeat!important;font-size:0!important;min-width:34px;cursor:pointer}

#tmsColumnChooser.tms-column-open{display:block!important;visibility:visible!important;pointer-events:auto!important}
#rosterFixedHeader .tms-column-toggle{position:relative;z-index:1}
</style>
<style type="text/css">
/* Flight group controls removed by request: all crew rows remain visible. */
#rosterGridViewport .roster-grid .tms-flight-toggle,
#rosterGridViewport .roster-grid .tms-flight-count {display:none!important;}
#rosterGridViewport .roster-grid tr.tms-flight-collapsed {display:table-row!important;}
</style>
<style>
#tmsFleetAlarmBar{display:none;position:fixed;left:8px;right:8px;bottom:55px;height:38px;box-sizing:border-box;z-index:15999;background:#fff0f0;border:1px solid #d55c65;border-radius:7px;padding:3px 8px;align-items:center;gap:8px;font:12px Tahoma,Arial;color:#9f1724;}
html.tms-fleet-alarm #tmsFleetAlarmBar{display:flex;}
html.tms-fleet-alarm #rosterGridViewport.grid-container{bottom:99px!important;}
html.tms-fleet-alarm.tms-events-minimized #rosterGridViewport.grid-container{bottom:99px!important;}
html.tms-fleet-alarm #tmsEventPanel{bottom:100px;}
#tmsFleetAlarmBar .fleet-list{display:flex;flex:1;min-width:0;overflow-x:auto;gap:7px;align-items:center;scrollbar-width:thin;height:100%;}
#tmsFleetAlarmBar .fleet-chip{flex:none;white-space:nowrap;background:white;border:1px solid #e5a5aa;border-radius:5px;padding:3px 8px;font:bold 12px Tahoma;color:#a31522;cursor:pointer;}
#tmsFleetAlarmBar button{font:12px Tahoma;cursor:pointer;}
#tmsFleetSoundSetup{font:11px Tahoma;white-space:nowrap;cursor:pointer;}
</style>
<style type="text/css">
body.tms-ticker-active #mainTabsBar.main-tabs-bar {height:177px !important;}
body.tms-ticker-active .main-tab-page, body.tms-ticker-active .roster-fixed-header {top:177px !important;}
#tmsNoticeTicker {position:absolute;top:143px;left:0;right:0;height:34px;display:none;align-items:center;background:#fff8ed;border-bottom:1px solid #dfd1b7;box-sizing:border-box;font:13px Tahoma,Arial,sans-serif;overflow:hidden;}
body.tms-ticker-active #tmsNoticeTicker {display:flex;}
#tmsNoticeTicker button {font-family:Tahoma,Arial,sans-serif;cursor:pointer;}
#tmsTickerLabel {align-self:stretch;background:#850510;color:white;border:0;padding:0 13px;font-size:11px;font-weight:bold;flex:none;}
#tmsTickerViewport {position:relative;flex:1;min-width:0;height:100%;overflow:hidden;}
#tmsTickerTrack {position:absolute;left:0;top:0;height:100%;display:flex;align-items:center;white-space:nowrap;width:max-content;}
#tmsTickerTrack button {background:transparent;border:0;color:#26374a;font-size:13px;padding:0 15px;white-space:nowrap;height:32px;}
#tmsTickerTrack button.tms-ticker-unread {color:#a40819;font-weight:bold;}
#tmsTickerTrack button:hover {text-decoration:underline;}
#tmsTickerCount {border:0;background:transparent;color:#850510;font-weight:bold;padding:0 10px;flex:none;}
#tmsTickerPause {border:0;background:transparent;color:#42546a;padding:0 8px;flex:none;}
#tmsTickerDialog {position:fixed;inset:0;z-index:1000000;background:rgba(15,30,48,.66);display:none;align-items:center;justify-content:center;}
#tmsTickerDialogCard {background:white;border:10px solid #233144;border-radius:12px;width:740px;max-width:94vw;max-height:85vh;overflow:auto;box-sizing:border-box;font:15px Tahoma,Arial,sans-serif;color:#202833;}
#tmsTickerDialogCard h2 {margin:0;background:#850510;color:white;text-align:center;padding:16px;font-size:18px;}
#tmsTickerDialogCard section {padding:20px;direction:rtl;white-space:normal;}
#tmsTickerBody {white-space:pre-wrap;overflow-wrap:break-word;background:#f1f3f5;padding:15px;line-height:1.8;border-radius:6px;}
#tmsTickerDialogCard button {padding:9px 18px;margin:12px 0 0 8px;border:0;border-radius:5px;background:#173b59;color:white;cursor:pointer;}
</style>
<style type="text/css">
#crewSearchModal.crew-search-modal{position:fixed!important;inset:0!important;width:100vw!important;height:100vh!important;z-index:2147483000!important;overflow:auto!important;box-sizing:border-box!important;}
#crewSearchModal .crew-search-window{position:fixed!important;top:50%!important;left:50%!important;transform:translate(-50%,-50%)!important;margin:0!important;width:760px!important;max-width:calc(100vw - 32px)!important;max-height:calc(100vh - 32px)!important;overflow:auto!important;box-sizing:border-box!important;}
#crewSearchModal .crew-search-titlebar{height:44px!important;line-height:44px!important;}
#crewSearchModal .crew-search-fields{grid-template-columns:90px minmax(0,1fr) 140px minmax(0,1.4fr);align-items:start;gap:10px;}
#crewSearchModal .crew-search-fields label{display:block;font:bold 12px Tahoma,Arial;color:#294b66;min-width:0;}
#crewSearchModal .crew-search-result{display:block;margin-top:6px;height:34px!important;border-radius:5px;}
@media(max-width:650px){#crewSearchModal .crew-search-fields{grid-template-columns:repeat(2,minmax(0,1fr));}}
</style>
<style type="text/css">
#tabCrewModification .v32-management-shell{position:absolute;inset:0;overflow:hidden;background:#f3f6f8;font:13px Tahoma,Arial,sans-serif;color:#263746}
#tabCrewModification .v32-side-menu{position:absolute;top:0;bottom:0;left:0;width:240px;background:#edf1f4;border-right:1px solid #b9c5ce;z-index:2;overflow:hidden;transition:width 180ms}
#tabCrewModification .v32-menu-header{height:50px;display:flex;align-items:center;gap:9px;padding:0 9px;background:#1f4667;color:white;white-space:nowrap;overflow:hidden}
#tabCrewModification .v32-menu-toggle{min-width:30px;width:30px;height:30px;background:#376181;color:white;border:1px solid #899eae;border-radius:5px;cursor:pointer}
#tabCrewModification .v32-menu-heading{font-weight:bold;font-size:14px}
#tabCrewModification .v32-menu-body{height:calc(100% - 50px);padding:8px 7px;overflow:auto;box-sizing:border-box}
#tabCrewModification .v32-tree-group{margin-bottom:5px}
#tabCrewModification .v32-tree-parent{position:relative;display:block;width:100%;height:35px;padding:0 8px 0 34px;border:0;border-radius:5px;background:transparent;color:#223a4d;text-align:left;font: bold 13px Tahoma,Arial,sans-serif;cursor:pointer;box-sizing:border-box}
#tabCrewModification .v32-tree-parent:hover,#tabCrewModification .v32-tree-parent.active{background:#d8e5ef}
#tabCrewModification .v32-tree-icon{position:absolute;left:9px;top:8px;width:18px;height:18px;border:1px solid #8195a5;background:white;text-align:center;box-sizing:border-box}
#tabCrewModification .v32-tree-children{display:none;margin:3px 0 7px 22px;padding-left:12px;border-left:1px dotted #869aa9}
#tabCrewModification .v32-tree-group.open .v32-tree-children{display:block}
#tabCrewModification .v32-tree-child{display:block;width:100%;min-height:31px;margin:2px 0;padding:6px 8px;border:0;border-radius:4px;background:transparent;text-align:left;cursor:pointer;font:13px Tahoma,Arial,sans-serif}
#tabCrewModification .v32-tree-child:hover{background:#dceaf4}
#tabCrewModification .v32-tree-child.active{background:#2879b1;color:white}
#tabCrewModification .v32-content-area{position:absolute;top:0;right:0;bottom:0;left:240px;overflow:hidden;transition:left 180ms}
#tabCrewModification .v32-management-page{display:none;position:absolute;inset:0;background:#fff}
#tabCrewModification .v32-management-page.active{display:block}
#tabCrewModification .v32-management-page iframe{display:block;width:100%;height:100%;border:0;background:#fff}
#tabCrewModification .v32-management-shell.menu-collapsed .v32-side-menu{width:48px}
#tabCrewModification .v32-management-shell.menu-collapsed .v32-content-area{left:48px}
#tabCrewModification .v32-management-shell.menu-collapsed .v32-menu-heading,#tabCrewModification .v32-management-shell.menu-collapsed .v32-tree-label,#tabCrewModification .v32-management-shell.menu-collapsed .v32-tree-children{display:none}
#tabCrewModification .v32-management-shell.menu-collapsed .v32-tree-parent{width:34px;padding:0}
</style>
</head>
<body>
<form id="form1" runat="server">
<asp:ScriptManager ID="ScriptManager1" runat="server" EnablePageMethods="true"></asp:ScriptManager>

<div id="crewHoverCard"
     class="crew-hover-card">
    <div id="crewHoverCardHeader" class="crew-hover-card-header">CREW INFORMATION CARD</div>
    <div id="crewHoverCardContent" class="crew-hover-card-loading">Loading...</div>
</div>

<!-- Main application tabs. Each external page is loaded only once. -->
<div id="mainTabsBar" class="main-tabs-bar">
<div id="tmsBrandBanner" class="tms-brand-banner" role="img" aria-label="Royal Jordanian Transportation Management System"></div>
<div id="tmsHeaderTools" class="tms-header-tools">
  <div class="tms-header-menu-wrap">
    <button type="button" id="tmsHeaderBell" class="tms-header-icon" aria-label="Notifications" aria-expanded="false" aria-controls="tmsHeaderNotifications" onclick="return tmsToggleHeaderMenu('tmsHeaderNotifications',this);">
      <svg viewBox="0 0 24 24" width="23" height="23" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M18 8a6 6 0 0 0-12 0c0 7-3 8-3 9h18c0-1-3-2-3-9"/><path d="M10 21h4"/></svg>
      <span id="tmsHeaderBellCount" class="tms-header-counter" style="display:none;"></span>
    </button>
    <div id="tmsHeaderNotifications" class="tms-header-dropdown tms-notifications-dropdown" style="display:none;">
      <div class="tms-notif-topline">
        <div><strong>Notifications</strong><small>Announcements and schedule approvals</small></div>
        <button type="button" class="tms-notif-refresh" onclick="if(window.tmsRefreshNotifications)window.tmsRefreshNotifications();return false;" aria-label="Refresh notifications" title="Refresh notifications">&#8635;</button>
      </div>
      <button type="button" class="tms-dropdown-action tms-notif-approval-action" onclick="return tmsOpenScheduleApprovals();">
        <span class="tms-notification-symbol" aria-hidden="true">&#128197;</span>
        <span class="tms-notif-text"><strong>Schedule approvals</strong><small id="tmsHeaderApprovalText">Checking pending requests...</small></span>
        <span id="tmsHeaderApprovalBadge" class="tms-dropdown-count" style="display:none;"></span>
      </button>
      <button type="button" class="tms-dropdown-action tms-notif-approval-action" onclick="return tmsOpenAnnouncements();"><span class="tms-notification-symbol" aria-hidden="true">&#128227;</span><span class="tms-notif-text"><strong>Announcements</strong><small id="tmsAnnouncementNoticeText">Checking announcements...</small></span><span id="tmsAnnouncementBadge" class="tms-dropdown-count" style="display:none"></span></button>
      <div class="tms-notif-footer"><span class="tms-notif-live-dot"></span><span id="tmsNotifRefreshTime">Updated when opened</span></div>
    </div>
  </div>
  <span class="tms-header-separator"></span>
  <div class="tms-header-menu-wrap">
    <button type="button" id="tmsHeaderAccountButton" class="tms-header-account" data-impersonating="<%= If(Session("TmsOriginalAdminID") IsNot Nothing, "true", "false") %>" aria-expanded="false" aria-controls="tmsHeaderAccountMenu" onclick="return tmsToggleHeaderMenu('tmsHeaderAccountMenu',this);">
      <span class="tms-header-avatar-wrap" style="position:relative;display:inline-flex;width:32px;height:32px;min-width:32px;max-width:32px;min-height:32px;max-height:32px;flex:0 0 32px;overflow:hidden;border-radius:50%;align-items:center;justify-content:center;">
        <svg class="tms-header-avatar-fallback" viewBox="0 0 24 24" width="21" height="21" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="7" r="4"/><path d="M4 21v-2a8 8 0 0 1 16 0v2"/></svg>
        <img class="tms-header-avatar-image" src="TmsUserAvatar.ashx" alt="" width="32" height="32" style="display:none;position:absolute;top:0;left:0;width:32px;height:32px;max-width:32px;max-height:32px;object-fit:cover;border-radius:50%;" onload="this.style.display='block';this.previousElementSibling.style.display='none';" onerror="this.style.display='none';" />
      </span>
      <span class="tms-header-identity">
        <% If Session("TmsOriginalAdminID") IsNot Nothing Then %>
          <small class="tms-acting-label">Viewing as</small>
        <% End If %>
        <span class="tms-header-login-name"><%= Server.HtmlEncode(If(String.IsNullOrWhiteSpace(Convert.ToString(Session("UserName"))), Convert.ToString(Session("DisplayName")), Convert.ToString(Session("UserName")))) %></span>
      </span>
      <span aria-hidden="true">&#9662;</span>
    </button>
    <div id="tmsHeaderAccountMenu" class="tms-header-dropdown tms-account-dropdown" style="display:none;">
      <div class="tms-header-dropdown-heading">Signed in as<br/><strong><%= Server.HtmlEncode(If(String.IsNullOrWhiteSpace(Convert.ToString(Session("UserName"))), Convert.ToString(Session("DisplayName")), Convert.ToString(Session("UserName")))) %></strong></div>
      <% If Session("TmsOriginalAdminID") IsNot Nothing Then %>
      <div class="tms-impersonation-notice"><span class="tms-impersonation-dot" aria-hidden="true"></span>Admin session is viewing another user's account. All page permissions use the selected user.</div>
      <% End If %>
      <% If Convert.ToString(Session("per")) = "3" OrElse Session("TmsOriginalAdminID") IsNot Nothing Then %>
      <div class="tms-switch-section" id="tmsSwitchSection">
        <button type="button" class="tms-dropdown-action" id="tmsSwitchMenuButton" title="Hover or click to view users" onclick="return tmsToggleUserSwitchPanel();" aria-expanded="false">
          <span aria-hidden="true">&#8644;</span><strong>Login as User</strong><span style="margin-left:auto">&#8250;</span>
        </button>
        <div id="tmsSwitchPanel" class="tms-switch-panel" style="display:none;">
          <div class="tms-switch-title">Login as User <small>Select an account below</small></div>
          <input type="text" id="tmsSwitchSearch" class="tms-switch-search" placeholder="Search users..." autocomplete="off" oninput="tmsFilterSwitchUsers();" />
          <div id="tmsSwitchUsers" class="tms-switch-users">Select Login as User to load accounts.</div>
          <div id="tmsSwitchError" class="tms-switch-error" role="alert"></div>
        </div>
        <div id="tmsRestoreAdminWrap" style="display:none;">
          <button type="button" class="tms-dropdown-action tms-restore-admin" onclick="return tmsSwitchAccount('restore');"><span aria-hidden="true">&#8634;</span><strong>Return to Admin</strong></button>
        </div>
      </div>
      <% End If %>
      <!-- The original server-side logout LinkButton is moved here, retaining its handler. -->
      <asp:LinkButton ID="btnLogout"
runat="server"
CssClass="tms-logout-button tms-dropdown-logout"
CausesValidation="false"
OnClientClick="return window.confirm('Log out from TMS?');">
Log Out
</asp:LinkButton>
    </div>
  </div>
</div>

<input type="button"
class="main-tab-button active"
data-tab-id="tabRoster"
value="Roster"
onclick="return showMainTab('tabRoster', this);" />
<input type="button" class="main-tab-button" data-tab-id="tabCabinCrewArrival" value="Cabin Crew Arrival" onclick="return showMainTab('tabCabinCrewArrival', this);" />
<input type="button"
class="main-tab-button"
data-tab-id="tabOrders"
value="Orders"
onclick="return showMainTab('tabOrders', this);" />
<% If CanViewAllBusLocator Then %>
<input type="button"
class="main-tab-button"
value="Bus Locator"
title="Open the live locator containing all buses"
onclick="window.open('BusLocator.aspx', 'TMSBusLocator'); return false;" />
<% End If %>
<input type="button"
class="main-tab-button"
data-tab-id="tabArrivals"
value="Arrivals"
onclick="return showMainTab('tabArrivals', this);" />
<% If Session("per") IsNot Nothing AndAlso
(Convert.ToString(Session("per")) = "2" OrElse
Convert.ToString(Session("per")) = "3" OrElse
Convert.ToString(Session("per")) = "5") Then %>
<input type="button"
class="main-tab-button"
data-tab-id="tabNote"
value="Note"
onclick="return showMainTab('tabNote', this);" />
<% End If %>
<% If V30Grant("CityTerminalShuttleAccess") Then %>
<input type="button" class="main-tab-button" data-tab-id="tabCityTerminalShuttle" value="City Terminal Shuttle" onclick="return showMainTab('tabCityTerminalShuttle', this);" />
<% End If %>
<% If CanViewCityTerminalRegistration Then %>
<span class="tms-notification-tab">
<input type="button"
class="main-tab-button"
data-tab-id="tabCityTerminalRegistration"
value="City Terminal Registration"
onclick="return showMainTab('tabCityTerminalRegistration', this);" />
<span id="tmsCityCount" class="tms-count-badge" style="display:none;" aria-live="polite"></span>
</span>
<% End If %>
<% If TmsSmartCrewPlannerAccess.IsAllowed(System.Web.HttpContext.Current) Then %>
<input type="button"
class="main-tab-button"
data-tab-id="tabSmartCrewPlanner"
value="Smart Crew Planner"
onclick="return showMainTab('tabSmartCrewPlanner', this);" />
<% End If %>
<% If Session("per") IsNot Nothing AndAlso
(Convert.ToString(Session("per")) = "2" OrElse
Convert.ToString(Session("per")) = "3" OrElse
Convert.ToString(Session("per")) = "5") Then %>
<input type="button"
class="main-tab-button"
data-tab-id="tabCreateRoster"
value="Create Roster"
onclick="return showMainTab('tabCreateRoster', this);" />
<% End If %>
<input type="button" class="main-tab-button" data-tab-id="tabAnnouncements" value="Announcements" onclick="return showMainTab('tabAnnouncements', this);" />
<% If Session("per") IsNot Nothing AndAlso
(Convert.ToString(Session("per")) = "3" OrElse
Convert.ToString(Session("per")) = "5") Then %>
<input type="button"
class="main-tab-button"
data-tab-id="tabReport"
value="Report"
onclick="return showMainTab('tabReport', this);" />
<% End If %>
<input type="button"
class="main-tab-button"
data-tab-id="tabBusDriver"
value="Bus &amp; Driver"
onclick="return showMainTab('tabBusDriver', this);" />
<% If V30Grant("CrewModificationAccess") OrElse V30Grant("BusDriverManagementAccess") Then %>
<input type="button" class="main-tab-button" data-tab-id="tabCrewModification" value="Crew, Bus &amp; Driver Management" onclick="return showMainTab('tabCrewModification', this);" />
<% End If %>
<span class="tms-notification-tab">
<input type="button"
class="main-tab-button"
data-tab-id="tabTransportationSchedule"
value="Staff Schedule"
onclick="return showMainTab('tabTransportationSchedule', this);" />
<span id="tmsScheduleCount" class="tms-count-badge" style="display:none;" aria-live="polite"></span>
</span>
<% If Session("per") IsNot Nothing AndAlso Convert.ToString(Session("per")) = "3" Then %>
<input type="button"
class="main-tab-button"
data-tab-id="tabTransportationRoster"
value="Staff Roster"
onclick="return showMainTab('tabTransportationRoster', this);" />
<input type="button"
class="main-tab-button"
data-tab-id="tabUserManagement"
value="User Management"
onclick="return showMainTab('tabUserManagement', this);" />
<% End If %>

<div id="tmsNoticeTicker" aria-label="Active announcements">
<button type="button" id="tmsTickerLabel">&#9679; ANNOUNCEMENTS</button>
<div id="tmsTickerViewport"><div id="tmsTickerTrack"></div></div>
<button type="button" id="tmsTickerPause" aria-label="Pause announcement movement">&#10074;&#10074;</button>
<button type="button" id="tmsTickerCount">0 Unread</button>
</div>
</div>
<!-- Existing roster page content. -->
<div id="tabRoster" class="main-tab-page active">
<!-- Fixed toolbar. -->
<div id="rosterFixedHeader" class="roster-fixed-header">
<div class="page-title"><span class="tms-title-bus" aria-hidden="true"><svg viewBox="0 0 32 32" width="30" height="30" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><rect x="5" y="4" width="22" height="22" rx="4"/><path d="M5 17h22M9 26v3M23 26v3M10 10h12"/><circle cx="10" cy="21" r="1" fill="currentColor"/><circle cx="22" cy="21" r="1" fill="currentColor"/></svg></span><span class="tms-title-divider"></span><span>Transportation Roster</span></div>
<div class="toolbar tms-toolbar-refined">
  <span class="tms-toolbar-group tms-toolbar-upload">
<!-- Modern roster upload is intentionally the first toolbar action. -->
<span id="uploadRosterGroup" runat="server" class="modern-upload-group">
<asp:FileUpload ID="fuRosterExcel" runat="server"
CssClass="modern-upload-file"
accept=".xlsx"
onchange="return rosterUploadFileSelected(this);" />
<label class="modern-upload-picker" for="<%= fuRosterExcel.ClientID %>" title="Select roster Excel file">
<span class="modern-upload-icon" aria-hidden="true">&#128194;</span>
<span class="modern-upload-text tms-icon-label">Select Roster</span>
</label>
<asp:LinkButton ID="btnUploadRoster" runat="server"
CssClass="modern-upload-submit tms-upload-icon-only" ToolTip="Upload selected roster Excel"
CausesValidation="false"
OnClientClick="return prepareRosterUpload();">
<span class="modern-upload-arrow" aria-hidden="true">&#8679;</span>
<span class="tms-icon-label">Upload</span>
</asp:LinkButton>
<span id="rosterUploadFileName" class="modern-upload-file-name">No file selected</span>
<asp:LinkButton ID="btnReviewStaging"
runat="server"
CssClass="stage-review-button"
CausesValidation="false"
Visible="false">
Review Upload
</asp:LinkButton>
</span>
  </span>
  <span class="tms-toolbar-group tms-toolbar-date">
    <label class="tms-toolbar-caption" for="<%= txtRosterDate.ClientID %>">Roster Date</label>
<asp:TextBox ID="txtRosterDate" runat="server" CssClass="toolbar-textbox roster-date-textbox" Width="110px" placeholder="dd/MM/yyyy" autocomplete="off"></asp:TextBox>
<asp:Button ID="btnLoadDate" runat="server" Text="" CssClass="toolbar-button tms-icon-action tms-glyph-load" ToolTip="Load selected roster date" UseSubmitBehavior="false"></asp:Button>
  </span>
<span id="crewSearchGroup" runat="server" class="tms-toolbar-group tms-toolbar-crew">
<label class="tms-toolbar-caption" for="<%= txtCrewQuickSearch.ClientID %>">Crew</label>
<asp:TextBox ID="txtCrewQuickSearch" runat="server"
CssClass="toolbar-textbox crew-directory-search-box"
onkeydown="return crewQuickSearchKeyDown(event);"></asp:TextBox>
<asp:Button ID="btnCrewQuickSearch" runat="server"
Text="" ToolTip="Find crew"
CssClass="toolbar-button tms-icon-action tms-glyph-search"
UseSubmitBehavior="false"></asp:Button>
</span>

  <span class="tms-toolbar-group tms-toolbar-find">
    <label class="tms-toolbar-caption" for="<%= txtSearch.ClientID %>">Roster Search</label>
<span class="roster-find-wrap" title="Ctrl+F: search Flight, Crew ID, or Arabic Name">
<span class="roster-find-icon" aria-hidden="true">&#128269;</span>
<asp:TextBox ID="txtSearch" runat="server"
CssClass="toolbar-textbox roster-find-input"
placeholder="Search both roster dates: Flight, Crew ID, or Name"
autocomplete="off"
onfocus="beginRosterSearchFocus(this);"
onmousedown="preferRosterSearchFocus(this);"
onblur="endRosterSearchFocus(this);"
oninput="return rosterSearchEdited(this);"
onkeydown="return rosterSearchKeyDown(event);"></asp:TextBox>
<span id="rosterFindCount" class="roster-find-count">0/0</span>
<button type="button" class="roster-find-nav" title="Previous match (Shift+Enter)" onclick="return focusPreviousRosterSearch();">&#9650;</button>
<button type="button" class="roster-find-nav" title="Next match (click arrow)" onclick="return focusRosterSearch();">&#9660;</button>
<button type="button" class="roster-find-close" title="Clear search (Esc)" onclick="return clearRosterSearch();">&#10005;</button>
</span>
  </span>
  <span class="tms-toolbar-group tms-toolbar-actions">
<button type="button" class="toolbar-button tms-icon-action" aria-label="Bus Crew"
onclick="return openBusCrewSearch();"
title="Show all crew assigned to a bus">&#128653;</button>
<asp:Button ID="btnManualRefresh" runat="server" Text="" CssClass="toolbar-button tms-icon-action tms-glyph-refresh" ToolTip="Refresh both visible roster dates" UseSubmitBehavior="false"></asp:Button>
  </span>
  <span class="tms-toolbar-group tms-toolbar-status">
    <button type="button" id="tmsDualSplitToggle" class="tms-icon-action tms-dual-toggle" title="Split roster by date" aria-label="Split roster by date" aria-pressed="false" onclick="return tmsDualToggle();">
  <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="4" width="18" height="16" rx="2"/><path d="M12 4v16"/></svg>
</button>
<button type="button" id="tmsColumnButton" class="toolbar-button tms-icon-action tms-column-toggle"
 title="Choose visible roster columns" aria-label="Choose visible roster columns" aria-controls="tmsColumnChooser"
 aria-expanded="false" onclick="return window.tmsOpenColumnChooser();">
 <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 5h18l-7 8v6l-4 2v-8L3 5z"/></svg>
</button>
<button type="button" id="tmsSmartAlertsOpen" class="tms-smart-open"
    aria-expanded="false" aria-controls="tmsSmartAlertsPanel"
    title="View live alerts from the loaded roster"
    onclick="return tmsSmartAlertsToggle();">
  <span class="tms-smart-dot" aria-hidden="true"></span>
  <span class="tms-icon-label">Live Alerts</span><span id="tmsSmartAlertsCount" aria-live="polite">0</span>
</button>
<span id="tmsAutoRefreshPill" class="tms-auto-refresh-pill" title="Automatic roster refresh interval: 30 seconds"><span class="tms-status-dot"></span><span id="tmsAutoRefreshPillText">Auto 30s</span></span>
<asp:Label ID="lblLastRefresh" runat="server" CssClass="status-label">Last refresh: --:--:--</asp:Label>
<asp:Label ID="lblPermissionRole" runat="server" CssClass="permission-role-badge"></asp:Label>
<button type="button"
id="uncalledCrewBadge"
class="uncalled-crew-badge"
title="Crew not called 30 minutes after pickup time"
onclick="return focusNextUncalledCrew();"
style="display:none;">
&#9888; Uncalled: <span id="uncalledCrewCount">0</span>
</button>
  </span>
</div>
<!-- Roster Columns: per-user preferences, independent for each roster date pane. -->
<div id="tmsColumnChooser" role="dialog" aria-modal="false" aria-label="Choose roster columns">
 <div class="tms-column-head"><strong>&#9776; Roster Columns</strong><button type="button" class="tms-column-x" title="Close" aria-label="Close column chooser" onclick="return tmsColumnChooserClose();">&times;</button></div>
 <div class="tms-column-mode">
  <button type="button" id="tmsColumnsLeft" aria-pressed="true" onclick="return tmsColumnChooserSide('left');">Left roster</button>
  <button type="button" id="tmsColumnsRight" aria-pressed="false" onclick="return tmsColumnChooserSide('right');">Right roster</button>
 </div>
 <p id="tmsColumnsInfo" class="tms-column-info">Choose which columns are displayed.</p>
 <input type="search" id="tmsColumnSearch" class="tms-column-search" placeholder="Find a column..." aria-label="Find a roster column" oninput="tmsColumnChooserRender();" />
 <div id="tmsColumnList" class="tms-column-list" role="group" aria-label="Roster columns"></div>
 <div class="tms-column-actions">
  <button type="button" onclick="return tmsColumnChooserAll();">Show all</button>
  <button type="button" id="tmsColumnsCopy" onclick="return tmsColumnChooserCopy();" title="Copy the selected column settings to the other roster">Copy to other</button>
  <button type="button" onclick="return tmsColumnChooserClose();">Done</button>
 </div>
 <div class="tms-column-foot">Flight Date is always visible. Column choices are saved for this TMS user in this browser.</div>
</div>
<!-- Smart operational alerts are derived from the visible roster. No schema or server handler is changed. -->
<div id="tmsSmartAlertsPanel" class="tms-smart-panel" role="dialog" aria-label="Live operational alerts" aria-modal="false" aria-hidden="true">
  <div class="tms-smart-panel-head">
    <div><strong>Live Operational Alerts</strong><small>Current roster date · checked automatically</small></div>
    <button type="button" class="tms-smart-close" title="Close" aria-label="Close live alerts" onclick="return tmsSmartAlertsToggle(false);">&#10005;</button>
  </div>
  <div class="tms-smart-stats">
    <div class="tms-smart-stat"><span>Crew calls</span><b id="tmsSmartCalls">0</b></div>
    <div class="tms-smart-stat"><span>No bus</span><b id="tmsSmartNoBus">0</b></div>
    <div class="tms-smart-stat"><span>Follow-ups</span><b id="tmsSmartFollowups">0</b></div>
  </div>
  <div class="tms-smart-filters">
    <button type="button" class="tms-smart-filter active" data-alert-filter="all" onclick="return tmsSmartAlertsFilter('all');">All</button>
    <button type="button" class="tms-smart-filter" data-alert-filter="calls" onclick="return tmsSmartAlertsFilter('calls');">Calls</button>
    <button type="button" class="tms-smart-filter" data-alert-filter="bus" onclick="return tmsSmartAlertsFilter('bus');">No bus</button>
    <button type="button" class="tms-smart-filter" data-alert-filter="followup" onclick="return tmsSmartAlertsFilter('followup');">Follow-ups</button>
  </div>
  <div id="tmsSmartAlertsList" aria-live="polite"></div>
  <div id="tmsSmartAlertsStatus" role="status" aria-live="polite"></div>
  <div class="tms-smart-panel-foot">Calls: 10 min before pickup or overdue, with no recorded GPS call. No bus: within 60 min of pickup. Follow-ups: explicitly flagged in DM Note. Current date only. Click an alert to locate the roster row.</div>
</div>
<asp:Label ID="lblMessage" runat="server" Visible="false"></asp:Label>
</div>
<!-- =====================================================
SAFE ROSTER STAGING PREVIEW
Uploading a file only fills RosterUpload_Staging.
FullRoster changes only after explicit publication.
===================================================== -->
<asp:Panel ID="pnlRosterStaging"
runat="server"
CssClass="stage-modal"
Visible="false">
<div class="stage-window">
<div class="stage-header">
<div>
<div class="stage-title">
Roster Upload Review
</div>
<div class="stage-subtitle">
Test copy only â€” FullRoster has not been changed.
</div>
</div>
<asp:Button ID="btnCloseRosterStaging"
runat="server"
Text="X"
CssClass="stage-close"
CausesValidation="false" />
</div>
<div class="stage-body">
<div class="stage-file-line">
File:
<strong>
<asp:Label ID="lblStageFile"
runat="server"
Text="-"></asp:Label>
</strong>
</div>
<div class="stage-summary-grid">
<div class="stage-summary-card">
<span class="stage-summary-label">Roster Date</span>
<span class="stage-summary-value">
<asp:Label ID="lblStageDate"
runat="server"
Text="-"></asp:Label>
</span>
</div>
<div class="stage-summary-card">
<span class="stage-summary-label">Uploaded Rows</span>
<span class="stage-summary-value">
<asp:Label ID="lblStageTotal"
runat="server"
Text="0"></asp:Label>
</span>
</div>
<div class="stage-summary-card">
<span class="stage-summary-label">Valid</span>
<span class="stage-summary-value">
<asp:Label ID="lblStageValid"
runat="server"
Text="0"></asp:Label>
</span>
</div>
<div class="stage-summary-card">
<span class="stage-summary-label">Warnings</span>
<span class="stage-summary-value">
<asp:Label ID="lblStageWarning"
runat="server"
Text="0"></asp:Label>
</span>
</div>
<div class="stage-summary-card">
<span class="stage-summary-label">Errors</span>
<span class="stage-summary-value">
<asp:Label ID="lblStageError"
runat="server"
Text="0"></asp:Label>
</span>
</div>
<div class="stage-summary-card">
<span class="stage-summary-label">Current Live Rows</span>
<span class="stage-summary-value">
<asp:Label ID="lblStageLive"
runat="server"
Text="0"></asp:Label>
</span>
</div>
</div>
<asp:Label ID="lblStageReplaceNotice"
runat="server"
CssClass="stage-replace-notice">
</asp:Label>
<div class="stage-grid-wrap">
    s</div>
<div class="stage-actions">
<asp:Button ID="btnDiscardRosterBatch"
runat="server"
Text="Delete Test Upload"
CssClass="stage-action stage-action-danger"
CausesValidation="false"
OnClientClick="return confirm('Delete only this staged test upload? FullRoster will not be changed.');" />
<asp:Button ID="btnPublishRosterBatch"
runat="server"
Text="Publish Live Roster"
CssClass="stage-action stage-action-publish"
CausesValidation="false"
OnClientClick="return confirm('Publish this roster? If a live roster exists for the same date it will be archived and replaced.');" />
</div>
</div>
</div>
</asp:Panel>
<!-- Crew directory search result popup. -->
<asp:UpdatePanel ID="updCrewDirectorySearch" runat="server" UpdateMode="Conditional">
<ContentTemplate>
<div id="crewSearchModal" class="crew-search-modal">
<div class="crew-search-window">
<div class="crew-search-titlebar">
Crew Search
<input type="button" value="X" class="crew-search-close"
onclick="return closeCrewSearchPopup();" />
</div>
<div class="crew-search-body">
<asp:Panel ID="pnlCrewSearchMatches"
runat="server"
CssClass="crew-search-matches-panel"
Visible="false">
<div class="crew-search-match-title">
More than one crew member was found. Select the correct crew:
</div>
<div class="crew-search-match-grid-wrap">
<asp:GridView ID="gvCrewSearchMatches"
runat="server"
AutoGenerateColumns="false"
DataKeyNames="ID"
CssClass="crew-search-match-grid"
GridLines="None"
EmptyDataText="No matching crew records found.">
<Columns>
<asp:BoundField DataField="ID" HeaderText="Crew ID" />
<asp:BoundField DataField="Name" HeaderText="Name" />
<asp:BoundField DataField="Phone" HeaderText="Mobile" />
<asp:BoundField DataField="HomeAddress" HeaderText="Address" />
<asp:TemplateField HeaderText="">
<ItemTemplate>
<asp:LinkButton ID="lnkSelectCrewSearch"
runat="server"
Text="Select"
CssClass="crew-search-select-button"
CommandName="SelectCrew"
CommandArgument='<%# Eval("ID") %>'
OnClientClick="tmsRememberCrewRosterSelection(this);"
CausesValidation="false">
</asp:LinkButton>
</ItemTemplate>
</asp:TemplateField>
</Columns>
</asp:GridView>
</div>
</asp:Panel>
<div class="crew-search-fields">
<label>Crew ID
<asp:TextBox ID="txtCrewSearchID" runat="server"
CssClass="crew-search-result" ReadOnly="true"
ToolTip="Crew ID"></asp:TextBox></label>
<label>Crew Name
<asp:TextBox ID="txtCrewSearchName" runat="server"
CssClass="crew-search-result crew-search-clickable"
ReadOnly="true"
ToolTip="Double-click to open pickup notification email."
ondblclick="return sendPickupEmailFromSearch();"></asp:TextBox></label>
<label>Mobile
<asp:TextBox ID="txtCrewSearchPhone" runat="server"
CssClass="crew-search-result crew-search-clickable"
ReadOnly="true"
ToolTip="Double-click to call through Cisco WebDialer."
ondblclick="return callCrewFromSearch();"></asp:TextBox></label>
<label>Home Address
<asp:TextBox ID="txtCrewSearchAddress" runat="server"
CssClass="crew-search-result" ReadOnly="true"
ToolTip="Home Address"></asp:TextBox></label>
</div>
<div class="crew-search-note">
Double-click the crew name to open the pickup notification email.
Double-click the phone number to call.
</div>
<div class="tms-crew-roster-jump-wrap">
  <button type="button" class="tms-crew-roster-jump-button"
    onclick="return tmsLocateSelectedCrewOnRoster();"
    title="Select the crew's current record on the displayed roster date">Go to Roster Record</button>
  <span id="tmsCrewRosterJumpMessage" class="tms-crew-roster-jump-message" aria-live="polite"></span>
</div>
</div>
</div>
</div>
</ContentTemplate>
<Triggers>
<asp:AsyncPostBackTrigger ControlID="btnCrewQuickSearch" EventName="Click" />
</Triggers>
</asp:UpdatePanel>
<!-- Roster GridView. -->
<asp:UpdatePanel ID="updRoster" runat="server" UpdateMode="Conditional" ChildrenAsTriggers="true">
<ContentTemplate>
<asp:Timer ID="tmrRosterRefresh" runat="server" Interval="30000"></asp:Timer>
<asp:Button ID="btnRefreshRoster" runat="server" Text="" Style="display:none;" UseSubmitBehavior="false"></asp:Button>
<div id="rosterGridViewport" class="grid-container">
<asp:HiddenField ID="hfDualDateSplit" runat="server" Value="0" />
<div class="tms-dual-controls" id="tmsDualControls">
 <div class="tms-dual-side-title">LEFT ROSTER <span id="tmsDualLeftDateDisplay"></span><small> Original editable roster</small></div>
 <div class="tms-dual-side-title tms-dual-right-date"><label for="<%= SecondRosterDateControl.ClientID %>">RIGHT ROSTER</label>
 <asp:TextBox ID="txtSecondRosterDate" runat="server" CssClass="tms-dual-date-input" placeholder="dd/MM/yyyy" autocomplete="off"></asp:TextBox>
 <asp:Button ID="btnLoadSecondRoster" runat="server" OnClick="btnLoadSecondRoster_Click" Text="" CssClass="tms-dual-date-load tms-icon-action tms-glyph-load-second" UseSubmitBehavior="false" ToolTip="Load second roster date" />
 </div>
</div>
<div class="tms-grid-scroll tms-dual-left-grid">
<asp:GridView ID="gvRoster" runat="server" AutoGenerateColumns="False" DataKeyNames="RID" CssClass="roster-grid" GridLines="None" EmptyDataText="No roster records were found.">
<Columns>
<asp:TemplateField HeaderText="Flight Date">
<ItemTemplate>
<asp:Label ID="lblGridFDate" runat="server"></asp:Label>
</ItemTemplate>
</asp:TemplateField>
<asp:TemplateField HeaderText="Pickup Time">
<ItemTemplate>
<asp:Label ID="lblGridPickupTime" runat="server"></asp:Label>
</ItemTemplate>
</asp:TemplateField>
<asp:TemplateField HeaderText="Flight">
<ItemTemplate>
<asp:Label ID="lblGridFlight" runat="server"></asp:Label>
</ItemTemplate>
</asp:TemplateField>
<asp:TemplateField HeaderText="Crew ID">
<ItemTemplate>
<asp:TextBox ID="txtRosterCID" runat="server" CssClass="roster-cell-input roster-cell-id" Text='<%# Eval("CID") %>' AutoPostBack="false" onfocus="rememberRosterField(this);pauseRosterUpdate();rememberOriginalRosterValue(this);" onblur="resumeRosterUpdate();" onkeydown="return rosterCommitOnEnter(event,this,'CID');" ondblclick="event.cancelBubble=true;if(event.preventDefault){event.preventDefault();}return showCrewCardForControl(this);" title="Double click to open Crew Card"></asp:TextBox>
</ItemTemplate>
</asp:TemplateField>
<asp:BoundField DataField="CEnName" HeaderText="English Name" />
<asp:TemplateField HeaderText="Mobile">
<ItemTemplate>
<asp:Label ID="lblMobile" runat="server" CssClass="mobile-link"></asp:Label>
</ItemTemplate>
</asp:TemplateField>
<asp:BoundField DataField="CArName" HeaderText="Arabic Name" />
<asp:TemplateField HeaderText="Address">
<ItemTemplate>
<asp:Label ID="lblRosterAddress"
runat="server"
CssClass="roster-address-link roster-double-click-action"
Text='<%# Eval("CAdd") %>'
ToolTip="Hover for satellite preview; double-click for full map"
onmouseenter="if(window.tmsV30&&tmsV30.hover&&typeof tmsGpsHoverEnter==='function'){tmsGpsHoverEnter(this);}else{tmsAddressEnter(this);}" onmouseleave="if(window.tmsV30&&tmsV30.hover&&typeof tmsGpsHoverScheduleLeave==='function'){tmsGpsHoverScheduleLeave();}else{tmsAddressLeave();}"
ondblclick="event.cancelBubble=true;if(event.preventDefault){event.preventDefault();}return window.tmsV30&&tmsV30.nav&&typeof gpsCrewOpen==='function'?gpsCrewOpen(this):openCrewLocationFromRosterAddress(this);">
</asp:Label>
</ItemTemplate>
</asp:TemplateField>
<asp:TemplateField HeaderText="GPS Call Time">
<ItemTemplate>
<asp:Label ID="lblGPSCallTime" runat="server" CssClass="call-time"></asp:Label>
</ItemTemplate>
</asp:TemplateField>
<asp:TemplateField HeaderText="Bus">
<ItemTemplate>
<asp:TextBox ID="txtRosterBus" runat="server" Text='<%# Eval("Bus") %>' CssClass="roster-cell-input roster-cell-bus" AutoPostBack="false" onfocus="rememberRosterField(this);pauseRosterUpdate();rememberOriginalRosterValue(this);setRosterKeyboardFocusedRow(this.parentNode.parentNode);this.select();" onblur="return commitRosterExitChange(this,'BUS');" onkeydown="return rosterBusNavigationKeyDown(event,this);" title="Double click for Locator or Call (Control Room/Admin); Transportation Officer opens Locator directly" ondblclick="event.cancelBubble=true;if(event.preventDefault){event.preventDefault();}return openBusActions(this);"></asp:TextBox>
</ItemTemplate>
</asp:TemplateField>
<asp:TemplateField HeaderText="Driver">
<ItemTemplate>
<asp:Label ID="lblRosterDriver" runat="server" CssClass="roster-driver-display roster-double-click-action" Text='<%# Eval("Driver") %>' ToolTip="Double click to show crew for this driver" ondblclick="event.cancelBubble=true;if(event.preventDefault){event.preventDefault();}return openBusCrewSearchForDriver(this);"></asp:Label>
</ItemTemplate>
</asp:TemplateField>
<asp:TemplateField HeaderText="GPS Note">
<ItemTemplate>
<asp:TextBox ID="txtRosterGPSNote" runat="server" CssClass="roster-cell-input roster-cell-note" Text='<%# Eval("GPSNote") %>' AutoPostBack="false" onfocus="rememberRosterField(this);pauseRosterUpdate();" oninput="applyGpsNoteColorFromTextBox(this);if(window.tmsFitGPSNoteToContent){window.tmsFitGPSNoteToContent();}" onkeyup="applyGpsNoteColorFromTextBox(this);if(window.tmsFitGPSNoteToContent){window.tmsFitGPSNoteToContent();}" onpropertychange="applyGpsNoteColorFromTextBox(this);" onchange="applyGpsNoteColorFromTextBox(this);if(window.tmsFitGPSNoteToContent){window.tmsFitGPSNoteToContent();}return saveRosterNoteAsync(this,'GPSNote');" onblur="applyGpsNoteColorFromTextBox(this);scheduleRosterResume();" onkeydown="return rosterEditableKeyDown(event, this);"></asp:TextBox>
</ItemTemplate>
</asp:TemplateField>
<asp:BoundField DataField="Area" HeaderText="Area" />
<asp:BoundField DataField="BrfTime" HeaderText="Briefing Time" />
<asp:TemplateField HeaderText="Arrival Time">
<ItemTemplate>
<asp:TextBox ID="txtRosterArrTime" runat="server"
CssClass="roster-cell-input"
Text='<%# Eval("ArrTime") %>'
AutoPostBack="false"
onfocus="rememberRosterField(this);pauseRosterUpdate();this.select();"
onchange="return saveRosterArrivalAsync(this);"
onblur="scheduleRosterResume();"
onkeydown="return rosterEditableKeyDown(event, this);"
ToolTip="Enter arrival time, for example 09:10"></asp:TextBox>
</ItemTemplate>
</asp:TemplateField>
<asp:TemplateField HeaderText="DM Note">
<ItemTemplate>
<asp:TextBox ID="txtRosterDMNote" runat="server" CssClass="roster-cell-input roster-cell-note" Text='<%# Eval("DMnote") %>' AutoPostBack="false" onfocus="rememberRosterField(this);pauseRosterUpdate();" onchange="return saveRosterNoteAsync(this,'DMnote');" onblur="scheduleRosterResume();" onkeydown="return rosterEditableKeyDown(event, this);"></asp:TextBox>
</ItemTemplate>
</asp:TemplateField>
<asp:TemplateField HeaderText="Late">
<ItemTemplate>
<asp:Label ID="lblRosterLate" runat="server" Text='<%# Eval("late") %>'></asp:Label>
</ItemTemplate>
</asp:TemplateField>
<asp:BoundField DataField="CF" HeaderText="CF" />
<asp:BoundField DataField="RNum" HeaderText="RNum" />
<asp:BoundField DataField="isinsert" HeaderText="Is Insert" />
<asp:BoundField DataField="RID" HeaderText="RID" />
<asp:BoundField DataField="GPSOfficer" HeaderText="GPS Officer" />
<asp:BoundField DataField="DM" HeaderText="DM" />
<asp:BoundField DataField="TransOfficer" HeaderText="Transport Officer" />
<asp:BoundField DataField="DAtee" HeaderText="Database Date" DataFormatString="{0:dd/MM/yyyy HH:mm}" HtmlEncode="False" />
</Columns>
</asp:GridView>
</div>
<div class="tms-grid-scroll tms-dual-right-grid" id="tmsDualRightGrid" aria-label="Second editable roster">
<asp:GridView ID="gvRosterSecond" runat="server" OnRowDataBound="gvRoster_RowDataBound" AutoGenerateColumns="False" DataKeyNames="RID" CssClass="roster-grid" GridLines="None" EmptyDataText="No roster records were found.">
<Columns>
<asp:TemplateField HeaderText="Flight Date">
<ItemTemplate>
<asp:Label ID="lblGridFDate" runat="server"></asp:Label>
</ItemTemplate>
</asp:TemplateField>
<asp:TemplateField HeaderText="Pickup Time">
<ItemTemplate>
<asp:Label ID="lblGridPickupTime" runat="server"></asp:Label>
</ItemTemplate>
</asp:TemplateField>
<asp:TemplateField HeaderText="Flight">
<ItemTemplate>
<asp:Label ID="lblGridFlight" runat="server"></asp:Label>
</ItemTemplate>
</asp:TemplateField>
<asp:TemplateField HeaderText="Crew ID">
<ItemTemplate>
<asp:TextBox ID="txtRosterCID" runat="server" CssClass="roster-cell-input roster-cell-id" Text='<%# Eval("CID") %>' AutoPostBack="false" onfocus="rememberRosterField(this);pauseRosterUpdate();rememberOriginalRosterValue(this);" onblur="resumeRosterUpdate();" onkeydown="return rosterCommitOnEnter(event,this,'CID');" ondblclick="event.cancelBubble=true;if(event.preventDefault){event.preventDefault();}return showCrewCardForControl(this);" title="Double click to open Crew Card"></asp:TextBox>
</ItemTemplate>
</asp:TemplateField>
<asp:BoundField DataField="CEnName" HeaderText="English Name" />
<asp:TemplateField HeaderText="Mobile">
<ItemTemplate>
<asp:Label ID="lblMobile" runat="server" CssClass="mobile-link"></asp:Label>
</ItemTemplate>
</asp:TemplateField>
<asp:BoundField DataField="CArName" HeaderText="Arabic Name" />
<asp:TemplateField HeaderText="Address">
<ItemTemplate>
<asp:Label ID="lblRosterAddress"
runat="server"
CssClass="roster-address-link roster-double-click-action"
Text='<%# Eval("CAdd") %>'
ToolTip="Hover for satellite preview; double-click for full map"
onmouseenter="if(window.tmsV30&&tmsV30.hover&&typeof tmsGpsHoverEnter==='function'){tmsGpsHoverEnter(this);}else{tmsAddressEnter(this);}" onmouseleave="if(window.tmsV30&&tmsV30.hover&&typeof tmsGpsHoverScheduleLeave==='function'){tmsGpsHoverScheduleLeave();}else{tmsAddressLeave();}"
ondblclick="event.cancelBubble=true;if(event.preventDefault){event.preventDefault();}return window.tmsV30&&tmsV30.nav&&typeof gpsCrewOpen==='function'?gpsCrewOpen(this):openCrewLocationFromRosterAddress(this);">
</asp:Label>
</ItemTemplate>
</asp:TemplateField>
<asp:TemplateField HeaderText="GPS Call Time">
<ItemTemplate>
<asp:Label ID="lblGPSCallTime" runat="server" CssClass="call-time"></asp:Label>
</ItemTemplate>
</asp:TemplateField>
<asp:TemplateField HeaderText="Bus">
<ItemTemplate>
<asp:TextBox ID="txtRosterBus" runat="server" Text='<%# Eval("Bus") %>' CssClass="roster-cell-input roster-cell-bus" AutoPostBack="false" onfocus="rememberRosterField(this);pauseRosterUpdate();rememberOriginalRosterValue(this);setRosterKeyboardFocusedRow(this.parentNode.parentNode);this.select();" onblur="return commitRosterExitChange(this,'BUS');" onkeydown="return rosterBusNavigationKeyDown(event,this);" title="Double click for Locator or Call (Control Room/Admin); Transportation Officer opens Locator directly" ondblclick="event.cancelBubble=true;if(event.preventDefault){event.preventDefault();}return openBusActions(this);"></asp:TextBox>
</ItemTemplate>
</asp:TemplateField>
<asp:TemplateField HeaderText="Driver">
<ItemTemplate>
<asp:Label ID="lblRosterDriver" runat="server" CssClass="roster-driver-display roster-double-click-action" Text='<%# Eval("Driver") %>' ToolTip="Double click to show crew for this driver" ondblclick="event.cancelBubble=true;if(event.preventDefault){event.preventDefault();}return openBusCrewSearchForDriver(this);"></asp:Label>
</ItemTemplate>
</asp:TemplateField>
<asp:TemplateField HeaderText="GPS Note">
<ItemTemplate>
<asp:TextBox ID="txtRosterGPSNote" runat="server" CssClass="roster-cell-input roster-cell-note" Text='<%# Eval("GPSNote") %>' AutoPostBack="false" onfocus="rememberRosterField(this);pauseRosterUpdate();" oninput="applyGpsNoteColorFromTextBox(this);if(window.tmsFitGPSNoteToContent){window.tmsFitGPSNoteToContent();}" onkeyup="applyGpsNoteColorFromTextBox(this);if(window.tmsFitGPSNoteToContent){window.tmsFitGPSNoteToContent();}" onpropertychange="applyGpsNoteColorFromTextBox(this);" onchange="applyGpsNoteColorFromTextBox(this);if(window.tmsFitGPSNoteToContent){window.tmsFitGPSNoteToContent();}return saveRosterNoteAsync(this,'GPSNote');" onblur="applyGpsNoteColorFromTextBox(this);scheduleRosterResume();" onkeydown="return rosterEditableKeyDown(event, this);"></asp:TextBox>
</ItemTemplate>
</asp:TemplateField>
<asp:BoundField DataField="Area" HeaderText="Area" />
<asp:BoundField DataField="BrfTime" HeaderText="Briefing Time" />
<asp:TemplateField HeaderText="Arrival Time">
<ItemTemplate>
<asp:TextBox ID="txtRosterArrTime" runat="server"
CssClass="roster-cell-input"
Text='<%# Eval("ArrTime") %>'
AutoPostBack="false"
onfocus="rememberRosterField(this);pauseRosterUpdate();this.select();"
onchange="return saveRosterArrivalAsync(this);"
onblur="scheduleRosterResume();"
onkeydown="return rosterEditableKeyDown(event, this);"
ToolTip="Enter arrival time, for example 09:10"></asp:TextBox>
</ItemTemplate>
</asp:TemplateField>
<asp:TemplateField HeaderText="DM Note">
<ItemTemplate>
<asp:TextBox ID="txtRosterDMNote" runat="server" CssClass="roster-cell-input roster-cell-note" Text='<%# Eval("DMnote") %>' AutoPostBack="false" onfocus="rememberRosterField(this);pauseRosterUpdate();" onchange="return saveRosterNoteAsync(this,'DMnote');" onblur="scheduleRosterResume();" onkeydown="return rosterEditableKeyDown(event, this);"></asp:TextBox>
</ItemTemplate>
</asp:TemplateField>
<asp:TemplateField HeaderText="Late">
<ItemTemplate>
<asp:Label ID="lblRosterLate" runat="server" Text='<%# Eval("late") %>'></asp:Label>
</ItemTemplate>
</asp:TemplateField>
<asp:BoundField DataField="CF" HeaderText="CF" />
<asp:BoundField DataField="RNum" HeaderText="RNum" />
<asp:BoundField DataField="isinsert" HeaderText="Is Insert" />
<asp:BoundField DataField="RID" HeaderText="RID" />
<asp:BoundField DataField="GPSOfficer" HeaderText="GPS Officer" />
<asp:BoundField DataField="DM" HeaderText="DM" />
<asp:BoundField DataField="TransOfficer" HeaderText="Transport Officer" />
<asp:BoundField DataField="DAtee" HeaderText="Database Date" DataFormatString="{0:dd/MM/yyyy HH:mm}" HtmlEncode="False" />
</Columns>
</asp:GridView>
</div>
</div>
</ContentTemplate>
<Triggers>
<asp:AsyncPostBackTrigger ControlID="btnLoadSecondRoster" EventName="Click" />
<asp:AsyncPostBackTrigger ControlID="tmrRosterRefresh" EventName="Tick" />
<asp:AsyncPostBackTrigger ControlID="btnRefreshRoster" EventName="Click" />
<asp:AsyncPostBackTrigger ControlID="btnManualRefresh" EventName="Click" />
<asp:AsyncPostBackTrigger ControlID="btnLoadDate" EventName="Click" />
<asp:PostBackTrigger ControlID="btnUploadRoster" />
</Triggers>
</asp:UpdatePanel>
<!-- Operations notices: hidden server data remains inside the existing UpdatePanel. -->
<!-- The visible bar is outside the UpdatePanel to prevent flicker and ticker restarts during 30-second refreshes. -->
<asp:UpdatePanel ID="updEvents" runat="server" UpdateMode="Conditional" ChildrenAsTriggers="false">
<ContentTemplate>
<asp:Label ID="lblTodayEvents" runat="server" CssClass="tms-event-data-source"
    Text="No events have been added for today."></asp:Label>
</ContentTemplate>
</asp:UpdatePanel>
<% If V30Gps("SpeedAlarmAccess") Then %>
<div id="tmsFleetAlarmBar" role="region" aria-label="Fleet overspeed alarms"></div>
<% End If %>
<div id="tmsNewsBar" class="tms-operations-bar" role="region" aria-label="Operations notices">
    <div class="tms-operations-brand">
        <svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 10v4a2 2 0 0 0 2 2h3l2 4h3l-3-7V9l3-5h-3L8 8H5a2 2 0 0 0-2 2Z"/><path d="M15 8a5 5 0 0 1 0 8M18 5a9 9 0 0 1 0 14"/></svg>
        <span>OPERATIONS NOTICES</span>
    </div>
    <span id="tmsEventSeverity" class="tms-event-level info">INFO</span>
    <button type="button" id="tmsEventCurrent" class="tms-event-message-button" onclick="return tmsToggleEventPanel();" title="Show all operations notices"><span id="tmsEventMessage">Loading notices...</span></button>
    <span id="tmsEventDate" class="tms-event-date"></span>
    <span id="tmsEventPosition" class="tms-event-count">0 / 0</span>
    <div class="tms-event-actions">
        <button type="button" id="tmsEventPrevious" class="tms-event-icon-button" onclick="return tmsChangeEvent(-1);" title="Previous notice" aria-label="Previous notice">&#10094;</button>
        <button type="button" id="tmsEventNext" class="tms-event-icon-button" onclick="return tmsChangeEvent(1);" title="Next notice" aria-label="Next notice">&#10095;</button>
<% If V30Gps("SpeedAlarmAccess") OrElse V30Gps("SpeedAlarmLogAccess") OrElse V30Gps("SpeedAlarmSettingsAccess") Then %>
<% If V30Gps("SpeedAlarmLogAccess") Then %>
<button type="button" id="tmsFleetLog" class="tms-event-icon-button" title="Speed Alarm Log" aria-label="Speed Alarm Log">&#9873; 0</button>
<% End If %>
<% If V30Gps("SpeedAlarmSettingsAccess") Then %>
<button type="button" id="tmsFleetLimitSetup" class="tms-event-icon-button" title="Fleet and individual bus alarm settings" aria-label="Fleet and individual bus alarm settings">&#9881;</button>
<% End If %>
<% If V30Gps("SpeedAlarmAccess") Then %>
<button type="button" id="tmsFleetSoundSetup" class="tms-event-icon-button" title="Enable fleet alarm sound" aria-label="Enable fleet alarm sound">&#128264;</button>
<% End If %>
<% End If %>
        <button type="button" id="tmsEventExpand" class="tms-event-icon-button" onclick="return tmsToggleEventPanel();" title="Show all notices" aria-label="Show all notices" aria-expanded="false" aria-controls="tmsEventPanel">&#9650;</button>
        <button type="button" id="tmsEventMinimize" class="tms-event-icon-button" onclick="return tmsMinimizeEventBar();" title="Minimize notices" aria-label="Minimize notices">&#8722;</button>
    </div>
</div>
<button type="button" id="tmsEventRestore" class="tms-event-restore" style="display:none;" onclick="return tmsRestoreEventBar();" title="Restore operations notices" aria-label="Restore operations notices">
    <span aria-hidden="true">&#128227;</span><span id="tmsEventRestoreCount" class="tms-event-restore-count">0</span>
</button>
<div id="tmsEventPanel" class="tms-event-panel" style="display:none;" role="dialog" aria-label="Operations events and notes" aria-modal="false">
    <div class="tms-event-panel-header">
        <div><strong>Operations Events &amp; Notes</strong><div id="tmsEventPanelDate" class="tms-event-panel-subtitle">Current event feed</div></div>
        <button type="button" class="tms-event-panel-close" onclick="return tmsToggleEventPanel(false);" title="Close" aria-label="Close notices">&#10005;</button>
    </div>
    <div id="tmsEventItems" class="tms-event-panel-items"></div>
    <div id="tmsEventNavigationFeedback" class="tms-event-navigation-feedback" style="display:none;" role="status" aria-live="polite"></div>
    <div class="tms-event-panel-footer">
        <span id="tmsEventCheckedAt">Loaded from TMS events</span>
        <button type="button" id="tmsEventOpenNote" class="tms-event-note-link" style="display:none;" onclick="return tmsOpenEventsNotePage();">Open Note Page &#8250;</button>
    </div>
</div>
<!-- Insert multiple crew popup. -->
<div id="insertCrewOverlay" class="insert-popup-overlay"></div>
<asp:UpdatePanel ID="updInsertCrew" runat="server" UpdateMode="Conditional">
<ContentTemplate>
<asp:Button ID="btnOpenInsertCrew" runat="server" Text="" Style="display:none;" UseSubmitBehavior="false"></asp:Button>
<asp:Panel ID="pnlInsertCrew" runat="server" CssClass="insert-popup-window" Style="display:none;">
<div class="insert-popup-header">
Insert Crew into the Same Flight
<input type="button" value="X" class="insert-popup-close" onclick="return closeInsertCrewPopup();" />
</div>
<div class="insert-popup-body">
<asp:HiddenField ID="hfInsertSourceRID" runat="server" />
<div class="insert-popup-row">
<span class="insert-popup-label">Flight:</span>
<asp:Label ID="lblInsertFlight" runat="server" CssClass="insert-popup-value"></asp:Label>
</div>
<div class="insert-popup-row">
<span class="insert-popup-label">Pickup Time:</span>
<asp:Label ID="lblInsertPickupTime" runat="server" CssClass="insert-popup-value"></asp:Label>
</div>
<div class="insert-popup-row">
<span class="insert-popup-label">Crew ID:</span>
<asp:TextBox ID="txtInsertCrewID" runat="server" CssClass="insert-id-textbox" Width="300px" placeholder="Example: 12345, 23456, 34567" onkeydown="return insertCrewIDKeyDown(event);"></asp:TextBox>
<asp:Button ID="btnSearchInsertCrew" runat="server" Text="Add" CssClass="insert-popup-button" UseSubmitBehavior="false"></asp:Button>
</div>
<asp:Label ID="lblInsertMessage" runat="server" CssClass="insert-popup-message"></asp:Label>
<asp:Panel ID="pnlInsertSwitchHistory" runat="server" CssClass="insert-switch-box" Visible="false">
<div class="insert-switch-title">Previous duties found for this crew member</div>
<asp:Literal ID="litInsertSwitchHistory" runat="server"></asp:Literal>
<div style="margin-top:12px;text-align:right;">
<asp:Button ID="btnConfirmInsertSwitch" runat="server" Text="Confirm Switch" CssClass="insert-popup-button" UseSubmitBehavior="false"></asp:Button>
<asp:Button ID="btnCancelInsertSwitch" runat="server" Text="Cancel" CssClass="insert-popup-button" UseSubmitBehavior="false"></asp:Button>
</div>
</asp:Panel>
<asp:Panel ID="pnlInsertCrewPreview" runat="server">
<asp:GridView ID="gvInsertCrewPreview" runat="server" AutoGenerateColumns="False" CssClass="insert-preview-grid" DataKeyNames="CrewID" EmptyDataText="No crew members selected.">
<Columns>
<asp:BoundField DataField="CrewID" HeaderText="ID" />
<asp:BoundField DataField="CrewName" HeaderText="Name" />
<asp:BoundField DataField="CrewAddress" HeaderText="Address" />
<asp:BoundField DataField="CrewMobile" HeaderText="Mobile" />
<asp:BoundField DataField="CrewArea" HeaderText="Area" />
<asp:TemplateField HeaderText="Extra Crew">
<ItemTemplate>
<asp:CheckBox ID="chkPreviewExtraCrew" runat="server" Checked='<%# Convert.ToBoolean(Eval("IsExtraCrew")) %>' />
</ItemTemplate>
</asp:TemplateField>
<asp:TemplateField HeaderText="Remove">
<ItemTemplate>
<asp:LinkButton ID="btnRemovePreviewCrew" runat="server" Text="Remove" CommandName="RemoveCrew" CommandArgument='<%# Eval("CrewID") %>' CausesValidation="false"></asp:LinkButton>
</ItemTemplate>
</asp:TemplateField>
</Columns>
</asp:GridView>
</asp:Panel>
<asp:Panel ID="pnlInsertNormalActions" runat="server">
<div style="margin-top:18px;text-align:right;">
<asp:Button ID="btnInsertCrew" runat="server" Text="Insert All" CssClass="insert-popup-button" UseSubmitBehavior="false"></asp:Button>
<input type="button" value="Cancel" class="insert-popup-button" onclick="return closeInsertCrewPopup();" />
</div>
</asp:Panel>
</div>
</asp:Panel>
</ContentTemplate>
<Triggers>
<asp:AsyncPostBackTrigger ControlID="btnOpenInsertCrew" EventName="Click" />
<asp:AsyncPostBackTrigger ControlID="btnSearchInsertCrew" EventName="Click" />
<asp:AsyncPostBackTrigger ControlID="btnConfirmInsertSwitch" EventName="Click" />
<asp:AsyncPostBackTrigger ControlID="btnCancelInsertSwitch" EventName="Click" />
<asp:AsyncPostBackTrigger ControlID="btnInsertCrew" EventName="Click" />
</Triggers>
</asp:UpdatePanel>
<!-- Add Flight popup. -->
<asp:UpdatePanel ID="updAddFlight" runat="server" UpdateMode="Conditional">
<ContentTemplate>
<asp:Panel ID="pnlAddFlightOverlay" runat="server" CssClass="insert-popup-overlay" Style="display:none;"></asp:Panel>
<asp:Button ID="btnOpenAddFlight" runat="server" Text="" Style="display:none;" UseSubmitBehavior="false"></asp:Button>
<asp:Panel ID="pnlAddFlight" runat="server" CssClass="flight-popup-window" Style="display:none;">
<div class="insert-popup-header">
Add Flight
<input type="button" value="X" class="insert-popup-close" onclick="return closeAddFlightPopup();" />
</div>
<div class="insert-popup-body">
<div class="insert-popup-row">
<span class="insert-popup-label">Flight Date:</span>
<asp:TextBox ID="txtAddFlightDate" runat="server" CssClass="flight-popup-textbox" autocomplete="off"></asp:TextBox>
<span class="insert-popup-label" style="margin-left:20px;">Pickup Time:</span>
<asp:TextBox ID="txtAddFlightPickupTime" runat="server" CssClass="flight-popup-textbox" placeholder="HH:mm" autocomplete="off"></asp:TextBox>
</div>
<div class="insert-popup-row">
<span class="insert-popup-label">Flight:</span>
<asp:TextBox ID="txtAddFlightName" runat="server" CssClass="flight-popup-textbox flight-popup-wide"></asp:TextBox>
</div>
<div class="insert-popup-row">
<span class="insert-popup-label">Crew ID:</span>
<asp:TextBox ID="txtAddFlightCrewID" runat="server" CssClass="insert-id-textbox" Width="300px" placeholder="Example: 12345, 23456, 34567" onkeydown="return addFlightCrewIDKeyDown(event);"></asp:TextBox>
<asp:Button ID="btnAddFlightCrew" runat="server" Text="Add Crew" CssClass="insert-popup-button" UseSubmitBehavior="false"></asp:Button>
<span style="margin-left:8px;color:#666666;font-size:11px;">Separate multiple Crew IDs with commas.</span>
</div>
<asp:Label ID="lblAddFlightMessage" runat="server" CssClass="insert-popup-message"></asp:Label>
<asp:GridView ID="gvAddFlightCrew" runat="server" AutoGenerateColumns="False"
CssClass="flight-popup-grid" DataKeyNames="CrewID" EmptyDataText="No crew members selected.">
<Columns>
<asp:BoundField DataField="CrewID" HeaderText="ID" />
<asp:BoundField DataField="CrewMobile" HeaderText="Phone" />
<asp:BoundField DataField="CrewName" HeaderText="Name" />
<asp:BoundField DataField="CrewAddress" HeaderText="Address" />
<asp:BoundField DataField="CrewArea" HeaderText="Area" />
<asp:TemplateField HeaderText="Remove">
<ItemTemplate>
<asp:LinkButton ID="btnRemoveAddFlightCrew" runat="server" Text="Remove"
CommandName="RemoveCrew" CommandArgument='<%# Eval("CrewID") %>'
CausesValidation="false"></asp:LinkButton>
</ItemTemplate>
</asp:TemplateField>
</Columns>
</asp:GridView>
<div class="flight-popup-actions">
<asp:Button ID="btnSaveAddFlight" runat="server" Text="OK" CssClass="insert-popup-button" UseSubmitBehavior="false"></asp:Button>
<input type="button" value="Cancel" class="insert-popup-button" onclick="return closeAddFlightPopup();" />
</div>
</div>
</asp:Panel>
</ContentTemplate>
<Triggers>
<asp:AsyncPostBackTrigger ControlID="btnOpenAddFlight" EventName="Click" />
<asp:AsyncPostBackTrigger ControlID="btnAddFlightCrew" EventName="Click" />
<asp:AsyncPostBackTrigger ControlID="btnSaveAddFlight" EventName="Click" />
</Triggers>
</asp:UpdatePanel>
<!-- Edit Flight popup. -->
<asp:UpdatePanel ID="updEditFlight" runat="server" UpdateMode="Conditional">
<ContentTemplate>
<asp:Panel ID="pnlEditFlightOverlay" runat="server" CssClass="insert-popup-overlay" Style="display:none;"></asp:Panel>
<asp:Button ID="btnOpenEditFlight" runat="server" Text="" Style="display:none;" UseSubmitBehavior="false"></asp:Button>
<asp:HiddenField ID="hfEditFlightRID" runat="server" />
<asp:HiddenField ID="hfEditOriginalFDate" runat="server" />
<asp:HiddenField ID="hfEditOriginalPickupTime" runat="server" />
<asp:HiddenField ID="hfEditOriginalFlight" runat="server" />
<asp:HiddenField ID="hfEditOriginalDAtee" runat="server" />
<asp:Panel ID="pnlEditFlight" runat="server" CssClass="flight-popup-window" Style="display:none;">
<div class="insert-popup-header">
Edit Flight
<input type="button" value="X" class="insert-popup-close" onclick="return closeEditFlightPopup();" />
</div>
<div class="insert-popup-body">
<asp:Label ID="lblEditFlightMessage" runat="server" CssClass="insert-popup-message"></asp:Label>
<asp:GridView ID="gvEditFlightCrew" runat="server" AutoGenerateColumns="False"
CssClass="flight-popup-grid" EmptyDataText="No crew records were found.">
<Columns>
<asp:BoundField DataField="CID" HeaderText="ID" />
<asp:BoundField DataField="CMobile" HeaderText="Phone" />
<asp:BoundField DataField="CArName" HeaderText="Name" />
<asp:BoundField DataField="CAdd" HeaderText="Address" />
<asp:BoundField DataField="RID" HeaderText="RID" />
</Columns>
</asp:GridView>
<div class="insert-popup-row" style="margin-top:16px;">
<span class="insert-popup-label">Date:</span>
<asp:TextBox ID="txtEditFlightDate" runat="server" CssClass="flight-popup-textbox" autocomplete="off"></asp:TextBox>
<span class="insert-popup-label" style="margin-left:20px;">Pickup Time:</span>
<asp:TextBox ID="txtEditFlightPickupTime" runat="server" CssClass="flight-popup-textbox" placeholder="HH:mm" autocomplete="off"></asp:TextBox>
</div>
<div class="insert-popup-row">
<span class="insert-popup-label">Dep. Time:</span>
<asp:TextBox ID="txtEditDepartureTime" runat="server" CssClass="flight-popup-textbox" placeholder="HH:mm" autocomplete="off"></asp:TextBox>
<span class="insert-popup-label" style="margin-left:20px;">Flight:</span>
<asp:TextBox ID="txtEditFlightName" runat="server" CssClass="flight-popup-textbox flight-popup-wide"></asp:TextBox>
</div>
<div class="flight-popup-actions">
<asp:Button ID="btnSaveEditFlight" runat="server" Text="OK" CssClass="insert-popup-button" UseSubmitBehavior="false"></asp:Button>
<input type="button" value="Cancel" class="insert-popup-button" onclick="return closeEditFlightPopup();" />
</div>
</div>
</asp:Panel>
</ContentTemplate>
<Triggers>
<asp:AsyncPostBackTrigger ControlID="btnOpenEditFlight" EventName="Click" />
<asp:AsyncPostBackTrigger ControlID="btnSaveEditFlight" EventName="Click" />
</Triggers>
</asp:UpdatePanel>
<!-- Modern crew actions: all existing command IDs and permission checks are preserved. -->
<div id="rosterContextMenu" class="roster-context-menu tms-crew-context-modern" role="menu" aria-label="Crew actions" oncontextmenu="return false;">
  <div class="tms-ctx-header">
    <span class="tms-ctx-header-icon"><svg class="tms-ctx-icon" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="8" r="4"/><path d="M4 21a8 8 0 0 1 16 0"/></svg></span>
    <span class="tms-ctx-header-info"><strong>Crew Actions</strong><small id="tmsCtxRecordLabel">Selected roster record</small></span>
    <button type="button" class="tms-ctx-close" aria-label="Close crew actions" title="Close" onclick="hideRosterContextMenu(true);return false;"><svg class="tms-ctx-icon" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M18 6 6 18M6 6l12 12"/></svg></button>
  </div>
  <div class="tms-ctx-menu-body">
    <div class="tms-ctx-section-label">CREW TRANSPORTATION</div>
<button type="button" class="roster-context-normal-item tms-ctx-action tms-ctx-alone" onclick="return executeRosterCommand('ALONE');" title="Mark as Alone without selecting a contact method"><svg class="tms-ctx-icon" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M17 21v-2a4 4 0 0 0-4-4H7a4 4 0 0 0-4 4v2"/><circle cx="10" cy="7" r="4"/><path d="m16 11 2 2 4-4"/></svg><span class="tms-ctx-action-text">Alone</span></button>
<div class="roster-context-holder tms-ctx-holder">
<button type="button" class="roster-context-menu-item tms-ctx-action tms-ctx-parent" aria-haspopup="true" title="Choose pickup or drop-off" onclick="return false;"><svg class="tms-ctx-icon" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M21 11.5a8.38 8.38 0 0 1-.9 3.8 8.5 8.5 0 0 1-7.6 4.7 8.38 8.38 0 0 1-3.8-.9L3 21l1.9-5.7a8.38 8.38 0 0 1-.9-3.8 8.5 8.5 0 0 1 4.7-7.6 8.38 8.38 0 0 1 3.8-.9h.5a8.48 8.48 0 0 1 8 8v.5z"/></svg><span class="tms-ctx-action-text">Alone by SMS</span><span class="tms-ctx-chevron"><svg class="tms-ctx-icon" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="m9 18 6-6-6-6"/></svg></span></button>
<div class="roster-context-level tms-ctx-flyout" role="menu" aria-label="Alone by SMS">
<div class="tms-ctx-flyout-heading">Alone by SMS</div>
<button type="button" class="roster-context-menu-item tms-ctx-subitem" onclick="return executeRosterCommand('ALONE_SMS_BOTH');">Pickup &amp; Drop-off</button>
<button type="button" class="roster-context-menu-item tms-ctx-subitem" onclick="return executeRosterCommand('ALONE_SMS_DROPOFF');">Drop-off only</button>
<button type="button" class="roster-context-menu-item tms-ctx-subitem" onclick="return executeRosterCommand('ALONE_SMS_PICKUP');">Pickup only</button>
</div>
</div>
<div class="roster-context-holder tms-ctx-holder">
<button type="button" class="roster-context-menu-item tms-ctx-action tms-ctx-parent" aria-haspopup="true" title="Choose pickup or drop-off" onclick="return false;"><svg class="tms-ctx-icon" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M22 16.9v3a2 2 0 0 1-2.2 2 19.7 19.7 0 0 1-8.6-3.1 19.4 19.4 0 0 1-6-6A19.7 19.7 0 0 1 2.1 4.2 2 2 0 0 1 4.1 2h3a2 2 0 0 1 2 1.7c.1 1 .4 2 .7 2.9a2 2 0 0 1-.5 2.1L8.1 10a16 16 0 0 0 6 6l1.3-1.2a2 2 0 0 1 2.1-.5c.9.3 1.9.6 2.9.7a2 2 0 0 1 1.6 1.9z"/></svg><span class="tms-ctx-action-text">Alone by Call</span><span class="tms-ctx-chevron"><svg class="tms-ctx-icon" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="m9 18 6-6-6-6"/></svg></span></button>
<div class="roster-context-level tms-ctx-flyout" role="menu" aria-label="Alone by Call">
<div class="tms-ctx-flyout-heading">Alone by Call</div>
<button type="button" class="roster-context-menu-item tms-ctx-subitem" onclick="return executeRosterCommand('ALONE_CALL_BOTH');">Pickup &amp; Drop-off</button>
<button type="button" class="roster-context-menu-item tms-ctx-subitem" onclick="return executeRosterCommand('ALONE_CALL_DROPOFF');">Drop-off only</button>
<button type="button" class="roster-context-menu-item tms-ctx-subitem" onclick="return executeRosterCommand('ALONE_CALL_PICKUP');">Pickup only</button>
</div>
</div>
<div class="roster-context-holder tms-ctx-holder">
<button type="button" class="roster-context-menu-item tms-ctx-action tms-ctx-parent" aria-haspopup="true" title="Choose pickup or drop-off" onclick="return false;"><svg class="tms-ctx-icon" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="2" y="4" width="20" height="16" rx="2"/><path d="m22 7-10 6L2 7"/></svg><span class="tms-ctx-action-text">Alone by Email</span><span class="tms-ctx-chevron"><svg class="tms-ctx-icon" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="m9 18 6-6-6-6"/></svg></span></button>
<div class="roster-context-level tms-ctx-flyout" role="menu" aria-label="Alone by Email">
<div class="tms-ctx-flyout-heading">Alone by Email</div>
<button type="button" class="roster-context-menu-item tms-ctx-subitem" onclick="return executeRosterCommand('ALONE_EMAIL_BOTH');">Pickup &amp; Drop-off</button>
<button type="button" class="roster-context-menu-item tms-ctx-subitem" onclick="return executeRosterCommand('ALONE_EMAIL_DROPOFF');">Drop-off only</button>
<button type="button" class="roster-context-menu-item tms-ctx-subitem" onclick="return executeRosterCommand('ALONE_EMAIL_PICKUP');">Pickup only</button>
</div>
</div>
    <div class="tms-ctx-divider"></div>
    <div class="tms-ctx-section-label">ROSTER ACTIONS</div>
<button type="button" class="roster-context-normal-item tms-ctx-action " onclick="return executeRosterCommand('ADD_FLIGHT');"><svg class="tms-ctx-icon" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M17 21v-8l-5-3V2.7a1.3 1.3 0 0 0-2.6 0V10l-5 3v8l6.3-2 6.3 2z" transform="translate(1,0)"/></svg><span class="tms-ctx-action-text">Add Flight</span></button>
<button type="button" class="roster-context-normal-item tms-ctx-action " onclick="return executeRosterCommand('INSERT');"><svg class="tms-ctx-icon" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="4" y="4" width="16" height="16" rx="3"/><path d="M12 8v8m-4-4h8"/></svg><span class="tms-ctx-action-text">Insert Crew</span></button>
<button type="button" class="roster-context-normal-item tms-ctx-action " onclick="return executeRosterCommand('SWITCHED');"><svg class="tms-ctx-icon" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M7 7h14m-4-4 4 4-4 4M17 17H3m4-4-4 4 4 4"/></svg><span class="tms-ctx-action-text">Switched</span></button>
<button type="button" class="roster-context-normal-item tms-ctx-action " onclick="return executeRosterCommand('NO_SHOW');"><svg class="tms-ctx-icon" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="12" r="9"/><path d="M8 8l8 8m0-8-8 8"/></svg><span class="tms-ctx-action-text">No Show</span></button>
<button type="button" class="roster-context-normal-item tms-ctx-action " onclick="return executeRosterCommand('CANCEL_ON_CALL');"><svg class="tms-ctx-icon" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M21 7V3m0 0h-4m4 0-4.5 4.5M3 12a9 9 0 1 0 3.3-7"/><path d="M9 12h6"/></svg><span class="tms-ctx-action-text">Cancel on Call</span></button>
    <div class="tms-ctx-divider"></div>
<button type="button" class="roster-context-normal-item tms-ctx-action tms-ctx-delete" onclick="return executeRosterCommand('DELETE');"><svg class="tms-ctx-icon" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 6h18m-2 0-.8 14H5.8L5 6m3 0V4h8v2M10 10v7m4-7v7"/></svg><span class="tms-ctx-action-text">Delete</span></button>
    <% If CanPermanentDeleteRosterRows Then %>
<button type="button" class="roster-context-normal-item tms-ctx-action roster-context-permanent-delete tms-ctx-danger" onclick="return executeRosterCommand('DELETE_PERMANENT');"><svg class="tms-ctx-icon" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="4" y="10" width="16" height="11" rx="2"/><path d="M8 10V7a4 4 0 0 1 8 0v3"/></svg><span class="tms-ctx-action-text">Delete Permanently</span></button>
    <% End If %>
  </div>
</div>
<!-- Additional row actions remain available through keyboard-safe hidden commands. -->
<div id="rosterSecondaryActions" style="display:none;">
<button type="button" onclick="return executeRosterCommand('DELETE');">Delete</button>
<button type="button" onclick="return executeRosterCommand('SWITCHED');">Switched</button>
<button type="button" onclick="return executeRosterCommand('NO_SHOW');">NO SHOW</button>
<button type="button" onclick="return executeRosterCommand('CANCEL_ON_CALL');">CANCEL ON CALL</button>
</div>
<div id="refreshOverlay" class="refresh-overlay">Updating roster...</div>
<!-- Hidden controls used by JavaScript and the code-behind. -->
<!-- Hidden controls used by crew email and bus locator double-click actions. -->
<asp:HiddenField ID="hfLocatorBusNumber" runat="server" />
<asp:Button ID="btnOpenBusLocator" runat="server" Text="" Style="display:none;" UseSubmitBehavior="false"></asp:Button>
<asp:HiddenField ID="hfContextRID" runat="server" />
<asp:HiddenField ID="hfContextCommand" runat="server" />
<asp:HiddenField ID="hfContextValue" runat="server" />
<asp:HiddenField ID="hfRosterEditing" runat="server" Value="0" />
<asp:Button ID="btnContextCommand" runat="server" Text="" Style="display:none;" UseSubmitBehavior="false"></asp:Button>
</div>
<!-- End of tabRoster -->
<% If V30Grant("CityTerminalShuttleAccess") Then %>
<div id="tabCityTerminalShuttle" class="main-tab-page" data-page-url="CityTerminalShuttle.aspx">
<div class="tab-loading-message">Loading City Terminal Shuttle...</div>
</div>
<% End If %>
<% If CanViewCityTerminalRegistration Then %>
<div id="tabCityTerminalRegistration"
class="main-tab-page"
data-page-url="CityTerminalRegistration.aspx">
<div class="tab-loading-message">Loading City Terminal registrations...</div>
</div>
<% End If %>
<% If TmsSmartCrewPlannerAccess.IsAllowed(System.Web.HttpContext.Current) Then %>
<div id="tabSmartCrewPlanner"
class="main-tab-page"
data-page-url="SmartCrewPlanner.aspx">
<div class="tab-loading-message">Loading Smart Crew Planner...</div>
</div>
<% End If %>
<!-- =====================================================
EXTERNAL TAB PAGES
These exact page URLs must be preserved in future updates.
Each page is loaded only once when its tab is first opened.
===================================================== -->
<% If Session("per") IsNot Nothing AndAlso
(Convert.ToString(Session("per")) = "3" OrElse
Convert.ToString(Session("per")) = "5") Then %>
<div id="tabReport"
class="main-tab-page report-main-page">
<div class="report-subtabs-bar">
<input type="button"
id="btnReportPage"
class="report-subtab-button active"
value="Reports"
onclick="return showReportSubTab('reportPageReports', this);" />
<% If CanViewSqlDataTool Then %>
<input type="button"
id="btnReportSqlDataTool"
class="report-subtab-button"
value="SQL Data Tool"
onclick="return showReportSubTab('reportPageSqlDataTool', this);" />
<% End If %>
</div>
<div id="reportPageReports"
class="report-subtab-page active"
data-page-url="Reportes.aspx">
<div class="tab-loading-message">
Loading Reports...
</div>
</div>
<% If CanViewSqlDataTool Then %>
<div id="reportPageSqlDataTool"
class="report-subtab-page"
data-page-url="SQLDataTool.aspx">
<div class="tab-loading-message">
Loading SQL Data Tool...
</div>
</div>
<% End If %>
</div>
<% End If %>
<% If V30Grant("CrewModificationAccess") OrElse V30Grant("BusDriverManagementAccess") Then %>
<div id="tabCrewModification" class="main-tab-page report-main-page">
<div id="v32ManagementShell" class="v32-management-shell">
<aside class="v32-side-menu" aria-label="Management sections">
<div class="v32-menu-header"><button type="button" class="v32-menu-toggle" aria-label="Toggle management menu" aria-expanded="true" onclick="return toggleV32ManagementMenu(this);">&#9776;</button><span class="v32-menu-heading">Crew, Bus &amp; Driver</span></div>
<div class="v32-menu-body">
<% If V30Grant("CrewModificationAccess") Then %>
<div id="v32CrewGroup" class="v32-tree-group open">
<button type="button" class="v32-tree-parent" id="v32CrewParent" aria-expanded="true" onclick="return toggleV32CrewGroup(this);"><span class="v32-tree-icon">&#9776;</span><span class="v32-tree-label">Crew</span></button>
<div class="v32-tree-children">
<button type="button" class="v32-tree-child" data-management-page="managementCrew" data-crew-view="crewSearchView" onclick="return showManagementSubTab(this);">Search &amp; Change</button>
<button type="button" class="v32-tree-child" data-management-page="managementCrew" data-crew-view="crewAddView" onclick="return showManagementSubTab(this);">Add New</button>
</div></div>
<% End If %>
<% If V30Grant("BusDriverManagementAccess") Then %>
<div class="v32-tree-group"><button type="button" class="v32-tree-parent" data-management-page="managementFleet" onclick="return showManagementSubTab(this);"><span class="v32-tree-icon">&#9635;</span><span class="v32-tree-label">Bus &amp; Driver</span></button></div>
<% End If %>
</div></aside>
<section class="v32-content-area">
<% If V30Grant("CrewModificationAccess") Then %>
<div id="managementCrew" class="v32-management-page" data-page-url="CrewModification.aspx"><div class="tab-loading-message">Loading Crew Modification...</div></div>
<% End If %>
<% If V30Grant("BusDriverManagementAccess") Then %>
<div id="managementFleet" class="v32-management-page" data-page-url="DriverBusManagement.aspx"><div class="tab-loading-message">Loading Bus &amp; Driver Management...</div></div>
<% End If %>
</section></div></div>
<% End If %>
<div id="tabBusDriver"
class="main-tab-page"
data-page-url="LinkBusToDriver.aspx">
<div class="tab-loading-message">
Loading Bus &amp; Driver...
</div>
</div>
<div id="tabAnnouncements" class="main-tab-page" data-page-url="announcements.aspx"><div class="tab-loading-message">Loading announcements...</div></div>
<div id="tabCabinCrewArrival" class="main-tab-page" data-page-url="CabinCrewArrival.aspx"><div class="tab-loading-message">Loading Cabin Crew Arrival...</div></div>
<div id="tabArrivals"
class="main-tab-page"
data-page-url="ArrivalSchedule.aspx">
<div class="tab-loading-message">
Loading Arrivals...
</div>
</div>
<% If Session("per") IsNot Nothing AndAlso
(Convert.ToString(Session("per")) = "2" OrElse
Convert.ToString(Session("per")) = "3" OrElse
Convert.ToString(Session("per")) = "5") Then %>
<div id="tabNote"
class="main-tab-page"
data-page-url="Default2.aspx">
<div class="tab-loading-message">
Loading Note...
</div>
</div>
<% End If %>
<div id="tabOrders"
class="main-tab-page"
data-page-url="MovementOrder.aspx">
<div class="tab-loading-message">
Loading Orders...
</div>
</div>
<% If Session("per") IsNot Nothing AndAlso
(Convert.ToString(Session("per")) = "2" OrElse
Convert.ToString(Session("per")) = "3" OrElse
Convert.ToString(Session("per")) = "5") Then %>
<div id="tabCreateRoster"
class="main-tab-page"
data-page-url="rosterwebAPP.aspx">
<div class="tab-loading-message">
Loading Create Roster...
</div>
</div>
<% End If %>
<div id="tabTransportationSchedule"
class="main-tab-page"
data-page-url="TransportationSchedule.aspx">
<div class="tab-loading-message">
Loading Transportation Staff Schedule...
</div>
</div>
<% If Session("per") IsNot Nothing AndAlso Convert.ToString(Session("per")) = "3" Then %>
<div id="tabTransportationRoster"
class="main-tab-page"
data-page-url="TransportationRoster.aspx">
<div class="tab-loading-message">
Loading Transportation Staff Roster...
</div>
</div>
<div id="tabUserManagement"
class="main-tab-page"
data-page-url="UserManagement.aspx">
<div class="tab-loading-message">
Loading User Management...
</div>
</div>
<% End If %>
<!-- Call follow-up timing selector. Saves only the selected number to GPSNote. -->
<div id="callTimingPopup" class="call-timing-popup" style="display:none;">
<div class="call-timing-title">
Call Follow-up
<button type="button" class="call-timing-close" onclick="return closeCallTimingPopup();">&#10005;</button>
</div>
<div class="call-timing-subtitle">Select minutes to save in GPS Note:</div>
<div id="callTimingButtons" class="call-timing-buttons"></div>
</div>
<!-- Non-blocking overdue crew warning. -->
<div id="uncalledCrewPopup" class="uncalled-popup" style="display:none;">
<div class="uncalled-popup-title">&#9888; Crew Call Alert</div>
<div id="uncalledCrewPopupText" class="uncalled-popup-text"></div>
<div class="uncalled-popup-actions">
<button type="button" onclick="return goToUncalledCrew();">Go to Crew</button>
<button type="button" onclick="return dismissUncalledCrewPopup();">Dismiss</button>
</div>
</div>
<!-- Pickup email recipient selection popup -->
<div id="pickupEmailPopup" class="pickup-email-popup" style="display:none;">
<div class="pickup-email-title">
Pickup Notification Email
<button type="button" class="pickup-email-close" onclick="return closePickupEmailPopup();">&#10005;</button>
</div>
<div class="pickup-email-body">
<div class="pickup-email-line">
<strong>To:</strong>
<span id="pickupEmailToText"></span>
</div>
<div class="pickup-email-cc-title">CC Recipients</div>
<label class="pickup-email-check all">
<input type="checkbox" id="pickupEmailCCAll" checked="checked"
onclick="togglePickupEmailCCAll(this);" />
Copy All
</label>
<label class="pickup-email-check">
<input type="checkbox" class="pickup-email-cc-item"
value="TCR@rj.com" checked="checked"
onclick="syncPickupEmailCCAll();" />
TCR@rj.com
</label>
<label class="pickup-email-check">
<input type="checkbox" class="pickup-email-cc-item"
value="crew.scheduling@rj.com" checked="checked"
onclick="syncPickupEmailCCAll();" />
crew.scheduling@rj.com
</label>
<label class="pickup-email-check">
<input type="checkbox" class="pickup-email-cc-item"
value="Performance@rj.com" checked="checked"
onclick="syncPickupEmailCCAll();" />
Performance@rj.com
</label>
<div class="pickup-email-other">
<label for="pickupEmailOtherCC"><strong>Other CC:</strong></label>
<input type="text"
id="pickupEmailOtherCC"
class="pickup-email-other-input"
placeholder="email1@rj.com; email2@rj.com"
autocomplete="off" />
<div class="pickup-email-other-note">
Separate additional email addresses with ;
</div>
</div>
<div class="pickup-email-actions">
<button type="button" onclick="return closePickupEmailPopup();">Cancel</button>
<button type="button" class="primary" onclick="return sendSelectedPickupEmail();">
Open Email
</button>
</div>
</div>
</div>
<style type="text/css">
/* Group divider in the Driver/Bus double-click search popup. */
.bus-crew-pickup-group a, .bus-crew-order-number a { color:#005ba1; font-weight:bold; text-decoration:underline; cursor:pointer; }
.bus-crew-pickup-group a:hover, .bus-crew-order-number a:hover { color:#a40000; }
.bus-crew-order-number {white-space:nowrap;}

.bus-crew-sort-label { margin-left:8px; color:#203d5e; font-weight:bold; font-size:12px; white-space:nowrap; }
.bus-crew-sort-select { min-width:210px; padding:7px 10px; border:1px solid #b4c0cf; border-radius:6px; background:#fff; color:#203d5e; font:13px Tahoma,Arial,sans-serif; }
.bus-crew-results tr.bus-crew-pickup-group { cursor:default; }
.bus-crew-results tr.bus-crew-pickup-group td,
.bus-crew-results tr.bus-crew-pickup-group:hover td {
    background:#e8eff7 !important;
    color:#203d5e !important;
    border-top:2px solid #203d5e !important;
    border-bottom:1px solid #aec0d2 !important;
    padding:9px 12px !important;
    text-align:left !important;
    font-weight:bold !important;
    white-space:normal !important;
}
</style>
<!-- Search all crew assigned to a bus in the currently loaded roster -->
<div id="busCrewSearchPopup" class="bus-crew-popup" style="display:none;">
<div class="bus-crew-title">
Crew Assigned to Bus
<button type="button" class="bus-crew-close" onclick="return closeBusCrewSearch();">&#10005;</button>
</div>
<div class="bus-crew-search-row">
<input type="text"
id="busCrewSearchInput"
class="bus-crew-input"
placeholder="Full bus or last 3 digits"
oninput="return syncBusCrewBusDropdown();"
onkeydown="return busCrewSearchKeyDown(event);" />
<select id="busCrewBusSelect"
class="bus-crew-driver-select"
title="Choose the complete bus number from the loaded roster"
onchange="return selectBusCrewFullBus(this);">
<option value="">-- Full Bus Number --</option>
</select>
<select id="busCrewDriverSelect"
class="bus-crew-driver-select"
onchange="return searchCrewByBusOrDriver();">
<option value="">-- Driver Name --</option>
</select>
<button type="button" class="bus-crew-search-button" onclick="return searchCrewByBusOrDriver();">
Search
</button>
<span id="busCrewBusMatchHint" class="bus-crew-bus-match-hint" aria-live="polite"></span>
<label for="busCrewCallSortDirection" class="bus-crew-sort-label">Call Time:</label>
<select id="busCrewCallSortDirection" class="bus-crew-sort-select" onchange="return changeBusCrewCallSort();" title="Sort call times within each pickup group">
<option value="desc" selected="selected">Latest first (newest to oldest)</option>
<option value="asc">Earliest first (oldest to newest)</option>
</select>
</div>
<div id="busCrewSearchSummary" class="bus-crew-summary"></div>
<div class="bus-crew-results-wrap">
<table class="bus-crew-results">
<thead>
<tr>
<th>Pickup</th>
<th>Order No.</th>
<th>Flight</th>
<th>Crew ID</th>
<th>Crew Name</th>
<th>Arabic Name</th>
<th>Address</th>
<% If Session("per") IsNot Nothing AndAlso
(Convert.ToString(Session("per")) = "2" OrElse
Convert.ToString(Session("per")) = "3" OrElse
Convert.ToString(Session("per")) = "5") Then %>
<th>Mobile</th>
<% End If %>
<th>Bus</th>
<th>Driver</th>
<th>GPS Note</th>
<th>DM Note</th>
<th>Call Status</th>
<th>Call Time</th>
<% If Session("per") IsNot Nothing AndAlso
(Convert.ToString(Session("per")) = "2" OrElse
Convert.ToString(Session("per")) = "3" OrElse
Convert.ToString(Session("per")) = "5") Then %>
<th>Action</th>
<% End If %>
</tr>
</thead>
<tbody id="busCrewSearchResults"></tbody>
</table>
</div>
</div>
<!-- Read-only quick satellite view. Data comes from the existing GetCrewLocation method. -->
<div id="tmsAddressHover" class="tms-address-hover" style="display:none" role="tooltip" onmouseenter="tmsAddressCardEnter();" onmouseleave="tmsAddressCardLeave();">
  <div class="tms-address-hover-head"><span id="tmsAddressHoverName">Crew location</span><span class="tms-address-hover-tag">SATELLITE</span></div>
  <div id="tmsAddressMiniMap" class="tms-address-mini-map"></div>
  <div id="tmsAddressHoverStatus" class="tms-address-hover-status">Loading saved coordinates...</div>
  <div class="tms-address-hover-bottom"><span id="tmsAddressHoverAddress"></span><button type="button" onclick="return tmsAddressOpenFull();">Full Map &#8599;</button></div>
</div>
<!-- Crew Location Map - exact coordinates from mobile.xloc / mobile.yloc -->
<div id="crewRosterMapOverlay" class="crew-roster-map-overlay" style="display:none;">
<div class="crew-roster-map-window">
<div class="crew-roster-map-header">
<span id="crewRosterMapTitle">Crew Location</span>
<button type="button" class="crew-roster-map-close" onclick="return closeCrewRosterMap();">Close</button>
</div>
<div id="crewRosterMap"></div>
</div>
</div>
<!-- Bus actions dialog: retained outside the roster UpdatePanel. -->
<div id="tmsBusActionsOverlay" class="tms-bus-actions-overlay" style="display:none;" onclick="if(event.target===this)closeBusActions();">
  <div class="tms-bus-actions-box" role="dialog" aria-modal="true" aria-labelledby="tmsBusActionsTitle">
    <div class="tms-bus-actions-heading">
      <span id="tmsBusActionsTitle">Bus Actions</span>
      <button type="button" class="tms-bus-actions-x" onclick="closeBusActions();" aria-label="Close">&#215;</button>
    </div>
    <div class="tms-bus-actions-content">
      <div class="tms-bus-actions-number" id="tmsBusSelectedNumber"></div>
      <div class="tms-bus-actions-mobile" id="tmsBusSelectedMobile"></div>
      <div class="tms-bus-actions-buttons">
        <button type="button" onclick="return selectBusLocatorAction();">&#128205; Open Locator</button>
        <button type="button" id="tmsBusCallButton" onclick="return selectBusCallAction();">&#9742; Call Driver</button>
      </div>
      <div id="tmsBusActionsMessage" class="tms-bus-actions-message" aria-live="polite"></div>
    </div>
  </div>
</div>
<style type="text/css">
.tms-bus-actions-overlay {position:fixed;inset:0;z-index:4000000;background:rgba(15,24,39,.43);display:none;align-items:center;justify-content:center;}
.tms-bus-actions-box {width:330px;max-width:calc(100% - 28px);background:#fff;border:1px solid #b9c8d6;border-radius:12px;box-shadow:0 12px 40px rgba(0,0,0,.24);font-family:Tahoma,Arial,sans-serif;overflow:hidden;color:#213043;}
.tms-bus-actions-heading {background:#f0f4f8;border-bottom:1px solid #dce4ec;padding:11px 15px;font-weight:bold;display:flex;align-items:center;justify-content:space-between;}
.tms-bus-actions-x {background:transparent;border:0;font-size:24px;line-height:22px;cursor:pointer;color:#536477;}
.tms-bus-actions-content {padding:18px;text-align:center;}
.tms-bus-actions-number {font-size:23px;font-weight:bold;letter-spacing:.5px;}
.tms-bus-actions-mobile {margin:8px 0 18px;font-size:13px;color:#657589;}
.tms-bus-actions-buttons {display:flex;gap:9px;}
.tms-bus-actions-buttons button {flex:1;padding:12px 7px;border:1px solid #ccd8e2;border-radius:8px;background:#eef4fa;color:#193e61;font-family:inherit;font-weight:bold;cursor:pointer;}
.tms-bus-actions-buttons button:hover {background:#dcebf8;}
.tms-bus-actions-buttons button:disabled {opacity:.4;cursor:not-allowed;}
.tms-bus-actions-message {font-size:12px;color:#a03434;padding-top:11px;min-height:15px;}

.tms-header-avatar-wrap{position:relative;display:inline-flex;width:32px;height:32px;min-width:32px;border:1px solid rgba(255,255,255,.32);border-radius:50%;align-items:center;justify-content:center;overflow:hidden;color:#fff;background:rgba(255,255,255,.10)}
#tmsHeaderTools .tms-header-avatar-image{position:absolute;inset:0;width:32px;height:32px;max-width:32px;max-height:32px;object-fit:cover;border-radius:50%;background:#d9e4ec}
#tmsHeaderTools .tms-header-avatar-fallback{flex:0 0 auto}

</style>
<% If V30Gps("SpeedAlarmAccess") OrElse V30Gps("SpeedAlarmLogAccess") OrElse V30Gps("SpeedAlarmSettingsAccess") OrElse V30Gps("CrewGPSHoverAccess") OrElse V30Gps("CrewGPSNavigationAccess") Then %>
<script src="https://tam.trak-link.net/wsdk/script/wialon.js" type="text/javascript"></script>
<script>window.tmsV30={alarm:<%= If(V30Gps("SpeedAlarmAccess"), "true", "false") %>,call:<%= If(V30Gps("SpeedAlarmCallAccess"), "true", "false") %>,log:<%= If(V30Gps("SpeedAlarmLogAccess"), "true", "false") %>,close:<%= If(V30Gps("SpeedAlarmCloseAccess"), "true", "false") %>,settings:<%= If(V30Gps("SpeedAlarmSettingsAccess"), "true", "false") %>,hover:<%= If(V30Gps("CrewGPSHoverAccess"), "true", "false") %>,nav:<%= If(V30Gps("CrewGPSNavigationAccess"), "true", "false") %>};</script>
<script src="js/TMS_GPS_Live_V33.js?v=20261130-33" type="text/javascript"></script>
<% End If %>
</form>
<script type="text/javascript">
var savedRosterScrollLeft = 0;
var savedRosterScrollTop = 0;
var rosterRefreshInProgress = false;
var rosterRestoreTimer = null;
var currentFocusedRosterRow = null;
var currentSearchMatchIndex = -1;
var currentSearchMatches = [];
var lastRosterSearchText = "";
var selectedContextRow = null;
var savedRosterFieldID = "";
var savedRosterSelectionStart = -1;
var savedRosterSelectionEnd = -1;
// Search/toolbar focus must not be stolen by an old GridView editor
// when an UpdatePanel refresh finishes.
var preferredRosterFocusID = "";
var preferredRosterFocusTimer = null;
var rosterResumeTimeout = null;
var rosterContextActionInProgress = false;
var rosterInsertPopupOpen = false;
var rosterContextMenuOpen = false;
var rosterSelectedRID = "";
var addFlightPopupOpen = false;
var editFlightPopupOpen = false;
// Automatically position today's roster on the nearest uncalled pickup.
var rosterNeedsNearestUncalledFocus = true;
var rosterNearestUncalledFocusTimer = null;
// Returns the fixed outer roster viewport.
function getRosterGridViewport() {
return document.getElementById("rosterGridViewport");
}
// Returns the inner DIV that owns both scrollbars.
function getRosterScrollElement() {
var outerViewport = getRosterGridViewport();
if (outerViewport === null) {
return null;
}
var innerScroll = outerViewport.getElementsByClassName("tms-grid-scroll");
if (innerScroll && innerScroll.length > 0) {
return innerScroll[0];
}
return outerViewport;
}
// Saves the current GridView scroll position.
function saveRosterGridPosition() {
if (!tmsRosterTabIsVisible()) return;
var viewport = getRosterScrollElement();
if (viewport === null) {
return;
}
savedRosterScrollLeft = viewport.scrollLeft || 0;
savedRosterScrollTop = viewport.scrollTop || 0;
}
// Restores the GridView scroll position after an asynchronous postback.
function restoreRosterGridPosition() {
if (!tmsRosterTabIsVisible()) return;
var viewport = getRosterScrollElement();
if (viewport === null) {
return;
}
viewport.scrollLeft = savedRosterScrollLeft;
viewport.scrollTop = savedRosterScrollTop;
}
// Tracks GridView scrolling.
function attachRosterScrollTracking() {
var viewport = getRosterScrollElement();
if (viewport === null) {
return;
}
viewport.onscroll = function () {
if (rosterRefreshInProgress) {
return;
}
savedRosterScrollLeft = viewport.scrollLeft || 0;
savedRosterScrollTop = viewport.scrollTop || 0;
};
}
// Places the GridView directly below the fixed toolbar.
function resizeRosterGridViewport() {
var tabsBar = document.getElementById("mainTabsBar");
var fixedHeader = document.getElementById("rosterFixedHeader");
var viewport = getRosterGridViewport();
if (fixedHeader === null || viewport === null) {
return;
}
var tabsHeight = tabsBar !== null ? tabsBar.offsetHeight : 50;
viewport.style.top =
(tabsHeight + fixedHeader.offsetHeight + 8) + "px";
}
// Initializes date and time pickers using the same logic as order.aspx.
function initializeRosterDatePicker() {
var rosterDateBox =
$('#<%= txtRosterDate.ClientID %>');
var addFlightDateBox =
$('#<%= txtAddFlightDate.ClientID %>');
var editFlightDateBox =
$('#<%= txtEditFlightDate.ClientID %>');
var addFlightPickupTimeBox =
$('#<%= txtAddFlightPickupTime.ClientID %>');
var editFlightPickupTimeBox =
$('#<%= txtEditFlightPickupTime.ClientID %>');
var editDepartureTimeBox =
$('#<%= txtEditDepartureTime.ClientID %>');
if (
rosterDateBox.length &&
$.fn.datepicker
) {
try {
rosterDateBox.datepicker('destroy');
} catch (e) {
}
rosterDateBox.datepicker({
dateFormat: 'dd/mm/yy',
<% If Session("per") IsNot Nothing AndAlso
Convert.ToString(Session("per")) <> "3" Then %>
minDate: -1,
maxDate: 1,
<% End If %>
onSelect: function () {
saveRosterGridPosition();
__doPostBack(
'<%= btnLoadDate.UniqueID %>',
''
);
}
});
}
if (
addFlightDateBox.length &&
$.fn.datepicker
) {
try {
addFlightDateBox.datepicker('destroy');
} catch (e) {
}
addFlightDateBox.datepicker({
dateFormat: 'dd/mm/yy'
});
}
if (
editFlightDateBox.length &&
$.fn.datepicker
) {
try {
editFlightDateBox.datepicker('destroy');
} catch (e) {
}
editFlightDateBox.datepicker({
dateFormat: 'dd/mm/yy'
});
}
if (
addFlightPickupTimeBox.length &&
$.fn.timepicker
) {
try {
addFlightPickupTimeBox.timepicker('remove');
} catch (e) {
}
addFlightPickupTimeBox.timepicker({
timeFormat: 'HH:mm'
});
}
if (
editFlightPickupTimeBox.length &&
$.fn.timepicker
) {
try {
editFlightPickupTimeBox.timepicker('remove');
} catch (e) {
}
editFlightPickupTimeBox.timepicker({
timeFormat: 'HH:mm'
});
}
if (
editDepartureTimeBox.length &&
$.fn.timepicker
) {
try {
editDepartureTimeBox.timepicker('remove');
} catch (e) {
}
editDepartureTimeBox.timepicker({
timeFormat: 'HH:mm'
});
}
}
// Displays the selected Excel filename beside the modern upload icon.
function rosterUploadFileSelected(fileInput) {
var fileNameLabel = document.getElementById("rosterUploadFileName");
var selectedName = "No file selected";
if (fileInput && fileInput.files && fileInput.files.length > 0) {
selectedName = fileInput.files[0].name || selectedName;
} else if (fileInput && fileInput.value) {
selectedName = String(fileInput.value).split(/[/\\]/).pop();
}
if (fileNameLabel) {
fileNameLabel.innerHTML = escapeRosterHtml(selectedName);
fileNameLabel.title = selectedName;
}
return true;
}
// Validates the roster file before performing the required full postback.
function prepareRosterUpload() {
var fileInput = document.getElementById("<%= fuRosterExcel.ClientID %>");
if (!fileInput || !fileInput.value) {
alert("Please select an Excel roster file first.");
return false;
}
if (!/\.xlsx$/i.test(fileInput.value)) {
alert("Only .xlsx roster files are supported.");
return false;
}
saveRosterGridPosition();
pauseRosterUpdate();
return true;
}
function escapeRosterHtml(value) {
return String(value || "")
.replace(/&/g, "&amp;")
.replace(/</g, "&lt;")
.replace(/>/g, "&gt;")
.replace(/"/g, "&quot;")
.replace(/'/g, "&#39;");
}
// Returns true when the supplied element is the roster Ctrl+F search box.
function isRosterSearchField(element) {
if (!element) {
return false;
}
return element.id === "<%= txtSearch.ClientID %>";
}
// Search focus has priority over restoring an old GridView editor.
function preferRosterSearchFocus(element) {
if (!element) {
return;
}
preferredRosterFocusID = element.id || "";
savedRosterFieldID = "";
savedRosterSelectionStart = -1;
savedRosterSelectionEnd = -1;
if (preferredRosterFocusTimer !== null) {
window.clearTimeout(preferredRosterFocusTimer);
}
preferredRosterFocusTimer = window.setTimeout(function () {
preferredRosterFocusTimer = null;
if (!rosterRefreshInProgress &&
!isRosterSearchField(document.activeElement)) {
preferredRosterFocusID = "";
}
}, 2500);
}
function beginRosterSearchFocus(element) {
preferRosterSearchFocus(element);
setRosterTimerEnabled(false);
}
function endRosterSearchFocus(element) {
window.setTimeout(function () {
if (!isRosterSearchField(document.activeElement)) {
restartRosterTimerWhenSafe(350);
}
}, 150);
}
function restorePreferredRosterFocus() {
if (!tmsRosterTabIsVisible()) return;
if (preferredRosterFocusID === "") {
return false;
}
var preferredElement =
document.getElementById(preferredRosterFocusID);
if (!preferredElement) {
preferredRosterFocusID = "";
return false;
}
try {
preferredElement.focus();
} catch (focusError) {
}
return true;
}
// Returns the roster search TextBox.
function getRosterSearchBox() {
return document.getElementById("<%= txtSearch.ClientID %>");
}
// Both rendered date grids participate when Split Roster is active.
// The right grid is excluded in normal (single-date) mode.
function getActiveRosterSearchGrids() {
    var grids = [];
    var left = document.getElementById("<%= gvRoster.ClientID %>");
    var right = document.getElementById("<%= SecondRosterGridControl.ClientID %>");
    var splitField = document.getElementById("<%= DualDateSplitControl.ClientID %>");
    if (left) grids.push(left);
    if (right && splitField && splitField.value === '1') grids.push(right);
    return grids;
}
// Each split roster owns its own independent vertical scrollbar.
function getRosterSearchScrollPane(row) {
    var node = row;
    while (node && node !== document.body) {
        if (node.classList && node.classList.contains('tms-grid-scroll')) return node;
        node = node.parentNode;
    }
    return getRosterScrollElement();
}
// Selects the complete GridView row and keeps one selected row at a time.
// keepSelected=true is used by roster/bus search so a found row never toggles off.
// Normal mouse click on an already-selected row unselects it.
function selectRosterRow(row, keepSelected) {
if (!row) {
return false;
}
var wasSelected =
(" " + String(row.className || "") + " ")
.indexOf(" roster-row-selected ") >= 0;
var grids = getActiveRosterSearchGrids();
for (var g = 0; g < grids.length; g++) {
    var rows = grids[g].getElementsByTagName('tr');
    for (var i = 0; i < rows.length; i++) {
        rows[i].className = String(rows[i].className || '')
            .replace(/\broster-row-selected\b/g, '')
            .replace(/\s+/g, ' ')
            .replace(/^\s+|\s+$/g, '');
    }
}
if (wasSelected && keepSelected !== true) {
rosterSelectedRID = "";
selectedContextRow = null;
return false;
}
if (
(" " + String(row.className || "") + " ")
.indexOf(" roster-row-selected ") < 0
) {
row.className += " roster-row-selected";
}
rosterSelectedRID =
String(
row.getAttribute("data-rid") || ""
);
selectedContextRow = row;
return false;
}
// Clears the current roster-row selection without changing
// any operational/status coloring.
function clearRosterRowSelection() {
var grids = getActiveRosterSearchGrids();
for (var g = 0; g < grids.length; g++) {
    var rows = grids[g].getElementsByTagName('tr');
    for (var i = 0; i < rows.length; i++) {
        rows[i].className = String(rows[i].className || '')
            .replace(/\broster-row-selected\b/g, '')
            .replace(/\s+/g, ' ')
            .replace(/^\s+|\s+$/g, '');
    }
}
rosterSelectedRID = "";
selectedContextRow = null;
}
// Removes the current search highlight.
function removeRosterSearchFocus() {
// Enter can focus one row in EACH roster simultaneously. Remove both safely.
var grids = getActiveRosterSearchGrids();
for (var g = 0; g < grids.length; g++) {
    var focused = grids[g].querySelectorAll('tr.search-focused-row');
    for (var i = 0; i < focused.length; i++) {
        focused[i].classList.remove('search-focused-row');
    }
}
if (currentFocusedRosterRow && currentFocusedRosterRow.classList)
    currentFocusedRosterRow.classList.remove('search-focused-row');
currentFocusedRosterRow = null;
}
// Finds all rows matching the entered search value.
function collectRosterSearchMatches(searchText) {
    var matches = [];
    var normalizedSearch = String(searchText || '').toLowerCase().replace(/^\s+|\s+$/g, '');
    if (!normalizedSearch) return matches;
    var grids = getActiveRosterSearchGrids();
    for (var g = 0; g < grids.length; g++) {
        var rows = grids[g].getElementsByTagName('tr');
        for (var i = 0; i < rows.length; i++) {
            var rowSearchText = rows[i].getAttribute('data-search-text');
            if (rowSearchText !== null && rowSearchText.toLowerCase().indexOf(normalizedSearch) >= 0) {
                matches.push(rows[i]);
            }
        }
    }
    return matches;
}
// Scrolls to and highlights one matching roster row.
// The common red selected-row style is used for crew search,
// roster search, and Bus Crew search.
function focusRosterRow(row) {
if (row && row.classList && row.classList.contains('tms-flight-collapsed')) {
    var groupStart = row;
    while (groupStart && (!groupStart.className || String(groupStart.className).indexOf('first-flight-row') < 0)) {
        groupStart = groupStart.previousElementSibling;
    }
    if (groupStart) {
        var expandButton = groupStart.querySelector('.tms-flight-toggle');
        if (expandButton && expandButton.getAttribute('aria-expanded') === 'false') expandButton.click();
    }
}
if (row === null || row === undefined) {
return;
}
removeRosterSearchFocus();
currentFocusedRosterRow = row;
// Force selection so repeated search/navigation does not toggle it off.
selectRosterRow(
row,
true
);
var viewport = getRosterSearchScrollPane(row);
if (!viewport) return;
var rowRect = row.getBoundingClientRect();
var scrollRect = viewport.getBoundingClientRect();
var rowHeight = rowRect.height || row.offsetHeight || 26;
var newScrollTop = viewport.scrollTop + (rowRect.top - scrollRect.top)
    - Math.max(0, (viewport.clientHeight - rowHeight) / 2);
viewport.scrollTop = Math.max(0, newScrollTop);
// The legacy scroll cache is for the LEFT roster only.
// Never overwrite it with the right-hand date's scroll position.
if (viewport === getRosterScrollElement()) savedRosterScrollTop = viewport.scrollTop;
}
// ENTER: search both visible date grids together and scroll each one to its
// first result. All matches stay highlighted; the arrows are only for browsing.
function focusRosterSearchBothOnEnter() {
    var searchBox = getRosterSearchBox();
    if (!searchBox) return false;
    preferRosterSearchFocus(searchBox);
    var query = String(searchBox.value || '').replace(/^\s+|\s+$/g, '');
    if (!query) return clearRosterSearch();

    // Re-run even for the same query: the other date may have just been loaded.
    currentSearchMatches = collectRosterSearchMatches(query);
    lastRosterSearchText = query.toLowerCase();
    currentSearchMatchIndex = currentSearchMatches.length ? 0 : -1;
    removeRosterSearchFocus();

    var grids = getActiveRosterSearchGrids();
    var counts = [];
    var first = [];
    for (var g = 0; g < grids.length; g++) {
        counts[g] = 0;
        first[g] = null;
    }
    for (var m = 0; m < currentSearchMatches.length; m++) {
        var row = currentSearchMatches[m];
        for (var side = 0; side < grids.length; side++) {
            if (grids[side].contains(row)) {
                counts[side]++;
                if (!first[side]) first[side] = row;
                break;
            }
        }
    }
    for (var k = 0; k < first.length; k++) {
        var target = first[k];
        if (!target) continue;
        target.classList.add('search-focused-row');
        var pane = getRosterSearchScrollPane(target);
        if (!pane) continue;
        var rowRect = target.getBoundingClientRect();
        var paneRect = pane.getBoundingClientRect();
        var rowHeight = rowRect.height || target.offsetHeight || 26;
        var desired = pane.scrollTop + rowRect.top - paneRect.top -
            Math.max(0, (pane.clientHeight - rowHeight) / 2);
        pane.scrollTop = Math.max(0, desired);
        // Only the LEFT roster owns the legacy scroll position cache.
        if (k === 0 && pane === getRosterScrollElement())
            savedRosterScrollTop = pane.scrollTop;
    }
    currentFocusedRosterRow = first[0] || first[1] || null;
    updateRosterFindCount();
    var badge = document.getElementById('rosterFindCount');
    if (badge && grids.length > 1) {
        badge.textContent = 'L:' + (counts[0] || 0) + ' R:' + (counts[1] || 0);
        badge.title = 'Both roster dates searched together. Left: ' +
            (counts[0] || 0) + ', Right: ' + (counts[1] || 0) +
            '. Use arrows only to browse additional matches.';
    }
    return false;
}
// Searches the roster and moves through matching rows.
function focusRosterSearch() {
var searchBox = getRosterSearchBox();
if (searchBox === null) {
return false;
}
preferRosterSearchFocus(searchBox);
var searchText = String(searchBox.value || "").replace(/^\s+|\s+$/g, "");
if (searchText === "") {
return clearRosterSearch();
}
var normalizedSearch = searchText.toLowerCase();
if (normalizedSearch !== lastRosterSearchText) {
currentSearchMatches = collectRosterSearchMatches(normalizedSearch);
currentSearchMatchIndex = -1;
lastRosterSearchText = normalizedSearch;
}
if (currentSearchMatches.length === 0) {
removeRosterSearchFocus();
updateRosterFindCount();
return false;
}
currentSearchMatchIndex++;
if (currentSearchMatchIndex >= currentSearchMatches.length) {
currentSearchMatchIndex = 0;
}
focusRosterRow(currentSearchMatches[currentSearchMatchIndex]);
updateRosterFindCount();
return false;
}
// Moves to the previous Ctrl+F roster result.
function focusPreviousRosterSearch() {
var searchBox = getRosterSearchBox();
if (!searchBox) {
return false;
}
var searchText = String(searchBox.value || "").replace(/^\s+|\s+$/g, "");
if (searchText === "") {
searchBox.focus();
return false;
}
var normalizedSearch = searchText.toLowerCase();
if (normalizedSearch !== lastRosterSearchText) {
currentSearchMatches = collectRosterSearchMatches(normalizedSearch);
currentSearchMatchIndex = currentSearchMatches.length;
lastRosterSearchText = normalizedSearch;
}
if (currentSearchMatches.length === 0) {
removeRosterSearchFocus();
updateRosterFindCount();
return false;
}
currentSearchMatchIndex--;
if (currentSearchMatchIndex < 0) {
currentSearchMatchIndex = currentSearchMatches.length - 1;
}
focusRosterRow(currentSearchMatches[currentSearchMatchIndex]);
updateRosterFindCount();
return false;
}
function updateRosterFindCount() {
var counter = document.getElementById("rosterFindCount");
if (!counter) return;
if (!currentSearchMatches || currentSearchMatches.length === 0) {
    counter.textContent = '0/0';
    counter.title = 'No matching crew or flight in the loaded roster dates';
} else {
    counter.textContent = String(currentSearchMatchIndex + 1) + '/' + String(currentSearchMatches.length);
    var row = currentSearchMatches[currentSearchMatchIndex];
    var grid = row ? row.closest('table.roster-grid') : null;
    var right = document.getElementById('<%= SecondRosterGridControl.ClientID %>');
    var isRight = !!grid && grid === right;
    var dateField = isRight
        ? document.getElementById('<%= SecondRosterDateControl.ClientID %>')
        : document.getElementById('<%= txtRosterDate.ClientID %>');
    counter.title = 'Result ' + (currentSearchMatchIndex + 1) + ' of ' + currentSearchMatches.length +
        ' | ' + (isRight ? 'Right roster' : 'Left roster') +
        (dateField && dateField.value ? ' | ' + dateField.value : '');
}
}
// Clear old matched rows as the operator edits the query; do not auto-run Search.
function rosterSearchEdited(box) {
    removeRosterSearchFocus();
    if (typeof window.clearRosterMatchHighlights === 'function') window.clearRosterMatchHighlights();
    currentSearchMatches = [];
    currentSearchMatchIndex = -1;
    lastRosterSearchText = '';
    updateRosterFindCount();
    return true;
}
// Typing does not start a search. Search runs only on Enter or the navigation buttons.
function rosterSearchKeyUp(eventObject) {
currentSearchMatches = [];
currentSearchMatchIndex = -1;
lastRosterSearchText = "";
updateRosterFindCount();
return true;
}
// Clears the roster search.
function clearRosterSearch() {
var searchBox = getRosterSearchBox();
if (searchBox !== null) {
searchBox.value = "";
preferRosterSearchFocus(searchBox);
searchBox.focus();
}
removeRosterSearchFocus();
if (typeof window.clearRosterMatchHighlights === 'function') window.clearRosterMatchHighlights();
currentSearchMatches = [];
currentSearchMatchIndex = -1;
lastRosterSearchText = "";
updateRosterFindCount();
clearRosterRowSelection();
return false;
}
// Handles Enter and Escape in the roster search box.
function rosterSearchKeyDown(eventObject) {
eventObject = eventObject || window.event;
var keyCode = eventObject.keyCode || eventObject.which;
if (keyCode === 13) {
if (eventObject.preventDefault) {
eventObject.preventDefault();
}
eventObject.returnValue = false;
return eventObject.shiftKey ? focusPreviousRosterSearch() : focusRosterSearchBothOnEnter();
}
if (keyCode === 27) {
return clearRosterSearch();
}
return true;
}
// Resets search references after the GridView is rebound.
function resetRosterSearchReferences() {
currentFocusedRosterRow = null;
currentSearchMatches = [];
currentSearchMatchIndex = -1;
lastRosterSearchText = "";
}
// Removes non-numeric characters from a mobile number.
function cleanMobileNumber(mobile) {
if (mobile === null || mobile === undefined) {
return "";
}
return String(mobile).replace(/[^\d]/g, "");
}
// Creates the Cisco WebDialer URL.
function buildWebDialerUrl(mobile) {
var cleanMobile = cleanMobileNumber(mobile);
if (cleanMobile === "") {
return "";
}
var dialerUrl = "<%= System.Web.HttpUtility.JavaScriptStringEncode(Convert.ToString(System.Configuration.ConfigurationManager.AppSettings("WebDialerUrl"))) %>";
var dialerPrefix = "<%= System.Web.HttpUtility.JavaScriptStringEncode(Convert.ToString(System.Configuration.ConfigurationManager.AppSettings("WebDialerPrefix"))) %>";
var dialerRef = "<%= System.Web.HttpUtility.JavaScriptStringEncode(Convert.ToString(System.Configuration.ConfigurationManager.AppSettings("WebDialerRef"))) %>";
if (!dialerUrl || !dialerPrefix || !dialerRef) { return ""; }
return dialerUrl + "?destination=" + encodeURIComponent(dialerPrefix + cleanMobile) + "&ref=" + encodeURIComponent(dialerRef);
}
// Gives immediate visual feedback for a successful call action.
function applyImmediateCalledColor(rosterRID, gpsCallTimeLabelID) {
var row = findRosterRowByRID(String(rosterRID || ""));
if (!row && gpsCallTimeLabelID) {
var label = document.getElementById(gpsCallTimeLabelID);
var node = label;
while (node && node.tagName !== "TR") {
node = node.parentNode;
}
row = node;
}
if (!row) {
return;
}
row.setAttribute(
"data-gps-call",
formatClientCallTime()
);
var gpsNote =
String(row.getAttribute("data-gps-note") || "");
// Re-evaluate the row using GPS Note priority.
applyImmediateGpsNoteColor(
row,
gpsNote
);
}
function formatClientCallTime() {
var now = new Date();
function pad(value) {
return value < 10 ? "0" + value : String(value);
}
return pad(now.getHours()) + ":" +
pad(now.getMinutes()) + ":" +
pad(now.getSeconds());
}
// Opens Cisco WebDialer and saves the GPS call time.
// The row turns light blue immediately and is not rebound on success.
function dialMobileAndSaveCallTime(rosterRID, mobile, gpsCallTimeLabelID) {
saveRosterGridPosition();
var callAnchorElement = null;
if (gpsCallTimeLabelID) {
var callTimeLabelForAnchor =
document.getElementById(gpsCallTimeLabelID);
var rowNode = callTimeLabelForAnchor;
while (rowNode && rowNode.tagName !== "TR") {
rowNode = rowNode.parentNode;
}
if (rowNode) {
var rowCells = rowNode.getElementsByTagName("td");
if (rowCells && rowCells.length > 5) {
callAnchorElement = rowCells[5];
}
}
}
var webDialerUrl = buildWebDialerUrl(mobile);
if (webDialerUrl === "") {
alert("No valid mobile number was found.");
return false;
}
var callWindow = window.open(
webDialerUrl,
"CiscoWebDialerWindow",
"width=1100,height=750,resizable=yes,scrollbars=yes,toolbar=yes,location=yes,status=yes"
);
if (callWindow === null) {
alert("Please allow popups for this website.");
return false;
}
applyImmediateCalledColor(
rosterRID,
gpsCallTimeLabelID
);
var callTimeLabel =
document.getElementById(gpsCallTimeLabelID);
if (callTimeLabel !== null) {
callTimeLabel.innerHTML = formatClientCallTime();
}
PageMethods.UpdateGPSCallTime(
parseInt(rosterRID, 10),
function (savedTime) {
var savedLabel =
document.getElementById(gpsCallTimeLabelID);
if (savedLabel !== null) {
savedLabel.innerHTML = savedTime;
}
var calledRow = findRosterRowByRID(String(rosterRID || ""));
if (calledRow) {
calledRow.setAttribute("data-gps-call", savedTime);
}
// Ask the officer for the numeric follow-up timing (5..15)
// directly above the phone number that was called.
showCallTimingPopup(
rosterRID,
callAnchorElement
);
checkUncalledCrewAlerts();
// No GridView refresh here. The UI already reflects the DB update.
},
function (error) {
var message =
"The call time could not be saved.";
if (error && error.get_message) {
message += "\n" + error.get_message();
}
alert(message);
// Only a failed save needs a rebind to restore the real DB state.
refreshRosterGridOnly();
}
);
return false;
}
// Refreshes only the roster UpdatePanel.
function refreshRosterGridOnly() {
saveRosterGridPosition();
__doPostBack("<%= btnRefreshRoster.UniqueID %>", "");
}
// Opens the insert-crew popup.
function openInsertCrewPopup(rosterRID) {
saveRosterGridPosition();
rosterInsertPopupOpen = true;
rosterSelectedRID = String(rosterRID || "");
pauseRosterUpdate();
document.getElementById("<%= hfInsertSourceRID.ClientID %>").value = rosterRID;
__doPostBack("<%= btnOpenInsertCrew.UniqueID %>", "");
return false;
}
// Displays the insert-crew popup.
function showInsertCrewPopup() {
rosterInsertPopupOpen = true;
pauseRosterUpdate();
var overlay = document.getElementById("insertCrewOverlay");
var popup = document.getElementById("<%= pnlInsertCrew.ClientID %>");
if (overlay !== null) {
overlay.style.display = "block";
}
if (popup !== null) {
popup.style.display = "block";
}
window.setTimeout(function () {
var crewIDBox = document.getElementById("<%= txtInsertCrewID.ClientID %>");
if (crewIDBox !== null) {
crewIDBox.focus();
}
}, 100);
}
// Closes the insert-crew popup.
function closeInsertCrewPopup() {
rosterInsertPopupOpen = false;
var overlay = document.getElementById("insertCrewOverlay");
var popup = document.getElementById("<%= pnlInsertCrew.ClientID %>");
if (overlay !== null) {
overlay.style.display = "none";
}
if (popup !== null) {
popup.style.display = "none";
}
restartRosterTimerWhenSafe(300);
return false;
}
// Submits the crew ID search when Enter is pressed.
function insertCrewIDKeyDown(eventObject) {
eventObject = eventObject || window.event;
var keyCode = eventObject.keyCode || eventObject.which;
if (keyCode === 13) {
if (eventObject.preventDefault) {
eventObject.preventDefault();
}
eventObject.returnValue = false;
__doPostBack("<%= btnSearchInsertCrew.UniqueID %>", "");
return false;
}
return true;
}
// Removes the context-selection style from all roster rows.
function clearRosterSelectedRowStyle() {
var grid = document.getElementById("<%= gvRoster.ClientID %>");
if (grid === null) {
return;
}
var rows = grid.getElementsByTagName("tr");
for (var i = 0; i < rows.length; i++) {
rows[i].className = String(rows[i].className || "")
.replace(/\bcontext-selected-row\b/g, "")
.replace(/\s+/g, " ")
.replace(/^\s+|\s+$/g, "");
}
}
// Finds a roster row using its data-rid attribute.
function findRosterRowByRID(rosterRID) {
var grid = document.getElementById("<%= gvRoster.ClientID %>");
if (grid === null || rosterRID === null || rosterRID === undefined || String(rosterRID) === "") {
return null;
}
var rows = grid.getElementsByTagName("tr");
for (var i = 0; i < rows.length; i++) {
if (String(rows[i].getAttribute("data-rid") || "") === String(rosterRID)) {
return rows[i];
}
}
return null;
}
// Highlights the selected roster row after the GridView is refreshed.
function restoreRosterSelectedRow() {
if (rosterSelectedRID === "") {
rosterSelectedRID = document.getElementById("<%= hfContextRID.ClientID %>").value || "";
}
if (rosterSelectedRID === "") {
return;
}
window.setTimeout(function () {
var row = findRosterRowByRID(rosterSelectedRID);
if (row === null) {
return;
}
clearRosterSelectedRowStyle();
if ((" " + row.className + " ").indexOf(" context-selected-row ") < 0) {
row.className += " context-selected-row";
}
selectedContextRow = row;
}, 40);
}
// Returns true while the user is working with a field, popup, or context command.
function rosterInteractionIsActive() {
return rosterInsertPopupOpen ||
addFlightPopupOpen ||
editFlightPopupOpen ||
rosterContextMenuOpen ||
rosterContextActionInProgress ||
isEditableRosterField(document.activeElement) ||
isRosterSearchField(document.activeElement);
}
// Enables or disables the ASP.NET Timer.
function setRosterTimerEnabled(enabled) {
try {
var timer = $find("<%= tmrRosterRefresh.ClientID %>");
if (timer !== null) {
timer.set_enabled(enabled);
}
} catch (ex) {
}
}
// Restarts the Timer only when no roster interaction is active.
function restartRosterTimerWhenSafe(delayMilliseconds) {
window.setTimeout(function () {
if (!rosterInteractionIsActive()) {
var hiddenField = document.getElementById("<%= hfRosterEditing.ClientID %>");
if (hiddenField !== null) {
hiddenField.value = "0";
}
setRosterTimerEnabled(true);
}
}, delayMilliseconds || 300);
}
// Opens the Add Flight popup and pauses automatic refresh.
function openAddFlightPopup() {
saveRosterGridPosition();
addFlightPopupOpen = true;
pauseRosterUpdate();
var overlay = document.getElementById("<%= pnlAddFlightOverlay.ClientID %>");
var popup = document.getElementById("<%= pnlAddFlight.ClientID %>");
if (overlay !== null) {
overlay.style.display = "block";
}
if (popup !== null) {
popup.style.display = "block";
}
__doPostBack("<%= btnOpenAddFlight.UniqueID %>", "");
return false;
}
// Displays the Add Flight popup.
function showAddFlightPopup() {
addFlightPopupOpen = true;
pauseRosterUpdate();
var overlay = document.getElementById("<%= pnlAddFlightOverlay.ClientID %>");
var popup = document.getElementById("<%= pnlAddFlight.ClientID %>");
if (overlay !== null) {
overlay.style.display = "block";
}
if (popup !== null) {
popup.style.display = "block";
}
window.setTimeout(function () {
var field = document.getElementById("<%= txtAddFlightPickupTime.ClientID %>");
if (field !== null) {
field.focus();
}
}, 80);
}
// Closes the Add Flight popup and safely restarts refresh.
function closeAddFlightPopup() {
addFlightPopupOpen = false;
var overlay = document.getElementById("<%= pnlAddFlightOverlay.ClientID %>");
var popup = document.getElementById("<%= pnlAddFlight.ClientID %>");
if (overlay !== null) {
overlay.style.display = "none";
}
if (popup !== null) {
popup.style.display = "none";
}
restartRosterTimerWhenSafe(300);
return false;
}
// Adds a crew member to the Add Flight preview when Enter is pressed.
function addFlightCrewIDKeyDown(eventObject) {
eventObject = eventObject || window.event;
var keyCode = eventObject.keyCode || eventObject.which;
if (keyCode === 13) {
if (eventObject.preventDefault) {
eventObject.preventDefault();
}
eventObject.returnValue = false;
__doPostBack("<%= btnAddFlightCrew.UniqueID %>", "");
return false;
}
return true;
}
// Opens the Edit Flight popup for the selected flight group.
function openEditFlightPopup(rosterRID) {
saveRosterGridPosition();
editFlightPopupOpen = true;
rosterSelectedRID = String(rosterRID || "");
pauseRosterUpdate();
var overlay = document.getElementById("<%= pnlEditFlightOverlay.ClientID %>");
var popup = document.getElementById("<%= pnlEditFlight.ClientID %>");
if (overlay !== null) {
overlay.style.display = "block";
}
if (popup !== null) {
popup.style.display = "block";
}
document.getElementById("<%= hfEditFlightRID.ClientID %>").value = rosterRID;
__doPostBack("<%= btnOpenEditFlight.UniqueID %>", "");
return false;
}
// Displays the Edit Flight popup.
function showEditFlightPopup() {
editFlightPopupOpen = true;
pauseRosterUpdate();
var overlay = document.getElementById("<%= pnlEditFlightOverlay.ClientID %>");
var popup = document.getElementById("<%= pnlEditFlight.ClientID %>");
if (overlay !== null) {
overlay.style.display = "block";
}
if (popup !== null) {
popup.style.display = "block";
}
window.setTimeout(function () {
var field = document.getElementById("<%= txtEditFlightName.ClientID %>");
if (field !== null) {
field.focus();
field.select();
}
}, 80);
}
// Closes the Edit Flight popup and safely restarts refresh.
function closeEditFlightPopup() {
editFlightPopupOpen = false;
var overlay = document.getElementById("<%= pnlEditFlightOverlay.ClientID %>");
var popup = document.getElementById("<%= pnlEditFlight.ClientID %>");
if (overlay !== null) {
overlay.style.display = "none";
}
if (popup !== null) {
popup.style.display = "none";
}
restartRosterTimerWhenSafe(300);
return false;
}
// Displays the right-click roster menu.
function showRosterContextMenu(eventObject, row, rosterRID) {
eventObject = eventObject || window.event;
hideRosterContextMenu(false);
rosterContextMenuOpen = true;
rosterSelectedRID = String(rosterRID || "");
pauseRosterUpdate();
if (row !== null) {
row.className += " context-selected-row";
selectedContextRow = row;
}
document.getElementById("<%= hfContextRID.ClientID %>").value = rosterRID;
document.getElementById("<%= hfContextCommand.ClientID %>").value = "";
document.getElementById("<%= hfContextValue.ClientID %>").value = "";
var menu = document.getElementById("rosterContextMenu");
if (!menu) { return false; }
var recordLabel = document.getElementById("tmsCtxRecordLabel");
if (recordLabel) { recordLabel.textContent = "Roster record #" + String(rosterRID || ""); }
/* Measure the real menu. Do not reserve a fixed 575px width, as the old
   three-level menu did. Flip the flyout when near the right edge. */
menu.style.visibility = "hidden";
menu.style.left = "0px";
menu.style.top = "0px";
menu.style.display = "block";
var menuWidth = menu.offsetWidth || 270;
var menuHeight = menu.offsetHeight || 460;
var browserWidth = window.innerWidth || document.documentElement.clientWidth;
var browserHeight = window.innerHeight || document.documentElement.clientHeight;
var mouseX = typeof eventObject.clientX === "number" ? eventObject.clientX : 0;
var mouseY = typeof eventObject.clientY === "number" ? eventObject.clientY : 0;
mouseX = Math.max(5, Math.min(mouseX, Math.max(5, browserWidth - menuWidth - 5)));
mouseY = Math.max(5, Math.min(mouseY, Math.max(5, browserHeight - menuHeight - 5)));
var flyoutWidth = 218;
var flipSubmenu = mouseX + menuWidth + flyoutWidth + 8 > browserWidth && mouseX >= flyoutWidth + 5;
if (menu.classList) { menu.classList.toggle("tms-context-flip", flipSubmenu); }
menu.style.left = mouseX + "px";
menu.style.top = mouseY + "px";
menu.style.visibility = "visible";
if (eventObject.preventDefault) { eventObject.preventDefault(); }
eventObject.returnValue = false;
return false;
}
// Hides the right-click roster menu and optionally resumes automatic refresh.
function hideRosterContextMenu(resumeTimer) {
var menu = document.getElementById("rosterContextMenu");
if (menu !== null) {
menu.style.display = "none";
}
rosterContextMenuOpen = false;
if (resumeTimer !== false && !rosterContextActionInProgress) {
restartRosterTimerWhenSafe(250);
}
}
// Returns the exact GPS Note text for the selected roster action.
function getRosterActionText(commandName) {
var actions = {
"ALONE": "ALONE",
"ALONE_SMS_BOTH": "ALONE BY SMS - Pickup_Drop-off",
"ALONE_SMS_DROPOFF": "ALONE BY SMS - Drop-off",
"ALONE_SMS_PICKUP": "ALONE BY SMS - Pickup",
"ALONE_CALL_BOTH": "ALONE BY CALL - Pickup_Drop-off",
"ALONE_CALL_DROPOFF": "ALONE BY CALL - Drop-off",
"ALONE_CALL_PICKUP": "ALONE BY CALL - Pickup",
"ALONE_EMAIL_BOTH": "ALONE BY EMAIL - Pickup_Drop-off",
"ALONE_EMAIL_DROPOFF": "ALONE BY EMAIL - Drop-off",
"ALONE_EMAIL_PICKUP": "ALONE BY EMAIL - Pickup",
"DELETE": "Deleted",
"SWITCHED": "Switched",
"NO_SHOW": "NO SHOW",
"CANCEL_ON_CALL": "CANCEL ON CALL"
};
return actions[commandName] || "";
}
// Formats the current browser date and time as dd/MM/yyyy HH:mm.
function getRosterClientTimestamp() {
var now = new Date();
function pad(value) {
return value < 10 ? "0" + value : String(value);
}
return pad(now.getDate()) + "/" +
pad(now.getMonth() + 1) + "/" +
now.getFullYear() + " " +
pad(now.getHours()) + ":" +
pad(now.getMinutes());
}
// Finds one editable TextBox inside a roster row by the server-control suffix.
function findRosterInputBySuffix(row, controlSuffix) {
if (row === null) {
return null;
}
var inputs = row.getElementsByTagName("input");
for (var i = 0; i < inputs.length; i++) {
if (inputs[i].id && inputs[i].id.indexOf(controlSuffix) >= 0) {
return inputs[i];
}
}
return null;
}
// Removes all action-related row colors before applying the selected one.
function clearRosterActionColor(row) {
if (row === null) {
return;
}
row.className = String(row.className || "")
.replace(/\bstatus-alone\b/g, "")
.replace(/\bstatus-deleted\b/g, "")
.replace(/\bstatus-switched\b/g, "")
.replace(/\bstatus-no-show\b/g, "")
.replace(/\bstatus-cancel\b/g, "")
.replace(/\bstatus-called\b/g, "")
.replace(/\s+/g, " ")
.replace(/^\s+|\s+$/g, "");
}
// Changes GPS Note, DM Note, and row color immediately without waiting for refresh.
function applyRosterActionImmediately(commandName) {
var row = selectedContextRow;
if (row === null) {
var rosterRID = document.getElementById("<%= hfContextRID.ClientID %>").value;
row = findRosterRowByRID(rosterRID);
}
var actionText = getRosterActionText(commandName);
if (row === null || actionText === "") {
return;
}
var gpsNoteText =
(commandName === "ALONE" || commandName.indexOf("ALONE_") === 0)
? "Alone"
: actionText;
var gpsNoteBox = findRosterInputBySuffix(row, "txtRosterGPSNote");
var dmNoteBox = findRosterInputBySuffix(row, "txtRosterDMNote");
if (gpsNoteBox !== null) {
gpsNoteBox.value = gpsNoteText;
}
if (dmNoteBox !== null) {
dmNoteBox.value =
actionText +
" - " +
getRosterClientTimestamp();
}
clearRosterActionColor(row);
row.setAttribute(
"data-gps-note",
gpsNoteText
);
applyImmediateGpsNoteColor(
row,
gpsNoteText
);
rosterSelectedRID = String(row.getAttribute("data-rid") || "");
selectedContextRow = row;
}
// Opens Add Flight from the exact Alone-style menu.
function openAddFlightPopupFromContext() {
hideRosterContextMenu(false);
return openAddFlightPopup();
}
// Executes the selected right-click menu command.
var tmsCurrentUserIsAdmin =
<% If Session("per") IsNot Nothing AndAlso
Convert.ToString(Session("per")) = "3" Then %>
true;
<% Else %>
false;
<% End If %>;
var tmsCurrentUserCanPermanentDelete =
<% If CanPermanentDeleteRosterRows Then %>
true;
<% Else %>
false;
<% End If %>;
function executeRosterCommand(commandName) {
var rosterRID = document.getElementById("<%= hfContextRID.ClientID %>").value;
if (rosterRID === "") {
alert("No roster row was selected.");
return false;
}
commandName = String(commandName || "").toUpperCase();
if (commandName === "INSERT") {
rosterContextActionInProgress = false;
hideRosterContextMenu(false);
return openInsertCrewPopup(rosterRID);
}
var commandValue = "";
if (commandName === "DELETE") {
if (!confirm("Are you sure you want to mark this record as deleted?")) {
return false;
}
}
if (commandName === "DELETE_PERMANENT") {
if (!tmsCurrentUserCanPermanentDelete) {
alert("You do not have permission to permanently delete roster rows.");
return false;
}
if (!confirm(
"Permanently delete this roster row from the database?\n\n" +
"This action cannot be undone."
)) {
return false;
}
}
if (commandName === "ADD_FLIGHT") {
rosterContextActionInProgress = false;
hideRosterContextMenu(false);
return openAddFlightPopup();
}
saveRosterGridPosition();
// A context-menu action must not restore focus to GPS Note or DM Note.
savedRosterFieldID = "";
savedRosterSelectionStart = -1;
savedRosterSelectionEnd = -1;
try {
if (document.activeElement && document.activeElement.blur) {
document.activeElement.blur();
}
} catch (focusError) {
}
applyRosterActionImmediately(commandName);
rosterContextActionInProgress = true;
rosterSelectedRID = String(rosterRID || "");
pauseRosterUpdate();
document.getElementById("<%= hfContextCommand.ClientID %>").value = commandName;
document.getElementById("<%= hfContextValue.ClientID %>").value = commandValue;
hideRosterContextMenu(false);
__doPostBack("<%= btnContextCommand.UniqueID %>", "");
return false;
}
// Initializes events used to close the right-click menu.
function initializeRosterContextMenu() {
var menu = document.getElementById("rosterContextMenu");
if (menu === null) {
return;
}
document.onmousedown = function (eventObject) {
eventObject = eventObject || window.event;
var target = eventObject.target || eventObject.srcElement;
var clickedInsideMenu = false;
var currentElement = target;
while (currentElement !== null) {
if (currentElement.id === "rosterContextMenu") {
clickedInsideMenu = true;
break;
}
currentElement = currentElement.parentNode;
}
if (!clickedInsideMenu) {
hideRosterContextMenu(true);
}
};
menu.onmousedown = function (eventObject) {
eventObject = eventObject || window.event;
if (eventObject.stopPropagation) {
eventObject.stopPropagation();
}
eventObject.cancelBubble = true;
};
}
// Returns true when the supplied element is an editable roster field.
function isEditableRosterField(element) {
if (element === null || element === undefined || element.tagName !== "INPUT") {
return false;
}
var className = " " + String(element.className || "") + " ";
return className.indexOf(" roster-cell-input ") >= 0;
}
// Saves the exact client ID and selection of the currently edited roster field.
function rememberRosterField(textBox) {
if (!isEditableRosterField(textBox)) {
return;
}
preferredRosterFocusID = "";
savedRosterFieldID = textBox.id || "";
savedRosterSelectionStart = -1;
savedRosterSelectionEnd = -1;
try {
if (typeof textBox.selectionStart === "number") {
savedRosterSelectionStart = textBox.selectionStart;
savedRosterSelectionEnd = textBox.selectionEnd;
}
} catch (ex) {
}
}
// Saves the active roster field immediately before an UpdatePanel request.
function rememberActiveRosterField() {
var activeElement = document.activeElement;
if (isEditableRosterField(activeElement)) {
rememberRosterField(activeElement);
}
}
// Restores focus to the exact roster field after an UpdatePanel refresh.
function restoreRememberedRosterField() {
if (!tmsRosterTabIsVisible()) return;
if (preferredRosterFocusID !== "") {
restorePreferredRosterFocus();
return;
}
if (savedRosterFieldID === "") {
return;
}
window.setTimeout(function () {
if (!tmsRosterTabIsVisible()) return;
var textBox = document.getElementById(savedRosterFieldID);
if (textBox === null) {
return;
}
textBox.focus();
try {
if (textBox.setSelectionRange) {
var startPosition = savedRosterSelectionStart;
var endPosition = savedRosterSelectionEnd;
if (startPosition < 0 || startPosition > textBox.value.length) {
startPosition = textBox.value.length;
}
if (endPosition < startPosition || endPosition > textBox.value.length) {
endPosition = startPosition;
}
textBox.setSelectionRange(startPosition, endPosition);
} else if (textBox.createTextRange) {
var range = textBox.createTextRange();
var legacyPosition = savedRosterSelectionStart;
if (legacyPosition < 0 || legacyPosition > textBox.value.length) {
legacyPosition = textBox.value.length;
}
range.collapse(true);
range.moveStart("character", legacyPosition);
range.moveEnd("character", 0);
range.select();
}
} catch (ex) {
}
pauseRosterUpdate();
}, 40);
}
// Resumes the timer after leaving an editable field, unless another roster field has focus.
function scheduleRosterResume() {
if (rosterResumeTimeout !== null) {
window.clearTimeout(rosterResumeTimeout);
}
rosterResumeTimeout = window.setTimeout(function () {
rosterResumeTimeout = null;
if (!isEditableRosterField(document.activeElement)) {
savedRosterFieldID = "";
savedRosterSelectionStart = -1;
savedRosterSelectionEnd = -1;
resumeRosterUpdate();
}
}, 250);
}
// Pauses automatic roster refresh while a field, menu, or popup is active.
function pauseRosterUpdate() {
var hiddenField = document.getElementById("<%= hfRosterEditing.ClientID %>");
if (hiddenField !== null) {
hiddenField.value = "1";
}
setRosterTimerEnabled(false);
}
// Resumes automatic roster refresh when no interaction remains active.
function resumeRosterUpdate() {
restartRosterTimerWhenSafe(250);
}
// Causes any editable roster TextBox to post back when Enter is pressed.
function rosterEditableKeyDown(eventObject, textBox) {
eventObject = eventObject || window.event;
var keyCode = eventObject.which || eventObject.keyCode;
if (keyCode !== 13) {
return true;
}
if (eventObject.preventDefault) {
eventObject.preventDefault();
}
eventObject.returnValue = false;
rememberRosterField(textBox);
pauseRosterUpdate();
saveRosterGridPosition();
window.setTimeout(function () {
if (typeof textBox.onchange === "function") {
textBox.onchange();
} else {
__doPostBack(textBox.name, "");
}
}, 10);
return false;
}
// Immediately submits the Bus TextBox when Enter is pressed.
function rosterBusKeyDown(eventObject, textBox) {
rememberRosterField(textBox);
return rosterEditableKeyDown(eventObject, textBox);
}
// Confirms the exact server-saved values without changing editor focus.
function confirmRosterActionSaved(rosterRID, gpsNote, dmNote, commandName) {
var row = findRosterRowByRID(String(rosterRID));
savedRosterFieldID = "";
savedRosterSelectionStart = -1;
savedRosterSelectionEnd = -1;
if (row !== null) {
var gpsNoteBox = findRosterInputBySuffix(row, "txtRosterGPSNote");
var dmNoteBox = findRosterInputBySuffix(row, "txtRosterDMNote");
if (gpsNoteBox !== null) {
gpsNoteBox.value = gpsNote;
}
if (dmNoteBox !== null) {
dmNoteBox.value = dmNote;
if (typeof window.tmsFitDMNoteToContent === "function") {
    window.tmsFitDMNoteToContent();
}
}
rosterSelectedRID = String(rosterRID);
selectedContextRow = row;
restoreRosterSelectedRow();
}
rosterContextActionInProgress = false;
hideRosterContextMenu(false);
restartRosterTimerWhenSafe(700);
}
// Removes a permanently deleted Admin row from the visible roster
// without reloading the complete GridView.
function confirmRosterRowPermanentlyDeleted(rosterRID) {
var row =
findRosterRowByRID(
String(rosterRID || "")
);
if (row && row.parentNode) {
row.parentNode.removeChild(row);
}
if (String(rosterSelectedRID || "") === String(rosterRID || "")) {
rosterSelectedRID = "";
selectedContextRow = null;
}
currentFocusedRosterRow = null;
rosterContextActionInProgress = false;
hideRosterContextMenu(false);
if (typeof resetRosterSearchReferences === "function") {
resetRosterSearchReferences();
}
if (typeof checkUncalledCrewAlerts === "function") {
checkUncalledCrewAlerts();
}
restartRosterTimerWhenSafe(500);
}
// Finds today's uncalled pickup nearest to the current clock time.
// Rows already called or carrying an exempt operational GPS Note are skipped.
function focusNearestUncalledPickupAroundNow() {
if (!rosterNeedsNearestUncalledFocus) {
return false;
}
var grid = document.getElementById("<%= gvRoster.ClientID %>");
if (!grid) {
return false;
}
var rows = grid.getElementsByTagName("tr");
var now = new Date();
var bestRow = null;
var bestDifference = null;
for (var i = 0; i < rows.length; i++) {
var rid = String(rows[i].getAttribute("data-rid") || "");
if (rid === "") {
continue;
}
var flightDate = String(rows[i].getAttribute("data-flight-date") || "");
var pickupTime = String(rows[i].getAttribute("data-pickup-time") || "");
var gpsNote = String(rows[i].getAttribute("data-gps-note") || "");
var gpsCall = String(rows[i].getAttribute("data-gps-call") || "");
if (hasCallValue(gpsCall) || isUncalledExemption(gpsNote)) {
continue;
}
var pickupDateTime =
parseRosterPickupDateTime(
flightDate,
pickupTime
);
if (!pickupDateTime) {
continue;
}
if (
pickupDateTime.getFullYear() !== now.getFullYear() ||
pickupDateTime.getMonth() !== now.getMonth() ||
pickupDateTime.getDate() !== now.getDate()
) {
continue;
}
var difference =
Math.abs(
pickupDateTime.getTime() -
now.getTime()
);
if (
bestDifference === null ||
difference < bestDifference
) {
bestDifference = difference;
bestRow = rows[i];
}
}
rosterNeedsNearestUncalledFocus = false;
if (!bestRow) {
return false;
}
if (typeof setRosterKeyboardFocusedRow === "function") {
setRosterKeyboardFocusedRow(bestRow);
}
if (typeof focusRosterRow === "function") {
focusRosterRow(bestRow);
} else if (typeof selectRosterRow === "function") {
selectRosterRow(bestRow, true);
}
return false;
}
// Wait until the GridView layout is complete before applying the focus.
function scheduleNearestUncalledPickupFocus() {
if (!rosterNeedsNearestUncalledFocus) {
return;
}
if (rosterNearestUncalledFocusTimer !== null) {
window.clearTimeout(rosterNearestUncalledFocusTimer);
}
rosterNearestUncalledFocusTimer =
window.setTimeout(
function () {
rosterNearestUncalledFocusTimer = null;
focusNearestUncalledPickupAroundNow();
},
180
);
}
// Adds clear hover instructions to roster cells that support double click.
function applyRosterDoubleClickTooltips() {
var grid =
document.getElementById("<%= gvRoster.ClientID %>");
if (!grid) {
return;
}
var elements =
grid.getElementsByTagName("*");
for (var i = 0; i < elements.length; i++) {
var id =
String(elements[i].id || "");
if (id.indexOf("lblMobile") >= 0) {
elements[i].title =
"Double click to call number";
}
if (id.indexOf("lblRosterDriver") >= 0) {
elements[i].title =
"Double click to show crew for this driver";
}
if (id.indexOf("lblRosterAddress") >= 0) {
elements[i].title =
window.tmsV30&&(tmsV30.hover||tmsV30.nav) ? ((tmsV30.hover?"Hover for live ETA":"Hover for satellite preview")+"; "+(tmsV30.nav?"double-click for live navigation":"double-click for full map")) : "Hover for satellite preview; double-click for full map";
}
if (id.indexOf("txtRosterBus") >= 0) {
elements[i].title =
tmsBusActionPopupForAdmin ? "Double click for Bus Locator or Call" : "Double click to open Bus Locator";
}
}
}
// Initializes the page after the first load and each partial postback.
function initializeRosterPage() {
initializeMainTabs();
initializeRosterDatePicker();
initializeRosterContextMenu();
resizeRosterGridViewport();
attachRosterScrollTracking();
restoreRosterGridPosition();
restoreRosterMailIcons();
applyRosterDoubleClickTooltips();
/*
IMPORTANT:
Do NOT schedule the "nearest uncalled pickup around current time"
focus here. initializeRosterPage() also runs after every UpdatePanel
refresh, which can make the GridView jump to a row near system time
before the saved scroll position is restored.
*/
}
// Registers ASP.NET AJAX partial-postback events.
function initializePartialPostbackEvents() {
if (typeof Sys === "undefined" || !Sys.WebForms || !Sys.WebForms.PageRequestManager) {
initializeRosterPage();
return;
}
var requestManager = Sys.WebForms.PageRequestManager.getInstance();
requestManager.add_beginRequest(function () {
/*
Once any ASP.NET postback starts, the initial automatic
time-based roster focus is permanently cancelled for this page.
This prevents a pending first-load focus timer from firing
during Manual Refresh or the 60-second automatic refresh.
*/
rosterNeedsNearestUncalledFocus = false;
if (rosterNearestUncalledFocusTimer !== null) {
window.clearTimeout(rosterNearestUncalledFocusTimer);
rosterNearestUncalledFocusTimer = null;
}
if (preferredRosterFocusID !== "") {
savedRosterFieldID = "";
savedRosterSelectionStart = -1;
savedRosterSelectionEnd = -1;
} else if (!rosterContextActionInProgress) {
rememberActiveRosterField();
} else {
savedRosterFieldID = "";
savedRosterSelectionStart = -1;
savedRosterSelectionEnd = -1;
}
saveRosterGridPosition();
rosterRefreshInProgress = true;
var overlay = document.getElementById("refreshOverlay");
if (overlay !== null) {
overlay.style.display = "none";
}
});
requestManager.add_endRequest(function () {
var overlay = document.getElementById("refreshOverlay");
if (overlay !== null) {
overlay.style.display = "none";
}
resetRosterSearchReferences();
initializeRosterPage();
restoreRosterSelectedRow();
restoreRosterGridPosition();
window.setTimeout(function () {
restoreRosterGridPosition();
if (window.requestAnimationFrame) {
window.requestAnimationFrame(function () {
restoreRosterGridPosition();
});
}
}, 0);
if (preferredRosterFocusID !== "") {
restorePreferredRosterFocus();
preferredRosterFocusID = "";
} else if (!rosterContextActionInProgress) {
restoreRememberedRosterField();
}
rosterRefreshInProgress = false;
if (rosterContextActionInProgress) {
rosterContextActionInProgress = false;
restartRosterTimerWhenSafe(700);
} else if (!rosterInsertPopupOpen &&
!isEditableRosterField(document.activeElement)) {
restartRosterTimerWhenSafe(300);
}
});
initializeRosterPage();
/*
Run the time-based positioning exactly once, only on the genuine
first full browser load. It is deliberately NOT called from
initializeRosterPage(), so partial postbacks cannot trigger it.
*/
scheduleNearestUncalledPickupFocus();
}
// Closes the context menu when Escape is pressed.
document.onkeydown = function (eventObject) {
eventObject = eventObject || window.event;
var keyCode = eventObject.keyCode || eventObject.which;
if ((eventObject.ctrlKey || eventObject.metaKey) && keyCode === 70) {
if (eventObject.preventDefault) {
eventObject.preventDefault();
}
eventObject.returnValue = false;
var rosterTab = document.getElementById("tabRoster");
if (rosterTab && (" " + rosterTab.className + " ").indexOf(" active ") < 0) {
var rosterButton = document.querySelector(".main-tab-button[data-tab-id='tabRoster']");
showMainTab("tabRoster", rosterButton);
}
var findBox = getRosterSearchBox();
if (findBox) {
preferRosterSearchFocus(findBox);
findBox.focus();
try { findBox.select(); } catch (selectError) { }
}
return false;
}
if (keyCode === 27) {
closeBusActions();
hideRosterContextMenu(true);
clearRosterSearch();
}
};
if (window.addEventListener) {
window.addEventListener("load", initializePartialPostbackEvents, false);
window.addEventListener("resize", resizeRosterGridViewport, false);
} else if (window.attachEvent) {
window.attachEvent("onload", initializePartialPostbackEvents);
window.attachEvent("onresize", resizeRosterGridViewport);
}
// Numbers are loaded live from dbo.BusMobileNumbers via DriverBusManagement.aspx.
var tmsSelectedBusMobile = "";
var tmsBusMobileRequestId = 0;
function loadBusMobileFromSQL(busNumber) {
var requestId = ++tmsBusMobileRequestId;
var mobileLabel = document.getElementById("tmsBusSelectedMobile");
var callButton = document.getElementById("tmsBusCallButton");
mobileLabel.textContent = "Loading mobile number...";
callButton.disabled = true;
tmsSelectedBusMobile = "";
var xhr = new XMLHttpRequest();
xhr.open("POST", "DriverBusManagement.aspx/GetBusMobileNumber", true);
xhr.setRequestHeader("Content-Type", "application/json; charset=utf-8");
xhr.onreadystatechange = function () {
 if (xhr.readyState !== 4 || requestId !== tmsBusMobileRequestId) return;
 var label = document.getElementById("tmsBusSelectedMobile");
 var btn = document.getElementById("tmsBusCallButton");
 if (xhr.status !== 200) {
  label.textContent = "Unable to retrieve bus mobile number";
  document.getElementById("tmsBusActionsMessage").textContent = "Please check your TMS login and database connection.";
  return;
 }
 try {
  var data = JSON.parse(xhr.responseText);
  var mobile = String(data.d || "").replace(/[^0-9]/g, "");
  tmsSelectedBusMobile = mobile;
  label.textContent = mobile ? "Mobile: " + mobile : "No mobile number registered for this bus";
  btn.disabled = !mobile;
  btn.title = mobile ? "Call " + mobile + " using Cisco WebDialer" : "No mobile number registered";
 } catch (error) {
  label.textContent = "Unable to read bus mobile number";
 }
};
xhr.send(JSON.stringify({busNumber: busNumber}));
}
// Admin (per=3) sees the bus actions popup. All other signed-in users open the locator directly.
var tmsBusActionPopupForAdmin = <%= If(Convert.ToString(Session("per")) = "2" OrElse Convert.ToString(Session("per")) = "3" OrElse Convert.ToString(Session("per")) = "5", "true", "false") %>;
var tmsSelectedBusActionNumber = "";
function normalizeBusActionNumber(value) {
return String(value || "").replace(/\s+/g, "").replace(/[\u2010-\u2015]/g, "-").replace(/^\s+|\s+$/g, "").toUpperCase();
}
function openBusActions(busTextBox) {
if (!busTextBox) return false;
var busNumber = normalizeBusActionNumber(busTextBox.value);
if (!busNumber) { alert("Please enter or select a bus number first."); return false; }
// Only Transportation Officers (4) and other non-2/3/5 users open the locator directly.
if (!tmsBusActionPopupForAdmin) return openBusLocatorForNumber(busNumber);
// Do not interrupt the existing edit/save logic. The dialog is client-side.
saveRosterGridPosition();
tmsSelectedBusActionNumber = busNumber;
var overlay = document.getElementById("tmsBusActionsOverlay");
if (!overlay) return false;
document.getElementById("tmsBusSelectedNumber").textContent = busNumber;
document.getElementById("tmsBusActionsMessage").textContent = "";
overlay.style.display = "flex";
loadBusMobileFromSQL(busNumber);
return false;
}
function closeBusActions() {
++tmsBusMobileRequestId;
var overlay = document.getElementById("tmsBusActionsOverlay");
if (overlay) overlay.style.display = "none";
return false;
}
function selectBusLocatorAction() {
var bus = tmsSelectedBusActionNumber;
closeBusActions();
return openBusLocatorForNumber(bus);
}
function selectBusCallAction() {
var mobile = tmsSelectedBusMobile;
if (!mobile) {
 document.getElementById("tmsBusActionsMessage").textContent = "No mobile number is registered for this bus.";
 return false;
}
// Dial the stored bus mobile number exactly as provided (without a prefixed zero).
var dialMobile = mobile;
var url = buildWebDialerUrl(dialMobile);
if (!url) return false;
// This matches the existing crew call integration; no GPS Call Time is written.
var callWindow = window.open(url, "CiscoWebDialerWindow", "width=1100,height=750,resizable=yes,scrollbars=yes,toolbar=yes,location=yes,status=yes");
if (!callWindow) { document.getElementById("tmsBusActionsMessage").textContent = "Please allow popups for this website."; return false; }
closeBusActions();
callWindow.focus();
return false;
}

// Opens the bus locator without refreshing the roster GridView.
// The URL is retrieved through an ASP.NET PageMethod.
function openBusLocatorForNumber(busNumber) {
busNumber = String(busNumber || "").replace(/^\s+|\s+$/g, "");
if (busNumber === "") {
alert("Please enter or select a bus number first.");
return false;
}
if (typeof PageMethods === "undefined" ||
typeof PageMethods.GetBusLocatorUrl !== "function") {
alert("The bus locator service is not available.");
return false;
}
saveRosterGridPosition();
/*
* Open the window immediately inside the double-click event.
* This prevents popup blocking while the database lookup runs.
*/
var locatorWindow = window.open(
"about:blank",
"BusLocatorWindow",
"resizable=yes,scrollbars=yes,toolbar=yes,location=yes,status=yes"
);
if (locatorWindow === null) {
alert("Please allow popups for this website.");
return false;
}
try {
locatorWindow.document.open();
locatorWindow.document.write(
"<!DOCTYPE html>" +
"<html><head><title>Bus Locator</title></head>" +
"<body style='margin:0;background:#f3f5f7;font-family:Tahoma,Arial,sans-serif;'>" +
"<div style='position:absolute;top:50%;left:50%;" +
"transform:translate(-50%,-50%);" +
"padding:18px 24px;background:#ffffff;" +
"border:1px solid #ccd6df;border-radius:10px;" +
"box-shadow:0 6px 22px rgba(0,0,0,.15);" +
"font-weight:bold;color:#203d5e;'>" +
"Opening bus locator..." +
"</div>" +
"<" + "/body><" + "/html>"
);
locatorWindow.document.close();
} catch (ignoreWriteError) {
}
PageMethods.GetBusLocatorUrl(
busNumber,
function (locatorUrl) {
locatorUrl =
String(locatorUrl || "")
.replace(/^\s+|\s+$/g, "");
if (locatorUrl === "") {
try {
locatorWindow.close();
} catch (ignoreCloseError) {
}
alert(
"No locator address was found for bus '" +
busNumber +
"'."
);
return;
}
try {
locatorWindow.location.replace(locatorUrl);
locatorWindow.focus();
} catch (replaceError) {
try {
locatorWindow.location.href = locatorUrl;
locatorWindow.focus();
} catch (openError) {
alert(
"Unable to open bus locator.\n" +
openError.message
);
}
}
},
function (error) {
try {
locatorWindow.close();
} catch (ignoreCloseError) {
}
var message =
"Unable to open bus locator.";
if (error && error.get_message) {
message += "\n" + error.get_message();
}
alert(message);
}
);
return false;
}
// Opens the protected fleet-wide locator in the current browser tab.
// BusLocator.aspx checks permission and redirects directly to locator 9999.
function openAllBusLocator() {
window.location.href = "BusLocator.aspx";
return false;
}
// Opens the pickup notification email for the double-clicked roster row.
function sendPickupEmailFromRow(rowElement) {
if (!rowElement) {
return false;
}
var crewId = rowElement.getAttribute("data-crew-id") || "";
var crewName = rowElement.getAttribute("data-crew-name") || "";
crewId = String(crewId).replace(/^\s+|\s+$/g, "");
crewName = String(crewName).replace(/^\s+|\s+$/g, "");
if (crewId === "") {
alert("The crew ID is not available.");
return false;
}
return openPickupNotificationEmail(
crewId,
crewName,
rowElement
);
}
// Opens the crew search popup.
function openCrewSearchPopup() {
var modal = document.getElementById("crewSearchModal");
if (modal) {
modal.style.display = "block";
}
return false;
}
// Closes the crew search popup.
function closeCrewSearchPopup() {
var modal = document.getElementById("crewSearchModal");
if (modal) {
modal.style.display = "none";
}
return false;
}
// Executes crew directory search when Enter is pressed.
function crewQuickSearchKeyDown(eventObject) {
eventObject = eventObject || window.event;
var keyCode = eventObject.keyCode || eventObject.which;
if (keyCode === 13) {
if (eventObject.preventDefault) {
eventObject.preventDefault();
}
eventObject.returnValue = false;
__doPostBack("<%= btnCrewQuickSearch.UniqueID %>", "");
return false;
}
return true;
}
// Opens a pickup notification email for the crew displayed in the search popup.
function sendPickupEmailFromSearch() {
var crewIdBox = document.getElementById("<%= txtCrewSearchID.ClientID %>");
var crewNameBox = document.getElementById("<%= txtCrewSearchName.ClientID %>");
var crewId = crewIdBox ? crewIdBox.value : "";
var crewName = crewNameBox ? crewNameBox.value : "";
crewId = String(crewId || "").replace(/^\s+|\s+$/g, "");
crewName = String(crewName || "").replace(/^\s+|\s+$/g, "");
if (crewId === "") {
alert("No crew record is selected.");
return false;
}
return openPickupNotificationEmail(
crewId,
crewName,
null
);
}
// Calls the phone number displayed in the search popup.
function callCrewFromSearch() {
var phoneBox = document.getElementById("<%= txtCrewSearchPhone.ClientID %>");
var phone = phoneBox ? phoneBox.value : "";
var webDialerUrl = buildWebDialerUrl(phone);
if (webDialerUrl === "") {
alert("No valid mobile number was found.");
return false;
}
var callWindow = window.open(
webDialerUrl,
"CiscoWebDialerWindow",
"width=1100,height=750,resizable=yes,scrollbars=yes,toolbar=yes,location=yes,status=yes"
);
if (callWindow === null) {
alert("Please allow popups for this website.");
}
return false;
}
// Opens the recipient selector before launching the pickup notification email.
var pendingPickupEmailCrewID = "";
var pendingPickupEmailCrewName = "";
var pendingPickupEmailRosterRID = "";
function openPickupNotificationEmail(crewId, crewName, rowElement) {
pendingPickupEmailCrewID =
String(crewId || "").replace(/^\s+|\s+$/g, "");
pendingPickupEmailCrewName =
String(crewName || "").replace(/^\s+|\s+$/g, "");
pendingPickupEmailRosterRID =
rowElement
? String(rowElement.getAttribute("data-rid") || "")
: "";
if (pendingPickupEmailCrewID === "") {
alert("The crew ID is not available.");
return false;
}
var popup =
document.getElementById("pickupEmailPopup");
var toText =
document.getElementById("pickupEmailToText");
if (toText) {
toText.innerHTML =
htmlEncodeClient(
pendingPickupEmailCrewID + "@rj.com"
);
}
// Default each new email to Copy All.
var all =
document.getElementById("pickupEmailCCAll");
if (all) {
all.checked = true;
}
var boxes =
document.getElementsByClassName("pickup-email-cc-item");
for (var i = 0; i < boxes.length; i++) {
boxes[i].checked = true;
}
var otherCC =
document.getElementById("pickupEmailOtherCC");
if (otherCC) {
otherCC.value = "";
}
if (popup) {
popup.style.display = "block";
}
return false;
}
function closePickupEmailPopup() {
var popup =
document.getElementById("pickupEmailPopup");
if (popup) {
popup.style.display = "none";
}
return false;
}
function togglePickupEmailCCAll(checkBox) {
var boxes =
document.getElementsByClassName("pickup-email-cc-item");
for (var i = 0; i < boxes.length; i++) {
boxes[i].checked =
checkBox ? checkBox.checked : false;
}
}
function syncPickupEmailCCAll() {
var all =
document.getElementById("pickupEmailCCAll");
var boxes =
document.getElementsByClassName("pickup-email-cc-item");
if (!all) {
return;
}
var allChecked = true;
for (var i = 0; i < boxes.length; i++) {
if (!boxes[i].checked) {
allChecked = false;
break;
}
}
all.checked = allChecked;
}
function sendSelectedPickupEmail() {
if (pendingPickupEmailCrewID === "") {
alert("No crew record is selected.");
return false;
}
var toAddress =
pendingPickupEmailCrewID + "@rj.com";
var selectedCC = [];
var boxes =
document.getElementsByClassName("pickup-email-cc-item");
for (var i = 0; i < boxes.length; i++) {
if (boxes[i].checked) {
selectedCC.push(
String(boxes[i].value || "")
);
}
}
var otherCCBox =
document.getElementById("pickupEmailOtherCC");
var otherCCText =
otherCCBox
? String(otherCCBox.value || "")
: "";
if (otherCCText !== "") {
var otherAddresses =
otherCCText.split(";");
for (var o = 0; o < otherAddresses.length; o++) {
var address =
String(otherAddresses[o] || "")
.replace(/^\s+|\s+$/g, "");
if (address !== "") {
selectedCC.push(address);
}
}
}
var subject =
"Pickup Notification";
var body =
"Dear,\r\n\r\n" +
"Please contact Transportation Control Room ASAP on 064793660.\r\n\r\n\r\n" +
"Regards,\r\n\r\n" +
"Transportation Control Room\r\n" +
"AIRPORT SERVICES\r\n" +
"Tel: +962-6-4793660\r\n" +
"Email: TCR@rj.com\r\n" +
"Queen Alia International Airport\r\n" +
"Amman, Jordan\r\n" +
"www.rj.com";
/*
* Outlook Desktop expects semicolon-separated recipients.
*
* IMPORTANT:
* Do NOT encode the semicolon separator itself. Some Outlook
* versions then treat the next query parameter as part of CC
* (for example: "&subject=Pickup Notification" appears in CC).
*
* Encode each address separately and join using a literal ";".
* Also omit the cc parameter completely when no CC is selected.
*/
var cleanCC = [];
for (var c = 0; c < selectedCC.length; c++) {
var ccAddress =
String(selectedCC[c] || "")
.replace(/^\s+|\s+$/g, "");
if (ccAddress !== "") {
cleanCC.push(
encodeURIComponent(ccAddress)
);
}
}
var queryParts = [];
if (cleanCC.length > 0) {
queryParts.push(
"cc=" + cleanCC.join(";")
);
}
queryParts.push(
"subject=" + encodeURIComponent(subject)
);
queryParts.push(
"body=" + encodeURIComponent(body)
);
var mailtoUrl =
"mailto:" +
encodeURIComponent(toAddress) +
"?" +
queryParts.join("&");
function launchPickupMail() {
closePickupEmailPopup();
try {
var mailLink =
document.createElement("a");
mailLink.href = mailtoUrl;
mailLink.style.display = "none";
document.body.appendChild(mailLink);
if (mailLink.click) {
mailLink.click();
} else {
window.location.href = mailtoUrl;
}
document.body.removeChild(mailLink);
} catch (mailError) {
window.location.href = mailtoUrl;
}
}
if (pendingPickupEmailRosterRID !== "") {
var emailRID =
String(pendingPickupEmailRosterRID);
var emailRow =
findRosterRowByRID(emailRID);
/*
* Persist the envelope first. This makes the icon survive
* GridView refreshes, logout/login, and other workstations.
*/
if (typeof PageMethods !== "undefined" &&
PageMethods.MarkPickupEmailSent) {
PageMethods.MarkPickupEmailSent(
parseInt(emailRID, 10),
function (updatedEnglishName) {
if (emailRow) {
emailRow.setAttribute(
"data-email-sent",
"1"
);
var nameCells =
emailRow.getElementsByTagName("td");
if (nameCells && nameCells.length > 4) {
var nameCell = nameCells[4];
if (typeof nameCell.textContent !== "undefined") {
nameCell.textContent =
String(updatedEnglishName || "");
} else {
nameCell.innerText =
String(updatedEnglishName || "");
}
nameCell.setAttribute(
"data-mail-icon",
"1"
);
}
try {
window.sessionStorage.setItem(
getRosterEmailStorageKey(emailRID),
"1"
);
} catch (storageError) {
}
}
launchPickupMail();
},
function (error) {
var message =
"The pickup email record could not be saved to the database.";
if (error && error.get_message) {
message += "\\n" + error.get_message();
}
message +=
"\\n\\nOpen the email anyway?";
if (window.confirm(message)) {
if (emailRow) {
addRosterMailIcon(emailRow);
}
launchPickupMail();
}
}
);
return false;
}
if (emailRow) {
addRosterMailIcon(emailRow);
}
}
launchPickupMail();
return false;
}
function getRosterEmailStorageKey(rosterRID) {
return "tmsPickupEmailSent_" + String(rosterRID || "");
}
function markRosterEmailSentVisualOnly(rowElement) {
if (!rowElement) {
return;
}
var rosterRID =
String(
rowElement.getAttribute("data-rid") || ""
);
if (rosterRID !== "") {
try {
window.sessionStorage.setItem(
getRosterEmailStorageKey(rosterRID),
"1"
);
} catch (storageError) {
}
}
addRosterMailIcon(rowElement);
}
function markRosterEmailSent(rowElement) {
if (!rowElement) {
return;
}
var rosterRID =
String(rowElement.getAttribute("data-rid") || "");
if (rosterRID !== "") {
try {
window.sessionStorage.setItem(
getRosterEmailStorageKey(rosterRID),
"1"
);
} catch (storageError) {
}
}
markRosterEmailSentVisualOnly(rowElement);
if (rosterRID !== "" &&
typeof PageMethods !== "undefined" &&
PageMethods.MarkPickupEmailSent) {
PageMethods.MarkPickupEmailSent(
parseInt(rosterRID, 10),
function () {
rowElement.setAttribute("data-email-sent", "1");
},
function (error) {
var message =
"The email was opened, but the email notification " +
"record could not be saved to the roster.";
if (error && error.get_message) {
message += "\\n" + error.get_message();
}
alert(message);
}
);
}
}
function addRosterMailIcon(rowElement) {
if (!rowElement) {
return;
}
var cells =
rowElement.getElementsByTagName("td");
// English Name is column 5 => zero-based cell index 4.
if (!cells || cells.length <= 4) {
return;
}
var nameCell = cells[4];
var existingNameText =
String(
typeof nameCell.textContent !== "undefined"
? nameCell.textContent
: nameCell.innerText
);
if (existingNameText.indexOf("✉") >= 0) {
nameCell.setAttribute("data-mail-icon", "1");
return;
}
if (nameCell.getAttribute("data-mail-icon") === "1") {
return;
}
var icon =
document.createElement("span");
icon.className = "roster-mail-icon";
icon.title = "Pickup notification email opened";
icon.innerHTML = "&#9993;";
nameCell.appendChild(icon);
nameCell.setAttribute("data-mail-icon", "1");
}
function restoreRosterMailIcons() {
var grid =
document.getElementById("<%= gvRoster.ClientID %>");
if (!grid) {
return;
}
var rows =
grid.getElementsByTagName("tr");
for (var i = 0; i < rows.length; i++) {
var rosterRID =
String(rows[i].getAttribute("data-rid") || "");
if (rosterRID === "") {
continue;
}
var databaseEmailSent =
String(
rows[i].getAttribute("data-email-sent") || ""
) === "1";
var sessionEmailSent = false;
try {
sessionEmailSent =
window.sessionStorage.getItem(
getRosterEmailStorageKey(rosterRID)
) === "1";
} catch (storageError) {
}
if (databaseEmailSent || sessionEmailSent) {
addRosterMailIcon(rows[i]);
}
}
}
// Shows a main application tab without reloading previously opened tabs.
function toggleV32ManagementMenu(button) {
    var shell=document.getElementById('v32ManagementShell');
    if(!shell)return false;
    var collapsed=shell.classList.toggle('menu-collapsed');
    button.setAttribute('aria-expanded',String(!collapsed));
    return false;
}
function toggleV32CrewGroup(button) {
    var shell=document.getElementById('v32ManagementShell'),group=document.getElementById('v32CrewGroup');
    if(!shell||!group)return false;
    if(shell.classList.contains('menu-collapsed')){
        shell.classList.remove('menu-collapsed');
        shell.querySelector('.v32-menu-toggle').setAttribute('aria-expanded','true');
        group.classList.add('open');
    }else group.classList.toggle('open');
    button.setAttribute('aria-expanded',String(group.classList.contains('open')));
    return false;
}
// The existing CrewModification form remains intact. Use a single outer list
// and collapse the duplicate inner sidebar, without replacing the crew code-behind.
function v32ApplyCrewView(frame) {
    try {
        var win=frame.contentWindow,doc=frame.contentDocument;
        if(!doc||!doc.getElementById('modificationShell'))return;
        var style=doc.getElementById('v32EmbeddedCrewStyle');
        if(!style){
            style=doc.createElement('style');style.id='v32EmbeddedCrewStyle';
            style.textContent='#modificationShell .side-menu{display:none!important} #modificationShell .content-area{left:0!important}';
            doc.head.appendChild(style);
        }
        var view=frame.getAttribute('data-crew-view')||'crewSearchView';
        if(typeof win.showModificationView==='function'&&doc.getElementById(view)){
            win.showModificationView(view,doc.getElementById(view==='crewAddView'?'menuCrewAdd':'menuCrewSearch'));
        }
    }catch(e){if(window.console)console.warn('Crew management frame integration:',e);}
}
function showManagementSubTab(button) {
    var root=document.getElementById('tabCrewModification');
    if(!root||!button||!root.contains(button))return false;
    var id=button.getAttribute('data-management-page'),page=document.getElementById(id);
    if(!page||!root.contains(page))return false;
    var buttons=root.querySelectorAll('[data-management-page]'),pages=root.querySelectorAll('.v32-management-page');
    for(var i=0;i<buttons.length;i++)buttons[i].classList.toggle('active',buttons[i]===button);
    for(var j=0;j<pages.length;j++)pages[j].classList.toggle('active',pages[j]===page);
    var parent=document.getElementById('v32CrewParent'),group=document.getElementById('v32CrewGroup');
    if(parent)parent.classList.toggle('active',id==='managementCrew');
    if(id==='managementCrew'&&group){group.classList.add('open');parent.setAttribute('aria-expanded','true');}
    var view=button.getAttribute('data-crew-view')||'';
    var frame=page.querySelector('iframe');
    if(!frame){
        frame=document.createElement('iframe');frame.title=id==='managementCrew'?'Crew Modification':'Bus & Driver Management';
        if(id==='managementCrew'){
            frame.setAttribute('data-crew-view',view);
            frame.addEventListener('load',function(){v32ApplyCrewView(frame);});
        }
        frame.src=page.getAttribute('data-page-url');page.innerHTML='';page.appendChild(frame);
        page.setAttribute('data-loaded','1');
    }else if(id==='managementCrew'&&frame.getAttribute('data-crew-view')!==view){
        frame.setAttribute('data-crew-view',view);v32ApplyCrewView(frame);
    }
    try{sessionStorage.setItem('tmsActiveManagementSubTab',id);sessionStorage.setItem('tmsActiveManagementCrewView',view);}catch(e){}
    return false;
}
function initializeManagementSubTabs() {
    var root=document.getElementById('tabCrewModification');if(!root)return;
    var active=root.querySelector('[data-management-page].active');if(active)return;
    var buttons=root.querySelectorAll('[data-management-page]');if(!buttons.length)return;
    var id='',view='';try{id=sessionStorage.getItem('tmsActiveManagementSubTab');view=sessionStorage.getItem('tmsActiveManagementCrewView')||'';}catch(e){}
    var chosen=buttons[0];
    for(var i=0;i<buttons.length;i++)if(buttons[i].getAttribute('data-management-page')===id&&(id!=='managementCrew'||(buttons[i].getAttribute('data-crew-view')===(view||'crewSearchView')))){chosen=buttons[i];break;}
    showManagementSubTab(chosen);
}

function tmsRosterTabIsVisible() {
    var roster = document.getElementById('tabRoster');
    return !!(roster && roster.classList.contains('active'));
}
var tmsTabRosterPosition = null;
function showMainTab(tabId, clickedButton) {
    var selectedPage = document.getElementById(tabId);
    if (!selectedPage) return false;
    var oldPage = document.querySelector('.main-tab-page.active');
    if (oldPage && oldPage.id === 'tabRoster' && tabId !== 'tabRoster') {
        var pane = getRosterScrollElement();
        if (pane) tmsTabRosterPosition = {top:pane.scrollTop,left:pane.scrollLeft};
    }
    var pages = document.getElementsByClassName('main-tab-page');
    var buttons = document.getElementsByClassName('main-tab-button');
    var i;
    for (i=0;i<pages.length;i++) pages[i].classList.toggle('active',pages[i]===selectedPage);
    for (i=0;i<buttons.length;i++) buttons[i].classList.toggle('active',buttons[i].getAttribute('data-tab-id')===tabId);
    // Never replace or reassign the URL of an existing frame on a tab switch.
    var pageUrl = selectedPage.getAttribute('data-page-url');
    if (tabId !== 'tabRoster' && pageUrl && !selectedPage.querySelector('iframe')) {
        var frame = document.createElement('iframe');
        frame.className = 'main-tab-frame';
        frame.setAttribute('frameborder','0');
        frame.src = pageUrl;
        selectedPage.innerHTML = '';
        selectedPage.appendChild(frame);
        selectedPage.setAttribute('data-loaded','1');
    }
    try { window.sessionStorage.setItem('tmsActiveMainTab',tabId); } catch(e) {}
    if (tabId === 'tabCrewModification') initializeManagementSubTabs();
    if (tabId === 'tabReport' && !selectedPage.querySelector('.report-subtab-page.active iframe')) initializeReportSubTabs();
    if (tabId === 'tabRoster') {
        window.setTimeout(function(){
            if (!tmsRosterTabIsVisible()) return;
            resizeRosterGridViewport();
            if(tmsTabRosterPosition){
                var pane=getRosterScrollElement();
                if(pane){
                    savedRosterScrollTop=tmsTabRosterPosition.top;
                    savedRosterScrollLeft=tmsTabRosterPosition.left;
                    pane.scrollTop=savedRosterScrollTop; pane.scrollLeft=savedRosterScrollLeft;
                    if(typeof saveRosterScrollPosition==='function') saveRosterScrollPosition();
                }
                tmsTabRosterPosition=null;
            }else restoreRosterGridPosition();
        },20);
    }
    return false;
}
// Opens one page inside the Report tab and lazy-loads it once.
function showReportSubTab(pageId, clickedButton) {
var reportContainer =
document.getElementById("tabReport");
if (!reportContainer) {
return false;
}
var pages =
reportContainer.getElementsByTagName("div");
var buttons =
reportContainer.getElementsByTagName("input");
var i;
for (i = 0; i < pages.length; i++) {
if (
(" " + String(pages[i].className || "") + " ")
.indexOf(" report-subtab-page ") >= 0
) {
pages[i].className =
String(pages[i].className || "")
.replace(/\s*active/g, "");
}
}
for (i = 0; i < buttons.length; i++) {
if (
(" " + String(buttons[i].className || "") + " ")
.indexOf(" report-subtab-button ") >= 0
) {
buttons[i].className =
String(buttons[i].className || "")
.replace(/\s*active/g, "");
}
}
var selectedPage =
document.getElementById(pageId);
if (!selectedPage) {
return false;
}
selectedPage.className += " active";
if (clickedButton) {
clickedButton.className += " active";
}
if (!selectedPage.querySelector("iframe")) {
var pageUrl =
selectedPage.getAttribute("data-page-url");
if (pageUrl && pageUrl !== "") {
selectedPage.innerHTML =
'<iframe frameborder="0"></iframe>';
var frame =
selectedPage.getElementsByTagName("iframe")[0];
frame.src =
pageUrl;
selectedPage.setAttribute(
"data-loaded",
"1"
);
}
}
try {
window.sessionStorage.setItem(
"tmsActiveReportSubTab",
pageId
);
} catch (storageError) {
}
return false;
}
// Restores the last Report sub-tab. If the saved SQL tool tab
// is no longer permitted, it safely falls back to Reports.
function initializeReportSubTabs() {
var reportContainer =
document.getElementById("tabReport");
if (!reportContainer) {
return;
}
var pageId =
"reportPageReports";
try {
pageId =
window.sessionStorage.getItem(
"tmsActiveReportSubTab"
) ||
"reportPageReports";
} catch (storageError) {
}
if (!document.getElementById(pageId)) {
pageId =
"reportPageReports";
}
var buttonId =
pageId === "reportPageSqlDataTool"
? "btnReportSqlDataTool"
: "btnReportPage";
showReportSubTab(
pageId,
document.getElementById(buttonId)
);
}
// Restores the tab selected by the user during this browser session.
function initializeMainTabs() {
// The tab shell is outside the roster UpdatePanel. Keep its live iframe and view.
var currentPage = document.querySelector('.main-tab-page.active');
var currentButton = document.querySelector('.main-tab-button.active[data-tab-id]');
if (window.tmsMainTabsInitialized && currentPage && currentButton &&
    currentButton.getAttribute('data-tab-id') === currentPage.id) return;
var selectedTabId = "tabRoster";
try {
selectedTabId =
window.sessionStorage.getItem("tmsActiveMainTab") ||
"tabRoster";
} catch (storageError) {
}
var buttons = document.getElementsByClassName("main-tab-button");
var selectedButton = null;
var i;
for (i = 0; i < buttons.length; i++) {
if (buttons[i].getAttribute("data-tab-id") === selectedTabId) {
selectedButton = buttons[i];
break;
}
}
if (!document.getElementById(selectedTabId)) {
selectedTabId = "tabRoster";
selectedButton = buttons.length > 0 ? buttons[0] : null;
}
showMainTab(selectedTabId, selectedButton);
window.tmsMainTabsInitialized = true;
}
</script>
<script type="text/javascript">
    /*
    =====================================================
    PRESERVE GRIDVIEW SCROLL POSITION
    Keeps vertical and horizontal position after
    UpdatePanel, timer, manual, and full-page refreshes.
    ===================================================== */
    var rosterSavedScrollTop = 0;
    var rosterSavedScrollLeft = 0;
    function getRosterScrollContainer() {
        var viewport = document.getElementById("rosterGridViewport");
        if (viewport === null) {
            return null;
        }
        if (viewport.querySelector) {
            return viewport.querySelector(".tms-grid-scroll");
        }
        var divs = viewport.getElementsByTagName("div");
        for (var i = 0; i < divs.length; i++) {
            if ((" " + divs[i].className + " ").indexOf(" tms-grid-scroll ") >= 0) {
                return divs[i];
            }
        }
        return null;
    }
    function saveRosterScrollPosition() {
if (!tmsRosterTabIsVisible()) return;
        var scrollContainer = getRosterScrollContainer();
        if (scrollContainer === null) {
            return;
        }
        rosterSavedScrollTop = scrollContainer.scrollTop;
        rosterSavedScrollLeft = scrollContainer.scrollLeft;
        try {
            window.sessionStorage.setItem(
"TMS_RosterScrollTop",
rosterSavedScrollTop.toString()
);
            window.sessionStorage.setItem(
"TMS_RosterScrollLeft",
rosterSavedScrollLeft.toString()
);
        }
        catch (ex) {
        }
    }
    function restoreRosterScrollPosition() {
if (!tmsRosterTabIsVisible()) return;
        var savedTop = rosterSavedScrollTop;
        var savedLeft = rosterSavedScrollLeft;
        try {
            var storedTop = window.sessionStorage.getItem("TMS_RosterScrollTop");
            var storedLeft = window.sessionStorage.getItem("TMS_RosterScrollLeft");
            if (storedTop !== null && storedTop !== "") {
                savedTop = parseInt(storedTop, 10);
                if (isNaN(savedTop)) {
                    savedTop = 0;
                }
            }
            if (storedLeft !== null && storedLeft !== "") {
                savedLeft = parseInt(storedLeft, 10);
                if (isNaN(savedLeft)) {
                    savedLeft = 0;
                }
            }
        }
        catch (ex) {
        }
        window.setTimeout(function () {
            var scrollContainer = getRosterScrollContainer();
            if (scrollContainer !== null) {
                scrollContainer.scrollTop = savedTop;
                scrollContainer.scrollLeft = savedLeft;
            }
        }, 0);
        window.setTimeout(function () {
            var scrollContainer = getRosterScrollContainer();
            if (scrollContainer !== null) {
                scrollContainer.scrollTop = savedTop;
                scrollContainer.scrollLeft = savedLeft;
            }
        }, 100);
    }
    function wireRosterScrollPreservation() {
        var scrollContainer = getRosterScrollContainer();
        if (scrollContainer !== null &&
scrollContainer.getAttribute("data-scroll-wired") !== "1") {
            scrollContainer.setAttribute("data-scroll-wired", "1");
            if (scrollContainer.attachEvent) {
                scrollContainer.attachEvent(
"onscroll",
saveRosterScrollPosition
);
            }
            else {
                scrollContainer.addEventListener(
"scroll",
saveRosterScrollPosition,
false
);
            }
        }
        restoreRosterScrollPosition();
    }
    if (window.attachEvent) {
        window.attachEvent(
"onbeforeunload",
saveRosterScrollPosition
);
        window.attachEvent(
"onload",
wireRosterScrollPreservation
);
    }
    else {
        window.addEventListener(
"beforeunload",
saveRosterScrollPosition,
false
);
        window.addEventListener(
"load",
wireRosterScrollPreservation,
false
);
    }
    if (typeof (Sys) !== "undefined" &&
Sys.WebForms &&
Sys.WebForms.PageRequestManager) {
        var rosterRequestManager =
Sys.WebForms.PageRequestManager.getInstance();
        rosterRequestManager.add_beginRequest(function () {
            saveRosterScrollPosition();
        });
        rosterRequestManager.add_pageLoading(function () {
            saveRosterScrollPosition();
        });
        rosterRequestManager.add_endRequest(function () {
            wireRosterScrollPreservation();
        });
    }
</script>
<script type="text/javascript">
    /*
    =====================================================
    FLICKER-FREE ROSTER UPDATE
    Displays a temporary clone of the current roster
    while ASP.NET replaces the UpdatePanel content.
    ===================================================== */
    var rosterRefreshSnapshot = null;
    var rosterRefreshTop = 0;
    var rosterRefreshLeft = 0;
    function getRosterViewportElement() {
        return document.getElementById("rosterGridViewport");
    }
    function getRosterInnerScrollElement(viewport) {
        if (!viewport) {
            return null;
        }
        if (viewport.querySelector) {
            return viewport.querySelector(".tms-grid-scroll");
        }
        var divs = viewport.getElementsByTagName("div");
        for (var i = 0; i < divs.length; i++) {
            if ((" " + divs[i].className + " ").indexOf(" tms-grid-scroll ") >= 0) {
                return divs[i];
            }
        }
        return null;
    }
    function createRosterRefreshSnapshot() {
        removeRosterRefreshSnapshot();
        var viewport = getRosterViewportElement();
        var scrollElement = getRosterInnerScrollElement(viewport);
        if (!viewport || !scrollElement) {
            return;
        }
        rosterRefreshTop = scrollElement.scrollTop;
        rosterRefreshLeft = scrollElement.scrollLeft;
        var bounds = viewport.getBoundingClientRect();
        var clone = viewport.cloneNode(true);
        clone.removeAttribute("id");
        clone.className = "roster-refresh-snapshot";
        clone.style.top = Math.round(bounds.top) + "px";
        clone.style.left = Math.round(bounds.left) + "px";
        clone.style.width = Math.round(bounds.width) + "px";
        clone.style.height = Math.round(bounds.height) + "px";
        var cloneScroll = getRosterInnerScrollElement(clone);
        if (cloneScroll) {
            cloneScroll.scrollTop = rosterRefreshTop;
            cloneScroll.scrollLeft = rosterRefreshLeft;
            /*
            * Translate the cloned table because the clone itself
            * is not scrollable while it is acting as a snapshot.
            */
            var clonedGrid = cloneScroll.getElementsByTagName("table");
            if (clonedGrid.length > 0) {
                clonedGrid[0].style.position = "relative";
                clonedGrid[0].style.top = (-rosterRefreshTop) + "px";
                clonedGrid[0].style.left = (-rosterRefreshLeft) + "px";
            }
        }
        document.body.appendChild(clone);
        rosterRefreshSnapshot = clone;
    }
    function removeRosterRefreshSnapshot() {
        if (rosterRefreshSnapshot &&
rosterRefreshSnapshot.parentNode) {
            rosterRefreshSnapshot.parentNode.removeChild(rosterRefreshSnapshot);
        }
        rosterRefreshSnapshot = null;
    }
    function restoreRosterPositionWithoutFlash() {
        var viewport = getRosterViewportElement();
        var scrollElement = getRosterInnerScrollElement(viewport);
        if (!scrollElement) {
            removeRosterRefreshSnapshot();
            return;
        }
        scrollElement.scrollTop = rosterRefreshTop;
        scrollElement.scrollLeft = rosterRefreshLeft;
        window.setTimeout(function () {
            var currentViewport = getRosterViewportElement();
            var currentScroll = getRosterInnerScrollElement(currentViewport);
            if (currentScroll) {
                currentScroll.scrollTop = rosterRefreshTop;
                currentScroll.scrollLeft = rosterRefreshLeft;
            }
            removeRosterRefreshSnapshot();
        }, 30);
    }
    if (typeof (Sys) !== "undefined" &&
Sys.WebForms &&
Sys.WebForms.PageRequestManager) {
        var rosterFlickerRequestManager =
Sys.WebForms.PageRequestManager.getInstance();
        rosterFlickerRequestManager.add_beginRequest(function (sender, args) {
            createRosterRefreshSnapshot();
        });
        rosterFlickerRequestManager.add_endRequest(function (sender, args) {
            restoreRosterPositionWithoutFlash();
        });
    }
    if (window.attachEvent) {
        window.attachEvent("onunload", removeRosterRefreshSnapshot);
    }
    else {
        window.addEventListener(
"unload",
removeRosterRefreshSnapshot,
false
);
    }
</script>
<script type="text/javascript">
    (function () {
        var originalImmediateAction = window.applyRosterActionImmediately;
        window.applyRosterActionImmediately = function (commandName) {
            if (typeof originalImmediateAction === "function") {
                originalImmediateAction(commandName);
            }
            var ridField = document.getElementById("<%= hfContextRID.ClientID %>");
            var rid = ridField ? ridField.value : "";
            var row = window.selectedContextRow || findRosterRowByRID(rid);
            if (!row) {
                return;
            }
            clearRosterActionColor(row);
            commandName = String(commandName || "").toUpperCase();
            if (commandName === "ALONE" || commandName.indexOf("ALONE_") === 0) {
                row.className += " status-alone";
            } else if (commandName === "DELETE") {
                row.className += " status-deleted";
            } else if (commandName === "SWITCHED") {
                row.className += " status-switched";
            } else if (commandName === "NO_SHOW") {
                row.className += " status-no-show";
            } else if (commandName === "CANCEL_ON_CALL") {
                row.className += " status-cancel";
            }
        };
    })();
</script>
<script type="text/javascript">
    /* FINAL: Ctrl+F roster search and stable refresh position. */
    (function () {
        var stableAnchorRID = "";
        var stableAnchorOffset = 0;
        var stableScrollLeft = 0;
        function rosterScrollBox() {
            if (typeof getRosterScrollElement === "function") {
                return getRosterScrollElement();
            }
            var outer = document.getElementById("rosterGridViewport");
            if (!outer) return null;
            var inner = outer.getElementsByClassName("tms-grid-scroll");
            return inner && inner.length ? inner[0] : outer;
        }
        function normalizeRosterSearch(value) {
            return String(value || "")
.toLowerCase()
.replace(/[Ù€]/g, "")
.replace(/[\u200e\u200f]/g, "")
.replace(/\s+/g, " ")
.replace(/^\s+|\s+$/g, "");
        }
        function compactRosterSearch(value) {
            return normalizeRosterSearch(value).replace(/[\s\-\/()]/g, "");
        }
        // IMPORTANT: this later search implementation replaces the original search.
        // Search and highlight BOTH editable GridViews when Dual-Date mode is active.
        // Avoid reverting to gvRoster-only here: the right roster uses another date.
        function searchGrids() {
            if (typeof getActiveRosterSearchGrids === 'function') {
                return getActiveRosterSearchGrids();
            }
            var left = document.getElementById('<%= gvRoster.ClientID %>');
            var right = document.getElementById('<%= SecondRosterGridControl.ClientID %>');
            var split = document.getElementById('<%= DualDateSplitControl.ClientID %>');
            var grids = [];
            if (left) grids.push(left);
            if (right && split && split.value === '1') grids.push(right);
            return grids;
        }
        window.clearRosterMatchHighlights = function () {
            var grids = searchGrids();
            for (var g = 0; g < grids.length; g++) {
                var rows = grids[g].getElementsByTagName('tr');
                for (var i = 0; i < rows.length; i++) {
                    rows[i].className = String(rows[i].className || '')
                        .replace(/\broster-search-match-row\b/g, '')
                        .replace(/\s+/g, ' ').replace(/^\s+|\s+$/g, '');
                }
            }
        };
        window.collectRosterSearchMatches = function (searchText) {
            var matches = [];
            window.clearRosterMatchHighlights();
            var normalized = normalizeRosterSearch(searchText);
            if (!normalized) return matches;
            var compact = compactRosterSearch(normalized);
            var tokens = normalized.split(' ');
            var grids = searchGrids();
            for (var g = 0; g < grids.length; g++) {
                var rows = grids[g].getElementsByTagName('tr');
                for (var i = 0; i < rows.length; i++) {
                    var source = rows[i].getAttribute('data-search-text');
                    if (source === null) continue;
                    var rowText = normalizeRosterSearch(source);
                    var rowCompact = compactRosterSearch(rowText);
                    var matched = rowText.indexOf(normalized) >= 0 ||
                        (compact !== '' && rowCompact.indexOf(compact) >= 0);
                    if (!matched && tokens.length > 1) {
                        matched = true;
                        for (var t = 0; t < tokens.length; t++) {
                            if (tokens[t] !== '' && rowText.indexOf(tokens[t]) < 0) {
                                matched = false;
                                break;
                            }
                        }
                    }
                    if (matched) {
                        matches.push(rows[i]);
                        if ((' ' + rows[i].className + ' ').indexOf(' roster-search-match-row ') < 0)
                            rows[i].className += ' roster-search-match-row';
                    }
                }
            }
            return matches;
        };
        window.focusRosterRow = function (row) {
            if (!row) return;
            if (typeof removeRosterSearchFocus === 'function') removeRosterSearchFocus();
            if ((' ' + row.className + ' ').indexOf(' search-focused-row ') < 0)
                row.className += ' search-focused-row';
            currentFocusedRosterRow = row;
            selectRosterRow(row, true);
            // Scroll the pane containing the result, not always the left roster.
            var box = typeof getRosterSearchScrollPane === 'function'
                ? getRosterSearchScrollPane(row) : rosterScrollBox();
            if (!box) return;
            var rowRect = row.getBoundingClientRect();
            var boxRect = box.getBoundingClientRect();
            var targetTop = box.scrollTop + (rowRect.top - boxRect.top) -
                Math.max(0, Math.floor((box.clientHeight - row.offsetHeight) / 2));
            box.scrollTop = Math.max(0, targetTop);
            // Preserve the left grid's saved scroll coordinates when moving the right grid.
            if (box === rosterScrollBox()) {
                savedRosterScrollTop = box.scrollTop;
                savedRosterScrollLeft = box.scrollLeft;
            }
        };
        function captureStableRosterAnchor() {
            var box = rosterScrollBox();
            var grid = document.getElementById("<%= gvRoster.ClientID %>");
            if (!box || !grid) return;
            stableScrollLeft = box.scrollLeft || 0;
            savedRosterScrollTop = box.scrollTop || 0;
            savedRosterScrollLeft = stableScrollLeft;
            var boxRect = box.getBoundingClientRect();
            var rows = grid.getElementsByTagName("tr");
            stableAnchorRID = "";
            stableAnchorOffset = 0;
            for (var i = 0; i < rows.length; i++) {
                var rid = rows[i].getAttribute("data-rid");
                if (!rid) continue;
                var rect = rows[i].getBoundingClientRect();
                if (rect.bottom > boxRect.top + 1) {
                    stableAnchorRID = rid;
                    stableAnchorOffset = rect.top - boxRect.top;
                    break;
                }
            }
        }
        function restoreStableRosterAnchor() {
            var box = rosterScrollBox();
            if (!box) return;
            box.scrollLeft = stableScrollLeft;
            var row = stableAnchorRID && typeof findRosterRowByRID === "function"
? findRosterRowByRID(stableAnchorRID) : null;
            if (row) {
                var rowRect = row.getBoundingClientRect();
                var boxRect = box.getBoundingClientRect();
                box.scrollTop += (rowRect.top - boxRect.top) - stableAnchorOffset;
            } else {
                box.scrollTop = savedRosterScrollTop || 0;
            }
            box.scrollLeft = stableScrollLeft;
        }
        /* Disable the old cloned-grid snapshot, which changes the visible view. */
        window.createRosterRefreshSnapshot = function () { captureStableRosterAnchor(); };
        window.restoreRosterPositionWithoutFlash = function () {
            restoreStableRosterAnchor();
            if (typeof removeRosterRefreshSnapshot === "function") removeRosterRefreshSnapshot();
        };
        var oldSave = window.saveRosterGridPosition;
        window.saveRosterGridPosition = function () {
            captureStableRosterAnchor();
            if (typeof oldSave === "function") oldSave();
        };
        var oldRestore = window.restoreRosterGridPosition;
        window.restoreRosterGridPosition = function () {
            restoreStableRosterAnchor();
            window.setTimeout(restoreStableRosterAnchor, 0);
            window.setTimeout(restoreStableRosterAnchor, 80);
        };
        function wireStableRequestHandlers() {
            if (typeof Sys === "undefined" || !Sys.WebForms || !Sys.WebForms.PageRequestManager) return;
            var prm = Sys.WebForms.PageRequestManager.getInstance();
            prm.add_beginRequest(captureStableRosterAnchor);
            prm.add_endRequest(function () {
                restoreStableRosterAnchor();
                window.setTimeout(restoreStableRosterAnchor, 0);
                window.setTimeout(restoreStableRosterAnchor, 80);
            });
        }
        if (window.addEventListener) {
            window.addEventListener("load", wireStableRequestHandlers, false);
        } else if (window.attachEvent) {
            window.attachEvent("onload", wireStableRequestHandlers);
        }
    })();
</script>
<!-- TMS: The retired automatic all-column fitting script was removed. -->
<script type="text/javascript">
    /* Roster widths stay CSS-controlled: NO content-based sizing on load, refresh or edit.
    Only DM Note can be manually resized using the handle in its column heading. */
    (function () {
        var storeKey = 'tmsRosterDMNoteWidth';
        var minWidth = 160, maxWidth = 1400, defaultWidth = 340;
        function clamp(value) {
            var n = parseInt(value, 10);
            return isNaN(n) ? defaultWidth : Math.max(minWidth, Math.min(maxWidth, n));
        }
        function applyWidth(width, grid) {
            width = clamp(width);
            if (document.documentElement.style.setProperty) {
                document.documentElement.style.setProperty('--tmsDmWidth', width + 'px');
            }
            // Avoid touching other columns; only apply a width while the user drags.
            if (grid && grid.rows) {
                for (var r = 0; r < grid.rows.length; r++) {
                    var cell = grid.rows[r].cells && grid.rows[r].cells.length > 15 ? grid.rows[r].cells[15] : null;
                    if (cell && cell.style.setProperty) {
                        cell.style.setProperty('width', width + 'px', 'important');
                        cell.style.setProperty('min-width', width + 'px', 'important');
                        cell.style.setProperty('max-width', width + 'px', 'important');
                    }
                }
            }
            return width;
        }
        function attachHandle() {
            var grid = document.getElementById('<%= gvRoster.ClientID %>');
            if (!grid || !grid.rows || !grid.rows.length || !grid.rows[0].cells || grid.rows[0].cells.length < 16) return;
            var header = grid.rows[0].cells[15];
            if (header.querySelector && header.querySelector('.tms-dm-resize-grip')) return;
            var grip = document.createElement('span');
            grip.className = 'tms-dm-resize-grip';
            grip.title = 'Drag to resize DM Note — your width is remembered';
            grip.setAttribute('aria-label', 'Resize DM Note column');
            grip.onselectstart = function () { return false; };
            grip.onmousedown = function (e) {
                e = e || window.event;
                if (e.button !== undefined && e.button !== 0 && e.button !== 1) return true;
                if (e.stopPropagation) e.stopPropagation();
                if (e.preventDefault) e.preventDefault(); else e.returnValue = false;
                var initial = clamp(window.tmsManualDmWidth || defaultWidth);
                var startX = e.clientX;
                var last = initial;
                var tableWidth = grid.offsetWidth;
                function move(ev) {
                    ev = ev || window.event;
                    var width = clamp(initial + ev.clientX - startX);
                    if (width === last) return false;
                    last = applyWidth(width, grid);
                    // CSS min-content sizing handles other columns; no full-grid measuring.
                    var total = tableWidth + width - initial;
                    if (grid.style.setProperty) grid.style.setProperty('min-width', total + 'px', 'important');
                    window.tmsManualDmWidth = last;
                    if (ev.preventDefault) ev.preventDefault(); else ev.returnValue = false;
                    return false;
                }
                function end() {
                    if (document.removeEventListener) {
                        document.removeEventListener('mousemove', move, true);
                        document.removeEventListener('mouseup', end, true);
                    } else if (document.detachEvent) {
                        document.detachEvent('onmousemove', move);
                        document.detachEvent('onmouseup', end);
                    }
                    window.tmsManualDmWidth = last;
                    try { localStorage.setItem(storeKey, String(last)); } catch (ignore) { }
                }
                if (document.addEventListener) {
                    document.addEventListener('mousemove', move, true);
                    document.addEventListener('mouseup', end, true);
                } else if (document.attachEvent) {
                    document.attachEvent('onmousemove', move);
                    document.attachEvent('onmouseup', end);
                }
                return false;
            };
            header.appendChild(grip);
        }
        // Compatibility entry points called from old saving code; never auto-fit.
        window.tmsFitGPSNoteToContent = function () { };
        window.tmsFitDMNoteToContent = function () { };
        if (window.addEventListener) window.addEventListener('load', attachHandle, false);
        else if (window.attachEvent) window.attachEvent('onload', attachHandle);
        if (typeof Sys !== 'undefined' && Sys.WebForms && Sys.WebForms.PageRequestManager) {
            Sys.WebForms.PageRequestManager.getInstance().add_endRequest(attachHandle);
        }
    })();
</script>
<script type="text/javascript">
    var rosterAsyncSaveCount = 0;
    var currentCallTimingRID = "";
    var uncalledCrewRows = [];
    var currentUncalledRID = "";
    var uncalledAlertTimerID = null;
    function getRosterRIDFromElement(element) {
        var node = element;
        while (node && node.tagName !== "TR") {
            node = node.parentNode;
        }
        if (!node) {
            return "";
        }
        return String(node.getAttribute("data-rid") || "");
    }
    // Saves GPSNote / DMnote without a GridView postback or rebind.
    // Sets a row background immediately in both modern browsers and
    // the older IE engine used by the VB Windows application.
    //
    // Older IE does not reliably support:
    // element.style.setProperty(..., "important")
    //
    // Because the TMS stylesheet contains several !important status
    // rules, a normal style.backgroundColor assignment can be ignored.
    // cssText with !important is therefore used as the fallback.
    function setImportantBackground(element, color) {
        if (!element) {
            return;
        }
        try {
            if (element.style &&
typeof element.style.setProperty === "function") {
                element.style.setProperty(
"background",
color,
"important"
);
                element.style.setProperty(
"background-color",
color,
"important"
);
                return;
            }
        } catch (ignoreSetProperty) {
        }
        try {
            var currentCss =
String(
element.style.cssText || ""
);
            // Remove previous inline background declarations so
            // the new value is always the final authoritative one.
            currentCss = currentCss
.replace(
/background-color\s*:[^;]+;?/ig,
""
)
.replace(
/background\s*:[^;]+;?/ig,
""
);
            element.style.cssText =
currentCss +
";background:" + color + " !important;" +
"background-color:" + color + " !important;";
        } catch (ignoreCssText) {
            try {
                element.style.backgroundColor = color;
            } catch (ignoreFinalColor) {
            }
        }
    }
    function forceRosterRowBackground(row, color) {
        if (!row) {
            return;
        }
        setImportantBackground(
row,
color
);
        var cells =
row.getElementsByTagName("td");
        for (var i = 0; i < cells.length; i++) {
            setImportantBackground(
cells[i],
color
);
        }
    }
    function applyImmediateGpsNoteColor(row, gpsNoteValue) {
        if (!row) {
            return;
        }
        var gpsCall =
String(row.getAttribute("data-gps-call") || "")
.replace(/^\s+|\s+$/g, "");
        var note =
String(gpsNoteValue || "")
.replace(/\s+/g, " ")
.replace(/^\s+|\s+$/g, "")
.toUpperCase();
        var area =
String(row.getAttribute("data-area") || "")
.replace(/^\s+|\s+$/g, "");
        clearRosterActionColor(row);
        var cssClass = "";
        var color = "#FFFFFF";
        // GPS Note has priority over GPS Call Time.
        // Any GPS Note containing "ALONE" uses Alone color.
        if (note.indexOf("ALONE") >= 0) {
            cssClass = "status-alone";
            color = "#D2B48C";
        } else if (note === "DELETED") {
            cssClass = "status-deleted";
            color = "#FF8C00";
        } else if (note === "NO SHOW") {
            cssClass = "status-no-show";
            color = "#90EE90";
        } else if (note === "CANCEL ON CALL") {
            cssClass = "status-cancel";
            color = "#FFF2CC";
        } else if (note === "SWITCHED") {
            cssClass = "status-switched";
            color = "#EE82EE";
        } else if (note === "NEW INSERTED") {
            if (area === "3") {
                cssClass = "status-alone";
                color = "#D2B48C";
            } else {
                color = "#FFC0CB";
            }
        } else if (String(row.getAttribute("data-is-late") || "") === "1") {
            cssClass = "status-late";
            color = "#FF6347";
        } else if (gpsCall !== "" &&
gpsCall !== "00:00" &&
gpsCall !== "00:00:00") {
            cssClass = "status-called";
            color = "#ADD8E6";
        }
        if (cssClass !== "") {
            row.className =
String(row.className || "") +
" " +
cssClass;
        }
        // Also write the background inline as a fallback for the
        // legacy VB WebBrowser engine.
        forceRosterRowBackground(
row,
color
);
    }
    function rememberOriginalRosterValue(textBox) {
        if (!textBox) {
            return;
        }
        textBox.setAttribute(
"data-original-value",
String(textBox.value || "")
);
        textBox.setAttribute(
"data-commit-in-progress",
"0"
);
    }
    // Returns the Bus TextBox from one roster row without depending
    // on the visible column index. This is important because Office users
    // have different hidden columns.
    function getBusTextBoxFromRosterRow(row) {
        if (!row) {
            return null;
        }
        var inputs =
row.getElementsByTagName("input");
        for (var i = 0; i < inputs.length; i++) {
            var id =
String(inputs[i].id || "");
            if (
id.indexOf("txtRosterBus") >= 0 &&
!inputs[i].disabled
) {
                return inputs[i];
            }
        }
        return null;
    }
    // Draws one border around the complete roster row currently
    // being edited/navigated in the Bus column.
    function setRosterKeyboardFocusedRow(row) {
        var grid =
document.getElementById(
"<%= gvRoster.ClientID %>"
);
        if (grid) {
            var rows =
grid.getElementsByTagName("tr");
            for (var i = 0; i < rows.length; i++) {
                rows[i].className =
String(rows[i].className || "")
.replace(/\broster-keyboard-focused-row\b/g, "")
.replace(/\s+/g, " ")
.replace(/^\s+|\s+$/g, "");
            }
        }
        if (row) {
            if (
(" " + String(row.className || "") + " ")
.indexOf(" roster-keyboard-focused-row ") < 0
) {
                row.className +=
" roster-keyboard-focused-row";
            }
        }
    }
    // Moves to the next/previous editable Bus TextBox.
    // direction: 1 = next row, -1 = previous row.
    function moveRosterBusFocus(currentTextBox, direction) {
        if (!currentTextBox) {
            return false;
        }
        var currentRow =
currentTextBox;
        while (
currentRow &&
currentRow.tagName !== "TR"
) {
            currentRow =
currentRow.parentNode;
        }
        if (!currentRow) {
            return false;
        }
        var grid =
document.getElementById(
"<%= gvRoster.ClientID %>"
);
        if (!grid) {
            return false;
        }
        var rows =
grid.getElementsByTagName("tr");
        var currentIndex = -1;
        for (var i = 0; i < rows.length; i++) {
            if (rows[i] === currentRow) {
                currentIndex = i;
                break;
            }
        }
        if (currentIndex < 0) {
            return false;
        }
        var step =
direction < 0
? -1
: 1;
        for (
var r = currentIndex + step;
r >= 0 && r < rows.length;
r += step
) {
            if (
rows[r].style &&
rows[r].style.display === "none"
) {
                continue;
            }
            var nextBus =
getBusTextBoxFromRosterRow(
rows[r]
);
            if (!nextBus) {
                continue;
            }
            try {
                /*
                * First move/highlight the row, then focus the Bus TextBox.
                * The previous version focused the TextBox first and then
                * called the row-focus routine. On some browsers / WebBrowser
                * controls that caused the caret to leave the Bus TextBox.
                */
                setRosterKeyboardFocusedRow(
rows[r]
);
                if (typeof focusRosterRow === "function") {
                    focusRosterRow(
rows[r]
);
                } else if (typeof selectRosterRow === "function") {
                    selectRosterRow(
rows[r],
true
);
                }
                /*
                * Give the browser one short cycle after scrolling/highlighting,
                * then put the keyboard caret inside the destination Bus box.
                * A second focus attempt improves reliability in the legacy
                * Windows WebBrowser control.
                */
                (function (targetBus) {
                    window.setTimeout(
function () {
    try {
        targetBus.focus();
        targetBus.select();
    } catch (ignoreFirstBusFocus) {
    }
    window.setTimeout(
function () {
    try {
        targetBus.focus();
        targetBus.select();
    } catch (ignoreSecondBusFocus) {
    }
},
25
);
},
10
);
                })(nextBus);
                return true;
            } catch (focusError) {
                return false;
            }
        }
        return false;
    }
    // Bus keyboard behavior:
    // Enter / Down Arrow = save current Bus then move to next Bus row.
    // Up Arrow = save current Bus then move to previous Bus row.
    function rosterBusNavigationKeyDown(eventObject, textBox) {
        eventObject =
eventObject ||
window.event;
        var keyCode =
eventObject.keyCode ||
eventObject.which;
        var direction = 0;
        if (keyCode === 13 || keyCode === 40) {
            direction = 1;
        } else if (keyCode === 38) {
            direction = -1;
        } else {
            return true;
        }
        if (eventObject.preventDefault) {
            eventObject.preventDefault();
        }
        if (eventObject.stopPropagation) {
            eventObject.stopPropagation();
        }
        eventObject.cancelBubble = true;
        eventObject.returnValue = false;
        if (!textBox) {
            return false;
        }
        if (
textBox.getAttribute(
"data-commit-in-progress"
) === "1"
) {
            return false;
        }
        var newValue =
String(textBox.value || "")
.replace(/\s+$/g, "");
        var oldValue =
String(
textBox.getAttribute(
"data-original-value"
) || ""
)
.replace(/\s+$/g, "");
        textBox.value =
newValue;
        /*
        * If the Bus value changed, move only after the database save
        * succeeds. This prevents the officer from moving to the next
        * row before the Bus/Driver assignment has actually been saved.
        */
        if (newValue !== oldValue) {
            textBox.setAttribute(
"data-bus-nav-direction",
String(direction)
);
            commitRosterExitChange(
textBox,
"BUS"
);
            return false;
        }
        moveRosterBusFocus(
textBox,
direction
);
        return false;
    }
    function rosterCommitOnEnter(eventObject, textBox, fieldType) {
        eventObject = eventObject || window.event;
        var keyCode =
eventObject.keyCode ||
eventObject.which;
        if (keyCode !== 13) {
            return true;
        }
        if (eventObject.preventDefault) {
            eventObject.preventDefault();
        }
        eventObject.returnValue = false;
        commitRosterExitChange(
textBox,
fieldType
);
        try {
            textBox.blur();
        } catch (ignoreBlur) {
        }
        return false;
    }
    function commitRosterExitChange(textBox, fieldType) {
        if (!textBox) {
            return false;
        }
        if (textBox.getAttribute("data-commit-in-progress") === "1") {
            return false;
        }
        var newValue =
String(textBox.value || "")
.replace(/\s+$/g, "");
        var oldValue =
String(
textBox.getAttribute("data-original-value") || ""
)
.replace(/\s+$/g, "");
        textBox.value = newValue;
        if (newValue === oldValue) {
            scheduleRosterResume();
            return false;
        }
        var rosterRID =
getRosterRIDFromElement(textBox);
        if (rosterRID === "") {
            alert("Unable to identify the roster row.");
            scheduleRosterResume();
            return false;
        }
        textBox.setAttribute(
"data-commit-in-progress",
"1"
);
        pauseRosterUpdate();
        if (String(fieldType).toUpperCase() === "CID") {
            PageMethods.UpdateRosterCrewID(
parseInt(rosterRID, 10),
newValue,
function (result) {
    textBox.value = String(result.CID || "");
    textBox.setAttribute(
"data-original-value",
textBox.value
);
    var row = findRosterRowByRID(rosterRID);
    if (row) {
        row.setAttribute(
"data-crew-id",
String(result.CID || "")
);
        row.setAttribute(
"data-crew-name",
String(result.CrewDisplayName || "")
);
        row.setAttribute(
"data-area",
String(result.Area || "0")
);
        var cells = row.getElementsByTagName("td");
        if (cells.length > 4) {
            cells[4].innerHTML =
result.CEnNameHtml;
        }
        if (cells.length > 5) {
            var mobileSpans =
cells[5].getElementsByTagName("span");
            if (mobileSpans.length > 0) {
                mobileSpans[0].innerHTML =
result.CMobileHtml;
            }
        }
        if (cells.length > 6) {
            cells[6].innerHTML =
result.CArNameHtml;
        }
        if (cells.length > 7) {
            cells[7].innerHTML =
result.CAddHtml;
        }
    }
    textBox.setAttribute(
"data-commit-in-progress",
"0"
);
    /* Keep the just-updated crew row visible, identified by unique roster RID. */
    if (typeof tmsRevealRosterRID === "function") {
        window.setTimeout(function(){ tmsRevealRosterRID(rosterRID); }, 30);
    }
    restartRosterTimerWhenSafe(350);
    checkUncalledCrewAlerts();
},
function (error) {
    textBox.value = oldValue;
    textBox.setAttribute(
"data-commit-in-progress",
"0"
);
    var message =
"Unable to update Crew ID.";
    if (error && error.get_message) {
        message += "\n" + error.get_message();
    }
    alert(message);
    restartRosterTimerWhenSafe(500);
}
);
        } else if (String(fieldType).toUpperCase() === "BUS") {
            PageMethods.UpdateRosterBusValue(
parseInt(rosterRID, 10),
newValue,
function (result) {
    textBox.value = String(result.Bus || "");
    textBox.setAttribute(
"data-original-value",
textBox.value
);
    var row = findRosterRowByRID(rosterRID);
    if (row) {
        /*
        * Do NOT use a fixed cell index here.
        * Office users have hidden roster columns, so the
        * Driver column is not always cell 10. Using cell 10
        * caused the driver name to be written into GPS Note.
        */
        var driverLabel = null;
        var rowElements =
row.getElementsByTagName("*");
        for (var d = 0; d < rowElements.length; d++) {
            var driverId =
String(rowElements[d].id || "");
            if (
driverId.indexOf("lblRosterDriver") >= 0
) {
                driverLabel = rowElements[d];
                break;
            }
        }
        if (driverLabel) {
            driverLabel.innerHTML =
result.DriverHtml;
            row.setAttribute(
"data-driver",
String(
driverLabel.textContent ||
driverLabel.innerText ||
""
).replace(/^\s+|\s+$/g, "")
);
        }
    }
    var busMoveDirection =
parseInt(
textBox.getAttribute(
"data-bus-nav-direction"
) || "0",
10
);
    textBox.removeAttribute(
"data-bus-nav-direction"
);
    textBox.setAttribute(
"data-commit-in-progress",
"0"
);
    restartRosterTimerWhenSafe(350);
    if (
!isNaN(busMoveDirection) &&
busMoveDirection !== 0
) {
        window.setTimeout(
function () {
    moveRosterBusFocus(
textBox,
busMoveDirection
);
},
10
);
    }
},
function (error) {
    textBox.removeAttribute(
"data-bus-nav-direction"
);
    textBox.value = oldValue;
    textBox.setAttribute(
"data-commit-in-progress",
"0"
);
    var message =
"Unable to update Bus.";
    if (error && error.get_message) {
        message += "\n" + error.get_message();
    }
    alert(message);
    restartRosterTimerWhenSafe(500);
}
);
        }
        return false;
    }
    function applyGpsNoteColorFromTextBox(textBox) {
        if (!textBox) {
            return;
        }
        var row = textBox;
        while (row && row.tagName !== "TR") {
            row = row.parentNode;
        }
        if (!row) {
            return;
        }
        var value =
String(textBox.value || "")
.replace(/\s+$/g, "");
        row.setAttribute(
"data-gps-note",
value
);
        applyImmediateGpsNoteColor(
row,
value
);
        checkUncalledCrewAlerts();
    }
    // Saves Arrival Time, recalculates Late, and updates the row color immediately.
    function saveRosterArrivalAsync(textBox) {
        if (!textBox) {
            return false;
        }
        var rosterRID = getRosterRIDFromElement(textBox);
        if (rosterRID === "") {
            alert("Unable to identify the roster row.");
            return false;
        }
        var value = String(textBox.value || "").replace(/^\s+|\s+$/g, "");
        textBox.value = value;
        rosterAsyncSaveCount++;
        pauseRosterUpdate();
        textBox.setAttribute("data-save-state", "saving");
        textBox.style.borderColor = "#d79b00";
        PageMethods.UpdateRosterArrivalTime(
parseInt(rosterRID, 10),
value,
function (result) {
    result = result || {};
    textBox.value = String(result.ArrivalTime || "");
    textBox.setAttribute("data-save-state", "saved");
    textBox.style.borderColor = "";
    var row = textBox;
    while (row && row.tagName !== "TR") {
        row = row.parentNode;
    }
    if (row) {
        row.setAttribute("data-is-late", result.IsLate ? "1" : "0");
        row.setAttribute("data-arrival-time", String(result.ArrivalTime || ""));
        var labels = row.getElementsByTagName("span");
        for (var i = 0; i < labels.length; i++) {
            if (labels[i].id && labels[i].id.indexOf("lblRosterLate") >= 0) {
                labels[i].innerHTML = String(result.LateValue || "00:00:00");
                break;
            }
        }
        applyImmediateGpsNoteColor(
row,
String(row.getAttribute("data-gps-note") || "")
);
    }
    rosterAsyncSaveCount = Math.max(0, rosterAsyncSaveCount - 1);
    restartRosterTimerWhenSafe(500);
},
function (error) {
    textBox.setAttribute("data-save-state", "error");
    textBox.style.borderColor = "#cc0000";
    var message = "Unable to update Arrival Time.";
    if (error && error.get_message) {
        message += "\n" + error.get_message();
    }
    alert(message);
    rosterAsyncSaveCount = Math.max(0, rosterAsyncSaveCount - 1);
    restartRosterTimerWhenSafe(500);
}
);
        return false;
    }
    function saveRosterNoteAsync(textBox, columnName) {
        if (!textBox) {
            return false;
        }
        var rosterRID = getRosterRIDFromElement(textBox);
        if (rosterRID === "") {
            alert("Unable to identify the roster row.");
            return false;
        }
        var value = String(textBox.value || "").replace(/\s+$/g, "");
        textBox.value = value;
        rosterAsyncSaveCount++;
        pauseRosterUpdate();
        textBox.setAttribute("data-save-state", "saving");
        textBox.style.borderColor = "#d79b00";
        PageMethods.UpdateRosterTextValue(
parseInt(rosterRID, 10),
columnName,
value,
function (savedValue) {
    textBox.value = savedValue;
    textBox.setAttribute("data-save-state", "saved");
    textBox.style.borderColor = "";
    var row = textBox;
    while (row && row.tagName !== "TR") {
        row = row.parentNode;
    }
    if (row && String(columnName).toUpperCase() === "GPSNOTE") {
        row.setAttribute("data-gps-note", savedValue);
        applyImmediateGpsNoteColor(row, savedValue);
        if (typeof window.tmsFitGPSNoteToContent === "function") {
            window.tmsFitGPSNoteToContent();
        }
    }
    if (String(columnName).toUpperCase() === "DMNOTE" &&
        typeof window.tmsFitDMNoteToContent === "function") {
        window.tmsFitDMNoteToContent();
    }
    rosterAsyncSaveCount = Math.max(0, rosterAsyncSaveCount - 1);
    if (rosterAsyncSaveCount === 0) {
        restartRosterTimerWhenSafe(400);
    }
    checkUncalledCrewAlerts();
},
function (error) {
    rosterAsyncSaveCount = Math.max(0, rosterAsyncSaveCount - 1);
    textBox.setAttribute("data-save-state", "error");
    textBox.style.borderColor = "#c40000";
    var message = "Unable to save the roster note.";
    if (error && error.get_message) {
        message += "\n" + error.get_message();
    }
    alert(message);
    if (rosterAsyncSaveCount === 0) {
        restartRosterTimerWhenSafe(600);
    }
}
);
        return false;
    }
    function showCallTimingPopup(rosterRID, anchorElement) {
        currentCallTimingRID = String(rosterRID || "");
        var popup = document.getElementById("callTimingPopup");
        var buttons = document.getElementById("callTimingButtons");
        if (!popup || !buttons || currentCallTimingRID === "") {
            return;
        }
        buttons.innerHTML = "";
        for (var minute = 5; minute <= 15; minute++) {
            var button = document.createElement("button");
            button.type = "button";
            button.setAttribute("data-minute", String(minute));
            button.innerHTML = String(minute);
            button.onclick = function () {
                return saveCallTimingMinute(
parseInt(this.getAttribute("data-minute"), 10)
);
            };
            buttons.appendChild(button);
        }
        popup.style.display = "block";
        // Position directly above the phone number that was called.
        var anchor = anchorElement;
        if (!anchor) {
            var row = findRosterRowByRID(currentCallTimingRID);
            if (row) {
                var mobileCells = row.getElementsByTagName("td");
                if (mobileCells && mobileCells.length > 5) {
                    anchor = mobileCells[5];
                }
            }
        }
        if (anchor && anchor.getBoundingClientRect) {
            var rect = anchor.getBoundingClientRect();
            var popupWidth = popup.offsetWidth || 300;
            var popupHeight = popup.offsetHeight || 150;
            var left =
rect.left +
Math.floor((rect.width - popupWidth) / 2);
            var top =
rect.top -
popupHeight -
8;
            var browserWidth =
document.documentElement.clientWidth ||
document.body.clientWidth ||
1024;
            var browserHeight =
document.documentElement.clientHeight ||
document.body.clientHeight ||
768;
            if (left < 6) {
                left = 6;
            }
            if (left + popupWidth > browserWidth - 6) {
                left = browserWidth - popupWidth - 6;
            }
            // If there is not enough room above, place it just below the phone.
            if (top < 6) {
                top = rect.bottom + 8;
            }
            if (top + popupHeight > browserHeight - 6) {
                top = Math.max(
6,
browserHeight - popupHeight - 6
);
            }
            popup.style.left = Math.round(left) + "px";
            popup.style.top = Math.round(top) + "px";
            popup.style.right = "auto";
            popup.style.bottom = "auto";
        }
    }
    function closeCallTimingPopup() {
        var popup = document.getElementById("callTimingPopup");
        if (popup) {
            popup.style.display = "none";
        }
        currentCallTimingRID = "";
        restartRosterTimerWhenSafe(350);
        return false;
    }
    function saveCallTimingMinute(minuteValue) {
        if (currentCallTimingRID === "") {
            return closeCallTimingPopup();
        }
        if (minuteValue < 5 || minuteValue > 15) {
            return false;
        }
        var rid = currentCallTimingRID;
        var noteValue = String(minuteValue);
        pauseRosterUpdate();
        PageMethods.UpdateRosterTextValue(
parseInt(rid, 10),
"GPSNote",
noteValue,
function (savedValue) {
    var row = findRosterRowByRID(rid);
    if (row) {
        var gpsBox = findRosterInputBySuffix(row, "txtRosterGPSNote");
        if (gpsBox) {
            gpsBox.value = savedValue;
        }
        row.setAttribute("data-gps-note", savedValue);
        applyImmediateGpsNoteColor(
row,
savedValue
);
    }
    closeCallTimingPopup();
    checkUncalledCrewAlerts();
},
function (error) {
    var message = "Unable to save the selected timing.";
    if (error && error.get_message) {
        message += "\n" + error.get_message();
    }
    alert(message);
    restartRosterTimerWhenSafe(500);
}
);
        return false;
    }
    function parseDDMMYYYY(value) {
        var parts = String(value || "").replace(/^\s+|\s+$/g, "").split("/");
        if (parts.length !== 3) {
            return null;
        }
        var day = parseInt(parts[0], 10);
        var month = parseInt(parts[1], 10);
        var year = parseInt(parts[2], 10);
        if (isNaN(day) || isNaN(month) || isNaN(year)) {
            return null;
        }
        return new Date(year, month - 1, day, 0, 0, 0, 0);
    }
    function parseRosterPickupDateTime(dateText, pickupText) {
        var baseDate = parseDDMMYYYY(dateText);
        if (!baseDate) {
            return null;
        }
        var cleanTime = String(pickupText || "").replace(/^\s+|\s+$/g, "");
        var match = cleanTime.match(/^(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)?$/i);
        if (!match) {
            return null;
        }
        var hour = parseInt(match[1], 10);
        var minute = parseInt(match[2], 10);
        var meridiem = String(match[3] || "").toUpperCase();
        if (meridiem === "PM" && hour < 12) {
            hour += 12;
        } else if (meridiem === "AM" && hour === 12) {
            hour = 0;
        }
        if (hour < 0 || hour > 23 || minute < 0 || minute > 59) {
            return null;
        }
        baseDate.setHours(hour, minute, 0, 0);
        return baseDate;
    }
    function normalizeGpsNoteForAlert(value) {
        return String(value || "")
.replace(/\s+/g, " ")
.replace(/^\s+|\s+$/g, "")
.toUpperCase();
    }
    function isUncalledExemption(gpsNote) {
        var note = normalizeGpsNoteForAlert(gpsNote);
        return note.indexOf("ALONE") >= 0 ||
note === "SWITCHED" ||
note === "DELETED" ||
note === "NO SHOW" ||
note === "CANCEL ON CALL";
    }
    function hasCallValue(value) {
        var text = String(value || "").replace(/^\s+|\s+$/g, "");
        return text !== "" &&
text !== "00:00" &&
text !== "00:00:00";
    }
    function removeUncalledMarkers(gridRows) {
        for (var i = 0; i < gridRows.length; i++) {
            gridRows[i].className = String(gridRows[i].className || "")
.replace(/\buncalled-overdue-row\b/g, "")
.replace(/\s+/g, " ")
.replace(/^\s+|\s+$/g, "");
        }
    }
    function checkUncalledCrewAlerts() {
        var grid = document.getElementById("<%= gvRoster.ClientID %>");
        var badge = document.getElementById("uncalledCrewBadge");
        var countBox = document.getElementById("uncalledCrewCount");
        if (!grid || !badge || !countBox) {
            return;
        }
        var rows = grid.getElementsByTagName("tr");
        removeUncalledMarkers(rows);
        uncalledCrewRows = [];
        var now = new Date();
        for (var i = 0; i < rows.length; i++) {
            var rid = String(rows[i].getAttribute("data-rid") || "");
            if (rid === "") {
                continue;
            }
            var flightDate = rows[i].getAttribute("data-flight-date") || "";
            var pickupTime = rows[i].getAttribute("data-pickup-time") || "";
            var gpsNote = rows[i].getAttribute("data-gps-note") || "";
            var gpsCall = rows[i].getAttribute("data-gps-call") || "";
            if (hasCallValue(gpsCall) || isUncalledExemption(gpsNote)) {
                continue;
            }
            var pickupDateTime =
parseRosterPickupDateTime(
flightDate,
pickupTime
);
            if (!pickupDateTime) {
                continue;
            }
            // Only today's roster can become a live overdue alert.
            if (
pickupDateTime.getFullYear() !== now.getFullYear() ||
pickupDateTime.getMonth() !== now.getMonth() ||
pickupDateTime.getDate() !== now.getDate()
) {
                continue;
            }
            var overdueAt =
new Date(
pickupDateTime.getTime() +
(30 * 60 * 1000)
);
            if (now >= overdueAt) {
                rows[i].className += " uncalled-overdue-row";
                uncalledCrewRows.push(rows[i]);
            }
        }
        countBox.innerHTML = String(uncalledCrewRows.length);
        badge.style.display =
uncalledCrewRows.length > 0
? "inline-block"
: "none";
        if (uncalledCrewRows.length > 0) {
            showNewUncalledCrewPopup();
        } else {
            dismissUncalledCrewPopup();
        }
    }
    function getUncalledAlertStorageKey(row) {
        var rid = String(row.getAttribute("data-rid") || "");
        var date = String(row.getAttribute("data-flight-date") || "");
        return "tmsUncalledAlert_" + date + "_" + rid;
    }
    function showNewUncalledCrewPopup() {
        for (var i = 0; i < uncalledCrewRows.length; i++) {
            var row = uncalledCrewRows[i];
            var storageKey = getUncalledAlertStorageKey(row);
            var alreadyShown = false;
            try {
                alreadyShown =
window.sessionStorage.getItem(storageKey) === "1";
            } catch (storageError) {
            }
            if (alreadyShown) {
                continue;
            }
            currentUncalledRID =
String(row.getAttribute("data-rid") || "");
            var name =
String(row.getAttribute("data-crew-name") || "");
            var flight =
String(row.getAttribute("data-flight") || "");
            var pickup =
String(row.getAttribute("data-pickup-time") || "");
            var popup =
document.getElementById("uncalledCrewPopup");
            var textBox =
document.getElementById("uncalledCrewPopupText");
            if (popup && textBox) {
                textBox.innerHTML =
"<b>" + htmlEncodeClient(name) + "</b><br />" +
"Flight: " + htmlEncodeClient(flight) + "<br />" +
"Pickup: " + htmlEncodeClient(pickup) + "<br />" +
"No call has been recorded 30 minutes after pickup time.";
                popup.style.display = "block";
            }
            try {
                window.sessionStorage.setItem(storageKey, "1");
            } catch (storageError2) {
            }
            break;
        }
    }
    function htmlEncodeClient(value) {
        var div = document.createElement("div");
        if (typeof div.textContent !== "undefined") {
            div.textContent = String(value || "");
        } else {
            div.innerText = String(value || "");
        }
        return div.innerHTML;
    }
    function dismissUncalledCrewPopup() {
        var popup = document.getElementById("uncalledCrewPopup");
        if (popup) {
            popup.style.display = "none";
        }
        return false;
    }
    function goToUncalledCrew() {
        if (currentUncalledRID !== "") {
            var row = findRosterRowByRID(currentUncalledRID);
            if (row) {
                focusRosterRow(row);
            }
        }
        dismissUncalledCrewPopup();
        return false;
    }
    function focusNextUncalledCrew() {
        if (!uncalledCrewRows || uncalledCrewRows.length === 0) {
            checkUncalledCrewAlerts();
        }
        if (!uncalledCrewRows || uncalledCrewRows.length === 0) {
            return false;
        }
        var currentIndex = -1;
        for (var i = 0; i < uncalledCrewRows.length; i++) {
            if (
String(uncalledCrewRows[i].getAttribute("data-rid") || "") ===
String(rosterSelectedRID || "")
) {
                currentIndex = i;
                break;
            }
        }
        currentIndex++;
        if (currentIndex >= uncalledCrewRows.length) {
            currentIndex = 0;
        }
        focusRosterRow(uncalledCrewRows[currentIndex]);
        return false;
    }
    function initializeUncalledCrewAlerts() {
        checkUncalledCrewAlerts();
        if (uncalledAlertTimerID !== null) {
            window.clearInterval(uncalledAlertTimerID);
        }
        uncalledAlertTimerID =
window.setInterval(
checkUncalledCrewAlerts,
60000
);
    }
    if (window.addEventListener) {
        window.addEventListener(
"load",
initializeUncalledCrewAlerts,
false
);
    } else if (window.attachEvent) {
        window.attachEvent(
"onload",
initializeUncalledCrewAlerts
);
    }
    if (typeof (Sys) !== "undefined" &&
Sys.WebForms &&
Sys.WebForms.PageRequestManager) {
        Sys.WebForms.PageRequestManager
.getInstance()
.add_endRequest(function () {
    window.setTimeout(
checkUncalledCrewAlerts,
100
);
});
    }
</script>
<script type="text/javascript">
var tmsBusCrewCanCall =
<% If Session("per") IsNot Nothing AndAlso
(Convert.ToString(Session("per")) = "2" OrElse
Convert.ToString(Session("per")) = "3" OrElse
Convert.ToString(Session("per")) = "5") Then %>
true;
<% Else %>
false;
<% End If %>
var tmsCurrentUserIsAdmin =
<% If Session("per") IsNot Nothing AndAlso
Convert.ToString(Session("per")) = "3" Then %>
true;
<% Else %>
false;
<% End If %>
var crewRosterMapObject = null;
var crewRosterMapMarker = null;
function crewMapHtmlEncode(value) {
var div = document.createElement("div");
div.appendChild(
document.createTextNode(
String(value || "")
)
);
return div.innerHTML;
}
// Displays the exact database coordinates inside TMS using Leaflet,
// following the same marker/popup approach used by the Order page.
function showCrewRosterMap(latitude, longitude, crewID, crewName, address) {
if (typeof L === "undefined") {
alert("The map library could not be loaded.");
return false;
}
var overlay =
document.getElementById("crewRosterMapOverlay");
var title =
document.getElementById("crewRosterMapTitle");
if (!overlay) {
return false;
}
if (title) {
title.innerHTML =
"Crew Location - " +
crewMapHtmlEncode(
crewName || crewID
);
}
overlay.style.display = "block";
if (crewRosterMapObject === null) {
crewRosterMapObject =
L.map("crewRosterMap");
var streetLayer =
L.tileLayer(
"https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png",
{
maxZoom: 20,
attribution: "OpenStreetMap"
}
);
var satelliteLayer =
L.tileLayer(
"https://server.arcgisonline.com/ArcGIS/rest/services/" +
"World_Imagery/MapServer/tile/{z}/{y}/{x}",
{
maxZoom: 20,
attribution: "Esri World Imagery"
}
);
streetLayer.addTo(crewRosterMapObject);
L.control.layers(
{
"Map": streetLayer,
"Satellite": satelliteLayer
}
).addTo(crewRosterMapObject);
}
if (crewRosterMapMarker !== null) {
try {
crewRosterMapObject.removeLayer(
crewRosterMapMarker
);
} catch (ignoreMarkerRemove) {
}
crewRosterMapMarker = null;
}
var latLng =
L.latLng(
parseFloat(latitude),
parseFloat(longitude)
);
var popupContent =
"<div class='crew-location-popup'>" +
"<div class='crew-location-popup-title'>" +
crewMapHtmlEncode(crewName || "Crew Location") +
"</div>" +
"<div><strong>Crew ID:</strong> " +
crewMapHtmlEncode(crewID) +
"</div>" +
"<div><strong>Name:</strong> " +
crewMapHtmlEncode(crewName) +
"</div>" +
"<div><strong>Address:</strong> " +
crewMapHtmlEncode(address) +
"</div>" +
"</div>";
crewRosterMapMarker =
L.marker(latLng)
.addTo(crewRosterMapObject)
.bindPopup(popupContent)
.bindTooltip(
String(crewName || crewID) +
(address ? " - " + address : ""),
{
direction: "top",
offset: [0, -10]
}
);
crewRosterMapObject.setView(
latLng,
17
);
window.setTimeout(
function () {
if (crewRosterMapObject !== null) {
crewRosterMapObject.invalidateSize(true);
crewRosterMapMarker.openPopup();
}
},
120
);
return false;
}
function closeCrewRosterMap() {
var overlay =
document.getElementById("crewRosterMapOverlay");
if (overlay) {
overlay.style.display = "none";
}
return false;
}
// Fetches the selected crew's stored coordinates from the database,
// then opens the exact point in Google Maps with crew name/address as the label.
function openCrewLocationFromRosterAddress(addressControl) {
if (!addressControl) {
return false;
}
var row = addressControl.parentNode;
while (row && String(row.tagName || "").toUpperCase() !== "TR") {
row = row.parentNode;
}
if (!row) {
return false;
}
var crewID =
String(
row.getAttribute("data-crew-id") || ""
).replace(/^\s+|\s+$/g, "");
if (crewID === "") {
var crewBox =
findRosterInputBySuffix(
row,
"txtRosterCID"
);
if (crewBox) {
crewID =
String(crewBox.value || "")
.replace(/^\s+|\s+$/g, "");
}
}
if (crewID === "") {
alert("Crew ID is not available.");
return false;
}
if (
typeof PageMethods === "undefined" ||
typeof PageMethods.GetCrewLocation !== "function"
) {
alert("The crew location service is not available.");
return false;
}
PageMethods.GetCrewLocation(
crewID,
function (location) {
if (!location) {
alert("No saved location was found for this crew.");
return;
}
var latitude =
parseFloat(location.Latitude);
var longitude =
parseFloat(location.Longitude);
if (isNaN(latitude) || isNaN(longitude)) {
alert("The saved crew coordinates are not valid.");
return;
}
var crewName =
String(location.CrewName || "")
.replace(/^\s+|\s+$/g, "");
var address =
String(location.Address || "")
.replace(/^\s+|\s+$/g, "");
var label = crewName;
if (address !== "") {
if (label !== "") {
label += " - ";
}
label += address;
}
if (label === "") {
label = "Crew " + crewID;
}
showCrewRosterMap(
latitude,
longitude,
crewID,
crewName,
address
);
},
function (error) {
var message =
"Unable to load the crew location.";
if (error && error.get_message) {
message += "\n" + error.get_message();
}
alert(message);
}
);
return false;
}
// Opens Bus Crew directly for the driver on the double-clicked roster row.
function openBusCrewSearchForDriver(driverControl) {
if (!driverControl) {
return false;
}
var row = driverControl.parentNode;
while (row && String(row.tagName || "").toUpperCase() !== "TR") {
row = row.parentNode;
}
if (!row) {
return false;
}
var driver =
String(
getDriverFromRosterRow(row) || ""
).replace(/^\s+|\s+$/g, "");
if (driver === "") {
alert("Driver name is not available for this row.");
return false;
}
openBusCrewSearch();
var driverSelect =
document.getElementById("busCrewDriverSelect");
if (!driverSelect) {
return false;
}
var wanted =
driver.toUpperCase();
for (var i = 0; i < driverSelect.options.length; i++) {
if (
String(driverSelect.options[i].value || "")
.replace(/^\s+|\s+$/g, "")
.toUpperCase() === wanted
) {
driverSelect.selectedIndex = i;
break;
}
}
return searchCrewByBusOrDriver();
}
function openBusCrewSearch() {
var popup =
document.getElementById("busCrewSearchPopup");
var input =
document.getElementById("busCrewSearchInput");
if (popup) {
popup.style.display = "block";
}
if (input) {
input.value = "";
window.setTimeout(
function () {
try {
input.focus();
} catch (ignoreFocus) {
}
},
20
);
}
populateBusCrewDriverDropdown();
populateBusCrewBusDropdown();
clearBusCrewResults();
return false;
}
function closeBusCrewSearch() {
tmsBusCrewSearchSerial++;
var popup =
document.getElementById("busCrewSearchPopup");
if (popup) {
popup.style.display = "none";
}
return false;
}
function clearBusCrewResults() {
tmsBusCrewSearchSerial++;
tmsBusCrewOrderGroupsLoaded = false;
var body =
document.getElementById("busCrewSearchResults");
var summary =
document.getElementById("busCrewSearchSummary");
if (body) {
body.innerHTML = "";
}
if (summary) {
summary.innerHTML = "";
}
}
function normalizeBusSearch(value) {
return String(value || "")
.replace(/^\s+|\s+$/g, "")
.toUpperCase();
}
// Full bus list comes from the roster currently loaded in TMS.
// The dropdown is synchronized with the text field; it does not change roster data.
function populateBusCrewBusDropdown() {
    var select = document.getElementById("busCrewBusSelect");
    var grid = document.getElementById("<%= gvRoster.ClientID %>");
    if (!select) { return; }
    select.options.length = 0;
    var empty = document.createElement("option");
    empty.value = "";
    empty.text = "-- Full Bus Number --";
    select.options.add(empty);
    if (!grid) { return; }
    var seen = {};
    var busNumbers = [];
    var rows = grid.getElementsByTagName("tr");
    for (var i = 0; i < rows.length; i++) {
        if (!rows[i].getAttribute("data-rid")) { continue; }
        var fullBus = getBusFromRosterRow(rows[i]);
        if (fullBus && !seen[fullBus]) {
            seen[fullBus] = true;
            busNumbers.push(fullBus);
        }
    }
    busNumbers.sort(function(a, b) {
        var x = String(a).toUpperCase();
        var y = String(b).toUpperCase();
        return x < y ? -1 : (x > y ? 1 : 0);
    });
    for (var n = 0; n < busNumbers.length; n++) {
        var opt = document.createElement("option");
        opt.value = busNumbers[n];
        opt.text = busNumbers[n];
        select.options.add(opt);
    }
}
// Full-number match takes priority; 3+ digits match the end of the bus number.
function findBusCrewMatchingBuses(value) {
    var select = document.getElementById("busCrewBusSelect");
    var wanted = normalizeBusSearch(value);
    var matches = [];
    if (!select || !wanted) { return matches; }
    for (var i = 1; i < select.options.length; i++) {
        var fullBus = normalizeBusSearch(select.options[i].value);
        if (fullBus === wanted) { return [fullBus]; }
    }
    var digitsOnly = /^[0-9]+$/.test(wanted);
    for (var j = 1; j < select.options.length; j++) {
        var bus = normalizeBusSearch(select.options[j].value);
        var busDigits = bus.replace(/[^0-9]/g, "");
        if (digitsOnly && wanted.length >= 3 &&
            busDigits.slice(-wanted.length) === wanted) {
            matches.push(bus);
        } else if (!digitsOnly && bus.indexOf(wanted) >= 0) {
            matches.push(bus);
        }
    }
    return matches;
}
function syncBusCrewBusDropdown() {
    var input = document.getElementById("busCrewSearchInput");
    var select = document.getElementById("busCrewBusSelect");
    var hint = document.getElementById("busCrewBusMatchHint");
    if (!input || !select) { return 0; }
    var typed = normalizeBusSearch(input.value);
    var matches = findBusCrewMatchingBuses(typed);
    select.value = matches.length === 1 ? matches[0] : "";
    if (hint) {
        hint.textContent = matches.length > 1
            ? matches.length + " matching buses; select the full number"
            : "";
    }
    return matches.length;
}
function selectBusCrewFullBus(select) {
    var input = document.getElementById("busCrewSearchInput");
    var hint = document.getElementById("busCrewBusMatchHint");
    if (input) { input.value = select ? String(select.value || "") : ""; }
    if (hint) { hint.textContent = ""; }
    return searchCrewByBusOrDriver();
}
function busCrewSearchKeyDown(eventObject) {
eventObject = eventObject || window.event;
var keyCode =
eventObject.keyCode ||
eventObject.which;
if (keyCode === 13) {
if (eventObject.preventDefault) {
eventObject.preventDefault();
}
eventObject.returnValue = false;
return searchCrewByBusOrDriver();
}
if (keyCode === 27) {
return closeBusCrewSearch();
}
return true;
}
function getBusFromRosterRow(row) {
if (!row) {
return "";
}
var busBox =
findRosterInputBySuffix(
row,
"txtRosterBus"
);
if (busBox) {
return normalizeBusSearch(
busBox.value
);
}
return "";
}
function getRosterCellText(row, index) {
if (!row ||
!row.cells ||
row.cells.length <= index) {
return "";
}
var cell = row.cells[index];
var text = "";
if (typeof cell.textContent !== "undefined") {
text = cell.textContent;
} else if (typeof cell.innerText !== "undefined") {
text = cell.innerText;
}
return String(text || "")
.replace(/\s+/g, " ")
.replace(/^\s+|\s+$/g, "");
}
function getDriverFromRosterRow(row) {
if (!row) {
return "";
}
var driver =
String(
row.getAttribute("data-driver") || ""
).replace(/^\s+|\s+$/g, "");
if (driver !== "") {
return driver;
}
/*
* Driver is displayed in the roster row.
* Try the known server control suffix first.
*/
var controls =
row.getElementsByTagName("*");
for (var i = 0; i < controls.length; i++) {
var id =
String(
controls[i].id || ""
);
if (
id.indexOf("lblRosterDriver") >= 0 ||
id.indexOf("lblDriver") >= 0 ||
id.indexOf("txtRosterDriver") >= 0
) {
var value =
typeof controls[i].value !== "undefined"
? controls[i].value
: (
typeof controls[i].textContent !== "undefined"
? controls[i].textContent
: controls[i].innerText
);
value =
String(value || "")
.replace(/\s+/g, " ")
.replace(/^\s+|\s+$/g, "");
if (value !== "") {
return value;
}
}
}
/*
* Current roster order:
* 0 Date, 1 Pickup, 2 Flight, 3 CID, 4 English Name,
* 5 Mobile, 6 Arabic Name, 7 Address, 8 GPS Call,
* 9 Bus, 10 Driver.
*/
return getRosterCellText(row, 10);
}
function populateBusCrewDriverDropdown() {
var select =
document.getElementById("busCrewDriverSelect");
var grid =
document.getElementById("<%= gvRoster.ClientID %>");
if (!select || !grid) {
return;
}
select.options.length = 0;
var defaultOption =
document.createElement("option");
defaultOption.value = "";
defaultOption.text = "-- Driver Name --";
select.options.add(defaultOption);
var found = {};
var drivers = [];
var rows =
grid.getElementsByTagName("tr");
for (var i = 0; i < rows.length; i++) {
if (!rows[i].getAttribute("data-rid")) {
continue;
}
var driver =
getDriverFromRosterRow(rows[i]);
var key =
String(driver || "")
.toUpperCase()
.replace(/^\s+|\s+$/g, "");
if (key !== "" && !found[key]) {
found[key] = driver;
drivers.push(driver);
}
}
drivers.sort(function (a, b) {
a = String(a || "").toUpperCase();
b = String(b || "").toUpperCase();
if (a < b) {
return -1;
}
if (a > b) {
return 1;
}
return 0;
});
for (var d = 0; d < drivers.length; d++) {
var option =
document.createElement("option");
option.value = drivers[d];
option.text = drivers[d];
select.options.add(option);
}
}
function callCrewFromBusSearch(rosterRID, mobile) {
if (!tmsBusCrewCanCall) {
alert("You do not have permission to call crew.");
return false;
}
rosterRID =
String(rosterRID || "");
mobile =
String(mobile || "")
.replace(/^\s+|\s+$/g, "");
if (rosterRID === "" || mobile === "") {
alert("The crew mobile number is not available.");
return false;
}
var targetRow =
findRosterRowByRID(rosterRID);
if (!targetRow) {
alert("The roster row could not be found.");
return false;
}
closeBusCrewSearch();
/*
* Navigate to the crew first so the officer sees the main roster row.
*/
if (typeof tmsRevealRosterRID === "function") { tmsRevealRosterRID(rosterRID); }
else { focusRosterRow(targetRow); }
var callLabel =
targetRow.querySelector
? targetRow.querySelector("[id$='lblGPSCallTime']")
: null;
var callLabelID =
callLabel
? String(callLabel.id || "")
: "";
/*
* Existing TMS call function:
* - opens Cisco WebDialer
* - writes GPSCallTime to FullRoster
* - updates the visible GridView row without reload
* - applies current color priority
* - opens the 5..15 minute popup
*/
return dialMobileAndSaveCallTime(
parseInt(rosterRID, 10),
mobile,
callLabelID
);
}
// Converts the displayed GPS Call Time to seconds from midnight.
// Empty / invalid values sort after valid call times.
function getBusCrewCallSortValue(callTime) {
var value =
String(callTime || "")
.replace(/[()]/g, "")
.replace(/^\s+|\s+$/g, "")
.toUpperCase();
if (value === "") {
return "999999";
}
var isPM =
value.indexOf("PM") >= 0;
var isAM =
value.indexOf("AM") >= 0;
value =
value.replace(/\s*AM\s*/g, "")
.replace(/\s*PM\s*/g, "");
var parts =
value.split(":");
if (parts.length < 2) {
return "999999";
}
var hours =
parseInt(parts[0], 10);
var minutes =
parseInt(parts[1], 10);
var seconds =
parts.length > 2
? parseInt(parts[2], 10)
: 0;
if (isNaN(hours) ||
isNaN(minutes) ||
isNaN(seconds)) {
return "999999";
}
if (isPM && hours < 12) {
hours += 12;
}
if (isAM && hours === 12) {
hours = 0;
}
var total =
(hours * 3600) +
(minutes * 60) +
seconds;
var padded =
String(total);
while (padded.length < 6) {
padded = "0" + padded;
}
return padded;
}
// Bus Crew popup: group by pickup time, then GPS Call Time within each group.
// Default: latest (most recently called) first. Officers may switch the direction.
// Missing call times always appear last, regardless of direction.
function getBusCrewPickupGroup(value) {
    var text = String(value || "").replace(/^\s+|\s+$/g, "");
    var callSort = getBusCrewCallSortValue(text);
    if (callSort === "999999") {
        return {
            key: "MISSING:" + text.toUpperCase(),
            sort: "999999",
            label: text || "Not scheduled"
        };
    }
    var seconds = parseInt(callSort, 10);
    var hh = Math.floor(seconds / 3600);
    var mm = Math.floor((seconds % 3600) / 60);
    var label = (hh < 10 ? "0" : "") + hh + ":" +
                (mm < 10 ? "0" : "") + mm;
    return { key: label, sort: callSort, label: label };
}
// Real order grouping: fetch orderID and actual ORDERPICKUP.PICKUPTIME for the
// crew visible in this popup. Do not alter FullRoster or an existing order.
var tmsBusCrewSearchSerial = 0;
var tmsBusCrewOrderGroupsLoaded = false;
function changeBusCrewCallSort() {
    var body = document.getElementById("busCrewSearchResults");
    if (body) { sortBusCrewResultsByCallTime(body); }
    return false;
}
function tmsBusCrewCleanID(value) {
    return String(value == null ? "" : value).replace(/^\s+|\s+$/g, "").replace(/^0+(?=\d)/, "");
}
function tmsBusCrewCopyRow(source) {
    // cloneNode does not preserve JavaScript-bound Call Again handlers.
    var copy = source.cloneNode(true);
    copy.onclick = source.onclick;
    var oldCells = source.getElementsByTagName("td");
    var newCells = copy.getElementsByTagName("td");
    for (var i = 0; i < oldCells.length && i < newCells.length; i++) {
        newCells[i].ondblclick = oldCells[i].ondblclick;
        var oldButtons = oldCells[i].getElementsByTagName("button");
        var newButtons = newCells[i].getElementsByTagName("button");
        for (var b = 0; b < oldButtons.length && b < newButtons.length; b++) {
            newButtons[b].onclick = oldButtons[b].onclick;
        }
    }
    return copy;
}
function tmsBusCrewAmendOrderLink(orderID, label) {
    var link = document.createElement("a");
    link.href = "AmendMovementOrder.aspx?src=UnclosedOrders&orderID=" + encodeURIComponent(String(orderID));
    link.title = "Open order " + String(orderID) + " for amendment";
    link.appendChild(document.createTextNode(label || String(orderID)));
    link.onclick = function (e) {
        e = e || window.event;
        if (e.stopPropagation) { e.stopPropagation(); }
        e.cancelBubble = true;
        window.open(this.href, "TMSOrder" + String(orderID), "width=1200,height=820,scrollbars=yes,resizable=yes");
        return false;
    };
    return link;
}
function tmsBusCrewApplyOrderGroups(response, requestSerial) {
    if (requestSerial !== tmsBusCrewSearchSerial) { return; }
    var body = document.getElementById("busCrewSearchResults");
    if (!body) { return; }
    var orderRows = response && response.orders ? response.orders : [];
    var byCrew = {};
    for (var i = 0; i < orderRows.length; i++) {
        var found = orderRows[i];
        var orderID = parseInt(found.orderID, 10);
        var crewID = tmsBusCrewCleanID(found.crewID);
        if (!(orderID > 0) || !/^\d+$/.test(crewID)) { continue; }
        if (!byCrew[crewID]) { byCrew[crewID] = []; }
        // One roster crew can legitimately be included in two same-day orders.
        if (!byCrew[crewID].some(function (x) { return x.orderID === orderID; })) {
            byCrew[crewID].push({
                orderID: orderID,
                pickupTime: String(found.pickupTime || ""),
                bus: String(found.bus || ""),
                driver: String(found.driver || "")
            });
        }
    }
    var original = [];
    var rows = body.getElementsByTagName("tr");
    for (var j = 0; j < rows.length; j++) {
        if (rows[j].getAttribute("data-rid")) { original.push(rows[j]); }
    }
    var grouped = [];
    for (var r = 0; r < original.length; r++) {
        var row = original[r];
        var matches = byCrew[tmsBusCrewCleanID(row.getAttribute("data-crew-id"))] || [];
        if (matches.length === 0) { matches = [null]; }
        for (var m = 0; m < matches.length; m++) {
            var next = m === 0 ? row : tmsBusCrewCopyRow(row);
            var match = matches[m];
            var tds = next.getElementsByTagName("td");
            var orderCell = tds.length > 1 ? tds[1] : null;
            if (match) {
                next.setAttribute("data-order-id", String(match.orderID));
                next.setAttribute("data-order-pickup", match.pickupTime);
                next.setAttribute("data-order-bus", match.bus);
                next.setAttribute("data-order-driver", match.driver);
                // Actual pickup time, not the FullRoster proposed time.
                if (tds.length && match.pickupTime) { tds[0].textContent = match.pickupTime; }
                if (orderCell) {
                    orderCell.textContent = "";
                    orderCell.appendChild(tmsBusCrewAmendOrderLink(match.orderID, "#" + match.orderID));
                }
            } else {
                next.setAttribute("data-order-id", "");
                next.setAttribute("data-order-pickup", "");
                if (orderCell) { orderCell.textContent = "Not assigned"; }
            }
            // A duplicate row has a unique stable position for equal call times.
            next.setAttribute("data-search-order", String(r * 100 + m));
            grouped.push(next);
        }
    }
    while (body.firstChild) { body.removeChild(body.firstChild); }
    for (var g = 0; g < grouped.length; g++) { body.appendChild(grouped[g]); }
    tmsBusCrewOrderGroupsLoaded = true;
    sortBusCrewResultsByCallTime(body);
    var summary = document.getElementById("busCrewSearchSummary");
    if (summary) {
        var assigned = 0;
        for (var k = 0; k < grouped.length; k++) {
            if (grouped[k].getAttribute("data-order-id")) { assigned++; }
        }
        summary.appendChild(document.createTextNode(
            " | Actual movement orders: " + assigned + " crew/order assignment(s)." +
            " Unmatched crew remain under No Movement Order."
        ));
    }
}
// Visible diagnostic because a failed lookup is NOT evidence of no movement order.
function tmsBusCrewShowLookupFailure(statusCode, reason, serial) {
    if (serial !== tmsBusCrewSearchSerial) { return; }
    var body = document.getElementById("busCrewSearchResults");
    var summary = document.getElementById("busCrewSearchSummary");
    var text = "Movement-order lookup FAILED (HTTP " + String(statusCode || "network") + "): " +
               String(reason || "Unknown response") + ". Order numbers have NOT been checked.";
    if (summary) {
        // Roster row count remains unchanged; make lookup failure unmistakable.
        var flag = document.createElement("span");
        flag.style.color = "#b91c1c";
        flag.style.fontWeight = "bold";
        flag.appendChild(document.createTextNode(" | " + text));
        summary.appendChild(flag);
    }
    if (!body) { return; }
    var group = document.createElement("tr");
    group.className = "bus-crew-pickup-group";
    group.setAttribute("data-buscrew-lookup-error", "1");
    var cell = document.createElement("td");
    var table = body.parentNode;
    cell.colSpan = table && table.tHead && table.tHead.rows.length
        ? table.tHead.rows[0].cells.length : 1;
    cell.style.background = "#fff1f2";
    cell.style.color = "#9f1239";
    cell.style.fontWeight = "bold";
    cell.style.padding = "10px";
    cell.appendChild(document.createTextNode(text));
    group.appendChild(cell);
    body.insertBefore(group, body.firstChild);
}
function tmsBusCrewLookupErrorExplanation(status, raw) {
    var data = null;
    try { data = JSON.parse(raw || "{}"); } catch (ignored) { }
    var detail = data && data.error ? String(data.error) : "";
    if (status === 404) { return "BusCrewOrders.ashx is not found. Install the .ashx handler in the Reporting application folder"; }
    if (status === 403) { return "Access denied, missing login session, or roster date not permitted" + (detail ? " — " + detail : ""); }
    if (status === 400) { return "Invalid roster date or crew IDs" + (detail ? " — " + detail : ""); }
    if (status === 500) { return "Server/database lookup failed" + (detail ? " — " + detail : ""); }
    if (status === 0) { return "Request blocked or no response from server"; }
    if (/^\s*</.test(raw || "")) { return "Server returned an HTML page instead of JSON (possibly login redirect or handler error)"; }
    return detail || "Unexpected lookup response";
}
function tmsBusCrewLoadMovementOrders() {
    var body = document.getElementById("busCrewSearchResults");
    var summary = document.getElementById("busCrewSearchSummary");
    var dateBox = document.getElementById("<%= txtRosterDate.ClientID %>");
    if (!body || !dateBox) { return; }
    var date = String(dateBox.value || "").replace(/^\s+|\s+$/g, "");
    var ids = {}, uniqueIDs = [];
    var rows = body.getElementsByTagName("tr");
    for (var i = 0; i < rows.length; i++) {
        if (!rows[i].getAttribute("data-rid")) { continue; }
        var id = tmsBusCrewCleanID(rows[i].getAttribute("data-crew-id"));
        if (/^\d+$/.test(id) && !ids[id]) { uniqueIDs.push(id); ids[id] = true; }
    }
    if (uniqueIDs.length === 0) {
        tmsBusCrewShowLookupFailure("local", "No numeric crew IDs available in roster rows", tmsBusCrewSearchSerial);
        return;
    }
    var serial = ++tmsBusCrewSearchSerial;
    tmsBusCrewOrderGroupsLoaded = false;
    if (summary) { summary.appendChild(document.createTextNode(" | Checking movement orders for " + date + "...")); }
    var xhr = new XMLHttpRequest();
    xhr.open("POST", "BusCrewOrders.ashx", true);
    xhr.timeout = 20000;
    xhr.setRequestHeader("Content-Type", "application/x-www-form-urlencoded; charset=UTF-8");
    xhr.onreadystatechange = function () {
        if (xhr.readyState !== 4 || serial !== tmsBusCrewSearchSerial) { return; }
        if (xhr.status >= 200 && xhr.status < 300) {
            try {
                var payload = JSON.parse(xhr.responseText);
                if (!payload || !payload.orders || Object.prototype.toString.call(payload.orders) !== "[object Array]") {
                    tmsBusCrewShowLookupFailure(xhr.status, "Handler returned JSON without an orders array", serial);
                    return;
                }
                tmsBusCrewApplyOrderGroups(payload, serial);
                return;
            } catch (parseError) {
                tmsBusCrewShowLookupFailure(xhr.status, tmsBusCrewLookupErrorExplanation(xhr.status, xhr.responseText), serial);
                return;
            }
        }
        tmsBusCrewShowLookupFailure(xhr.status, tmsBusCrewLookupErrorExplanation(xhr.status, xhr.responseText), serial);
    };
    xhr.ontimeout = function () { tmsBusCrewShowLookupFailure("timeout", "Lookup exceeded 20 seconds", serial); };
    xhr.onerror = function () { tmsBusCrewShowLookupFailure("network", "Could not reach BusCrewOrders.ashx", serial); };
    try {
        xhr.send("date=" + encodeURIComponent(date) + "&crewIds=" + encodeURIComponent(uniqueIDs.join(",")));
    } catch (sendError) {
        tmsBusCrewShowLookupFailure("request", String(sendError.message || sendError), serial);
    }
}
function sortBusCrewResultsByCallTime(resultBody) {
    if (!resultBody) { return; }
    var direction = document.getElementById("busCrewCallSortDirection");
    var latestFirst = !direction || direction.value !== "asc";
    var rows = [];
    var nodes = resultBody.getElementsByTagName("tr");
    for (var i = 0; i < nodes.length; i++) {
        if (nodes[i].getAttribute("data-rid")) { rows.push(nodes[i]); }
    }
    var orderMinTime = {};
    if (tmsBusCrewOrderGroupsLoaded) {
        for (var o = 0; o < rows.length; o++) {
            var id = rows[o].getAttribute("data-order-id");
            if (!id) { continue; }
            var value = getBusCrewCallSortValue(rows[o].getAttribute("data-order-pickup"));
            if (!orderMinTime[id] || value < orderMinTime[id]) { orderMinTime[id] = value; }
        }
    }
    rows.sort(function (a, b) {
        if (tmsBusCrewOrderGroupsLoaded) {
            var ai = a.getAttribute("data-order-id") || "";
            var bi = b.getAttribute("data-order-id") || "";
            if (ai !== bi) {
                if (!ai) { return 1; }
                if (!bi) { return -1; }
                var at = orderMinTime[ai] || "999999";
                var bt = orderMinTime[bi] || "999999";
                if (at < bt) { return -1; }
                if (at > bt) { return 1; }
                return parseInt(ai, 10) - parseInt(bi, 10);
            }
            if (!ai) { // Crew without orders: use roster pickup time.
                var aMissingPickup = getBusCrewPickupGroup(a.getAttribute("data-pickup-time"));
                var bMissingPickup = getBusCrewPickupGroup(b.getAttribute("data-pickup-time"));
                if (aMissingPickup.sort < bMissingPickup.sort) { return -1; }
                if (aMissingPickup.sort > bMissingPickup.sort) { return 1; }
            }
        } else {
            var aPickup = getBusCrewPickupGroup(a.getAttribute("data-pickup-time"));
            var bPickup = getBusCrewPickupGroup(b.getAttribute("data-pickup-time"));
            if (aPickup.sort < bPickup.sort) { return -1; }
            if (aPickup.sort > bPickup.sort) { return 1; }
        }
        var aCall = String(a.getAttribute("data-call-sort") || "999999");
        var bCall = String(b.getAttribute("data-call-sort") || "999999");
        if ((aCall === "999999") !== (bCall === "999999")) { return aCall === "999999" ? 1 : -1; }
        if (aCall < bCall) { return latestFirst ? 1 : -1; }
        if (aCall > bCall) { return latestFirst ? -1 : 1; }
        return Number(a.getAttribute("data-search-order") || 0) - Number(b.getAttribute("data-search-order") || 0);
    });
    while (resultBody.firstChild) { resultBody.removeChild(resultBody.firstChild); }
    var table = resultBody.parentNode;
    var cols = table && table.tHead && table.tHead.rows.length ? table.tHead.rows[0].cells.length : 1;
    var last = null;
    for (var r = 0; r < rows.length; r++) {
        var row = rows[r];
        var orderID = tmsBusCrewOrderGroupsLoaded ? (row.getAttribute("data-order-id") || "") : "";
        var groupKey = tmsBusCrewOrderGroupsLoaded
            ? (orderID ? "ORDER:" + orderID : "UNASSIGNED")
            : getBusCrewPickupGroup(row.getAttribute("data-pickup-time")).key;
        if (groupKey !== last) {
            var size = 0;
            for (var j = r; j < rows.length; j++) {
                var nextID = tmsBusCrewOrderGroupsLoaded ? (rows[j].getAttribute("data-order-id") || "") : "";
                var nextKey = tmsBusCrewOrderGroupsLoaded
                    ? (nextID ? "ORDER:" + nextID : "UNASSIGNED")
                    : getBusCrewPickupGroup(rows[j].getAttribute("data-pickup-time")).key;
                if (nextKey !== groupKey) { break; }
                size++;
            }
            var tr = document.createElement("tr");
            tr.className = "bus-crew-pickup-group";
            tr.setAttribute("data-pickup-header", "1");
            var cell = document.createElement("td");
            cell.colSpan = cols;
            if (tmsBusCrewOrderGroupsLoaded && orderID) {
                cell.appendChild(tmsBusCrewAmendOrderLink(orderID, "Movement Order #" + orderID));
                var times = [];
                for (var k = r; k < r + size; k++) {
                    var when = rows[k].getAttribute("data-order-pickup") || "";
                    if (when && times.indexOf(when) < 0) { times.push(when); }
                }
                times.sort();
                var range = times.length ? (times[0] + (times.length > 1 ? " - " + times[times.length - 1] : "")) : "not recorded";
                cell.appendChild(document.createTextNode(
                    " | Actual pickup " + range + " | " + size + " crew | Bus " +
                    (row.getAttribute("data-order-bus") || "not entered") + " | Driver " +
                    (row.getAttribute("data-order-driver") || "not entered")
                ));
            } else if (tmsBusCrewOrderGroupsLoaded) {
                cell.appendChild(document.createTextNode("No Movement Order | " + size + " crew (roster pickup only)"));
            } else {
                var group = getBusCrewPickupGroup(row.getAttribute("data-pickup-time"));
                cell.appendChild(document.createTextNode("Roster pickup " + group.label + " | " + size + " crew"));
            }
            tr.appendChild(cell);
            resultBody.appendChild(tr);
            last = groupKey;
        }
        resultBody.appendChild(row);
    }
}
function searchCrewByBusOrDriver() {
var busInput =
document.getElementById("busCrewSearchInput");
var busSelect = document.getElementById("busCrewBusSelect");
var driverSelect =
document.getElementById("busCrewDriverSelect");
var busMatches = syncBusCrewBusDropdown();
var wantedBus =
busInput
? normalizeBusSearch(busInput.value)
: "";
// Do not choose an arbitrary bus when more than one shares the suffix.
if (wantedBus && busMatches > 1 && (!busSelect || !busSelect.value)) {
    var summary = document.getElementById("busCrewSearchSummary");
    if (summary) { summary.textContent = "More than one bus matches. Select the complete number from the dropdown."; }
    return false;
}
if (busSelect && busSelect.value) { wantedBus = normalizeBusSearch(busSelect.value); }
var wantedDriver =
driverSelect
? String(driverSelect.value || "")
.replace(/^\s+|\s+$/g, "")
.toUpperCase()
: "";
return searchCrewByBus(
wantedBus,
wantedDriver
);
}
function searchCrewByBus(wantedBus, wantedDriver) {
tmsBusCrewSearchSerial++;
tmsBusCrewOrderGroupsLoaded = false;
var driverSelect = document.getElementById("busCrewDriverSelect");
var input =
document.getElementById("busCrewSearchInput");
var body =
document.getElementById("busCrewSearchResults");
var summary =
document.getElementById("busCrewSearchSummary");
var grid =
document.getElementById("<%= gvRoster.ClientID %>");
if (!input || !body || !summary || !grid) {
return false;
}
var wanted =
typeof wantedBus !== "undefined"
? normalizeBusSearch(wantedBus)
: normalizeBusSearch(input.value);
var selectedDriver =
typeof wantedDriver !== "undefined"
? String(wantedDriver || "").toUpperCase()
: "";
if (wanted === "" && selectedDriver === "") {
alert("Please enter a bus number or select a driver.");
return false;
}
body.innerHTML = "";
var rows =
grid.getElementsByTagName("tr");
var count = 0;
for (var i = 0; i < rows.length; i++) {
var rid =
String(
rows[i].getAttribute("data-rid") || ""
);
if (rid === "") {
continue;
}
var bus =
getBusFromRosterRow(rows[i]);
/*
* Accept full number or last digits.
* Example:
* search 393 -> matches 56-30393
*/
var driver =
String(
getDriverFromRosterRow(rows[i]) || ""
).replace(/^\s+|\s+$/g, "");
var driverUpper =
driver.toUpperCase();
var busMatches =
wanted === "" ||
bus === wanted ||
bus.indexOf(wanted) >= 0;
var driverMatches =
selectedDriver === "" ||
driverUpper === selectedDriver;
if (!busMatches || !driverMatches) {
continue;
}
count++;
var tr =
document.createElement("tr");
tr.setAttribute(
"data-rid",
rid
);
tr.setAttribute("data-search-order", String(count));
tr.onclick = function () {
var targetRID =
this.getAttribute("data-rid");
closeBusCrewSearch();
var targetRow =
findRosterRowByRID(
targetRID
);
if (targetRow) {
  if (typeof tmsRevealRosterRID === "function") { tmsRevealRosterRID(targetRID); }
  else { focusRosterRow(targetRow); }
}
};
var pickup =
String(
rows[i].getAttribute("data-pickup-time") || ""
);
tr.setAttribute("data-pickup-time", pickup);
var flight =
String(
rows[i].getAttribute("data-flight") || ""
);
var crewID =
String(
rows[i].getAttribute("data-crew-id") || ""
);
tr.setAttribute("data-crew-id", crewID);
var crewName =
String(
rows[i].getAttribute("data-crew-name") || ""
);
var crewArabicName =
String(
rows[i].getAttribute("data-crew-ar-name") || ""
).replace(/^\s+|\s+$/g, "");
var crewAddress =
String(
rows[i].getAttribute("data-crew-address") || ""
).replace(/^\s+|\s+$/g, "");
var mobile =
tmsBusCrewCanCall
? String(
rows[i].getAttribute("data-mobile") || ""
).replace(/^\s+|\s+$/g, "")
: "";
var gpsNote =
String(
rows[i].getAttribute("data-gps-note") || ""
).replace(/^\s+|\s+$/g, "");
var dmNote =
String(
rows[i].getAttribute("data-dm-note") || ""
).replace(/^\s+|\s+$/g, "");
/*
* Read the current textbox value as well, because an officer may
* have edited GPS Note / DM Note asynchronously without a GridView reload.
*/
var gpsBox =
findRosterInputBySuffix(
rows[i],
"txtRosterGPSNote"
);
if (gpsBox) {
gpsNote =
String(gpsBox.value || "")
.replace(/^\s+|\s+$/g, "");
}
var dmBox =
findRosterInputBySuffix(
rows[i],
"txtRosterDMNote"
);
if (dmBox) {
dmNote =
String(dmBox.value || "")
.replace(/^\s+|\s+$/g, "");
}
var callTime =
String(
rows[i].getAttribute("data-gps-call") || ""
).replace(/^\s+|\s+$/g, "");
if (callTime === "") {
var callLabel =
rows[i].querySelector
? rows[i].querySelector("[id$='lblGPSCallTime']")
: null;
if (callLabel) {
callTime =
String(
typeof callLabel.textContent !== "undefined"
? callLabel.textContent
: callLabel.innerText
).replace(/^\s+|\s+$/g, "");
}
}
var callStatus =
callTime !== ""
? "CALLED"
: "NOT CALLED";
tr.setAttribute(
"data-call-sort",
getBusCrewCallSortValue(callTime)
);
function addResultCell(value, cssClass) {
var td =
document.createElement("td");
if (cssClass) {
td.className = cssClass;
}
if (typeof td.textContent !== "undefined") {
td.textContent = value;
} else {
td.innerText = value;
}
tr.appendChild(td);
return td;
}
addResultCell(pickup, "");
addResultCell("—", "bus-crew-order-number");
addResultCell(flight, "");
addResultCell(crewID, "");
addResultCell(crewName, "");
addResultCell(crewArabicName, "bus-crew-arabic-cell");
addResultCell(crewAddress, "bus-crew-address-cell");
if (tmsBusCrewCanCall) {
var mobileCell =
addResultCell(
mobile,
mobile !== ""
? "bus-crew-mobile-call"
: ""
);
if (mobile !== "") {
mobileCell.title = "Double-click to call";
mobileCell.ondblclick = (function (
targetRID,
targetMobile
) {
return function (eventObject) {
eventObject = eventObject || window.event;
if (eventObject) {
eventObject.cancelBubble = true;
if (eventObject.preventDefault) {
eventObject.preventDefault();
}
}
return callCrewFromBusSearch(
targetRID,
targetMobile
);
};
})(rid, mobile);
}
}
addResultCell(bus, "");
addResultCell(driver, "");
addResultCell(gpsNote, "bus-crew-note-cell");
addResultCell(dmNote, "bus-crew-note-cell");
addResultCell(
callStatus,
callStatus === "CALLED"
? "bus-call-called"
: "bus-call-not-called"
);
addResultCell(callTime, "");
if (tmsBusCrewCanCall) {
var actionCell =
document.createElement("td");
if (mobile !== "") {
var callButton =
document.createElement("button");
callButton.type = "button";
callButton.className = "bus-crew-call-button";
callButton.innerHTML =
callStatus === "CALLED"
? "Call Again"
: "Call";
callButton.onclick = (function (
targetRID,
targetMobile
) {
return function (eventObject) {
eventObject = eventObject || window.event;
if (eventObject) {
eventObject.cancelBubble = true;
if (eventObject.preventDefault) {
eventObject.preventDefault();
}
}
return callCrewFromBusSearch(
targetRID,
targetMobile
);
};
})(rid, mobile);
actionCell.appendChild(callButton);
}
tr.appendChild(actionCell);
}
body.appendChild(tr);
}
sortBusCrewResultsByCallTime(body);
var criteria = "";
if (wanted !== "") {
criteria =
"bus " + htmlEncodeClient(wanted);
}
if (selectedDriver !== "") {
if (criteria !== "") {
criteria += " / ";
}
criteria +=
"driver " +
htmlEncodeClient(
driverSelect
? driverSelect.value
: selectedDriver
);
}
summary.innerHTML =
count === 0
? "No crew found for " +
criteria +
" in the loaded roster."
: count +
" crew member(s) found for " +
criteria +
" — checking actual movement orders; use Call Time to sort within each order.";
if (count > 0) { tmsBusCrewLoadMovementOrders(); }
return false;
}
</script>
<script type="text/javascript">
    /*
    =========================================================
    SAFE 60-SECOND ROSTER AUTO REFRESH
    =========================================================
    The ASP.NET Timer remains at 60 seconds.
    Operational protection:
    1. A Timer refresh is cancelled while the mouse is over the
    roster, while a roster field has focus, while a popup/context
    action is active, or for 12 seconds after roster interaction.
    2. Manual refreshes/actions are never cancelled.
    3. Permitted Timer refreshes preserve the exact grid and page
    scroll position and do not focus/select/scroll to another row.
    4. Only a small "Refreshing..." badge is shown at the right edge
    of the roster. It never covers the GridView.
    =========================================================
    */
    (function () {
        var rosterPointerInside = false;
        var lastRosterActivity = 0;
        var safeRefreshTop = 0;
        var safeRefreshLeft = 0;
        var safeWindowX = 0;
        var safeWindowY = 0;
        var timerRefreshInProgress = false;
        var badge = null;
        function nowMilliseconds() {
            return new Date().getTime();
        }
        function rosterViewport() {
            return document.getElementById("rosterGridViewport");
        }
        function rosterScrollBox() {
            if (typeof getRosterScrollElement === "function") {
                return getRosterScrollElement();
            }
            var viewport = rosterViewport();
            if (!viewport) {
                return null;
            }
            var divs = viewport.getElementsByTagName("div");
            for (var i = 0; i < divs.length; i++) {
                if ((" " + String(divs[i].className || "") + " ")
.indexOf(" tms-grid-scroll ") >= 0) {
                    return divs[i];
                }
            }
            return viewport;
        }
        function elementInsideRoster(element) {
            var viewport = rosterViewport();
            if (!viewport || !element) {
                return false;
            }
            while (element) {
                if (element === viewport) {
                    return true;
                }
                element = element.parentNode;
            }
            return false;
        }
        function markRosterActivity() {
            lastRosterActivity = nowMilliseconds();
        }
        function operatorIsUsingRoster() {
            if (rosterPointerInside) {
                return true;
            }
            if (elementInsideRoster(document.activeElement)) {
                return true;
            }
            if (typeof rosterInteractionIsActive === "function" &&
rosterInteractionIsActive()) {
                return true;
            }
            return (nowMilliseconds() - lastRosterActivity) < 12000;
        }
        function captureExactPosition() {
if (!tmsRosterTabIsVisible()) return;
            var box = rosterScrollBox();
            if (box) {
                safeRefreshTop = box.scrollTop || 0;
                safeRefreshLeft = box.scrollLeft || 0;
            }
            safeWindowX =
window.pageXOffset ||
document.documentElement.scrollLeft ||
document.body.scrollLeft ||
0;
            safeWindowY =
window.pageYOffset ||
document.documentElement.scrollTop ||
document.body.scrollTop ||
0;
        }
        function restoreExactPosition() {
if (!tmsRosterTabIsVisible()) return;
            var box = rosterScrollBox();
            if (box) {
                box.scrollTop = safeRefreshTop;
                box.scrollLeft = safeRefreshLeft;
                if (typeof savedRosterScrollTop !== "undefined") {
                    savedRosterScrollTop = safeRefreshTop;
                }
                if (typeof savedRosterScrollLeft !== "undefined") {
                    savedRosterScrollLeft = safeRefreshLeft;
                }
            }
            try {
                window.scrollTo(
safeWindowX,
safeWindowY
);
            } catch (ignore) {
            }
        }
        function getBadge() {
            if (badge && badge.parentNode) {
                return badge;
            }
            badge =
document.getElementById(
"tmsRosterRefreshBadge"
);
            if (!badge) {
                badge =
document.createElement("div");
                badge.id =
"tmsRosterRefreshBadge";
                badge.innerHTML =
"Refreshing...";
                document.body.appendChild(
badge
);
            }
            return badge;
        }
        function positionBadge() {
            var viewport = rosterViewport();
            var item = getBadge();
            if (!viewport || !item) {
                return;
            }
            var rect =
viewport.getBoundingClientRect();
            var width =
item.offsetWidth || 72;
            item.style.left =
Math.max(
2,
rect.right - width - 8
) + "px";
            item.style.top =
Math.max(
2,
rect.top + 6
) + "px";
        }
        function showBadge() {
            var item = getBadge();
            if (!item) {
                return;
            }
            item.style.display = "block";
            positionBadge();
        }
        function hideBadge() {
            var item = getBadge();
            if (item) {
                item.style.display = "none";
            }
        }
        function wireRosterActivity() {
            var viewport = rosterViewport();
            if (!viewport ||
viewport.getAttribute(
"data-safe-refresh-wired"
) === "1") {
                return;
            }
            viewport.setAttribute(
"data-safe-refresh-wired",
"1"
);
            var enterHandler = function () {
                rosterPointerInside = true;
                markRosterActivity();
            };
            var leaveHandler = function () {
                rosterPointerInside = false;
                markRosterActivity();
            };
            var activityHandler = function () {
                markRosterActivity();
            };
            if (viewport.attachEvent) {
                viewport.attachEvent(
"onmouseenter",
enterHandler
);
                viewport.attachEvent(
"onmouseleave",
leaveHandler
);
                viewport.attachEvent(
"onmousedown",
activityHandler
);
                viewport.attachEvent(
"onkeydown",
activityHandler
);
                viewport.attachEvent(
"onscroll",
activityHandler
);
            } else {
                viewport.addEventListener(
"mouseenter",
enterHandler,
false
);
                viewport.addEventListener(
"mouseleave",
leaveHandler,
false
);
                viewport.addEventListener(
"mousedown",
activityHandler,
false
);
                viewport.addEventListener(
"keydown",
activityHandler,
false
);
                viewport.addEventListener(
"scroll",
activityHandler,
false
);
            }
        }
        function isRosterTimerRequest(args) {
            try {
                var element =
args.get_postBackElement();
                if (!element) {
                    return false;
                }
                var id =
String(element.id || "");
                return id ===
"<%= tmrRosterRefresh.ClientID %>";
            } catch (ignore) {
                return false;
            }
        }
        function wireSafeAutoRefresh() {
            wireRosterActivity();
            if (typeof Sys === "undefined" ||
!Sys.WebForms ||
!Sys.WebForms.PageRequestManager) {
                return;
            }
            var prm =
Sys.WebForms.PageRequestManager.getInstance();
            /*
            initializeRequest is early enough to cancel a Timer postback
            BEFORE ASP.NET starts replacing the GridView.
            */
            prm.add_initializeRequest(
function (sender, args) {
    if (!isRosterTimerRequest(args)) {
        return;
    }
    if (operatorIsUsingRoster()) {
        args.set_cancel(true);
        /*
        Restart the 30-second timer from now. This prevents
        repeated attempts while an officer is working.
        */
        try {
            var timer =
$find(
"<%= tmrRosterRefresh.ClientID %>"
);
            if (timer !== null) {
                timer.set_enabled(false);
                window.setTimeout(
function () {
    if (!operatorIsUsingRoster()) {
        timer.set_enabled(true);
    } else {
        /*
        Existing TMS safety routine will
        enable it again when interaction ends.
        */
        if (typeof restartRosterTimerWhenSafe ===
"function") {
            restartRosterTimerWhenSafe(1000);
        }
    }
},
1000
);
            }
        } catch (ignore) {
        }
        return;
    }
    captureExactPosition();
    timerRefreshInProgress = true;
    showBadge();
    /*
    The automatic refresh must not restore an old editor
    focus or selected-row navigation after the GridView
    has been rebound.
    */
    if (typeof preferredRosterFocusID !== "undefined") {
        preferredRosterFocusID = "";
    }
    if (typeof savedRosterFieldID !== "undefined") {
        savedRosterFieldID = "";
    }
    if (typeof savedRosterSelectionStart !== "undefined") {
        savedRosterSelectionStart = -1;
    }
    if (typeof savedRosterSelectionEnd !== "undefined") {
        savedRosterSelectionEnd = -1;
    }
}
);
            prm.add_pageLoaded(
function () {
    wireRosterActivity();
    if (timerRefreshInProgress) {
        restoreExactPosition();
        positionBadge();
    }
}
);
            prm.add_endRequest(
function () {
    wireRosterActivity();
    if (!timerRefreshInProgress) {
        return;
    }
    /*
    Restore after all existing endRequest handlers have had
    their first opportunity to run. Repeat briefly because
    GridView sizing/sticky-column code can run asynchronously.
    */
    restoreExactPosition();
    window.setTimeout(
restoreExactPosition,
0
);
    window.setTimeout(
restoreExactPosition,
50
);
    window.setTimeout(
function () {
    restoreExactPosition();
    hideBadge();
    timerRefreshInProgress = false;
},
180
);
}
);
        }
        if (window.addEventListener) {
            window.addEventListener(
"load",
wireSafeAutoRefresh,
false
);
            window.addEventListener(
"resize",
function () {
    if (timerRefreshInProgress) {
        positionBadge();
    }
},
false
);
        } else if (window.attachEvent) {
            window.attachEvent(
"onload",
wireSafeAutoRefresh
);
            window.attachEvent(
"onresize",
function () {
    if (timerRefreshInProgress) {
        positionBadge();
    }
}
);
        }
    })();
</script>
<script type="text/javascript">
    /*
    =========================================================
    MANUAL REFRESH - DO NOT JUMP TO SELECTED/EDITED ROW
    =========================================================
    The visible "jump then jump back" was caused by focus restoration:
    the UpdatePanel reloads, an old roster TextBox is focused, the browser
    scrolls to that row, then the saved GridView position is restored.
    For Manual Refresh only:
    - keep the exact current GridView/page scroll position
    - keep selected-row highlighting
    - DO NOT restore focus to the previously edited/selected roster field
    - show the same small non-blocking refresh badge
    =========================================================
    */
    (function () {
        var manualRosterRefresh = false;
        var manualTop = 0;
        var manualLeft = 0;
        var manualWindowX = 0;
        var manualWindowY = 0;
        var originalRestoreRememberedRosterField =
window.restoreRememberedRosterField;
        var originalRestorePreferredRosterFocus =
window.restorePreferredRosterFocus;
        function manualScrollBox() {
            if (typeof getRosterScrollElement === "function") {
                return getRosterScrollElement();
            }
            return document.getElementById("rosterGridViewport");
        }
        function captureManualPosition() {
            var box = manualScrollBox();
            if (box) {
                manualTop = box.scrollTop || 0;
                manualLeft = box.scrollLeft || 0;
                if (typeof savedRosterScrollTop !== "undefined") {
                    savedRosterScrollTop = manualTop;
                }
                if (typeof savedRosterScrollLeft !== "undefined") {
                    savedRosterScrollLeft = manualLeft;
                }
            }
            manualWindowX =
window.pageXOffset ||
document.documentElement.scrollLeft ||
document.body.scrollLeft ||
0;
            manualWindowY =
window.pageYOffset ||
document.documentElement.scrollTop ||
document.body.scrollTop ||
0;
        }
        function restoreManualPosition() {
            var box = manualScrollBox();
            if (box) {
                box.scrollTop = manualTop;
                box.scrollLeft = manualLeft;
                if (typeof savedRosterScrollTop !== "undefined") {
                    savedRosterScrollTop = manualTop;
                }
                if (typeof savedRosterScrollLeft !== "undefined") {
                    savedRosterScrollLeft = manualLeft;
                }
            }
            try {
                window.scrollTo(
manualWindowX,
manualWindowY
);
            } catch (ignore) {
            }
        }
        function isManualRefreshRequest(args) {
            try {
                var element = args.get_postBackElement();
                if (!element) {
                    return false;
                }
                return String(element.id || "") ===
"<%= btnManualRefresh.ClientID %>";
            } catch (ignore) {
                return false;
            }
        }
        /*
        These overrides preserve the normal behavior for every other
        request. During Manual Refresh they deliberately do nothing.
        */
        window.restoreRememberedRosterField =
function () {
    if (manualRosterRefresh) {
        return false;
    }
    if (typeof originalRestoreRememberedRosterField === "function") {
        return originalRestoreRememberedRosterField();
    }
    return false;
};
        window.restorePreferredRosterFocus =
function () {
    if (manualRosterRefresh) {
        return false;
    }
    if (typeof originalRestorePreferredRosterFocus === "function") {
        return originalRestorePreferredRosterFocus();
    }
    return false;
};
        function wireManualRefreshProtection() {
            if (typeof Sys === "undefined" ||
!Sys.WebForms ||
!Sys.WebForms.PageRequestManager) {
                return;
            }
            var prm =
Sys.WebForms.PageRequestManager.getInstance();
            /*
            initializeRequest fires before the older beginRequest code.
            Clear remembered focus here so the old handler cannot cause
            the browser to scroll to the selected/edited row.
            */
            prm.add_initializeRequest(
function (sender, args) {
    if (!isManualRefreshRequest(args)) {
        return;
    }
    manualRosterRefresh = true;
    captureManualPosition();
    if (typeof savedRosterFieldID !== "undefined") {
        savedRosterFieldID = "";
    }
    if (typeof savedRosterSelectionStart !== "undefined") {
        savedRosterSelectionStart = -1;
    }
    if (typeof savedRosterSelectionEnd !== "undefined") {
        savedRosterSelectionEnd = -1;
    }
    if (typeof preferredRosterFocusID !== "undefined") {
        preferredRosterFocusID = "";
    }
    /*
    Keep the selected RID itself. Only focus restoration is
    suppressed, so the red selected-row style remains.
    */
    if (typeof showBadge === "function") {
        showBadge();
    }
}
);
            prm.add_pageLoading(
function () {
    if (manualRosterRefresh) {
        restoreManualPosition();
    }
}
);
            prm.add_pageLoaded(
function () {
    if (manualRosterRefresh) {
        restoreManualPosition();
    }
}
);
            prm.add_endRequest(
function () {
    if (!manualRosterRefresh) {
        return;
    }
    /*
    Reapply after all older endRequest handlers and delayed
    sticky-column/layout calculations. Since no field is
    focused, there is no intermediate jump to another row.
    */
    restoreManualPosition();
    window.setTimeout(
restoreManualPosition,
0
);
    window.setTimeout(
restoreManualPosition,
40
);
    window.setTimeout(
restoreManualPosition,
100
);
    window.setTimeout(
function () {
    restoreManualPosition();
    if (typeof hideBadge === "function") {
        hideBadge();
    }
    manualRosterRefresh = false;
},
180
);
}
);
        }
        if (window.addEventListener) {
            window.addEventListener(
"load",
wireManualRefreshProtection,
false
);
        } else if (window.attachEvent) {
            window.attachEvent(
"onload",
wireManualRefreshProtection
);
        }
    })();
</script>

<script type="text/javascript">
/* Crew Card - opens ONLY by double-clicking Crew ID. */
var tmsCrewCardEnabled = <%= If(CanViewCrewCard, "true", "false") %>;
var crewCardCurrentControl = null;
var crewCardCache = {};
var crewCardRequestNumber = 0;

function crewCardEncode(value) {
    var div = document.createElement("div");
    div.appendChild(document.createTextNode(String(value || "")));
    return div.innerHTML;
}

function hideCrewCard() {
    var card = document.getElementById("crewHoverCard");
    if (card) {
        card.style.display = "none";
    }
    crewCardCurrentControl = null;
}

function showCrewCardForControl(control) {
    if (!tmsCrewCardEnabled || !control) {
        return false;
    }

    var crewID = String(control.value || "").replace(/^\s+|\s+$/g, "");

    if (crewID === "") {
        hideCrewCard();
        return false;
    }

    crewCardCurrentControl = control;
    positionCrewCard(control);

    var content = document.getElementById("crewHoverCardContent");
    var card = document.getElementById("crewHoverCard");

    if (card) {
        card.style.display = "block";
    }

    if (crewCardCache[crewID]) {
        renderCrewHoverCard(crewCardCache[crewID]);
        positionCrewCard(control);
        return false;
    }

    if (content) {
        content.className = "crew-hover-card-loading";
        content.innerHTML = "Loading crew information...";
    }

    if (typeof PageMethods === "undefined" ||
        typeof PageMethods.GetCrewHoverCard !== "function") {
        if (content) {
            content.innerHTML = "Crew Card service is not available.";
        }
        return false;
    }

    crewCardRequestNumber++;
    var thisRequest = crewCardRequestNumber;

    PageMethods.GetCrewHoverCard(
        crewID,
        function (result) {
            if (thisRequest !== crewCardRequestNumber) {
                return;
            }

            if (!result) {
                if (content) {
                    content.innerHTML = "Crew record was not found.";
                }
                return;
            }

            crewCardCache[crewID] = result;

            if (crewCardCurrentControl === control) {
                renderCrewHoverCard(result);
                positionCrewCard(control);
            }
        },
        function (error) {
            if (thisRequest !== crewCardRequestNumber) {
                return;
            }

            var message = "Unable to load the Crew Card.";

            try {
                if (error && typeof error.get_message === "function") {
                    var serverMessage = String(error.get_message() || "");
                    if (serverMessage !== "") {
                        message += " " + serverMessage;
                    }
                }
            } catch (ignore) {
            }

            if (content) {
                content.className = "crew-hover-card-loading";
                content.innerHTML = crewCardEncode(message);
            }
        }
    );

    return false;
}

function positionCrewCard(control) {
    var card = document.getElementById("crewHoverCard");

    if (!card || !control || !control.getBoundingClientRect) {
        return;
    }

    var rect = control.getBoundingClientRect();
    var left = rect.left;
    var top = rect.bottom + 5;
    var cardWidth = 350;
    var estimatedHeight = 225;
    var viewportWidth = document.documentElement.clientWidth || document.body.clientWidth;
    var viewportHeight = document.documentElement.clientHeight || document.body.clientHeight;

    if (left + cardWidth + 8 > viewportWidth) {
        left = viewportWidth - cardWidth - 8;
    }
    if (left < 8) {
        left = 8;
    }
    if (top + estimatedHeight + 8 > viewportHeight) {
        top = rect.top - estimatedHeight - 5;
    }
    if (top < 8) {
        top = 8;
    }

    card.style.left = left + "px";
    card.style.top = top + "px";
}

function buildCrewCardShareText(info) {
    if (!info) {
        return "";
    }

    var lines = [];
    var englishName = String(info.EnglishName || "");
    var arabicName = String(info.ArabicName || "");
    var mobile = String(info.Mobile || "");
    var address = String(info.Address || "");

    lines.push("Crew Information");
    lines.push("Crew ID: " + String(info.CrewID || ""));

    if (englishName !== "") {
        lines.push("Name: " + englishName);
    }
    if (arabicName !== "" && arabicName !== englishName) {
        lines.push("Arabic Name: " + arabicName);
    }
    if (info.ShowMobile === true && mobile !== "") {
        lines.push("Mobile: " + mobile);
    }
    if (address !== "") {
        lines.push("Address: " + address);
    }
    if (info.HasLocation === true &&
        String(info.Latitude || "") !== "" &&
        String(info.Longitude || "") !== "") {
        lines.push("Location: https://www.google.com/maps?q=" +
            String(info.Latitude) + "," + String(info.Longitude));
    }

    return lines.join("\r\n");
}


function buildCrewCardWhatsAppShareText(info) {
    info = info || {};

    var lines = [];
    var crewID = String(info.CrewID || "");
    var englishName = String(info.EnglishName || "");
    var arabicName = String(info.ArabicName || "");
    var address = String(info.Address || "");
    var mobile = String(info.Mobile || "");

    lines.push("Crew Information");

    if (crewID !== "") {
        lines.push("Crew ID: " + crewID);
    }
    if (englishName !== "") {
        lines.push("Name: " + englishName);
    }
    if (arabicName !== "" && arabicName !== englishName) {
        lines.push("Arabic Name: " + arabicName);
    }
    if (address !== "") {
        lines.push("Address: " + address);
    }

    var includeMobile = document.getElementById("crewWhatsAppIncludeMobile");

    /*
       Checked = include mobile when the server returned a mobile number.
       Unchecked = never include mobile.
       This is intentionally independent from ShowMobile because ShowMobile
       controls card display, while this checkbox controls WhatsApp sharing.
    */
    if (includeMobile && includeMobile.checked && mobile !== "") {
        lines.push("Mobile: " + mobile);
    }

    // Always include the saved crew location in WhatsApp when coordinates exist.
    if (info.HasLocation === true &&
        String(info.Latitude || "") !== "" &&
        String(info.Longitude || "") !== "") {
        lines.push("Location: https://www.google.com/maps?q=" +
            String(info.Latitude) + "," + String(info.Longitude));
    }

    return lines.join("\r\n");
}

function shareCrewCardByEmail(info) {
    var subject = "Crew Information - " + String(info.CrewID || "");
    var body = buildCrewCardShareText(info);
    window.location.href = "mailto:?subject=" + encodeURIComponent(subject) +
        "&body=" + encodeURIComponent(body);
    return false;
}

function crewPhotoDataUrlToFile(dataUrl, crewID) {
    try {
        if (!dataUrl || dataUrl.indexOf("data:image/") !== 0) {
            return null;
        }

        var parts = dataUrl.split(",");
        if (parts.length < 2) {
            return null;
        }

        var header = parts[0];
        var base64Data = parts.slice(1).join(",");
        var mimeMatch = /data:([^;]+);base64/i.exec(header);
        var mimeType = mimeMatch ? mimeMatch[1] : "image/jpeg";
        var extension = "jpg";

        if (mimeType.toLowerCase() === "image/png") {
            extension = "png";
        } else if (mimeType.toLowerCase() === "image/webp") {
            extension = "webp";
        }

        var binary = window.atob(base64Data);
        var bytes = new Uint8Array(binary.length);
        var i;

        for (i = 0; i < binary.length; i++) {
            bytes[i] = binary.charCodeAt(i);
        }

        var blob = new Blob([bytes], { type: mimeType });
        return new File(
            [blob],
            "Crew_" + String(crewID || "Photo") + "." + extension,
            { type: mimeType }
        );
    } catch (ex) {
        return null;
    }
}

function openWhatsAppTextFallback(info) {
    var body = buildCrewCardWhatsAppShareText(info);
    var url = "https://wa.me/?text=" + encodeURIComponent(body);
    window.open(url, "_blank");
    return false;
}

function shareCrewCardByWhatsApp(info) {
    var body = buildCrewCardWhatsAppShareText(info);
    var photoFile = crewPhotoDataUrlToFile(
        String(info && info.PhotoDataUrl ? info.PhotoDataUrl : ""),
        String(info && info.CrewID ? info.CrewID : "")
    );

    /*
       WhatsApp's wa.me link can prefill text but cannot attach a local image.
       When the browser supports Web Share with files, send the crew photo +
       crew details to the Windows/mobile share sheet, where WhatsApp can be chosen.
       Otherwise fall back to WhatsApp text sharing.
    */
    if (photoFile &&
        navigator.share &&
        navigator.canShare &&
        navigator.canShare({ files: [photoFile] })) {

        navigator.share({
            title: "Crew Information - " + String(info.CrewID || ""),
            text: body,
            files: [photoFile]
        }).catch(function (errorObject) {
            /* User cancelling the share sheet is not an application error. */
            if (!errorObject || errorObject.name !== "AbortError") {
                openWhatsAppTextFallback(info);
            }
        });

        return false;
    }

    return openWhatsAppTextFallback(info);
}

function renderCrewHoverCard(info) {
    var content = document.getElementById("crewHoverCardContent");
    var header = document.getElementById("crewHoverCardHeader");

    if (!content || !info) {
        return;
    }

    var displayName = String(info.EnglishName || "");
    var arabicName = String(info.ArabicName || "");
    var mobile = String(info.Mobile || "");
    var address = String(info.Address || "");
    var photo = String(info.PhotoDataUrl || "");
    // Safety guard. Server already reduces the image; this prevents an abnormal payload from breaking the card.
    if (photo.length > 500000) {
        photo = "";
        info.PhotoDataUrl = "";
    }
    var showMobile = (info.ShowMobile === true);

    if (displayName === "" && arabicName !== "") {
        displayName = arabicName;
    }

    if (header) {
        header.innerHTML = showMobile ?
            "CREW INFORMATION CARD - FULL DETAILS" :
            "CREW INFORMATION CARD";
    }

    var photoHtml = photo !== "" ?
        "<img class='crew-hover-card-photo' src='" + crewCardEncode(photo) + "' alt='Crew Picture' />" :
        "<div class='crew-hover-card-no-photo'>No Picture</div>";

    var mobileHtml = "";
    if (showMobile && mobile !== "") {
        mobileHtml =
            "<div class='crew-hover-card-row'>" +
            "<span class='crew-hover-card-label'>Mobile:</span>" +
            crewCardEncode(mobile) +
            "</div>";
    }

    var arabicHtml = "";
    if (arabicName !== "" && arabicName !== displayName) {
        arabicHtml =
            "<div class='crew-hover-card-row' dir='rtl'>" +
            crewCardEncode(arabicName) +
            "</div>";
    }

    var locationHtml = "";
    if (info.HasLocation === true &&
        String(info.Latitude || "") !== "" &&
        String(info.Longitude || "") !== "") {

        var mapUrl =
            "https://www.google.com/maps?q=" +
            encodeURIComponent(String(info.Latitude)) +
            "," +
            encodeURIComponent(String(info.Longitude));

        locationHtml =
            "<a class='crew-hover-card-location' target='_blank' href='" +
            crewCardEncode(mapUrl) +
            "'>View Crew Location</a>";
    }

    content.className = "crew-hover-card-body";
    content.innerHTML =
        "<div class='crew-hover-card-details'>" +
        "<div class='crew-hover-card-name'>" + crewCardEncode(displayName) + "</div>" +
        arabicHtml +
        "<div class='crew-hover-card-row'><span class='crew-hover-card-label'>Crew ID:</span>" +
        crewCardEncode(info.CrewID) + "</div>" +
        mobileHtml +
        "<div class='crew-hover-card-row'><span class='crew-hover-card-label'>Address:</span>" +
        crewCardEncode(address) + "</div>" +
        locationHtml +
        "<div>" +
        (showMobile && cleanMobileNumber(mobile) !== "" ? "<a href='#' id='crewCardCall' class='crew-hover-card-share' title='Call Crew' aria-label='Call Crew'><svg viewBox='0 0 24 24' width='17' height='17' fill='none' stroke='currentColor' stroke-width='1.8' stroke-linecap='round' stroke-linejoin='round' aria-hidden='true' focusable='false' style='vertical-align:middle;'><path d='M7 3H4a1 1 0 0 0-1 1c0 9.4 7.6 17 17 17a1 1 0 0 0 1-1v-3l-5-2-2 2a14 14 0 0 1-7-7l2-2-2-5z'/></svg></a>" : "") +
        "<a href='#' id='crewCardEmailShare' class='crew-hover-card-share' title='Share by Email' aria-label='Share by Email'><svg viewBox='0 0 24 24' width='17' height='17' fill='none' stroke='currentColor' stroke-width='1.8' stroke-linecap='round' stroke-linejoin='round' aria-hidden='true' focusable='false' style='vertical-align:middle;'><rect x='3' y='5' width='18' height='14' rx='2'/><path d='m3 7 9 6 9-6'/></svg></a>" +
        "<label class='crew-whatsapp-mobile-option' title='Include mobile number in WhatsApp share'>" +
        "<input type='checkbox' id='crewWhatsAppIncludeMobile' checked='checked' />" +
        "<span>Mobile</span>" +
        "</label>" +
        "<a href='#' id='crewCardWhatsAppShare' class='crew-hover-card-share' title='Share by WhatsApp' aria-label='Share by WhatsApp'><svg viewBox='0 0 32 32' width='19' height='19' aria-hidden='true' focusable='false' style='vertical-align:middle;'><path fill='#25D366' d='M16 3C8.83 3 3 8.69 3 15.69c0 2.46.72 4.86 2.08 6.91L3.7 27.5l5.06-1.32A13.1 13.1 0 0 0 16 28.31c7.17 0 13-5.69 13-12.62S23.17 3 16 3z'/><path fill='#fff' d='M22.95 18.62c-.38-.19-2.23-1.08-2.58-1.2-.35-.13-.6-.19-.86.19-.25.38-.98 1.2-1.2 1.45-.22.25-.44.28-.82.09-.38-.19-1.59-.57-3.03-1.83-1.12-.98-1.88-2.19-2.1-2.57-.22-.38-.02-.58.17-.77.17-.17.38-.44.57-.66.19-.22.25-.38.38-.63.13-.25.06-.47-.03-.66-.09-.19-.86-2.02-1.17-2.77-.31-.74-.63-.64-.86-.65h-.73c-.25 0-.66.09-1.01.47-.35.38-1.33 1.29-1.33 3.15s1.36 3.65 1.55 3.9c.19.25 2.68 4.08 6.49 5.72.91.39 1.61.62 2.16.8.91.28 1.74.24 2.39.15.73-.11 2.23-.91 2.55-1.79.32-.88.32-1.64.22-1.79-.09-.16-.34-.25-.72-.44z'/></svg></a>" +
        "</div>" +
        "</div>" +
        "<div class='crew-hover-card-photo-cell'>" + photoHtml + "</div>";

    var callButton = document.getElementById("crewCardCall");
    if (callButton) {
        callButton.onclick = function (eventObject) {
            eventObject = eventObject || window.event;
            if (eventObject.preventDefault) { eventObject.preventDefault(); }
            if (eventObject.stopPropagation) { eventObject.stopPropagation(); }
            if (info.ShowMobile !== true) return false;
            var url = buildWebDialerUrl(mobile);
            if (!url) { alert("No valid mobile number or WebDialer configuration was found."); return false; }
            var callWindow = window.open(url, "CiscoWebDialerWindow", "width=1100,height=750,resizable=yes,scrollbars=yes,toolbar=yes,location=yes,status=yes");
            if (!callWindow) { alert("Please allow popups for this website."); return false; }
            callWindow.focus();
            return false;
        };
    }
    var emailShare = document.getElementById("crewCardEmailShare");
    var whatsappMobileOption = document.getElementById("crewWhatsAppIncludeMobile");
    if (whatsappMobileOption) {
        whatsappMobileOption.checked = true;
    }

    var whatsappShare = document.getElementById("crewCardWhatsAppShare");

    if (emailShare) {
        emailShare.onclick = function (eventObject) {
            eventObject = eventObject || window.event;
            if (eventObject.preventDefault) { eventObject.preventDefault(); }
            if (eventObject.stopPropagation) { eventObject.stopPropagation(); }
            return shareCrewCardByEmail(info);
        };
    }

    if (whatsappShare) {
        whatsappShare.onclick = function (eventObject) {
            eventObject = eventObject || window.event;
            if (eventObject.preventDefault) { eventObject.preventDefault(); }
            if (eventObject.stopPropagation) { eventObject.stopPropagation(); }
            return shareCrewCardByWhatsApp(info);
        };
    }
}

/* Close the Crew Card when clicking anywhere outside the card and Crew ID field. */
if (document.addEventListener) {
    document.addEventListener("mousedown", function (eventObject) {
        var card = document.getElementById("crewHoverCard");
        var target = eventObject.target || eventObject.srcElement;

        if (!card || card.style.display === "none") {
            return;
        }

        if (card.contains && card.contains(target)) {
            return;
        }

        if (crewCardCurrentControl && target === crewCardCurrentControl) {
            return;
        }

        hideCrewCard();
    }, false);
}

/* Clear cached Crew Card data after an UpdatePanel refresh. */
if (typeof Sys !== "undefined" &&
    Sys.WebForms &&
    Sys.WebForms.PageRequestManager) {

    Sys.WebForms.PageRequestManager.getInstance().add_endRequest(
        function () {
            crewCardCache = {};
            crewCardRequestNumber++;
            hideCrewCard();
        }
    );
}
</script>

<script type="text/javascript">

    /* Recheck new City Terminal registrations and outstanding schedule approvals. */
    (function () {
        function badge(id, count) {
            var el = document.getElementById(id);
            if (!el) return;
            var n = parseInt(count, 10);
            if (isNaN(n) || n <= 0) { el.style.display = 'none'; el.innerHTML = ''; return; }
            el.innerHTML = n > 99 ? '99+' : String(n);
            el.style.display = 'inline-block';
            el.title = String(n) + ' outstanding item(s)';
        }
        function getJSON(url, callback) {
            var xhr = new XMLHttpRequest();
            xhr.open('GET', url + (url.indexOf('?') >= 0 ? '&' : '?') + '_=' + (new Date()).getTime(), true);
            xhr.onreadystatechange = function () {
                if (xhr.readyState !== 4) return;
                if (xhr.status !== 200) return;
                try { callback(JSON.parse(xhr.responseText)); } catch (e) { }
            };
            xhr.send(null);
        }
        // Read the date actually selected inside the City Terminal iframe.
        // Before the tab has been opened, the server defaults to today's date.
        function cityTerminalSelectedDate() {
            var tab = document.getElementById('tabCityTerminalRegistration');
            if (!tab) return '';
            var frames = tab.getElementsByTagName('iframe');
            if (!frames.length) return '';
            try {
                var doc = frames[0].contentWindow.document;
                var box = doc.getElementById('txtDate');
                var dateText = box ? String(box.value || '').replace(/^\s+|\s+$/g, '') : '';
                return /^\d{2}\/\d{2}\/\d{4}$/.test(dateText) ? dateText : '';
            } catch (e) { return ''; }
        }
        var lastCityRequestedDate = null;
        function updateCounts() {
            if (document.getElementById('tmsCityCount')) {
                var dateText = cityTerminalSelectedDate();
                // Avoid showing the previous date's badge while the new count loads.
                if (dateText !== lastCityRequestedDate) {
                    badge('tmsCityCount', 0);
                    lastCityRequestedDate = dateText;
                }
                var cityURL = 'CityTerminalRegistration.aspx?notification=count';
                if (dateText) cityURL += '&date=' + encodeURIComponent(dateText);
                getJSON(cityURL, function (data) {
                    // A delayed response for an earlier date must not replace the current count.
                    if (dateText !== cityTerminalSelectedDate()) return;
                    if (data && typeof data.count !== 'undefined') badge('tmsCityCount', data.count);
                });
            }
            if (document.getElementById('tmsScheduleCount')) {
                var xhr = new XMLHttpRequest();
                xhr.open('POST', 'TMS.aspx/GetPendingScheduleNotifications', true);
                xhr.setRequestHeader('Content-Type', 'application/json; charset=utf-8');
                xhr.onreadystatechange = function () {
                    if (xhr.readyState !== 4 || xhr.status !== 200) return;
                    try { var data = JSON.parse(xhr.responseText); badge('tmsScheduleCount', data.d); if (window.tmsUpdateHeaderApprovalCount) window.tmsUpdateHeaderApprovalCount(data.d); } catch (e) { }
                };
                xhr.send('{}');
            }
        }
        window.tmsRefreshNotifications = updateCounts;
        if (window.addEventListener) {
            window.addEventListener('load', function () { updateCounts(); window.setInterval(updateCounts, 60000); }, false);
            window.addEventListener('focus', updateCounts, false);
            window.addEventListener('message', function (e) {
                if (e.origin === window.location.protocol + '//' + window.location.host && e.data === 'RJ_TMS_NOTIFICATION_REFRESH') updateCounts();
            }, false);
        }
    } ());
</script>
<script type="text/javascript">
    /* CLICK-TO-FOCUS ROSTER ROW — 27/10/2026.
    Clicking any data row moves the solid gold highlight to that complete row.
    Search matches remain yellow; existing note/status values never change.
    Delegation survives the GridView UpdatePanel replacing its table. */
    (function () {
        function rosterGrid(target) {
            var node = target;
            while (node && node !== document.body) {
                if (node.tagName === 'TABLE' && node.classList && node.classList.contains('roster-grid')) {
                    var grids = getActiveRosterSearchGrids();
                    return grids.indexOf(node) >= 0 ? node : null;
                }
                node = node.parentNode;
            }
            return document.getElementById('<%= gvRoster.ClientID %>');
        }
        function dataRowForClick(target, grid) {
            var node = target;
            while (node && node !== grid) {
                if (node.nodeType === 1 && node.tagName === 'TR' && node.getAttribute('data-rid')) {
                    return node;
                }
                node = node.parentNode;
            }
            return null;
        }
        function moveGoldHighlight(row, updateSearchCounter) {
            if (!row) return;
            var grid = rosterGrid(row);
            if (!grid) return;
            // Remove the old active gold highlight but leave all matching-row yellow classes.
            if (typeof removeRosterSearchFocus === 'function') {
                removeRosterSearchFocus();
            }
            var focused = grid.querySelectorAll('tr.search-focused-row');
            for (var j = 0; j < focused.length; j++) {
                focused[j].className = String(focused[j].className || '')
                .replace(/\bsearch-focused-row\b/g, '')
                .replace(/\s+/g, ' ').replace(/^\s+|\s+$/g, '');
            }
            if ((' ' + row.className + ' ').indexOf(' search-focused-row ') < 0) {
                row.className += ' search-focused-row';
            }
            currentFocusedRosterRow = row;
            // Select persistently. Clicking the same row again must not toggle it off.
            if (typeof selectRosterRow === 'function') selectRosterRow(row, true);
            if (updateSearchCounter && typeof currentSearchMatches !== 'undefined') {
                var index = -1;
                for (var i = 0; i < currentSearchMatches.length; i++) {
                    if (currentSearchMatches[i] === row) { index = i; break; }
                }
                currentSearchMatchIndex = index;
                if (typeof updateRosterFindCount === 'function') updateRosterFindCount();
            }
        }
        function onRosterRowClick(evt) {
            evt = evt || window.event;
            if (evt.button !== undefined && evt.button !== 0) return;
            var target = evt.target || evt.srcElement;
            var grid = rosterGrid(target);
            if (!grid) return;
            var row = dataRowForClick(target, grid);
            if (row) moveGoldHighlight(row, true);
            // Do not cancel the click, scroll the page, or steal focus from editors.
        }
        function restoreFocusedRowAfterRefresh() {
            var rid = typeof rosterSelectedRID !== 'undefined' ? String(rosterSelectedRID || '') : '';
            if (!rid || typeof findRosterRowByRID !== 'function') return;
            var row = findRosterRowByRID(rid);
            if (row) moveGoldHighlight(row, false);
        }
        if (document.addEventListener) {
            document.addEventListener('click', onRosterRowClick, false);
        } else if (document.attachEvent) {
            document.attachEvent('onclick', onRosterRowClick);
        }
        if (typeof Sys !== 'undefined' && Sys.WebForms && Sys.WebForms.PageRequestManager) {
            Sys.WebForms.PageRequestManager.getInstance().add_endRequest(function () {
                window.setTimeout(restoreFocusedRowAfterRefresh, 90);
            });
        }
    })();
</script>

<script type="text/javascript">
/* TMS: Display the time of the last successfully completed roster load.
   The label sits outside the roster UpdatePanel, so it must be updated
   on the client after each successful partial postback. */
(function () {
    var rosterRefreshSourceId = "";
    function updateRosterRefreshTime() {
        var label = document.getElementById("<%= lblLastRefresh.ClientID %>");
        if (!label) return;
        var now = new Date();
        function two(n) { return (n < 10 ? "0" : "") + n; }
        label.textContent = "Last refresh: " +
            two(now.getHours()) + ":" +
            two(now.getMinutes()) + ":" +
            two(now.getSeconds());
    }
    function isRosterRefreshSource(id) {
        return id === "<%= btnLoadDate.ClientID %>" ||
            id === "<%= btnManualRefresh.ClientID %>" ||
            id === "<%= btnRefreshRoster.ClientID %>" ||
            id === "<%= tmrRosterRefresh.ClientID %>";
    }
    function initializeRefreshClock() {
        updateRosterRefreshTime();
        if (typeof Sys === "undefined" || !Sys.WebForms ||
            !Sys.WebForms.PageRequestManager) return;
        var prm = Sys.WebForms.PageRequestManager.getInstance();
        prm.add_beginRequest(function (sender, args) {
            var el = args.get_postBackElement();
            rosterRefreshSourceId = el ? String(el.id || "") : "";
        });
        prm.add_endRequest(function (sender, args) {
            var completedSource = rosterRefreshSourceId;
            rosterRefreshSourceId = "";
            if (!isRosterRefreshSource(completedSource)) return;
            if (args.get_error && args.get_error()) return;
            updateRosterRefreshTime();
        });
    }
    if (document.readyState === "complete") {
        initializeRefreshClock();
    } else if (window.addEventListener) {
        window.addEventListener("load", initializeRefreshClock, false);
    } else if (window.attachEvent) {
        window.attachEvent("onload", initializeRefreshClock);
    }
})();
</script>

<script type="text/javascript">
(function(){
  window.tmsToggleHeaderMenu=function(menuId,button){
    var ids=['tmsHeaderNotifications','tmsHeaderAccountMenu'];
    var target=document.getElementById(menuId);if(!target)return false;
    var opening=target.style.display==='none'||target.style.display==='';
    for(var i=0;i<ids.length;i++){
      var el=document.getElementById(ids[i]);if(el)el.style.display='none';
    }
    var buttons=['tmsHeaderBell','tmsHeaderAccountButton'];
    for(var j=0;j<buttons.length;j++){
      var b=document.getElementById(buttons[j]);if(b)b.setAttribute('aria-expanded','false');
    }
    if(opening){target.style.display='block';if(button)button.setAttribute('aria-expanded','true');}
    if(opening&&menuId==='tmsHeaderNotifications'&&typeof window.tmsRefreshNotifications==='function')window.tmsRefreshNotifications();
    return false;
  };
  window.tmsUpdateHeaderApprovalCount=function(count){
    var n=parseInt(count,10),badge=document.getElementById('tmsHeaderBellCount'),countEl=document.getElementById('tmsHeaderApprovalBadge'),label=document.getElementById('tmsHeaderApprovalText');
    if(isNaN(n)||n<0)return;
    if(badge){badge.style.display=n?'inline-block':'none';badge.textContent=n>99?'99+':String(n);}
    if(countEl){countEl.style.display=n?'inline-block':'none';countEl.textContent=n>99?'99+':String(n);}
    if(label)label.textContent=n?n+' pending request(s) waiting for review':'No pending schedule approvals';
    var updated=document.getElementById('tmsNotifRefreshTime');
    if(updated){var d=new Date();updated.textContent='Checked '+d.toLocaleTimeString();}
    var bell=document.getElementById('tmsHeaderBell');
    if(bell)bell.title=n?(n+' pending schedule approval(s)'):'No pending schedule approvals';
  };
  window.tmsOpenScheduleApprovals=function(){
    var button=document.querySelector('.main-tab-button[data-tab-id="tabTransportationSchedule"]');
    if(typeof showMainTab==='function')showMainTab('tabTransportationSchedule',button);
    var container=document.getElementById('tabTransportationSchedule');
    if(!container)return false;
    var frame=container.getElementsByTagName('iframe')[0];if(!frame)return false;
    function openApprovals(){
      try{
        var win=frame.contentWindow;
        if(win&&typeof win.showScheduleTab==='function')win.showScheduleTab('approvals');
      }catch(ignore){}
    }
    if(frame.addEventListener)frame.addEventListener('load',openApprovals,{once:true});
    else if(frame.attachEvent)frame.attachEvent('onload',openApprovals);
    openApprovals();
    var menu=document.getElementById('tmsHeaderNotifications');if(menu)menu.style.display='none';
    var bell=document.getElementById('tmsHeaderBell');if(bell)bell.setAttribute('aria-expanded','false');
    return false;
  };
  document.addEventListener('click',function(e){
    var wrap=e.target;
    while(wrap&&wrap!==document){if(wrap.className&&typeof wrap.className==='string'&&(' '+wrap.className+' ').indexOf(' tms-header-menu-wrap ')>=0)return;wrap=wrap.parentNode;}
    ['tmsHeaderNotifications','tmsHeaderAccountMenu'].forEach(function(id){var el=document.getElementById(id);if(el)el.style.display='none';});
    ['tmsHeaderBell','tmsHeaderAccountButton'].forEach(function(id){var el=document.getElementById(id);if(el)el.setAttribute('aria-expanded','false');});
  });
  document.addEventListener('keydown',function(e){if(e.key==='Escape'){['tmsHeaderNotifications','tmsHeaderAccountMenu'].forEach(function(id){var el=document.getElementById(id);if(el)el.style.display='none';});}});
})();
</script>

<script type="text/javascript">
/* All role checks and account changes are enforced server-side. */
(function(){
 var csrf='', userList=[], currentlySwitching=false;
 function el(id){return document.getElementById(id);}
 function showError(msg){var x=el('tmsSwitchError');if(x)x.textContent=msg||'';}
 function request(method,action,params,done){
   var xhr=new XMLHttpRequest(), url='TmsAdminSwitchUser.ashx?action='+encodeURIComponent(action);
   xhr.open(method,url,true);xhr.withCredentials=true;
   if(method==='POST')xhr.setRequestHeader('Content-Type','application/x-www-form-urlencoded; charset=UTF-8');
   xhr.setRequestHeader('X-Requested-With','XMLHttpRequest');
   if(csrf)xhr.setRequestHeader('X-TMS-Switch-Token',csrf);
   xhr.onreadystatechange=function(){if(xhr.readyState!==4)return;var o=null;try{o=JSON.parse(xhr.responseText);}catch(e){}done(o&&o.ok?null:(o&&o.error?o.error:'Request failed ('+xhr.status+')'),o);};
   xhr.send(params||null);
 }
 function refreshStatus(done){
   request('GET','list',null,function(err,res){
     if(err){showError(err);return;}
     csrf=res.token;userList=res.users||[];
     var restore=el('tmsRestoreAdminWrap'), button=el('tmsSwitchMenuButton');
     if(restore)restore.style.display=res.impersonating?'block':'none';
     if(button){button.style.display=res.impersonating?'none':'';}
     if(done)done();
   });
 }
 function renderUsers(){
   var host=el('tmsSwitchUsers');if(!host)return;
   while(host.firstChild)host.removeChild(host.firstChild);
   var query=String(el('tmsSwitchSearch')?el('tmsSwitchSearch').value:'').toLowerCase().trim(), count=0;
   userList.forEach(function(u){
     if(query && String(u.name).toLowerCase().indexOf(query)<0 && String(u.id).indexOf(query)<0)return;
     if(u.current)return;
     var b=document.createElement('button');b.type='button';b.className='tms-switch-user';
     b.textContent=u.name+' ('+u.id+')';b.onclick=function(){tmsSwitchAccount(u.id);return false;};
     host.appendChild(b);count++;
   });
   if(!count)host.textContent='No matching users.';
 }
 window.tmsFilterSwitchUsers=renderUsers;
 var switchHoverCloseTimer=null;
 function clearSwitchHoverClose(){
   if(switchHoverCloseTimer!==null){window.clearTimeout(switchHoverCloseTimer);switchHoverCloseTimer=null;}
 }
 function setSwitchPanel(open){
   var p=el('tmsSwitchPanel');if(!p)return;
   clearSwitchHoverClose();
   if((p.style.display!=='none')===open)return;
   p.style.display=open?'block':'none';
   var btn=el('tmsSwitchMenuButton');if(btn)btn.setAttribute('aria-expanded',open?'true':'false');
   if(open){showError('');refreshStatus(renderUsers);}
 }
 window.tmsToggleUserSwitchPanel=function(){
   var p=el('tmsSwitchPanel');if(!p)return false;
   setSwitchPanel(p.style.display==='none');
   return false;
 };
 function initializeSwitchHover(){
   var section=el('tmsSwitchSection');
   if(!section)return;
   section.addEventListener('mouseenter',function(){
     clearSwitchHoverClose();
     var btn=el('tmsSwitchMenuButton');
     if(btn && btn.style.display!=='none')setSwitchPanel(true);
   });
   section.addEventListener('mouseleave',function(){
     clearSwitchHoverClose();
     switchHoverCloseTimer=window.setTimeout(function(){
       switchHoverCloseTimer=null;
       setSwitchPanel(false);
     },200);
   });
 }
 if(document.readyState==='loading'){
   document.addEventListener('DOMContentLoaded',initializeSwitchHover);
 }else{initializeSwitchHover();}
 window.tmsSwitchAccount=function(target){
   if(currentlySwitching)return false;
   var restore=target==='restore', title=restore?'Return to your administrator account?':'Sign in as the selected user?';
   if(!window.confirm(title))return false;
   currentlySwitching=true;showError('');
   function execute(){
     var body='target='+encodeURIComponent(String(target));
     request('POST','switch',body,function(err,res){
       currentlySwitching=false;
       if(err){showError(err);return;}
       window.location.replace('TMS.aspx');
     });
   }
   if(csrf)execute();else refreshStatus(execute);
   return false;
 };
 var oldToggle=window.tmsToggleHeaderMenu;
 if(typeof oldToggle==='function'){
  window.tmsToggleHeaderMenu=function(id,btn){
    var result=oldToggle(id,btn);
    if(id==='tmsHeaderAccountMenu' && el('tmsHeaderAccountMenu') && el('tmsHeaderAccountMenu').style.display==='block')refreshStatus();
    else setSwitchPanel(false);
    return result;
  };
 }
 document.addEventListener('DOMContentLoaded',function(){
   var account=el('tmsHeaderAccountMenu');if(account)account.addEventListener('click',function(e){e.stopPropagation();});
 });
})();
</script>


<script type="text/javascript">
(function(){
  function status(){
    var pill=document.getElementById('tmsAutoRefreshPill');
    var label=document.getElementById('tmsAutoRefreshPillText');
    if(!pill||!label)return;
    var active=document.activeElement, isEditing=false;
    if(typeof isEditableRosterField==='function'){
      try{isEditing=!!isEditableRosterField(active);}catch(e){}
    }
    var editField=document.getElementById('<%= hfRosterEditing.ClientID %>');
    if(editField&&editField.value==='1')isEditing=true;
    if(typeof rosterContextActionInProgress!=='undefined'&&rosterContextActionInProgress)isEditing=true;
    var isBusy=(typeof rosterRefreshInProgress!=='undefined'&&rosterRefreshInProgress);
    var timerOn=true;
    try{
      if(typeof $find==='function'){
        var t=$find('<%= tmrRosterRefresh.ClientID %>');
        if(t&&typeof t.get_enabled==='function')timerOn=t.get_enabled();
      }
    }catch(ignore){}
    pill.className='tms-auto-refresh-pill'+(isBusy?' refreshing':(isEditing||!timerOn?' paused':''));
    label.textContent=isBusy?'Refreshing...':(isEditing||!timerOn?'Auto paused':'Auto 30s');
  }
  window.tmsUpdateAutoRefreshPill=status;
  function init(){
    status();
    document.addEventListener('focusin',status);
    document.addEventListener('focusout',function(){window.setTimeout(status,30);});
    if(typeof Sys!=='undefined'&&Sys.WebForms&&Sys.WebForms.PageRequestManager){
      var mgr=Sys.WebForms.PageRequestManager.getInstance();
      mgr.add_beginRequest(status);mgr.add_endRequest(status);
    }
    window.setInterval(status,1500);
  }
  if(document.readyState==='complete')init();
  else if(window.addEventListener)window.addEventListener('load',init,false);
  else if(window.attachEvent)window.attachEvent('onload',init);
})();
</script>

<script type="text/javascript">
/* TMS Operations Notices. Uses only the existing lblTodayEvents text feed.
   The SQL [event].Important bit is already shown by the server as IMPORTANT:.
   A WARNING:/CAUTION: prefix may be used by note authors for amber warnings.
   All other notes are informational. No new database columns are assumed. */
(function () {
    var messages = [];
    var currentIndex = 0;
    var activeSourceText = null;
    var eventsDate = "";
    var eventsFallback = false;
    var isExpanded = false;
    var isMinimized = false;
    var isHovered = false;
    var isFocused = false;
    var checkedAt = null;
    var hasInitialized = false;
    var marqueeSpeed = 65; /* Old-style continuous moving events line. */

    function byId(id) { return document.getElementById(id); }
    function oneSpace(text) { return String(text || "").replace(/\u00a0/g, " ").replace(/\s+/g, " ").trim(); }
    function setText(id, text) { var el = byId(id); if (el) el.textContent = String(text || ""); }
    function severityRank(level) { return level === "critical" ? 0 : level === "warning" ? 1 : 2; }
    function parseSource(text) {
        var raw = String(text || "").replace(/\u00a0/g," ").trim();
        var result = {list:[], date:"", fallback:false};
        if (!raw || /^No events? (?:or notes )?(?:have been added|are stored)/i.test(raw)) return result;
        if (/^Unable to load events:/i.test(raw)) {
            result.list.push({text:oneSpace(raw),level:"warning"});
            return result;
        }
        var match = raw.match(/^No event for\s+\d{1,2}\/\d{1,2}\/\d{4}\.\s*Latest saved events\s*\((\d{1,2}\/\d{1,2}\/\d{4})\)\s*:\s*/i);
        if (match) {
            result.date = match[1];result.fallback = true;
            raw = raw.substring(match[0].length);
        } else {
            match = raw.match(/^(\d{1,2}\/\d{1,2}\/\d{4})\s{3,}[?\u2022\u00b7|]\s{3,}/);
            if (match) { result.date = match[1];raw = raw.substring(match[0].length); }
        }
        /* Server joins event rows with five spaces, '?', and five spaces. */
        var parts = raw.split(/\s{3,}[?\u2022\u00b7|]\s{3,}/);
        for (var i=0;i<parts.length;i++) {
            var message = oneSpace(parts[i]);
            if (!message) continue;
            var level = "info";
            if (/^IMPORTANT\s*:/i.test(message)) {
                level="critical";message=oneSpace(message.replace(/^IMPORTANT\s*:/i,""));
            } else if (/^(WARNING|CAUTION)\s*:/i.test(message)) {
                level="warning";message=oneSpace(message.replace(/^(WARNING|CAUTION)\s*:/i,""));
            }
            if (message) result.list.push({text:message,level:level,order:i});
        }
        result.list.sort(function(a,b){
            var delta=severityRank(a.level)-severityRank(b.level);
            return delta!==0?delta:(a.order-b.order);
        });
        return result;
    }
    function levelLabel(level){return level==="critical"?"IMPORTANT":level==="warning"?"WARNING":"INFO";}
    function renderCurrent(){
        var current=messages.length?messages[currentIndex]:null;
        var pill=byId("tmsEventSeverity");
        if(pill){pill.className="tms-event-level "+(current?current.level:"info");pill.textContent=current?levelLabel(current.level):"INFO";}
        /* All notices move together, just as in the original EVENTS / NOTES bar. */
        var track=byId("tmsEventMessage");
        if(track){
            while(track.firstChild)track.removeChild(track.firstChild);
            if(!messages.length){
                track.appendChild(document.createTextNode("No active operations notices"));
            }else{
                for(var n=0;n<messages.length;n++){
                    var item=messages[(currentIndex+n)%messages.length];
                    if(n>0)track.appendChild(createNode("span","tms-ticker-divider","●"));
                    var content=(item.level==="critical"?"IMPORTANT: ":item.level==="warning"?"WARNING: ":"")+item.text;
                    track.appendChild(createNode("span","tms-ticker-notice "+item.level,content));
                }
            }
        }
        setText("tmsEventPosition",messages.length?(currentIndex+1)+" / "+messages.length:"0 / 0");
        setText("tmsEventDate",eventsDate?(eventsFallback?"Latest saved: ":"Event date: ")+eventsDate:"");
        setText("tmsEventRestoreCount",messages.length);
        var older=byId("tmsEventPrevious"),next=byId("tmsEventNext");
        if(older)older.disabled=messages.length<2;
        if(next)next.disabled=messages.length<2;
        restartMarquee();
    }
    function pauseMarqueeIfNeeded(){
        var track=byId("tmsEventMessage");
        if(!track)return;
        track.style.animationPlayState=(isHovered||isFocused||isExpanded||isMinimized||document.hidden)?"paused":"running";
    }
    function restartMarquee(){
        var track=byId("tmsEventMessage"),viewport=byId("tmsEventCurrent");
        if(!track||!viewport)return;
        /* The text changes in renderCurrent; an unchanged server refresh does not call this. */
        track.style.animation="none";
        if(!messages.length){track.style.transform="translateY(-50%)";return;}
        track.style.transform="";
        var viewportWidth=viewport.clientWidth||480;
        var messageWidth=track.scrollWidth||track.offsetWidth||Math.max(120,track.textContent.length*7);
        var distance=viewportWidth+messageWidth;
        /* 35-second minimum like the old bar; longer notices stay readable. */
        var seconds=Math.max(35,Math.min(180,distance/marqueeSpeed));
        track.style.setProperty("--tms-marquee-from",viewportWidth+"px");
        track.style.setProperty("--tms-marquee-to","-"+messageWidth+"px");
        track.style.setProperty("--tms-marquee-time",seconds+"s");
        /* Restart the current notice after manual Previous/Next or a new feed. */
        void track.offsetWidth;
        track.style.animation="tmsEventScroll var(--tms-marquee-time) linear infinite";
        pauseMarqueeIfNeeded();
    }
    function formatCheck(date){
        if(!date)return "Loaded from TMS events";
        function two(n){return(n<10?"0":"")+n;}
        return "Last checked at "+two(date.getHours())+":"+two(date.getMinutes())+":"+two(date.getSeconds());
    }
    function createNode(tag,className,text){
        var node=document.createElement(tag);node.className=className;
        if(typeof text!=="undefined")node.textContent=text;
        return node;
    }
    /* Events are free-text records, not foreign-key links to the roster.
       Resolve an employee ID written in the note against the actual GridView
       rows first, then fall back to a full crew name when no ID matches. */
    function eventCrewNumber(text){
        return String(text||"").replace(/[\u0660-\u0669\u06F0-\u06F9]/g,function(d){
            var code=d.charCodeAt(0);
            return String(code>=0x6F0?code-0x6F0:code-0x660);
        });
    }
    function normCrewName(text){
        return String(text||"").toLocaleLowerCase().replace(/[\u064B-\u065F\u0670]/g,"")
            .replace(/[\u0622\u0623\u0625]/g,"\u0627").replace(/[\u0649]/g,"\u064A")
            .replace(/[^\w\u0621-\u064A]+/g," ").replace(/\s+/g," ").trim();
    }
    function eventRosterRows(){
        var grid=byId("<%= gvRoster.ClientID %>")||document.querySelector("#rosterGridViewport table.roster-grid");
        return grid?grid.querySelectorAll('tr[data-rid][data-crew-id]'):[];
    }
    function findEventCrewRow(text){
        var rows=eventRosterRows(),raw=eventCrewNumber(text);
        var ids=raw.match(/\d{4,8}/g)||[];
        var seen={};
        for(var i=0;i<ids.length;i++){
            var id=String(parseInt(ids[i],10));
            if(seen[id])continue;
            seen[id]=true;
            for(var j=0;j<rows.length;j++){
                var rowId=String(parseInt(eventCrewNumber(rows[j].getAttribute("data-crew-id")||""),10));
                if(rowId===id)return rows[j];
            }
        }
        /* Name-only notices: require a complete English or Arabic crew name,
           not a substring of another name. Short names cause false matches. */
        var noteName=" "+normCrewName(raw)+" ";
        for(var k=0;k<rows.length;k++){
            var names=[rows[k].getAttribute("data-crew-name"),rows[k].getAttribute("data-crew-ar-name")];
            for(var n=0;n<names.length;n++){
                var crewName=normCrewName(names[n]);
                if(crewName.length>=7&&noteName.indexOf(" "+crewName+" ")>=0)return rows[k];
            }
        }
        return null;
    }
    function eventNavigationFeedback(message){
        var bar=byId("tmsEventNavigationFeedback");if(!bar)return;
        bar.textContent=message||"";
        bar.style.display=message?"block":"none";
    }
    function navigateEventNotice(item){
        var row=findEventCrewRow(item.text);
        if(!row){
            var hasId=/\d{4,8}/.test(eventCrewNumber(item.text));
            eventNavigationFeedback(hasId?
                "No matching crew record is loaded for this notice on the selected roster date.":
                "This note has no matching crew ID or complete crew name in the loaded roster.");
            return false;
        }
        var rid=row.getAttribute("data-rid");
        if(!rid||typeof window.tmsRevealRosterRID!=="function"){
            eventNavigationFeedback("Unable to locate this roster record. Please refresh the roster and try again.");
            return false;
        }
        eventNavigationFeedback("");
        /* tmsRevealRosterRID uses the unique RID and the existing scroll-position
           repair, so the selected row remains visible after the popup closes. */
        window.tmsToggleEventPanel(false);
        window.tmsRevealRosterRID(rid);
        return true;
    }
    function renderPanel(){
        var host=byId("tmsEventItems");if(!host)return;
        while(host.firstChild)host.removeChild(host.firstChild);
        setText("tmsEventPanelDate",eventsDate?(eventsFallback?"Latest saved notices from ":"Notices dated ")+eventsDate:"Current event feed");
        setText("tmsEventCheckedAt",formatCheck(checkedAt));
        if(!messages.length){host.appendChild(createNode("div","tms-event-empty","No active operations notices."));return;}
        for(var i=0;i<messages.length;i++){
            (function(index){
                var item=messages[index];
                var row=createNode("button","tms-event-item "+item.level+(index===currentIndex?" is-active":""));
                row.type="button";
                row.appendChild(createNode("span","tms-event-item-level "+item.level,levelLabel(item.level)));
                row.appendChild(createNode("span","tms-event-item-body",item.text));
                row.title="Click to locate the crew mentioned in this note on the roster";
                row.onclick=function(){
                    currentIndex=index;
                    renderCurrent();
                    renderPanel();
                    navigateEventNotice(item);
                    return false;
                };
                host.appendChild(row);
            })(i);
        }
    }
    function updateSource(){
        var source=byId("<%= lblTodayEvents.ClientID %>");
        if(!source)return;
        var text=source.textContent||source.innerText||"";
        checkedAt=new Date();
        if(text===activeSourceText){
            if(isExpanded)setText("tmsEventCheckedAt",formatCheck(checkedAt));
            return; /* Do not reset the current notice or rotation during UpdatePanel refresh. */
        }
        var selected=messages.length?messages[currentIndex]:null;
        var result=parseSource(text);
        activeSourceText=text;
        messages=result.list; eventsDate=result.date;eventsFallback=result.fallback;
        currentIndex=0;
        if(selected){
            for(var i=0;i<messages.length;i++){
                if(messages[i].text===selected.text&&messages[i].level===selected.level){currentIndex=i;break;}
            }
        }
        renderCurrent();
        if(isExpanded)renderPanel();
    }
    function showBar(minimized){
        isMinimized=!!minimized;
        var bar=byId("tmsNewsBar"), restore=byId("tmsEventRestore");
        if(bar)bar.style.display=isMinimized?"none":"flex";
        if(restore)restore.style.display=isMinimized?"flex":"none";
        if(document.documentElement.classList){document.documentElement.classList.toggle("tms-events-minimized",isMinimized);}
        try{window.sessionStorage.setItem("tmsEventsMinimized",isMinimized?"1":"0");}catch(ignore){}
        if(isMinimized){isFocused=false;isHovered=false;window.tmsToggleEventPanel(false);}
        if(!isMinimized)restartMarquee();
        pauseMarqueeIfNeeded();
        if(typeof resizeRosterGridViewport==="function"){
            window.setTimeout(function(){resizeRosterGridViewport();},0);
        }
    }
    window.tmsMinimizeEventBar=function(){showBar(true);return false;};
    window.tmsRestoreEventBar=function(){showBar(false);return false;};
    window.tmsToggleEventPanel=function(force){
        isExpanded=typeof force==="boolean"?force:!isExpanded;
        var panel=byId("tmsEventPanel"),trigger=byId("tmsEventExpand");
        if(panel)panel.style.display=isExpanded?"block":"none";
        if(trigger){trigger.setAttribute("aria-expanded",isExpanded?"true":"false");trigger.title=isExpanded?"Hide all notices":"Show all notices";}
        if(isExpanded)renderPanel();
        else eventNavigationFeedback("");
        pauseMarqueeIfNeeded();
        return false;
    };
    window.tmsChangeEvent=function(direction){
        if(messages.length<2)return false;
        currentIndex=(currentIndex+(direction<0?-1:1)+messages.length)%messages.length;
        renderCurrent();if(isExpanded)renderPanel();return false;
    };
    window.tmsOpenEventsNotePage=function(){
        var button=document.querySelector('.main-tab-button[data-tab-id="tabNote"]');
        if(!button||!byId("tabNote")||typeof showMainTab!=="function")return false;
        window.tmsToggleEventPanel(false);
        showMainTab("tabNote",button);return false;
    };
    function init(){
        if(hasInitialized)return;hasInitialized=true;
        var bar=byId("tmsNewsBar");if(!bar)return;
        bar.addEventListener("mouseenter",function(){isHovered=true;pauseMarqueeIfNeeded();});
        bar.addEventListener("mouseleave",function(){isHovered=false;pauseMarqueeIfNeeded();});
        bar.addEventListener("focusin",function(){isFocused=true;pauseMarqueeIfNeeded();});
        bar.addEventListener("focusout",function(){window.setTimeout(function(){isFocused=!!(bar.contains(document.activeElement));pauseMarqueeIfNeeded();},0);});
        /* CSS animation loops the entire events line without requiring a per-event timer. */
        document.addEventListener("visibilitychange",pauseMarqueeIfNeeded);
        window.addEventListener("resize",function(){if(!isMinimized&&messages.length)restartMarquee();});
        var openNote=byId("tmsEventOpenNote");
        if(openNote&&document.querySelector('.main-tab-button[data-tab-id="tabNote"]')&&byId("tabNote"))openNote.style.display="inline-block";
        updateSource();
        try{showBar(window.sessionStorage.getItem("tmsEventsMinimized")==="1");}catch(ignore){showBar(false);}
        document.addEventListener("keydown",function(ev){
            if((ev.key||ev.keyCode)==="Escape"||(ev.key||ev.keyCode)===27){
                if(isExpanded)window.tmsToggleEventPanel(false);
            }
        });
        if(typeof Sys!=="undefined"&&Sys.WebForms&&Sys.WebForms.PageRequestManager){
            var manager=Sys.WebForms.PageRequestManager.getInstance();
            manager.add_endRequest(function(sender,args){
                if(args.get_error&&args.get_error())return;
                updateSource();
            });
        }
    }
    if(document.readyState==="loading"){
        if(document.addEventListener)document.addEventListener("DOMContentLoaded",init);
        else if(window.attachEvent)window.attachEvent("onload",init);
    } else { init(); }
})();
</script>
<script type="text/javascript">
/* TMS CREW NAVIGATION REPAIR
   - Select from crew search still performs its original ASP.NET postback.
   - After the postback, navigate by numeric Crew ID to the live roster row.
   - After a roster Crew ID edit, navigate by the unique RID.
   - Save the new scroll position in every existing roster scroll cache.
   - Only navigate when the selected Crew ID actually exists on the loaded roster.
*/
(function () {
    var navigationStorageKey = 'TMS_PendingCrewRosterNavigation';
    var pendingCrewID = '';
    var navigationSerial = 0;
    var maxPendingAgeMs = 20000;

    function byId(id) { return document.getElementById(id); }
    function clean(v) { return String(v == null ? '' : v).replace(/^\s+|\s+$/g, ''); }
    function crewKey(v) {
        var key = clean(v);
        return /^\d+$/.test(key) ? String(parseInt(key, 10)) : key;
    }
    function message(value) {
        var label = byId('tmsCrewRosterJumpMessage');
        if (label) { label.textContent = value || ''; }
    }
    function gridRows() {
        var all = [];
        var grids = typeof getActiveRosterSearchGrids === 'function'
            ? getActiveRosterSearchGrids()
            : [byId('<%= gvRoster.ClientID %>')];
        for (var g = 0; g < grids.length; g++) {
            if (!grids[g]) continue;
            var rows = grids[g].getElementsByTagName('tr');
            for (var i = 0; i < rows.length; i++) all.push(rows[i]);
        }
        return all;
    }
    function rowRID(row) { return row ? clean(row.getAttribute('data-rid')) : ''; }
    function rowCrewID(row) {
        if (!row) { return ''; }
        var id = clean(row.getAttribute('data-crew-id'));
        if (!id && row.querySelector) {
            var input = row.querySelector('input[id$="txtRosterCID"]');
            if (input) { id = clean(input.value); }
        }
        return crewKey(id);
    }
    function findCrewRow(id) {
        var wanted = crewKey(id), rows = gridRows();
        if (!wanted) { return null; }
        for (var i = 0; i < rows.length; i++) {
            if (rowRID(rows[i]) && rowCrewID(rows[i]) === wanted) { return rows[i]; }
        }
        return null;
    }
    function findRIDRow(rid) {
        var wanted = clean(rid), rows = gridRows();
        for (var i = 0; i < rows.length; i++) {
            if (rowRID(rows[i]) === wanted && wanted !== '') { return rows[i]; }
        }
        return null;
    }
    function findScrollPane(row) {
        if (row && typeof getRosterSearchScrollPane === 'function') {
            var ownPane = getRosterSearchScrollPane(row);
            if (ownPane) return ownPane;
        }
        if (typeof getRosterScrollElement === 'function') return getRosterScrollElement();
        return document.querySelector('#rosterGridViewport .tms-grid-scroll') || byId('rosterGridViewport');
    }
    function keepScroll(pane) {
        if (!pane) { return; }
        // Keep primary roster scroll caches untouched when navigating to the right date.
        if (typeof getRosterScrollElement === 'function' && pane !== getRosterScrollElement()) return;
        /* TMS has multiple scroll restorers. Update all of their saved positions. */
        if (typeof savedRosterScrollTop !== 'undefined') { savedRosterScrollTop = pane.scrollTop; }
        if (typeof savedRosterScrollLeft !== 'undefined') { savedRosterScrollLeft = pane.scrollLeft; }
        if (typeof rosterSavedScrollTop !== 'undefined') { rosterSavedScrollTop = pane.scrollTop; }
        if (typeof rosterSavedScrollLeft !== 'undefined') { rosterSavedScrollLeft = pane.scrollLeft; }
        if (typeof rosterRefreshTop !== 'undefined') { rosterRefreshTop = pane.scrollTop; }
        if (typeof rosterRefreshLeft !== 'undefined') { rosterRefreshLeft = pane.scrollLeft; }
        try {
            sessionStorage.setItem('TMS_RosterScrollTop', String(pane.scrollTop));
            sessionStorage.setItem('TMS_RosterScrollLeft', String(pane.scrollLeft));
        } catch (ignore) { }
        /* Captures the current selected row as the stable anchor for later refreshes. */
        if (typeof saveRosterGridPosition === 'function') { saveRosterGridPosition(); }
        if (typeof saveRosterScrollPosition === 'function') { saveRosterScrollPosition(); }
    }
    function scrollToRow(row) {
        if (!row || !rowRID(row)) { return false; }
        var rosterTab = byId('tabRoster');
        var tabButton = document.querySelector('.main-tab-button[data-tab-id="tabRoster"]');
        if (rosterTab && (' ' + rosterTab.className + ' ').indexOf(' active ') < 0 && typeof showMainTab === 'function') {
            showMainTab('tabRoster', tabButton);
        }
        if (typeof removeRosterSearchFocus === 'function') { removeRosterSearchFocus(); }
        if (typeof selectRosterRow === 'function') { selectRosterRow(row, true); }
        if ((' ' + row.className + ' ').indexOf(' search-focused-row ') < 0) {
            row.className += ' search-focused-row';
        }
        if (typeof currentFocusedRosterRow !== 'undefined') { currentFocusedRosterRow = row; }
        var pane = findScrollPane(row);
        if (!pane) { return false; }
        var previousLeft = pane.scrollLeft;
        var rowBox = row.getBoundingClientRect(), paneBox = pane.getBoundingClientRect();
        var rowHeight = rowBox.height || row.offsetHeight || 26;
        var centerDelta = (pane.clientHeight - rowHeight) / 2;
        var nextTop = pane.scrollTop + (rowBox.top - paneBox.top) - Math.max(0, centerDelta);
        pane.scrollTop = Math.max(0, Math.round(nextTop));
        pane.scrollLeft = previousLeft;
        keepScroll(pane);
        return true;
    }
    function closeCrewPopup() {
        if (typeof closeCrewSearchPopup === 'function') { closeCrewSearchPopup(); }
    }
    function clearPending() {
        pendingCrewID = '';
        try { sessionStorage.removeItem(navigationStorageKey); } catch (ignore) { }
    }
    function queueNavigation(crewID, byRID, fromPostback) {
        var wanted = byRID ? clean(crewID) : crewKey(crewID);
        if (!wanted) { return false; }
        navigationSerial++;
        var thisSerial = navigationSerial;
        var foundOnce = false;
        /* Delayed retries override the separate scroll restoration handlers at 0/80/100ms. */
        var delays = fromPostback ? [150, 280, 480] : [0, 100, 260];
        for (var d = 0; d < delays.length; d++) {
            (function (delay, isFinal) {
                window.setTimeout(function () {
                    if (thisSerial !== navigationSerial) { return; }
                    var row = byRID ? findRIDRow(wanted) : findCrewRow(wanted);
                    if (row) {
                        foundOnce = true;
                        scrollToRow(row);
                        closeCrewPopup();
                        message('');
                        clearPending();
                    } else if (isFinal && !foundOnce) {
                        message('Crew ID ' + wanted + ' is not on either loaded roster date.');
                        clearPending();
                    }
                }, delay);
            })(delays[d], d === delays.length - 1);
        }
        return true;
    }
    window.tmsRevealRosterRID = function (rid) {
        if (!findRIDRow(rid)) { return false; }
        return queueNavigation(rid, true, false);
    };
    window.tmsLocateSelectedCrewOnRoster = function (id) {
        var input = byId('<%= txtCrewSearchID.ClientID %>');
        var crewID = crewKey(id || (input ? input.value : ''));
        if (!crewID) { message('Please select a crew member first.'); return false; }
        if (!findCrewRow(crewID)) {
            message('Crew ID ' + crewID + ' is not on either loaded roster date.');
            return false;
        }
        message('');
        return queueNavigation(crewID, false, false) && false;
    };
    window.tmsRememberCrewRosterSelection = function (link) {
        /* Called by the existing Select LinkButton. Do not cancel its postback. */
        var row = link;
        while (row && String(row.tagName).toUpperCase() !== 'TR') { row = row.parentNode; }
        var cells = row ? row.getElementsByTagName('td') : null;
        var id = cells && cells.length ? crewKey(cells[0].textContent || cells[0].innerText) : '';
        if (!id && link) { id = crewKey(link.getAttribute('data-crew-id')); }
        if (!id) { return true; }
        pendingCrewID = id;
        try {
            sessionStorage.setItem(navigationStorageKey, JSON.stringify({id:id, at:(new Date()).getTime()}));
        } catch (ignore) { }
        message('');
        return true;
    };
    function getPersistedPending() {
        try {
            var stored = sessionStorage.getItem(navigationStorageKey);
            if (!stored) { return ''; }
            var entry = JSON.parse(stored);
            if (entry && entry.id && ((new Date()).getTime() - Number(entry.at) < maxPendingAgeMs)) {
                return crewKey(entry.id);
            }
        } catch (ignore) { }
        clearPending();
        return '';
    }
    function afterPostback(sender, args) {
        if (args && args.get_error && args.get_error()) { clearPending(); return; }
        var crewID = pendingCrewID || getPersistedPending();
        if (!crewID) { return; }
        /* The server still populates the selected crew's phone/name for existing actions. */
        queueNavigation(crewID, false, true);
    }
    function init() {
        if (typeof Sys !== 'undefined' && Sys.WebForms && Sys.WebForms.PageRequestManager) {
            Sys.WebForms.PageRequestManager.getInstance().add_endRequest(afterPostback);
        }
        var persisted = getPersistedPending();
        if (persisted) { queueNavigation(persisted, false, true); }
    }
    if (document.readyState === 'loading') {
        if (document.addEventListener) { document.addEventListener('DOMContentLoaded', init); }
        else if (window.attachEvent) { window.attachEvent('onload', init); }
    } else { init(); }
})();
</script>
<script type="text/javascript">
/* TMS Smart Operational Alerts: client-side interpretation of the live roster only.
   No changes to GPSNote values, row colors, existing call popup, backend or notifications.
   Authoritative on rows from TMS.aspx.vb; no background network calls.
*/
(function(){
  var smartItems=[];
  var activeFilter='all';
  var lastSignature='';
  var timerId=null;
  var refreshDelay=null;
  var initialized=false;
  var byId=function(id){return document.getElementById(id);};
  var clean=function(v){return String(v==null?'':v).replace(/^\s+|\s+$/g,'');};
  var text=function(el,v){if(!el)return;if(typeof el.textContent!=='undefined')el.textContent=String(v);else el.innerText=String(v);};
  function rows(){
    var grid=document.querySelector('#rosterGridViewport table.roster-grid');
    return grid?grid.getElementsByTagName('tr'):[];
  }
  function fieldValue(row,suffix){
    if(!row||!row.querySelector)return '';
    var input=row.querySelector('input[id$="'+suffix+'"]');
    return input?clean(input.value):null;
  }
  function attr(row,key){return clean(row.getAttribute(key));}
  function isCurrentDate(dt,now){
    return dt && dt.getFullYear()===now.getFullYear() &&
      dt.getMonth()===now.getMonth() && dt.getDate()===now.getDate();
  }
  function pickupDate(row){
    var date=attr(row,'data-flight-date'),time=attr(row,'data-pickup-time');
    /* Reuse TMS's existing dd/MM/yyyy + HH:mm parser for consistency. */
    if(typeof parseRosterPickupDateTime==='function')return parseRosterPickupDateTime(date,time);
    var m=date.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    var t=time.match(/^(\d{1,2}):(\d{2})$/);
    if(!m||!t)return null;
    var dt=new Date(+m[3],+m[2]-1,+m[1],+t[1],+t[2],0,0);
    return dt.getFullYear()===+m[3]&&dt.getMonth()===+m[2]-1&&dt.getDate()===+m[1]?dt:null;
  }
  function exempt(gpsNote){
    if(typeof isUncalledExemption==='function')return isUncalledExemption(gpsNote);
    var note=clean(gpsNote).toUpperCase();
    return note.indexOf('ALONE')>=0||note==='SWITCHED'||note==='DELETED'||note==='NO SHOW'||note==='CANCEL ON CALL';
  }
  function called(v){
    if(typeof hasCallValue==='function')return hasCallValue(v);
    v=clean(v);return !!v&&v!=='00:00'&&v!=='00:00:00';
  }
  function noBus(v){
    return /^(?:|0+|-|--|N\/A|NA|NONE|NOT ASSIGNED|PENDING)$/i.test(clean(v));
  }
  function followup(v){
    /* An explicit DM Note marker, never an inference from arbitrary text. */
    return /\[(?:FOLLOW[\s-]?UP|PENDING|ACTION REQUIRED|متابعة)\]/i.test(v)||
           /^(?:FOLLOW[\s-]?UP|PENDING|ACTION REQUIRED)\s*:/i.test(clean(v));
  }
  function entry(type,severity,label,description,meta,row,minutes){
    return {type:type,severity:severity,label:label,description:description,
      meta:meta,rid:attr(row,'data-rid'),minutes:minutes};
  }
  function scanRoster(now){
    now=now||new Date();var all=[];var rs=rows();
    for(var i=0;i<rs.length;i++){
      var row=rs[i],rid=attr(row,'data-rid');if(!rid)continue;
      var pickup=pickupDate(row);if(!isCurrentDate(pickup,now))continue;
      var mins=Math.round((pickup.getTime()-now.getTime())/60000);
      var crew=fieldValue(row,'txtRosterCID')||attr(row,'data-crew-id');
      var name=attr(row,'data-crew-name')||('Crew '+crew);
      var flight=attr(row,'data-flight');
      var clock=attr(row,'data-pickup-time');
      var meta='ID '+crew+(flight?' · '+flight:'')+(clock?' · Pickup '+clock:'');
      var gps=fieldValue(row,'txtRosterGPSNote');
      if(gps===null)gps=attr(row,'data-gps-note');
      var call=attr(row,'data-gps-call');
      var callLabel=row.querySelector?row.querySelector('[id$="lblGPSCallTime"]'):null;
      if(callLabel){var liveCall=clean(callLabel.textContent||callLabel.innerText);
        if(called(liveCall))call=liveCall;}
      var eligible=!exempt(gps);
      if(eligible&&!called(call)){
        if(mins<=-30){
          all.push(entry('calls','critical','Crew not called',name+' · No GPS call 30+ minutes after pickup',meta,row,mins));
        }else if(mins<=10){
          var detail=mins>=0?'Pickup in '+mins+' min':'Pickup passed '+(-mins)+' min ago';
          all.push(entry('calls',mins<0?'critical':'warning','Call required',name+' · '+detail+'; no GPS call recorded',meta,row,mins));
        }
      }
      var bus=fieldValue(row,'txtRosterBus');
      if(bus===null)bus=attr(row,'data-bus');
      if(eligible&&noBus(bus)&&mins<=60){
        all.push(entry('bus',mins<0?'critical':'warning','No bus assigned',name+' · Pickup '+(mins>=0?'in '+mins+' min':'passed '+(-mins)+' min ago'),meta,row,mins));
      }
      var dm=fieldValue(row,'txtRosterDMNote');
      if(dm===null)dm=attr(row,'data-dm-note');
      if(followup(dm)){
        all.push(entry('followup','info','DM Note follow-up',name+' · '+dm,meta,row,mins));
      }
    }
    var order={critical:0,warning:1,info:2};
    all.sort(function(a,b){
      var x=order[a.severity]-order[b.severity];
      if(x!==0)return x;
      var y=Math.abs(a.minutes)-Math.abs(b.minutes);
      return y||a.rid.localeCompare(b.rid);
    });
    return all;
  }
  function summary(){
    var calls=0,bus=0,followup=0,critical=0;
    for(var i=0;i<smartItems.length;i++){
      if(smartItems[i].type==='calls')calls++;
      if(smartItems[i].type==='bus')bus++;
      if(smartItems[i].type==='followup')followup++;
      if(smartItems[i].severity==='critical')critical++;
    }
    text(byId('tmsSmartAlertsCount'),smartItems.length);
    text(byId('tmsSmartCalls'),calls);
    text(byId('tmsSmartNoBus'),bus);
    text(byId('tmsSmartFollowups'),followup);
    var button=byId('tmsSmartAlertsOpen');if(button){
      button.className='tms-smart-open'+(smartItems.length?' has-alerts':'')+(critical?' has-critical':'');
      button.setAttribute('title',smartItems.length+' live roster alerts');
    }
  }
  function clearChildren(node){while(node&&node.firstChild)node.removeChild(node.firstChild);}
  function element(tag,className,value){
    var el=document.createElement(tag);if(className)el.className=className;
    if(value!=null)text(el,value);return el;
  }
  function visible(){var panel=byId('tmsSmartAlertsPanel');return panel&&panel.className.indexOf('is-open')>=0;}
  function render(){
    if(!visible())return;
    var root=byId('tmsSmartAlertsList');if(!root)return;
    var top=root.scrollTop;clearChildren(root);
    var count=0;
    for(var i=0;i<smartItems.length;i++){
      var item=smartItems[i];if(activeFilter!=='all'&&activeFilter!==item.type)continue;
      count++;
      (function(x){
        var button=element('button','tms-smart-item '+x.severity);
        button.type='button';button.title='Locate this crew in the roster';
        var line=element('span','tms-smart-item-line');
        line.appendChild(element('span','tms-smart-tag',x.severity==='critical'?'URGENT':x.severity==='warning'?'WARNING':'FOLLOW-UP'));
        line.appendChild(element('strong','',x.label));button.appendChild(line);
        button.appendChild(element('span','',x.description));
        button.appendChild(element('span','tms-smart-item-meta',x.meta));
        button.onclick=function(){return jump(x.rid);};
        root.appendChild(button);
      })(item);
    }
    if(!count){root.appendChild(element('div','tms-smart-empty',smartItems.length?'No alerts in this category.':'No live operational alerts on today\'s displayed roster.'));}
    root.scrollTop=top;
    var controls=byId('tmsSmartAlertsPanel').getElementsByTagName('button');
    for(var k=0;k<controls.length;k++){
      var f=controls[k].getAttribute('data-alert-filter');
      if(f)controls[k].className='tms-smart-filter'+(f===activeFilter?' active':'');
    }
  }
  function jump(rid){
    if(!rid)return false;
    if(typeof window.tmsRevealRosterRID==='function'&&window.tmsRevealRosterRID(rid)){
      window.tmsSmartAlertsToggle(false);return false;
    }
    var status=byId('tmsSmartAlertsStatus');
    if(status){text(status,'Roster record '+rid+' is no longer loaded. Refresh the roster and try again.');status.style.display='block';}
    return false;
  }
  function evaluate(){
    var next=scanRoster(new Date());
    var signature=next.map(function(item){return item.type+'|'+item.severity+'|'+item.rid+'|'+item.description+'|'+item.meta;}).join('~');
    smartItems=next;summary();
    if(signature!==lastSignature){lastSignature=signature;render();}
  }
  function scheduleEvaluate(){
    if(refreshDelay)window.clearTimeout(refreshDelay);
    refreshDelay=window.setTimeout(function(){refreshDelay=null;evaluate();},320);
  }
  window.tmsSmartAlertsToggle=function(open){
    var panel=byId('tmsSmartAlertsPanel'),button=byId('tmsSmartAlertsOpen');
    if(!panel||!button)return false;
    var show=(typeof open==='boolean')?open:!visible();
    panel.className='tms-smart-panel'+(show?' is-open':'');
    panel.setAttribute('aria-hidden',show?'false':'true');
    button.setAttribute('aria-expanded',show?'true':'false');
    if(show){evaluate();render();var status=byId('tmsSmartAlertsStatus');if(status)status.style.display='none';}
    return false;
  };
  window.tmsSmartAlertsFilter=function(filter){activeFilter=filter;var list=byId('tmsSmartAlertsList');if(list)list.scrollTop=0;render();return false;};
  window.tmsSmartAlertsRefresh=evaluate;
  /* Expose the pure computed alerts for testability only; does not access additional data. */
  window.tmsSmartAlertsInspect=scanRoster;
  function init(){
    if(initialized)return;initialized=true;
    evaluate();
    if(timerId)window.clearInterval(timerId);
    timerId=window.setInterval(evaluate,30000);
    if(document.addEventListener){
      document.addEventListener('keydown',function(e){if((e.key==='Escape'||e.keyCode===27)&&visible())window.tmsSmartAlertsToggle(false);},false);
      document.addEventListener('click',function(e){
        if(!visible())return;
        var panel=byId('tmsSmartAlertsPanel'),button=byId('tmsSmartAlertsOpen'),target=e.target;
        if(panel&&panel.contains(target))return;
        if(button&&button.contains(target))return;
        window.tmsSmartAlertsToggle(false);
      },false);
      document.addEventListener('change',function(e){
        var target=e.target||e.srcElement;
        if(target&&target.id&&/^.*(?:txtRosterBus|txtRosterGPSNote|txtRosterDMNote|txtRosterCID)$/.test(target.id))scheduleEvaluate();
      },false);
      document.addEventListener('input',function(e){
        var target=e.target||e.srcElement;
        if(target&&target.id&&/^.*(?:txtRosterBus|txtRosterGPSNote|txtRosterDMNote)$/.test(target.id))scheduleEvaluate();
      },false);
    }
    if(typeof Sys!=='undefined'&&Sys.WebForms&&Sys.WebForms.PageRequestManager){
      Sys.WebForms.PageRequestManager.getInstance().add_endRequest(function(){window.setTimeout(evaluate,150);});
    }
  }
  if(document.readyState==='loading'){
    if(document.addEventListener)document.addEventListener('DOMContentLoaded',init,false);
    else if(window.attachEvent)window.attachEvent('onload',init);
  }else init();
})();
</script>
<script type="text/javascript">
/* TMS Dual-Date roster, flight folding, and exact-coordinate satellite hover. */
(function(){
  var addressTimer=0, closeTimer=0, hoverSerial=0, target=null, locationCache={}, currentLocation=null;
  var miniMap=null,miniMarker=null, miniLayer=null;
  function elem(id){return document.getElementById(id);}
  function isSplit(){return elem('<%= DualDateSplitControl.ClientID %>') && elem('<%= DualDateSplitControl.ClientID %>').value==='1';}
  function setSplit(active){var h=elem('<%= DualDateSplitControl.ClientID %>');if(h)h.value=active?'1':'0';}
  window.tmsDualToggle=function(){
    var active=!isSplit();setSplit(active);
    var right=elem('<%= SecondRosterDateControl.ClientID %>');
    var left=elem('<%= txtRosterDate.ClientID %>');
    if(active&&right&&!right.value.trim()&&left){
      var m=/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(left.value.trim());
      if(m){var d=new Date(+m[3],+m[2]-1,+m[1]);d.setDate(d.getDate()+1);
        right.value=('0'+d.getDate()).slice(-2)+'/'+('0'+(d.getMonth()+1)).slice(-2)+'/'+d.getFullYear();}
    }
    drawSplit();
    if (typeof resetRosterSearchReferences === 'function') resetRosterSearchReferences();
    if (typeof updateRosterFindCount === 'function') updateRosterFindCount();
    if(active){var b=elem('<%= SecondRosterLoadButton.ClientID %>');if(b)b.click();}
    return false;
  };
  function drawSplit(){
    var viewport=elem('rosterGridViewport'),button=elem('tmsDualSplitToggle');
    if(viewport){if(isSplit())viewport.classList.add('tms-dual-on');else viewport.classList.remove('tms-dual-on');}
    if(button){button.classList.toggle('is-active',isSplit());button.setAttribute('aria-pressed',isSplit()?'true':'false');button.title=isSplit()?'Close split roster':'Open split roster for another date';}
    var left=elem('<%= txtRosterDate.ClientID %>'),label=elem('tmsDualLeftDateDisplay');
    if(left&&label)label.textContent=left.value;
  }
  function removeLegacyFlightFolding(grid){
    if(!grid)return;
    var toggles=grid.querySelectorAll('.tms-flight-toggle,.tms-flight-count');
    for(var i=0;i<toggles.length;i++){
      if(toggles[i].parentNode)toggles[i].parentNode.removeChild(toggles[i]);
    }
    var hiddenRows=grid.querySelectorAll('tr.tms-flight-collapsed');
    for(var j=0;j<hiddenRows.length;j++)hiddenRows[j].classList.remove('tms-flight-collapsed');
  }
  function init(){
    drawSplit();
    removeLegacyFlightFolding(elem('<%= gvRoster.ClientID %>'));
    removeLegacyFlightFolding(elem('<%= SecondRosterGridControl.ClientID %>'));
    var box=elem('<%= SecondRosterDateControl.ClientID %>');
    if(box&&window.jQuery&&jQuery.fn.datepicker){
      try{jQuery(box).datepicker('destroy');}catch(e){}
      jQuery(box).datepicker({dateFormat:'dd/mm/yy',changeMonth:true,changeYear:true});
    }
  }
  if(window.addEventListener)window.addEventListener('load',init,false);
  if(typeof Sys!=='undefined'&&Sys.WebForms&&Sys.WebForms.PageRequestManager){
    Sys.WebForms.PageRequestManager.getInstance().add_endRequest(init);
  }
  function hoverBox(){return elem('tmsAddressHover');}
  function closeMap(){clearTimeout(closeTimer);clearTimeout(addressTimer);hoverSerial++;target=null;
    var box=hoverBox();if(box)box.style.display='none';}
  function scheduleClose(){clearTimeout(closeTimer);closeTimer=setTimeout(closeMap,270);}
  window.tmsAddressLeave=scheduleClose;
  window.tmsAddressCardLeave=scheduleClose;
  window.tmsAddressCardEnter=function(){clearTimeout(closeTimer);};
  function locationFor(element){var r=element;while(r&&r.tagName!=='TR')r=r.parentNode;
    var id=r?r.getAttribute('data-crew-id'):'';
    return String(id||'').trim();}
  function positionCard(anchor){var box=hoverBox();if(!box||!anchor)return;
    var rect=anchor.getBoundingClientRect(), w=355,h=315;
    var x=Math.min(window.innerWidth-w-8,Math.max(8,rect.right+12));
    if(x<rect.right&&rect.left>w+12)x=Math.max(8,rect.left-w-12);
    var y=Math.min(window.innerHeight-h-8,Math.max(8,rect.top-35));
    box.style.left=x+'px';box.style.top=y+'px';}
  window.tmsAddressEnter=function(anchor){
    clearTimeout(closeTimer);clearTimeout(addressTimer);hoverSerial++;target=anchor;
    var id=locationFor(anchor),serial=hoverSerial;
    if(!id)return;
    addressTimer=setTimeout(function(){
      if(serial!==hoverSerial)return;
      var box=hoverBox();if(!box)return;
      box.style.display='block';positionCard(anchor);
      var status=elem('tmsAddressHoverStatus'),name=elem('tmsAddressHoverName'),label=elem('tmsAddressHoverAddress');
      if(status)status.textContent='Loading saved crew location...';
      if(name)name.textContent='Crew '+id;
      if(label)label.textContent=String(anchor.textContent||'').trim();
      var cached=locationCache[id];
      if(cached){updateLocation(cached,serial);return;}
      if(typeof PageMethods==='undefined'||typeof PageMethods.GetCrewLocation!=='function'){
        if(status)status.textContent='Crew location service is unavailable.';return;
      }
      PageMethods.GetCrewLocation(id,function(data){
        if(serial!==hoverSerial)return;
        if(data)locationCache[id]=data;
        updateLocation(data,serial);
      },function(){if(serial===hoverSerial&&status)status.textContent='Unable to load crew coordinates.';});
    },350);
  };
  function updateLocation(data,serial){
    if(serial!==hoverSerial)return;
    var status=elem('tmsAddressHoverStatus');
    if(!data){if(status)status.textContent='No saved GPS coordinates for this crew.';return;}
    var lat=Number(data.Latitude),lng=Number(data.Longitude);
    if(!isFinite(lat)||!isFinite(lng)||Math.abs(lat)>90||Math.abs(lng)>180||(lat===0&&lng===0)){
      if(status)status.textContent='Saved crew coordinates are invalid.';return;
    }
    currentLocation=data;
    var n=elem('tmsAddressHoverName'),a=elem('tmsAddressHoverAddress');
    if(n)n.textContent=String(data.CrewName||'Crew '+locationFor(target));
    if(a)a.textContent=String(data.Address||target&&target.textContent||'');
    if(typeof L==='undefined'){if(status)status.textContent='Map tiles not loaded. Double-click address for full map.';return;}
    if(!miniMap){
      miniMap=L.map('tmsAddressMiniMap',{zoomControl:false,attributionControl:true,scrollWheelZoom:false,dragging:false});
      miniLayer=L.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}',
        {maxZoom:19,attribution:'Esri World Imagery'}).addTo(miniMap);
    }
    if(miniMarker){miniMap.removeLayer(miniMarker);miniMarker=null;}
    miniMarker=L.marker([lat,lng]).addTo(miniMap);
    miniMap.setView([lat,lng],17);
    if(status)status.textContent='Saved crew location · satellite view';
    setTimeout(function(){if(serial===hoverSerial&&miniMap)miniMap.invalidateSize();},80);
  }
  window.tmsAddressOpenFull=function(){if(target&&typeof openCrewLocationFromRosterAddress==='function'){
    openCrewLocationFromRosterAddress(target);closeMap();}return false;};
})();
</script>
<script type="text/javascript">
/* Roster Columns v3. Applies visibility to ACTUAL rendered GridView table cells. */
(function () {
  'use strict';
  var names = ["Flight Date", "Pickup Time", "Flight", "Crew ID", "English Name", "Mobile", "Arabic Name", "Address", "GPS Call Time", "Bus", "Driver", "GPS Note", "Area", "Briefing Time", "Arrival Time", "DM Note", "Late", "CF", "RNum", "Is Insert", "RID", "GPS Officer", "DM", "Transport Officer", "Database Date"];
  var currentSide = 'left';
  var keyPrefix = 'TMS_RosterVisibleColumns_v2_' + '<%= System.Web.HttpUtility.JavaScriptStringEncode(Convert.ToString(Session("UserID"))) %>';
  var hidden = {left: read('left'), right: read('right')};
  /* Match the existing server-side ApplyUserPermissions() rules.
     This gate controls the chooser UI only; the VB.NET GridView remains
     the authority for which columns are rendered to each user. */
  var permission = parseInt('<%= System.Web.HttpUtility.JavaScriptStringEncode(Convert.ToString(Session("per"))) %>', 10);
  function permitted(index) {
    if(permission === 3) return true;
    if(permission === 2 || permission === 5) return index >= 0 && index <= 16;
    if(permission === 4) return index >= 0 && index <= 16 && index !== 5;
    return false;
  }
  var observer = null, queued = false;
  function byId(id) {return document.getElementById(id);}
  function grid(side) {
    var direct = side === 'right' ? '<%= SecondRosterGridControl.ClientID %>' : '<%= gvRoster.ClientID %>';
    var found = byId(direct);
    if (found) return found;
    /* WebForms may prefix IDs when a control is inside an UpdatePanel or naming container. */
    return document.querySelector('table.roster-grid[id$="' + (side==='right'?'gvRosterSecond':'gvRoster') + '"]');
  }
  function isSplit() {
    var f = byId('<%= DualDateSplitControl.ClientID %>');
    return !!f && f.value === '1';
  }
  function read(side) {
    try {
      var raw = localStorage.getItem(keyPrefix+'_'+side);
      var value = raw ? JSON.parse(raw) : [];
      return Array.isArray(value) ? value.filter(function(v){return typeof v==='number' && v>0 && v<names.length && Math.floor(v)===v;}) : [];
    } catch (ex) {return [];}
  }
  function save(side) {try {localStorage.setItem(keyPrefix+'_'+side,JSON.stringify(hidden[side]));}catch(ex){}}
  function visible(side, column) {return permitted(column) && hidden[side].indexOf(column) < 0;}
  /* Columns that Web Forms marks Visible=False are not emitted as <th>/<td>.
     Resolve physical cell positions from the actual header on each GridView.
     This works for admins, Control Room and Transportation Officers alike. */
  function renderedColumns(side) {
    var g = grid(side);
    if (!g) return null;
    var rows = g.getElementsByTagName('tr');
    for (var i=0;i<rows.length;i++) {
      var cells=rows[i].cells;
      if (!cells || !cells.length || cells[0].tagName.toUpperCase() !== 'TH') continue;
      var result=[],known=0;
      for(var j=0;j<cells.length;j++) {
        var label=(cells[j].textContent||cells[j].innerText||'').replace(/\s+/g,' ').trim();
        var canonical=names.indexOf(label);
        if(canonical>=0)known++;
        result.push({position:j, index:canonical});
      }
      if(known) return result;
    }
    return null;
  }
  function allowedColumns(side) {
    var map=renderedColumns(side) || renderedColumns('left') || renderedColumns('right');
    if(map) return map.filter(function(v){return v.index>=0 && permitted(v.index);}).map(function(v){return v.index;});
    /* An empty GridView might have no header. Still show only role-authorized choices. */
    return names.map(function(n,i){return i;}).filter(permitted);
  }
  function cellWidth(cell, fallback) {
    if (!cell) return fallback;
    var w=cell.getBoundingClientRect().width;
    return w > 0 ? w : fallback;
  }
  function apply(side) {
    var g=grid(side),map=renderedColumns(side);
    if(!g || !map || !map.length) return;
    var rows=g.rows;
    var w0=cellWidth(rows[0] && rows[0].cells[0],94);
    var w1=cellWidth(rows[0] && rows[0].cells[1],84);
    for(var r=0;r<rows.length;r++) {
      var cells=rows[r].cells;
      /* Ignore empty-message rows (colspan) and nonstandard group headers. */
      if(!cells || cells.length!==map.length) continue;
      for(var i=0;i<map.length;i++) {
        var field=map[i].index,cell=cells[map[i].position];
        if(!cell || field<0)continue;
        var show=visible(side,field);
        cell.classList.toggle('tms-column-hidden',!show);
        if(!show)cell.style.setProperty('display','none','important');
        else cell.style.removeProperty('display');
        if(field<3 && show) {
          var x=field===0?0:(field===1?w0:(w0+(visible(side,1)?w1:0)));
          cell.style.setProperty('left',Math.round(x)+'px','important');
        } else if(field<3) cell.style.removeProperty('left');
      }
    }
    if(hidden[side].some(function(i){return permitted(i);})) g.style.setProperty('min-width','0px','important');
    else g.style.removeProperty('min-width');
  }
  function applyAll(){apply('left');apply('right');}
  function queueApply(){if(queued)return;queued=true;window.setTimeout(function(){queued=false;applyAll();},20);}
  function position(){
    var panel=byId('tmsColumnChooser'),button=byId('tmsColumnButton');
    if(!panel||!button||!panel.classList.contains('tms-column-open'))return;
    var b=button.getBoundingClientRect(),pw=panel.offsetWidth||330;
    var x=Math.max(8,Math.min(b.right-pw,Math.max(8,window.innerWidth-pw-8)));
    panel.style.left=x+'px';
    var y=b.bottom+7;
    if(y+panel.offsetHeight>window.innerHeight-8)y=Math.max(8,b.top-panel.offsetHeight-6);
    panel.style.top=y+'px';
  }
  function sideButtons(){
    if(currentSide==='right'&&!isSplit())currentSide='left';
    var l=byId('tmsColumnsLeft'),r=byId('tmsColumnsRight'),cp=byId('tmsColumnsCopy');
    if(l)l.setAttribute('aria-pressed',currentSide==='left'?'true':'false');
    if(r){r.setAttribute('aria-pressed',currentSide==='right'?'true':'false');r.disabled=!isSplit();}
    if(cp)cp.disabled=!isSplit();
  }
  function render(){
    var list=byId('tmsColumnList'),search=byId('tmsColumnSearch'),info=byId('tmsColumnsInfo');
    if(!list)return false;
    sideButtons();
    list.textContent='';
    var term=search?search.value.trim().toLowerCase():'';
    var authorized=allowedColumns(currentSide);
    var count=authorized.filter(function(index){return visible(currentSide,index);}).length;
    if(info) info.textContent=(currentSide==='left'?'Left':'Right')+' roster: '+count+' of '+authorized.length+' authorized columns visible';
    authorized.forEach(function(index){
      var name=names[index];
      if(term && name.toLowerCase().indexOf(term)<0)return;
      var label=document.createElement('label');label.className='tms-column-option'+(index===0?' tms-fixed':'');
      var cb=document.createElement('input');cb.type='checkbox';cb.checked=visible(currentSide,index);cb.disabled=index===0;
      cb.setAttribute('aria-label','Show '+name);
      cb.addEventListener('change',function(){
        var side=currentSide,at=hidden[side].indexOf(index);
        if(this.checked && at>=0) hidden[side].splice(at,1);
        else if(!this.checked && at<0)hidden[side].push(index);
        save(side);apply(side);render();
      });
      var t=document.createElement('span');t.textContent=name+(index===0?' (fixed)':'');
      label.appendChild(cb);label.appendChild(t);list.appendChild(label);
    });
    position();return false;
  }
  function relocatePanel(){
    var panel=byId('tmsColumnChooser');
    if(panel && panel.parentNode!==document.body)document.body.appendChild(panel);
  }
  window.tmsColumnChooserRender=render;
  window.tmsOpenColumnChooser=function(){
    relocatePanel();
    var panel=byId('tmsColumnChooser'),button=byId('tmsColumnButton');
    if(!panel)return false;
    var show=!panel.classList.contains('tms-column-open');
    panel.classList.toggle('tms-column-open',show);
    panel.style.display=show?'block':'none';
    if(button){button.classList.toggle('is-active',show);button.setAttribute('aria-expanded',show?'true':'false');}
    if(show){var search=byId('tmsColumnSearch');if(search)search.value='';render();position();}
    return false;
  };
  window.tmsColumnChooserClose=function(){
    var panel=byId('tmsColumnChooser'),button=byId('tmsColumnButton');
    if(panel){panel.classList.remove('tms-column-open');panel.style.display='none';}
    if(button){button.classList.remove('is-active');button.setAttribute('aria-expanded','false');}
    return false;
  };
  window.tmsColumnChooserSide=function(side){
    if(side!=='left' && side!=='right')return false;
    if(side==='right'&&!isSplit())return false;
    currentSide=side;
    var search=byId('tmsColumnSearch');if(search)search.value='';
    render();return false;
  };
  window.tmsColumnChooserAll=function(){hidden[currentSide]=[];save(currentSide);apply(currentSide);render();return false;};
  window.tmsColumnChooserCopy=function(){
    if(!isSplit())return false;
    var other=currentSide==='left'?'right':'left';
    hidden[other]=hidden[currentSide].slice();save(other);apply(other);render();return false;
  };
  function init(){
    relocatePanel();
    applyAll();
    var viewport=byId('rosterGridViewport');
    if(viewport && !observer && window.MutationObserver){
      observer=new MutationObserver(queueApply);
      observer.observe(viewport,{childList:true,subtree:true});
    }
    if(byId('tmsColumnChooser') && byId('tmsColumnChooser').classList.contains('tms-column-open'))render();
  }
  if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',init,false);else init();
  if(typeof Sys!=='undefined' && Sys.WebForms && Sys.WebForms.PageRequestManager){
    Sys.WebForms.PageRequestManager.getInstance().add_endRequest(function(){window.setTimeout(init,0);});
  }
  document.addEventListener('click',function(e){
    var panel=byId('tmsColumnChooser'),button=byId('tmsColumnButton');
    if(panel&&panel.classList.contains('tms-column-open')&&!panel.contains(e.target)&&(!button||!button.contains(e.target)))window.tmsColumnChooserClose();
  },false);
  document.addEventListener('keydown',function(e){if(e.key==='Escape')window.tmsColumnChooserClose();},false);
  window.addEventListener('resize',position,false);
  window.addEventListener('scroll',position,true);
})();
</script>
<script type="text/javascript">
(function(){
 var pending=0, approval=0, busy=false, acting=<%= If(Session("TmsOriginalAdminID") IsNot Nothing,"true","false") %>;
 function el(id){return document.getElementById(id);}
 function paint(){var b=el('tmsHeaderBellCount'), n=pending+approval;if(b){b.style.display=n?'inline-block':'none';b.textContent=n>99?'99+':String(n);}var bell=el('tmsHeaderBell');if(bell)bell.title=n+' pending notification(s)';}
 var oldApproval=window.tmsUpdateHeaderApprovalCount;
 window.tmsUpdateHeaderApprovalCount=function(count){if(oldApproval)oldApproval(count);approval=Math.max(0,parseInt(count,10)||0);paint();};
 window.tmsOpenAnnouncements=function(){var menu=el('tmsHeaderNotifications');if(menu)menu.style.display='none';var bell=el('tmsHeaderBell');if(bell)bell.setAttribute('aria-expanded','false');if(pending&&!acting){window.location.href='TmsAnnouncementRequired.aspx';return false;}return showMainTab('tabAnnouncements',document.querySelector('[data-tab-id="tabAnnouncements"]'));};
 function check(){if(busy||typeof PageMethods==='undefined'||!PageMethods.GetPendingAnnouncementCount)return;busy=true;PageMethods.GetPendingAnnouncementCount(function(n){busy=false;pending=Math.max(0,parseInt(n,10)||0);var b=el('tmsAnnouncementBadge'),t=el('tmsAnnouncementNoticeText');if(b){b.style.display=pending?'inline-block':'none';b.textContent=pending>99?'99+':String(pending);}if(t)t.textContent=pending?pending+' unread announcement(s)'+(acting?' (view only)':''):'No unread announcements';paint();if(pending&&!acting){var rosterActive=typeof v33RosterVisible==='function'&&v33RosterVisible();var editing=typeof rosterInteractionIsActive==='function'&&rosterInteractionIsActive();var saving=typeof rosterAsyncSaveCount!=='undefined'&&rosterAsyncSaveCount>0;if(rosterActive&&!editing&&!saving&&!rosterRefreshInProgress)window.location.replace('TmsAnnouncementRequired.aspx');}},function(){busy=false;var t=el('tmsAnnouncementNoticeText');if(t)t.textContent='Unable to check announcements';});}
 var oldRefresh=window.tmsRefreshNotifications;window.tmsRefreshNotifications=function(){if(oldRefresh)oldRefresh();check();};
 window.addEventListener('load',function(){check();window.setInterval(check,30000);});window.addEventListener('focus',check);
})();
</script>
<div id="tmsTickerDialog" role="dialog" aria-modal="true" aria-labelledby="tmsTickerTitle">
<div id="tmsTickerDialogCard"><h2>التعاميم</h2><section><div id="tmsTickerMeta"></div><h3 id="tmsTickerTitle"></h3><div id="tmsTickerBody"></div><button type="button" id="tmsTickerAcknowledge">الانتقال إلى تأكيد الاطلاع</button><button type="button" id="tmsTickerClose">إغلاق</button></section></div>
</div>
<script type="text/javascript">
(function(){
'use strict';
var items=[], fingerprint='', loading=false, paused=false, hovering=false, focused=false, x=0, previous=0, animation=0, lastFocus=null;
function el(id){return document.getElementById(id);}
function openCenter(){return window.tmsOpenAnnouncements ? window.tmsOpenAnnouncements() : showMainTab('tabAnnouncements',document.querySelector('[data-tab-id="tabAnnouncements"]'));}
function setVisible(show){var old=document.body.classList.contains('tms-ticker-active');document.body.classList.toggle('tms-ticker-active',show);if(old!==show&&typeof resizeRosterGridViewport==='function')resizeRosterGridViewport();}
function closeDialog(){el('tmsTickerDialog').style.display='none';if(lastFocus&&document.contains(lastFocus))lastFocus.focus();lastFocus=null;}
function openNotice(n){lastFocus=document.activeElement;el('tmsTickerTitle').textContent=n.Title;el('tmsTickerMeta').textContent='تعميم رقم '+n.ID+' | '+n.Date;el('tmsTickerBody').textContent=n.Message;el('tmsTickerAcknowledge').style.display=n.Unread&&!n.ViewOnly?'inline-block':'none';el('tmsTickerDialog').style.display='flex';el('tmsTickerClose').focus();}
function draw(data){var track=el('tmsTickerTrack'),count=0;items=data;for(var i=0;i<data.length;i++)if(data[i].Unread)count++;el('tmsTickerCount').textContent=count+' Unread';var key=JSON.stringify(data);if(key!==fingerprint){fingerprint=key;track.textContent='';data.forEach(function(n,index){if(index){var sep=document.createElement('span');sep.textContent='◆';sep.style.color='#a48e70';track.appendChild(sep);}var b=document.createElement('button');b.type='button';b.dir='auto';b.textContent=(n.Unread?'جديد: ':'')+(n.Title||('تعميم رقم '+n.ID));if(n.Unread)b.className='tms-ticker-unread';b.onclick=function(){openNotice(n);};track.appendChild(b);});x=0;track.style.transform='translateX(0px)';}setVisible(data.length>0);}
function refresh(){if(loading)return;loading=true;var r=new XMLHttpRequest();r.open('GET','TmsAnnouncementTicker.ashx',true);r.timeout=15000;r.onreadystatechange=function(){if(r.readyState!==4)return;loading=false;if(r.status===200){try{var d=JSON.parse(r.responseText);if(Array.isArray(d))draw(d);}catch(e){}}else if(r.status===401){draw([]);}};r.onerror=r.ontimeout=function(){loading=false;};r.send();}
function frame(t){var dt=previous?Math.min(50,t-previous):0;previous=t;var track=el('tmsTickerTrack'),vp=el('tmsTickerViewport');if(items.length&&!paused&&!hovering&&!focused&&el('tmsTickerDialog').style.display!=='flex'&&vp.clientWidth){x+=dt*0.045;if(x>vp.clientWidth)x=-track.scrollWidth;track.style.transform='translateX('+x+'px)';}animation=requestAnimationFrame(frame);}
function init(){el('tmsTickerLabel').onclick=openCenter;el('tmsTickerCount').onclick=openCenter;el('tmsTickerViewport').onmouseenter=function(){hovering=true;};el('tmsTickerViewport').onmouseleave=function(){hovering=false;};el('tmsTickerViewport').onfocusin=function(){focused=true;};el('tmsTickerViewport').onfocusout=function(){focused=false;};el('tmsTickerPause').onclick=function(){paused=!paused;this.textContent=paused?'▶':'Ⅱ';this.setAttribute('aria-label',paused?'Resume announcement movement':'Pause announcement movement');};el('tmsTickerClose').onclick=closeDialog;el('tmsTickerAcknowledge').onclick=function(){window.location.href='TmsAnnouncementRequired.aspx';};document.addEventListener('keydown',function(e){if(el('tmsTickerDialog').style.display!=='flex')return;if(e.key==='Escape')closeDialog();if(e.key==='Tab'){var a=el('tmsTickerAcknowledge'),c=el('tmsTickerClose');if(a.style.display==='none'){e.preventDefault();c.focus();}else if((e.shiftKey&&document.activeElement===a)||(!e.shiftKey&&document.activeElement===c)){e.preventDefault();(e.shiftKey?c:a).focus();}}});if(window.matchMedia&&window.matchMedia('(prefers-reduced-motion: reduce)').matches)el('tmsTickerPause').click();refresh();setInterval(refresh,30000);window.addEventListener('focus',refresh);animation=requestAnimationFrame(frame);}
if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',init);else init();
})();
</script>
</body>
</html>




