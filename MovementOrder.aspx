<%@ Page Language="VB" AutoEventWireup="false" CodeFile="MovementOrder.aspx.vb" Inherits="MovementOrder" %>
<!DOCTYPE html>
<html dir="rtl" lang="ar">
<head id="Head1" runat="server">
    <meta charset="utf-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <title>Movement Order - Home</title>
    <link rel="stylesheet" href="css/tms-unified.css" />

    <style>
       body {
    margin: 0;
    font-family: "Segoe UI", Tahoma, Arial;
    background: #f4f5f7;
}
.popupBox {
    background: white;
    width: 700px;
    max-width: 95%;
    height: 80vh;

    display: flex;
    flex-direction: column;

    padding: 25px;
    border-radius: 16px;
    direction: rtl;
}

.popupMessage {
    flex: 1;
    overflow-y: auto;
    line-height: 1.9;
    padding-left: 5px;
}
.popupOverlay {
    position: fixed;
    top: 0;
    left: 0;
    right: 0;
    bottom: 0;
    background: rgba(0,0,0,0.55);
    z-index: 99999;
    display: flex;
    align-items: center;
    justify-content: center;
}

.popupBox {
    background: white;
    width: 520px;
    max-width: 92%;
    padding: 25px;
    border-radius: 16px;
    text-align: right;
    font-family: Tahoma;
    box-shadow: 0 0 25px rgba(0,0,0,0.4);
    direction: rtl;
}

.popupHeader {
    font-size: 22px;
    font-weight: bold;
    color: #7f0000;
    margin-bottom: 8px;
}

.popupDate {
    color: #777;
    font-size: 12px;
    margin-bottom: 15px;
}

.popupMessage {
    font-size: 15px;
    line-height: 1.9;
    white-space: pre-line;
}

.popupBtn {
    background: #7f0000;
    color: white;
    border: none;
    padding: 10px 35px;
    border-radius: 8px;
    cursor: pointer;
    font-family: Tahoma;
    font-weight: bold;
}

/* Layout */
.layout {
    display: flex;
    height: 100vh;
}

/* LEFT MENU */
.side-menu {
    width: 240px;
    background: #ffffff;
    border-left: 1px solid #ddd; /* RTL */
    display: flex;
    flex-direction: column;
    padding: 16px 12px;
}

.menu-title {
    font-size: 18px;
    font-weight: 800;
    color: #7f0000;
    margin-bottom: 20px;
    text-align: center;
}

.menu-item {
    background: #fff;
    border: 1px solid #ddd;
    border-radius: 10px;
    padding: 10px;
    margin-bottom: 10px;
    font-weight: 600;
    cursor: pointer;
}

.menu-item:hover {
    background: #f1f1f1;
}

.menu-bottom {
    margin-top: auto;
}

.logout-btn {
    width: 100%;
    background: #7f0000;
    color: #fff;
    border: none;
    padding: 10px;
    border-radius: 10px;
    font-weight: 700;
    cursor: pointer;
}

/* CONTENT */
.content {
    flex: 1;
    background: #f4f5f7;
}

.content-frame {
    width: 100%;
    height: 100%;
    border: none;
    background: #fff;
}

.sub-menu{
    display:none;
    flex-direction:column;
    margin-right:12px;
    margin-top:6px;
}

.sub-menu button{
    background:none;
    border:none;
    text-align:right;
    padding:8px 12px;
    font-size:14px;
    cursor:pointer;
    color:#444;
}

.sub-menu button:hover{
    background:#f2f2f2;
}

.has-sub{
    display:flex;
    justify-content:space-between;
    align-items:center;
}

.arrow{
    font-size:12px;
    transition:transform .3s ease;
}

.sub-open{
    display:flex;
}

.rotate{
    transform:rotate(180deg);
}

    </style>

    <script type="text/jscript">
        

        function toggleSubMenu(){
const menu = document.getElementById('reportsSubMenu');
const arrow = document.getElementById('reportArrow');


menu.classList.toggle('sub-open');
arrow.classList.toggle('rotate');
}


function loadPage(page){
document.getElementById('contentFrame').src = page;
}

function markEmbeddedContentFrame(frame){
try{
if(frame.contentDocument&&frame.contentDocument.body){
frame.contentDocument.body.classList.add('tms-embedded-tab');
}
}catch(error){
if(window.console)console.warn('Unable to apply embedded page styling:',error);
}
}
    </script>
<script src="js/tms-i18n.js"></script>
</head>

<body>
<form id="form1" runat="server">

<div class="layout">

    <!-- LEFT MENU -->
    <aside class="side-menu">
        <div class="menu-title">أوامر الحركة</div>

        <button type="button" class="menu-item" onclick="loadPage('order.aspx')">
            أمر حركة جديد
        </button>

        <button type="button" class="menu-item" onclick="loadPage('AmendMovementOrder.aspx')">
            بحث / تعديل أمر حركة
        </button>

        <!-- REPORTS PARENT -->
        <button type="button" class="menu-item has-sub" onclick="toggleSubMenu()">
            التقارير
            <span class="arrow" id="reportArrow">▾</span>
        </button>

        <!-- REPORTS SUB MENU -->
        <div class="sub-menu" id="reportsSubMenu">
            <button type="button" onclick="loadPage('DailyReport.aspx')">تقرير يومي </button>
            <button type="button" onclick="loadPage('report_monthly.aspx')"> تقرير شهري </button>
            
            <button type="button" onclick="loadPage('UnclosedOrders.aspx')">تقرير مراقبة جودة البيانات</button>
             <button type="button" onclick="loadPage('announcements.aspx')">التعاميم</button> 
               <button type="button"   onclick="loadPage('CrewPOI.aspx')">إدارة العناوين</button>
               <button type="button"   onclick="loadPage('ArrivalSchedule.aspx')">مواعيد الرحلات القادمة</button>
            <asp:Panel ID="pnlReadReport" runat="server" Visible="false">
<button type="button" onclick="loadPage('Order_dashboard.aspx')">تقرير إجمالي</button>    <br />          
    <button type="button"   onclick="loadPage('AnnouncementReadReport.aspx')">تقرير تأكيد قراءة التعاميم    </button><br />

    </asp:Panel>
        </div>

        <div class="menu-bottom">
            <asp:Button ID="btnLogout" runat="server"
                Text="تسجيل خروج"
                CssClass="logout-btn"
                OnClick="btnLogout_Click" />
        </div>
    </aside>

    <!-- CONTENT -->
    <main class="content">
        <iframe id="contentFrame"
                src="order.aspx"
                class="content-frame"
                onload="markEmbeddedContentFrame(this);"></iframe>
    </main>

</div>
<asp:Panel ID="pnlAnnouncementPopup"
    runat="server"
    CssClass="popupOverlay"
    Visible="false">
        <asp:HiddenField ID="hfAnnouncementIDs" runat="server" />
    <div class="popupBox">

        <div class="popupHeader">
            الإعلانات والتعاميم
        </div>

        <div class="popupMessage">
            <asp:Literal ID="litAnnouncements" runat="server"></asp:Literal>
        </div>

        <br />

       <asp:Button ID="btnConfirmAnnouncements"
    runat="server"
    Text="قرأت وأؤكد الاطلاع"
    CssClass="popupBtn" />

    </div>

</asp:Panel>
<asp:Panel ID="pnlConfirmMessage"
    runat="server"
    CssClass="popupOverlay"
    Visible="false">

    <div class="popupBox" style="max-width:600px;">

        <div class="popupHeader">
            تأكيد الاطلاع
        </div>

        <div class="popupMessage">

            بتأكيدك الاطلاع على هذا الإعلان / التعميم، يتم تسجيل ذلك في النظام
            ويعتبر إقراراً منك باستلامه وقراءته وفهم محتواه والالتزام
            بالتعليمات الواردة فيه.

        </div>

        <br />

        <asp:Button ID="btnCloseConfirmation"
            runat="server"
            Text="موافق"
            CssClass="popupBtn" />

    </div>

</asp:Panel>
<script>
    function closeAnnouncementPopup() {
        document.getElementById('<%= pnlAnnouncementPopup.ClientID %>').style.display = 'none';
    }
</script>
</form></body>
</html>
