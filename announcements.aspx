<%@ Page Language="VB" AutoEventWireup="false" CodeFile="announcements.aspx.vb" Inherits="announcements" ResponseEncoding="utf-8" %>
<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head runat="server">
<meta charset="utf-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1"/>
<title>التعاميم</title>
<style>
*{box-sizing:border-box}body{margin:0;background:#f3f5f7;color:#243044;font:14px Tahoma,Arial}main{max-width:1160px;margin:0 auto;padding:24px}.top{display:flex;align-items:center;justify-content:space-between;gap:12px}.top h1{margin:0;color:#7f0000}.card{background:white;border:1px solid #dce3ea;border-radius:10px;margin:14px 0;padding:20px}.message{white-space:pre-wrap;overflow-wrap:anywhere;line-height:1.8}.meta{font-size:12px;color:#657487}.btn,a.btn{display:inline-block;background:#7f0000;color:white;border:0;border-radius:6px;padding:9px 16px;font: bold 13px Tahoma;cursor:pointer;text-decoration:none;margin:3px}.secondary{background:#e8edf3!important;color:#203d5e!important}.field{display:block;width:100%;padding:10px;margin:8px 0 14px;border:1px solid #c3ccd6;border-radius:6px;font:inherit}.actions{display:flex;flex-wrap:wrap;align-items:center;gap:6px}.error{color:#a40000}.grid{width:100%;border-collapse:collapse}.grid th{background:#203d5e;color:white}.grid td,.grid th{padding:9px;border:1px solid #dce3ea;text-align:right}.status{font-weight:bold;color:#3b586b}.archived{opacity:.8}.scroll{overflow:auto}.toolbar{display:flex;align-items:center;gap:10px;flex-wrap:wrap}.toolbar select,.toolbar input[type=text]{padding:8px;border:1px solid #c3ccd6;border-radius:5px}.read{color:#176b35}.pending{color:#a40000}
 .ticker-scroll{max-height:420px;overflow:auto;margin:12px 0;border:1px solid #dce3ea;border-radius:8px}.ticker-list{width:100%;border-collapse:collapse}.ticker-list td{padding:12px;border-bottom:1px solid #e5ebf0}.ticker-list label{cursor:pointer;line-height:1.7;margin-right:8px}.ticker-list input{width:17px;height:17px;vertical-align:middle;accent-color:#203d5e}.ticker-list tr:hover{background:#f3f7fa}
</style>
<link rel="stylesheet" href="css/tms-unified.css" />
<script src="js/tms-i18n.js"></script>
</head>
<body>
<form id="form1" runat="server">
<main>
<div class="top">
<div class="tms-hide-tab-header">
<h1>الإعلانات والتعاميم</h1>
<p class="meta">Transportation Management System</p>
</div>
<asp:Panel ID="pnlAdminTools" runat="server">
<asp:Button ID="btnNew" runat="server" Text="＋ تعميم جديد" CssClass="btn"/>
<asp:Button ID="btnManageTicker" runat="server" Text="Manage Ticker | إدارة الشريط" CssClass="btn secondary" CausesValidation="false"/>
<asp:Button ID="btnReport" runat="server" Text="تقرير الاطلاع" CssClass="btn secondary"/>
</asp:Panel>
</div>
<asp:Label ID="lblMsg" runat="server" CssClass="error" EnableViewState="false"/>
<asp:Panel ID="pnlAdd" runat="server" Visible="false" CssClass="card">
<h2>
<asp:Literal ID="litFormTitle" runat="server" Mode="Encode"/>
</h2>
<label>عنوان التعميم</label>
<asp:TextBox ID="txtTitle" runat="server" MaxLength="200" CssClass="field"/>
<label>نص التعميم</label>
<asp:TextBox ID="txtMessage" runat="server" TextMode="MultiLine" Rows="8" CssClass="field"/>
<div style="margin:10px 0"><asp:CheckBox ID="chkShowOnTicker" runat="server" Text="إظهار التعميم في الشريط المتحرك" Checked="true" /></div>
<asp:Button ID="btnSave" runat="server" Text="نشر التعميم" CssClass="btn"/>
<asp:Button ID="btnCancel" runat="server" Text="إلغاء" CssClass="btn secondary"/>
</asp:Panel>
<asp:Panel ID="pnlTicker" runat="server" Visible="false" CssClass="card" ClientIDMode="Static">
<h2>إدارة الشريط المتحرك</h2>
<p class="meta">حدد التعاميم النشطة التي تريد عرضها، ثم احفظ التغييرات. لا يؤثر الاختيار على سجل الاطلاع أو الإشعارات.</p>
<div class="toolbar"><input type="text" id="tickerSearch" placeholder="بحث عن تعميم..." oninput="filterTickerRows()" />
<button type="button" class="btn secondary" onclick="selectTickerRows(true)">تحديد الكل</button>
<button type="button" class="btn secondary" onclick="selectTickerRows(false)">إلغاء تحديد الكل</button>
<span id="tickerCount" class="meta" aria-live="polite"></span></div>
<div class="ticker-scroll"><asp:CheckBoxList ID="cblTicker" runat="server" ClientIDMode="Static" RepeatLayout="Table" RepeatDirection="Vertical" RepeatColumns="1" CssClass="ticker-list" /></div>
<asp:Button ID="btnSaveTicker" runat="server" Text="حفظ التغييرات" CssClass="btn" CausesValidation="false" />
<asp:Button ID="btnCancelTicker" runat="server" Text="إلغاء" CssClass="btn secondary" CausesValidation="false" />
</asp:Panel>
<asp:Panel ID="pnlList" runat="server">
<div class="toolbar">
<asp:DropDownList ID="ddlFilter" runat="server" AutoPostBack="true">
<asp:ListItem Value="active">التعاميم النشطة</asp:ListItem>
<asp:ListItem Value="unread">غير المقروءة</asp:ListItem>
<asp:ListItem Value="archive">الأرشيف</asp:ListItem>
<asp:ListItem Value="all">جميع التعاميم</asp:ListItem>
</asp:DropDownList>
</div>
<asp:Repeater ID="rptAnnouncements" runat="server">
<ItemTemplate>
<article class="card">
<div class="meta">
<asp:Literal ID="litNoticeMeta" runat="server" Mode="Encode" />
</div>
<h2>
<asp:Literal ID="litNoticeTitle" runat="server" Mode="Encode" />
</h2>
<div class="status">
<asp:Literal ID="litNoticeStatus" runat="server" Mode="Encode" />
</div>
<p class="message">
<asp:Literal ID="litNoticeMessage" runat="server" Mode="Encode" />
</p>
<div class="actions">
<asp:LinkButton ID="lnkEmailNotice" runat="server" CssClass="btn secondary" CommandName="EmailNotice" Visible="false">Outlook</asp:LinkButton>
<asp:LinkButton ID="lnkEditNotice" runat="server" CssClass="btn secondary" CommandName="EditNotice" Visible="false">تعديل</asp:LinkButton>
<asp:LinkButton ID="lnkArchiveNotice" runat="server" CssClass="btn secondary" CommandName="ArchiveNotice" Visible="false" OnClientClick="return confirm('أرشفة التعميم مع الاحتفاظ بسجل الاطلاع؟');">أرشفة</asp:LinkButton>
<asp:LinkButton ID="lnkDeleteNotice" runat="server" CssClass="btn" CommandName="DeleteNotice" Visible="false" OnClientClick="return confirm('هل أنت متأكد من حذف التعميم نهائياً مع جميع سجلات الاطلاع؟ لا يمكن التراجع عن هذا الإجراء.');">حذف التعميم</asp:LinkButton>
<asp:LinkButton ID="lnkReportNotice" runat="server" CssClass="btn secondary" CommandName="ReportNotice" Visible="false">سجل الاطلاع</asp:LinkButton>
</div>
</article>
</ItemTemplate>
</asp:Repeater>
<asp:Literal ID="litEmpty" runat="server" Mode="Encode"/>
</asp:Panel>
<asp:Panel ID="pnlReport" runat="server" Visible="false" CssClass="card">
<h2>تقرير الاطلاع على التعاميم</h2>
<p class="meta">التذكير يفتح مسودة Outlook؛ أضف عناوين البريد وأرسلها. تذكير الجميع يشمل كافة المستخدمين غير المطلعين على التعميم المحدد.</p>
<p class="meta">يتضمن سجل الاطلاع التاريخي. غير المقروءة محسوبة حسب المستخدمين الحاليين في النظام.</p>
<div class="toolbar">
<asp:DropDownList ID="ddlReportNotice" runat="server"/>
<asp:TextBox ID="txtUserSearch" runat="server" placeholder="الرقم أو الاسم"/>
<asp:Button ID="btnSearch" runat="server" Text="بحث" CssClass="btn"/>
<asp:Button ID="btnRemindAll" runat="server" Text="تذكير جميع من لم يطلعوا" CssClass="btn"/>
<asp:Button ID="btnExcel" runat="server" Text="Excel" CssClass="btn secondary"/>
<asp:Button ID="btnBack" runat="server" Text="عودة" CssClass="btn secondary"/>
</div>
<p>
<asp:Literal ID="litReportSummary" runat="server" Mode="Encode"/>
</p>
<div class="scroll">
<asp:GridView ID="gvReport" runat="server" AutoGenerateColumns="false" CssClass="grid" EmptyDataText="لا توجد سجلات">
<Columns>
<asp:BoundField DataField="AnnouncementID" HeaderText="رقم التعميم"/>
<asp:BoundField DataField="Title" HeaderText="العنوان"/>
<asp:BoundField DataField="AnnouncementDate" HeaderText="تاريخ التعميم" DataFormatString="{0:dd/MM/yyyy HH:mm}"/>
<asp:BoundField DataField="UserID" HeaderText="الرقم"/>
<asp:BoundField DataField="UserName" HeaderText="المستخدم"/>
<asp:BoundField DataField="ReadDate" HeaderText="تاريخ الاطلاع" DataFormatString="{0:dd/MM/yyyy HH:mm}"/>
<asp:BoundField DataField="Status" HeaderText="الحالة"/>
<asp:TemplateField HeaderText="التذكير">
<ItemTemplate>
<asp:LinkButton ID="lnkRemind" runat="server" CommandName="RemindUser" CssClass="btn secondary" Visible="false">إرسال تذكير</asp:LinkButton>
</ItemTemplate>
</asp:TemplateField>
</Columns>
</asp:GridView>
</div>
</asp:Panel>
</main>
</form>
<script type="text/javascript">
function tickerBoxes(){return document.querySelectorAll('#cblTicker input[type=checkbox]');}
function updateTickerCount(){var b=tickerBoxes(),n=0;for(var i=0;i<b.length;i++){if(b[i].checked)n++;}var e=document.getElementById('tickerCount');if(e)e.textContent=n+' / '+b.length+' محدد';}
function selectTickerRows(value){var b=tickerBoxes();for(var i=0;i<b.length;i++)b[i].checked=value;updateTickerCount();}
function filterTickerRows(){var q=document.getElementById('tickerSearch').value.toLowerCase(),r=document.querySelectorAll('#cblTicker tr');for(var i=0;i<r.length;i++)r[i].style.display=r[i].textContent.toLowerCase().indexOf(q)>=0?'':'none';}
var tickerList=document.getElementById('cblTicker');if(tickerList)tickerList.addEventListener('change',updateTickerCount);updateTickerCount();
</script>
</body>
</html>
