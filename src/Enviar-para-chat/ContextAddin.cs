using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Net;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;

[assembly: AssemblyVersion("1.1.0.4")]
[assembly: ComVisible(false)]

namespace Lib195Chat2 {
 [ComImport, ComVisible(true), Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
 public interface IAddinLifecycle {
  [DispId(1)] void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object application, int connectMode, [MarshalAs(UnmanagedType.IDispatch)] object addin, [In, Out, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
  [DispId(2)] void OnDisconnection(int removeMode, [In, Out, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
  [DispId(3)] void OnAddInsUpdate([In, Out, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
  [DispId(4)] void OnStartupComplete([In, Out, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
  [DispId(5)] void OnBeginShutdown([In, Out, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
 }
 [ComImport, ComVisible(true), Guid("000C0396-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
 public interface IRibbonProvider {
  [DispId(1)] [return: MarshalAs(UnmanagedType.BStr)] string GetCustomUI([MarshalAs(UnmanagedType.BStr)] string ribbonId);
 }
 [ComVisible(true), Guid("F8F7EB5F-64CD-4F58-8287-F37F667DA346"), ProgId("Lib195.Chat.SelectionFix"), ClassInterface(ClassInterfaceType.AutoDispatch)]
 public class ContextAddin : IAddinLifecycle, IRibbonProvider {
  private object application;
  private object menuPicture;
  [return: MarshalAs(UnmanagedType.IDispatch)]
  public object ArchiveMenuIcon(object control){if(menuPicture==null){using(var icon=ArchiveIcon.Create())using(var bitmap=icon.ToBitmap())menuPicture=RibbonPicture.Convert(bitmap);}return menuPicture;}
  private bool showing;
  public void OnConnection(object app, int mode, object addin, ref Array custom) { application=app;try{dynamic a=addin;a.Object=this;}catch{}Log("Ligado ao Outlook — "+BuildVersion()); }
  public string BuildVersion(){return typeof(ContextAddin).Assembly.GetName().Version.ToString();}
  public void OnDisconnection(int mode, ref Array custom) { application=null; }
  public void OnAddInsUpdate(ref Array custom) {}
  public void OnStartupComplete(ref Array custom) {}
  public void OnBeginShutdown(ref Array custom) { application=null; }
  public string GetCustomUI(string ribbonId) {
   if(ribbonId!="Microsoft.Outlook.Explorer")return null;
   return "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\"><contextMenus>"+
    Menu("ContextMenuMailItem","Lib195Single")+Menu("ContextMenuMultipleItems","Lib195Multiple")+Menu("ContextMenuGroupHeader","Lib195Conversation")+Menu("ContextMenuFlaggedMailItem","Lib195Flagged")+
    "</contextMenus></customUI>";
  }
  private static string Menu(string menu,string id) {
   return "<contextMenu idMso=\""+menu+"\"><menuSeparator id=\"ChatFixed"+id+"Sep\"/><button id=\"ChatFixed"+id+"\" label=\"Enviar para chat…\" imageMso=\"FileSaveAs\" screentip=\"Guardar email e abrir novo chat\" supertip=\"Copia o email para a área de transferência e abre o ChatGPT. Cole com Ctrl+V no novo chat. Não envia a mensagem.\" onAction=\"SendSelectionToChat\"/></contextMenu>";
  }
  private object GetChatSelection(object control) {
   try{dynamic c=control;dynamic selected=c.Context;int count=selected.Count;return (object)selected;}catch{}
   if(application==null)throw new InvalidOperationException("O suplemento ainda não está ligado ao Outlook.");
   dynamic app=application;dynamic explorer=app.ActiveExplorer();if(explorer==null)throw new InvalidOperationException("Abra a lista de emails no Outlook.");return (object)explorer.Selection;
  }
  public void SendSelectionToChat(object control) {
   if(showing)return;showing=true;
   try{
    if(System.Threading.Thread.CurrentThread.GetApartmentState()!=System.Threading.ApartmentState.STA)throw new InvalidOperationException("Esta ação deve ser executada na thread do Outlook.");
    dynamic mail=ResolveChatMessage(GetChatSelection(control));
    if(Convert.ToInt32(mail.Class)!=43||!Convert.ToBoolean(mail.Sent))throw new InvalidOperationException("Selecione um email recebido ou enviado, sem rascunhos nem mensagens de reunião.");
    string root=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"Liberdade195","data","chat-staging");
    var result=BridgeDelivery.ExportToWeb(root,delegate(string path,int format){mail.SaveAs(path,format);},ChatDelivery.CopyFile,ChatDelivery.OpenDraft);
    Log("Exportação para chat preparada.");
    if(!String.IsNullOrEmpty(result.Warning))ThemedPrompt.Show(null,result.Warning+Environment.NewLine+"Ficheiro preservado: "+result.Path,"Enviar para chat",false);
   }catch(Exception e){Log("Enviar para chat: "+e.GetType().Name);ThemedPrompt.Show(null,e.Message,"Enviar para chat",false);}
   finally{showing=false;}
  }
  public static object ResolveChatMessage(object selection) {
   dynamic selected=selection;int count=Convert.ToInt32(selected.Count);dynamic headers=null;int headerCount=0;
   try{headers=selected.GetSelection(1);headerCount=Convert.ToInt32(headers.Count);}catch{}
   if(count>1||headerCount>1||count<0)throw new InvalidOperationException("Selecione um único email para enviar para o chat.");
   object candidate=count==1?(object)selected.Item(1):null;
   if(headerCount==1){
    dynamic items=headers.Item(1).GetItems();
    if(Convert.ToInt32(items.Count)!=1)throw new InvalidOperationException("A conversa contém várias mensagens. Expanda-a e selecione um único email individual.");
    dynamic only=items.Item(1);
    if(candidate!=null){dynamic mail=candidate;string id=Convert.ToString(mail.EntryID),store=Convert.ToString(mail.Parent.StoreID);
     if(String.IsNullOrEmpty(id)||String.IsNullOrEmpty(store)||id!=Convert.ToString(only.EntryID)||store!=Convert.ToString(only.Parent.StoreID))throw new InvalidOperationException("A seleção inclui mais de um email. Selecione um único email individual.");
    }else candidate=(object)only;
   }
   if(candidate==null)throw new InvalidOperationException("Selecione um email para enviar para o chat.");
   return candidate;
  }
  private dynamic GetSelection(object control) {
   try { dynamic c=control; dynamic selection=c.Context; int count=selection.Count; return ExpandSelection(selection); } catch {}
   if(application==null)throw new InvalidOperationException("O suplemento ainda não está ligado ao Outlook.");
   dynamic app=application;dynamic explorer=app.ActiveExplorer();if(explorer==null)throw new InvalidOperationException("Abra a lista de emails no Outlook.");return ExpandSelection(explorer.Selection);
  }
  public static string SenderSmtp(object message){
   dynamic mail=message;string value="";
   try{value=Convert.ToString(mail.SenderEmailAddress);if(value.Contains("@"))return value.Trim().ToLowerInvariant();}catch{}
   try{value=Convert.ToString(mail.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x5D01001F"));if(value.Contains("@"))return value.Trim().ToLowerInvariant();}catch{}
   try{dynamic sender=mail.Sender;if(sender!=null){try{value=Convert.ToString(sender.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x39FE001F"));}catch{}if(!value.Contains("@")){dynamic user=sender.GetExchangeUser();if(user!=null)value=Convert.ToString(user.PrimarySmtpAddress);}}}catch{}
   return value.Contains("@")?value.Trim().ToLowerInvariant():"";
  }
  public static bool IsArchiveType(int value){return value==43||(value>=53&&value<=57)||value==181;}
  public static object ExpandSelection(object rawSelection){
   dynamic raw=rawSelection,headers=null;try{headers=raw.GetSelection(1);if(Convert.ToInt32(headers.Count)==0)return rawSelection;}catch{return rawSelection;}
   var items=new List<object>();var seen=new HashSet<string>(StringComparer.Ordinal);Action<object> add=delegate(object value){dynamic item=value;string key=Convert.ToString(item.Parent.StoreID)+":"+Convert.ToString(item.EntryID);if(seen.Add(key))items.Add(value);if(items.Count>100)throw new InvalidOperationException("Selecione até 100 mensagens.");};
   for(int i=1;i<=Convert.ToInt32(raw.Count);i++)add((object)raw.Item(i));
   for(int i=1;i<=Convert.ToInt32(headers.Count);i++){dynamic group=headers.Item(i).GetItems();for(int j=1;j<=Convert.ToInt32(group.Count);j++)add((object)group.Item(j));}
   return new ArchiveSelectionItems(items);
  }
  public bool ArchiveVisible(object control) {
   try {dynamic selection=GetSelection(control);int count=selection.Count;return !showing&&count>0&&count<=100&&IsArchiveType(Convert.ToInt32(selection.Item(1).Class));}catch{return false;}
  }
  public void ArchiveSelection(object control) {
   if(showing)return;
   try {
    dynamic selection=GetSelection(control);int count=selection.Count;
    if(count<1||count>100)throw new InvalidOperationException("Selecione entre 1 e 100 emails.");
    var messages=new List<Dictionary<string,object>>();var ids=new HashSet<string>(StringComparer.Ordinal);string storeId=null,body="";
    for(int i=1;i<=count;i++) {
     dynamic mail=selection.Item(i);
     if(!IsArchiveType(Convert.ToInt32(mail.Class))||!Convert.ToBoolean(mail.Sent))throw new InvalidOperationException("Selecione apenas emails recebidos ou enviados, sem rascunhos.");
     string store=Convert.ToString(mail.Parent.StoreID);
     if(storeId==null)storeId=store;else if(storeId!=store)throw new InvalidOperationException("Selecione emails de uma única caixa de correio.");
     string mid=Convert.ToString(mail.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x1035001F"));
     if(String.IsNullOrEmpty(mid)||!ids.Add(mid))throw new InvalidOperationException("A seleção contém emails sem identificação única. Arquive essas cópias individualmente.");
     messages.Add(new Dictionary<string,object>{{"internetMessageId",mid},{"subject",Convert.ToString(mail.Subject)},{"senderEmail",SenderSmtp(mail)}});
     if(count==1){body=Convert.ToString(mail.Body);if(body.Length>14000)body=body.Substring(0,14000);}
    }
    string account=null;dynamic app=application;
    foreach(dynamic a in app.Session.Accounts) {
     try {if(Convert.ToString(a.DeliveryStore.StoreID)==storeId){account=Convert.ToString(a.SmtpAddress);break;}}catch{}
    }
    if(String.IsNullOrEmpty(account))throw new InvalidOperationException("Não foi possível identificar a conta dos emails selecionados.");
    showing=true;
    object seed=selection.Item(1),session=app.Session;
    using(var form=new ArchiveDialog(account,messages,body)) {if(count==1){form.ConversationAvailable=delegate{return HasConversationPeers(seed,session);};form.ConversationSnapshot=delegate{return ReadConversationSnapshot(seed,session,(object)app.ActiveExplorer());};}form.ShowDialog();}
   }catch(Exception e){Log(e.Message);ThemedPrompt.Show(null,e.Message,"Arquivar Liberdade195",false);}
   finally{showing=false;}
  }
  public static bool HasConversationPeers(object seedObject,object sessionObject){
   try{dynamic seed=seedObject,session=sessionObject;dynamic conversation=seed.GetConversation();if(conversation==null)return false;
    string store=Convert.ToString(seed.Parent.StoreID),column="http://schemas.microsoft.com/mapi/proptag/0x0FFB0102";dynamic table=conversation.GetTable();table.Columns.Add(column);var ids=new HashSet<string>(StringComparer.Ordinal);int scanned=0;
    while(!Convert.ToBoolean(table.EndOfTable)&&scanned++<1000){dynamic row=table.GetNextRow();if(Convert.ToString(row.BinaryToString(column))!=store)continue;dynamic mail=session.GetItemFromID(row["EntryID"],store);if(!IsArchiveType(Convert.ToInt32(mail.Class))||!Convert.ToBoolean(mail.Sent))continue;string mid=Convert.ToString(mail.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x1035001F"));if(!String.IsNullOrEmpty(mid))ids.Add(mid);if(ids.Count>=2)return true;}
   }catch{}return false;
  }
  public static Dictionary<string,object> ReadConversationSnapshot(object seedObject,object sessionObject,object explorerObject){
   var clock=System.Diagnostics.Stopwatch.StartNew();dynamic seed=seedObject,session=sessionObject,explorer=explorerObject;
   if(explorer==null)throw new InvalidOperationException("Abra a lista de emails no Outlook.");
   string seedId=Convert.ToString(seed.EntryID),store=Convert.ToString(seed.Parent.StoreID),conversationId=Convert.ToString(seed.ConversationID),seedMid=Convert.ToString(seed.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x1035001F"));bool found=false;
   dynamic selected=explorer.Selection;for(int i=1;i<=Convert.ToInt32(selected.Count);i++){dynamic item=selected.Item(i);if(!IsArchiveType(Convert.ToInt32(item.Class))||Convert.ToString(item.ConversationID)!=conversationId||Convert.ToString(item.Parent.StoreID)!=store)throw new InvalidOperationException("A seleção inclui emails de outra conversa.");if(Convert.ToString(item.EntryID)==seedId)found=true;}if(!found)throw new InvalidOperationException("O email inicial deixou de estar selecionado.");
   dynamic conversation=seed.GetConversation();if(conversation==null)throw new InvalidOperationException("O Outlook não disponibilizou esta conversa.");
   const string storeColumn="http://schemas.microsoft.com/mapi/proptag/0x0FFB0102",midColumn="http://schemas.microsoft.com/mapi/proptag/0x1035001F",flagsColumn="http://schemas.microsoft.com/mapi/proptag/0x0E070003",senderColumn="http://schemas.microsoft.com/mapi/proptag/0x0C1F001F",smtpColumn="http://schemas.microsoft.com/mapi/proptag/0x5D01001F";
   dynamic table=conversation.GetTable();table.Columns.Add(storeColumn);table.Columns.Add(midColumn);table.Columns.Add(flagsColumn);table.Columns.Add(senderColumn);table.Columns.Add(smtpColumn);
   var messages=new List<Dictionary<string,object>>();var ids=new HashSet<string>(StringComparer.Ordinal);int scanned=0;
   while(!Convert.ToBoolean(table.EndOfTable)){
    if(++scanned>2000)throw new InvalidOperationException("A conversa é demasiado extensa. Selecione um conjunto menor.");
    dynamic row=table.GetNextRow();if(Convert.ToString(row.BinaryToString(storeColumn))!=store)continue;
    string messageClass=Convert.ToString(row["MessageClass"]);if(!(messageClass.StartsWith("IPM.Note",StringComparison.OrdinalIgnoreCase)||messageClass.StartsWith("IPM.Schedule.Meeting.",StringComparison.OrdinalIgnoreCase))||(Convert.ToInt32(row[flagsColumn])&8)!=0)continue;
    string entryId=Convert.ToString(row["EntryID"]),mid=Convert.ToString(row[midColumn]),subject=Convert.ToString(row["Subject"]);
    if(mid.Length>=250||subject.Length>=250){dynamic full=session.GetItemFromID(entryId,store);mid=Convert.ToString(full.PropertyAccessor.GetProperty(midColumn));subject=Convert.ToString(full.Subject);}
    if(String.IsNullOrEmpty(mid)||!ids.Add(mid))throw new InvalidOperationException("A conversa contém cópias sem identificação única. Selecione os emails manualmente.");
    string senderEmail="";try{senderEmail=Convert.ToString(row[smtpColumn]);}catch{}if(!senderEmail.Contains("@")){try{senderEmail=Convert.ToString(row[senderColumn]);}catch{}}if(!senderEmail.Contains("@"))senderEmail="";
    if(mid==seedMid)entryId=seedId;
    messages.Add(new Dictionary<string,object>{{"internetMessageId",mid},{"subject",subject},{"senderEmail",senderEmail.Trim().ToLowerInvariant()},{"entryId",entryId},{"modified",Convert.ToDateTime(row["LastModificationTime"]).ToUniversalTime().ToString("o")}});
    if(messages.Count>100)throw new InvalidOperationException("A conversa tem mais de 100 emails. Selecione um conjunto menor.");
   }
   if(messages.Count<2)throw new InvalidOperationException("Não existem outros emails nesta conversa e nesta conta.");
   bool visualSupported=true;try{visualSupported=!Convert.ToBoolean(explorer.CurrentView.ShowConversationByDate);}catch{}
   if(visualSupported)foreach(var entry in messages){try{dynamic item=session.GetItemFromID(entry["entryId"],store);if(Convert.ToBoolean(explorer.IsItemSelectableInView(item)))explorer.AddToSelection(item);}catch{visualSupported=false;break;}}
   var selectedIds=new List<string>();selected=explorer.Selection;for(int i=1;i<=Convert.ToInt32(selected.Count);i++){dynamic item=selected.Item(i);string actualId=Convert.ToString(item.EntryID),mid=Convert.ToString(item.PropertyAccessor.GetProperty(midColumn));var entry=messages.FirstOrDefault(m=>Convert.ToString(m["internetMessageId"])==mid);if(entry==null)throw new InvalidOperationException("A seleção mudou durante a leitura da conversa.");entry["entryId"]=actualId;selectedIds.Add(actualId);}
   clock.Stop();return new Dictionary<string,object>{{"messages",messages},{"conversationId",conversationId},{"seedId",seedId},{"seedMid",seedMid},{"storeId",store},{"selectedIds",selectedIds},{"visualSelected",selectedIds.Count},{"visualSelectionSupported",visualSupported},{"collectionMs",clock.ElapsedMilliseconds}};
  }
  private static void Log(string text){try{string dir=null;using(var key=Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\Liberdade195")){if(key!=null)dir=Convert.ToString(key.GetValue("RuntimeDirectory"));}if(String.IsNullOrEmpty(dir))dir=Path.GetFullPath(Path.Combine(Path.GetDirectoryName(typeof(ContextAddin).Assembly.Location),"../../work/outlook-runtime"));if(Directory.Exists(dir))File.AppendAllText(Path.Combine(dir,"context-addin.log"),DateTime.UtcNow.ToString("o")+" "+text+Environment.NewLine);}catch{}}
 }
 [ComVisible(false)] public sealed class ArchiveSelectionItems {
  private readonly List<object> items;public ArchiveSelectionItems(List<object> values){items=values;}public int Count {get{return items.Count;}}public object Item(int index){return items[index-1];}
 }
 internal sealed class LocalClient : WebClient {
  protected override WebRequest GetWebRequest(Uri uri){ServicePointManager.SecurityProtocol|=SecurityProtocolType.Tls12;var r=base.GetWebRequest(uri);r.Timeout=650000;return r;}
 }
 internal sealed class RibbonPicture : AxHost {
  private RibbonPicture():base(""){}
  public static object Convert(Image image){return GetIPictureDispFromPicture(image);}
 }
 internal static class ArchiveIcon {
  [DllImport("user32.dll")] private static extern bool DestroyIcon(IntPtr handle);
  public static Icon Create(){using(var bitmap=new Bitmap(32,32)){using(var g=Graphics.FromImage(bitmap)){g.SmoothingMode=System.Drawing.Drawing2D.SmoothingMode.AntiAlias;g.Clear(Color.Transparent);using(var blue=new SolidBrush(Color.FromArgb(0,120,212)))g.FillRectangle(blue,3,5,26,23);using(var light=new SolidBrush(Color.FromArgb(75,169,235)))g.FillRectangle(light,3,3,12,5);using(var pen=new Pen(Color.White,2)){g.DrawRectangle(pen,8,12,16,10);g.DrawLine(pen,8,12,16,18);g.DrawLine(pen,16,18,24,12);}}var handle=bitmap.GetHicon();try{return (Icon)Icon.FromHandle(handle).Clone();}finally{DestroyIcon(handle);}}}
 }
 internal sealed class OutlookButton : Button {
  private bool hover,pressed;
  public OutlookButton(){SetStyle(ControlStyles.UserPaint|ControlStyles.AllPaintingInWmPaint|ControlStyles.OptimizedDoubleBuffer|ControlStyles.ResizeRedraw,true);}
  private static System.Drawing.Drawing2D.GraphicsPath Outline(RectangleF r,float radius){var path=new System.Drawing.Drawing2D.GraphicsPath();float d=radius*2;path.AddArc(r.X,r.Y,d,d,180,90);path.AddArc(r.Right-d,r.Y,d,d,270,90);path.AddArc(r.Right-d,r.Bottom-d,d,d,0,90);path.AddArc(r.X,r.Bottom-d,d,d,90,90);path.CloseFigure();return path;}
  protected override void OnPaint(PaintEventArgs e){
   e.Graphics.SmoothingMode=System.Drawing.Drawing2D.SmoothingMode.AntiAlias;e.Graphics.Clear(Parent==null?SystemColors.Control:Parent.BackColor);
   float scale=e.Graphics.DpiX/96F;var rect=new RectangleF(scale/2,scale/2,Math.Max(1,Width-scale),Math.Max(1,Height-scale));
   Color fill=BackColor;if(Enabled&&hover)fill=pressed?ControlPaint.Dark(fill,0.12F):ControlPaint.Light(fill,0.12F);
   using(var shape=Outline(rect,4*scale)){using(var brush=new SolidBrush(fill))e.Graphics.FillPath(brush,shape);using(var pen=new Pen(FlatAppearance.BorderColor,scale))e.Graphics.DrawPath(pen,shape);}
   var flags=TextFormatFlags.HorizontalCenter|TextFormatFlags.VerticalCenter|TextFormatFlags.SingleLine|TextFormatFlags.EndEllipsis;if(!ShowKeyboardCues)flags|=TextFormatFlags.HidePrefix;
   TextRenderer.DrawText(e.Graphics,Text,Font,ClientRectangle,ForeColor,flags);
   if(Focused&&ShowFocusCues){var focus=ClientRectangle;focus.Inflate(-4,-4);ControlPaint.DrawFocusRectangle(e.Graphics,focus,ForeColor,fill);}
  }
  protected override void OnMouseEnter(EventArgs e){hover=true;Invalidate();base.OnMouseEnter(e);}
  protected override void OnMouseLeave(EventArgs e){hover=false;pressed=false;Invalidate();base.OnMouseLeave(e);}
  protected override void OnMouseDown(MouseEventArgs e){pressed=e.Button==MouseButtons.Left;Invalidate();base.OnMouseDown(e);}
  protected override void OnMouseUp(MouseEventArgs e){pressed=false;Invalidate();base.OnMouseUp(e);}
 }
 internal static class UiType {
  private static readonly HashSet<string> Families=new HashSet<string>(FontFamily.Families.Select(f=>f.Name),StringComparer.OrdinalIgnoreCase);
  private static Font Make(string preferred,string fallback,float points){return new Font(Families.Contains(preferred)?preferred:fallback,points,FontStyle.Regular,GraphicsUnit.Point);}
  public static Font Body(){return Make("Segoe UI Variable Text","Segoe UI",10.5F);}
  public static Font Caption(){return Make("Segoe UI Variable Small","Segoe UI",9F);}
  public static Font Strong(){return Make("Segoe UI Variable Text Semibold","Segoe UI Semibold",10.5F);}
  public static Font Title(){return Make("Segoe UI Variable Display Semib","Segoe UI Semibold",21F);}
 }
 internal static class NativeTheme {
  [DllImport("uxtheme.dll",CharSet=CharSet.Unicode)]private static extern int SetWindowTheme(IntPtr handle,string app,string id);
  public static void Apply(Control control){control.HandleCreated+=delegate{try{if(!SystemInformation.HighContrast)SetWindowTheme(control.Handle,OfficePalette.Current().Dark?"DarkMode_Explorer":"Explorer",null);}catch{}};}
 }
 internal sealed class OutlookField : Panel {
  public OutlookField(Control content,bool multiline){SetStyle(ControlStyles.UserPaint|ControlStyles.AllPaintingInWmPaint|ControlStyles.OptimizedDoubleBuffer|ControlStyles.ResizeRedraw,true);Padding=new Padding(10,8,10,8);Margin=new Padding(0);Dock=multiline?DockStyle.Fill:DockStyle.Top;Height=40;MinimumSize=new Size(0,multiline?48:40);content.Dock=DockStyle.Fill;content.Margin=new Padding(0);content.Tag="framed";Controls.Add(content);content.Enter+=delegate{Invalidate();};content.Leave+=delegate{Invalidate();};}
  protected override void OnPaintBackground(PaintEventArgs e){e.Graphics.Clear(Parent==null?BackColor:Parent.BackColor);}
  protected override void OnPaint(PaintEventArgs e){var p=OfficePalette.Current();e.Graphics.SmoothingMode=System.Drawing.Drawing2D.SmoothingMode.AntiAlias;float radius=4*e.Graphics.DpiX/96F,d=radius*2;var r=new RectangleF(.5F,.5F,Math.Max(1,Width-1),Math.Max(1,Height-1));using(var shape=new System.Drawing.Drawing2D.GraphicsPath()){shape.AddArc(r.X,r.Y,d,d,180,90);shape.AddArc(r.Right-d,r.Y,d,d,270,90);shape.AddArc(r.Right-d,r.Bottom-d,d,d,0,90);shape.AddArc(r.X,r.Bottom-d,d,d,90,90);shape.CloseFigure();using(var fill=new SolidBrush(p.Surface))e.Graphics.FillPath(fill,shape);using(var pen=new Pen(ContainsFocus?p.Accent:p.Border,ContainsFocus?2F:1F))e.Graphics.DrawPath(pen,shape);}}
 }
 internal sealed class OutlookMailList : ListBox {
  public OutlookMailList(){DrawMode=DrawMode.OwnerDrawFixed;IntegralHeight=false;HorizontalScrollbar=false;BorderStyle=BorderStyle.None;}
  protected override void OnFontChanged(EventArgs e){base.OnFontChanged(e);ItemHeight=Math.Max(20,Font.Height+4);}
  protected override void OnDrawItem(DrawItemEventArgs e){if(e.Index<0)return;var p=OfficePalette.Current();using(var brush=new SolidBrush(p.Surface))e.Graphics.FillRectangle(brush,e.Bounds);TextRenderer.DrawText(e.Graphics,Convert.ToString(Items[e.Index]),Font,e.Bounds,p.Text,TextFormatFlags.Left|TextFormatFlags.VerticalCenter|TextFormatFlags.EndEllipsis|TextFormatFlags.NoPrefix);}
 }
 internal sealed class ConfidenceIndicator : Label {
  public int Level {get;set;}
  public ConfidenceIndicator(){SetStyle(ControlStyles.UserPaint|ControlStyles.AllPaintingInWmPaint|ControlStyles.OptimizedDoubleBuffer,true);}
  public override Size GetPreferredSize(Size proposedSize){var text=TextRenderer.MeasureText(Text,Font);return new Size(text.Width+38+Padding.Horizontal,Math.Max(22,text.Height+Padding.Vertical));}
  protected override void OnPaint(PaintEventArgs e){e.Graphics.Clear(BackColor);var p=OfficePalette.Current();int baseline=Height/2+7;for(int i=0;i<3;i++){int height=6+i*4;using(var brush=new SolidBrush(i<Level?ForeColor:p.Border))e.Graphics.FillRectangle(brush,Padding.Left+i*7,baseline-height,4,height);}TextRenderer.DrawText(e.Graphics,Text,Font,new Rectangle(Padding.Left+30,0,Math.Max(1,Width-Padding.Left-30),Height),ForeColor,TextFormatFlags.Left|TextFormatFlags.VerticalCenter|TextFormatFlags.NoPrefix);}
 }
 internal sealed class OutlookCombo : ComboBox {
  protected override void WndProc(ref Message m){base.WndProc(ref m);if((m.Msg!=0xF&&m.Msg!=0x317&&m.Msg!=0x318)||SystemInformation.HighContrast)return;using(var g=m.Msg==0xF?Graphics.FromHwnd(Handle):Graphics.FromHdc(m.WParam)){var p=OfficePalette.Current();using(var brush=new SolidBrush(p.Surface))g.FillRectangle(brush,ClientRectangle);int width=SystemInformation.VerticalScrollBarWidth+8;var area=new Rectangle(ClientSize.Width-width,1,width-1,ClientSize.Height-2);var textRect=new Rectangle(0,0,Math.Max(1,ClientSize.Width-width),ClientSize.Height);TextRenderer.DrawText(g,Text,Font,textRect,Enabled?p.Text:p.Muted,TextFormatFlags.Left|TextFormatFlags.VerticalCenter|TextFormatFlags.EndEllipsis|TextFormatFlags.NoPrefix);int x=area.Left+area.Width/2,y=area.Top+area.Height/2;using(var pen=new Pen(Enabled?p.Text:p.Muted,1.5F)){g.SmoothingMode=System.Drawing.Drawing2D.SmoothingMode.AntiAlias;g.DrawLines(pen,new[]{new Point(x-4,y-2),new Point(x,y+2),new Point(x+4,y-2)});}}}
 }
 internal sealed class OutlookProgress : Control {
  private readonly Timer timer=new Timer {Interval=25};
  private int position,completed,total;
  public void Report(int done,int count){completed=Math.Max(0,done);total=Math.Max(1,count);timer.Stop();Invalidate();}
  public OutlookProgress(){SetStyle(ControlStyles.UserPaint|ControlStyles.AllPaintingInWmPaint|ControlStyles.OptimizedDoubleBuffer,true);AccessibleName="Análise da pasta em curso";timer.Tick+=delegate{position=(position+4)%Math.Max(1,Width+Math.Max(40,Width/4));Invalidate();};}
  public int MarqueeAnimationSpeed {get{return timer.Enabled?timer.Interval:0;}set{if(value<=0){timer.Stop();position=0;}else{total=0;timer.Interval=Math.Max(15,value);timer.Start();}Invalidate();}}
  protected override void OnPaint(PaintEventArgs e){var palette=OfficePalette.Current();e.Graphics.Clear(palette.Surface);if(total>0){using(var fill=new SolidBrush(palette.Accent))e.Graphics.FillRectangle(fill,0,0,(int)(Width*Math.Min(1D,(double)completed/total)),Height);return;}int segment=Math.Max(40,Width/4);using(var brush=new SolidBrush(palette.Accent))e.Graphics.FillRectangle(brush,position-segment,0,segment,Height);}
  protected override void OnVisibleChanged(EventArgs e){base.OnVisibleChanged(e);if(!Visible)timer.Stop();}
  protected override void Dispose(bool disposing){if(disposing)timer.Dispose();base.Dispose(disposing);}
 }
 public sealed class OfficePalette {
  public bool Dark,HighContrast;
  public Color Background,Surface,Text,Muted,Border,Accent,AccentText;
  public static OfficePalette ForTheme(int officeTheme,bool windowsDark,bool highContrast){
   if(highContrast)return new OfficePalette {HighContrast=true,Dark=false,Background=SystemColors.Control,Surface=SystemColors.Window,Text=SystemColors.WindowText,Muted=SystemColors.GrayText,Border=SystemColors.WindowFrame,Accent=SystemColors.Highlight,AccentText=SystemColors.HighlightText};
   bool dark=officeTheme==3||officeTheme==4||((officeTheme==6||officeTheme<0)&&windowsDark);
   return new OfficePalette {Dark=dark,Background=dark?(officeTheme==3?Color.FromArgb(59,59,59):Color.FromArgb(32,32,32)):Color.FromArgb(250,250,250),Surface=dark?Color.FromArgb(51,51,51):Color.White,Text=dark?Color.FromArgb(242,242,242):Color.FromArgb(36,36,36),Muted=dark?Color.FromArgb(185,185,185):Color.FromArgb(96,96,96),Border=dark?Color.FromArgb(96,96,96):Color.FromArgb(190,190,190),Accent=Color.FromArgb(15,108,189),AccentText=Color.White};
  }
  public static OfficePalette Current(){
   int office=-1;bool windowsDark=false;
   try{using(var key=Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\16.0\Common")){if(key!=null&&key.GetValue("UI Theme")!=null)office=Convert.ToInt32(key.GetValue("UI Theme"));}}catch{}
   try{using(var key=Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize")){windowsDark=key!=null&&Convert.ToInt32(key.GetValue("AppsUseLightTheme",1))==0;}}catch{}
   return ForTheme(office,windowsDark,SystemInformation.HighContrast);
  }
  [DllImport("dwmapi.dll")] private static extern int DwmSetWindowAttribute(IntPtr handle,int attribute,ref int value,int size);
  public void WindowChrome(Form form){form.HandleCreated+=delegate{try{int value=Dark?1:0;DwmSetWindowAttribute(form.Handle,20,ref value,4);if(!HighContrast){int caption=ColorTranslator.ToWin32(Background),text=ColorTranslator.ToWin32(Text),border=ColorTranslator.ToWin32(Border);DwmSetWindowAttribute(form.Handle,35,ref caption,4);DwmSetWindowAttribute(form.Handle,36,ref text,4);DwmSetWindowAttribute(form.Handle,34,ref border,4);}}catch{}};}
  public void Apply(Control control){
   control.BackColor=Background;control.ForeColor=Text;
   var textbox=control as TextBox;if(textbox!=null){textbox.BackColor=Surface;textbox.ForeColor=Text;textbox.BorderStyle=Convert.ToString(textbox.Tag)=="framed"?BorderStyle.None:BorderStyle.FixedSingle;}
   var list=control as ListBox;if(list!=null){list.BackColor=Surface;list.ForeColor=Text;list.BorderStyle=Convert.ToString(list.Tag)=="framed"?BorderStyle.None:BorderStyle.FixedSingle;}
   var combo=control as ComboBox;if(combo!=null){combo.BackColor=Surface;combo.ForeColor=Text;combo.FlatStyle=FlatStyle.Flat;combo.DrawMode=DrawMode.OwnerDrawFixed;combo.DrawItem+=delegate(object sender,DrawItemEventArgs e){if(e.Index<0)return;bool selected=(e.State&DrawItemState.Selected)!=0;using(var brush=new SolidBrush(selected?Accent:Surface))e.Graphics.FillRectangle(brush,e.Bounds);TextRenderer.DrawText(e.Graphics,Convert.ToString(combo.Items[e.Index]),combo.Font,e.Bounds,selected?AccentText:Text,TextFormatFlags.Left|TextFormatFlags.VerticalCenter|TextFormatFlags.EndEllipsis|TextFormatFlags.NoPrefix);};}
   var button=control as Button;if(button!=null){button.FlatStyle=FlatStyle.Flat;button.UseVisualStyleBackColor=false;button.FlatAppearance.BorderColor=Border;button.Padding=new Padding(8,4,8,4);Action paint=delegate{bool primary=Convert.ToString(button.Tag)=="primary"&&button.Enabled;button.BackColor=primary?Accent:Surface;button.ForeColor=button.Enabled?(primary?AccentText:Text):Muted;};paint();button.EnabledChanged+=delegate{paint();};}
   var label=control as Label;if(label!=null&&Convert.ToString(label.Tag)=="muted")label.ForeColor=Muted;
   foreach(Control child in control.Controls)Apply(child);
  }
 }
 public static class ThemedPrompt {
  public static DialogResult Show(IWin32Window owner,string message,string title,bool question,string primaryText="Sim, mover"){
   var palette=OfficePalette.Current();
   using(var form=new Form {Text=title,Width=640,Height=310,MinimumSize=new Size(500,250),StartPosition=owner==null?FormStartPosition.CenterScreen:FormStartPosition.CenterParent,ShowInTaskbar=false,Font=UiType.Body(),AutoScaleMode=AutoScaleMode.Dpi,Icon=ArchiveIcon.Create()}){
    var layout=new TableLayoutPanel {Dock=DockStyle.Fill,Padding=new Padding(20),ColumnCount=1,RowCount=2};layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));layout.RowStyles.Add(new RowStyle(SizeType.Percent,100));layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
    var text=new TextBox {Text=message,Multiline=true,ReadOnly=true,AcceptsReturn=false,TabStop=false,Dock=DockStyle.Fill,ScrollBars=ScrollBars.Vertical};layout.Controls.Add(text,0,0);
    var buttons=new FlowLayoutPanel {Dock=DockStyle.Fill,AutoSize=true,FlowDirection=FlowDirection.RightToLeft,Padding=new Padding(0,12,0,0)};
    var no=new OutlookButton {Text=question?"Cancelar":"OK",AutoSize=true,DialogResult=question?DialogResult.No:DialogResult.OK};buttons.Controls.Add(no);form.CancelButton=no;form.AcceptButton=no;
    if(question){var yes=new OutlookButton {Text=primaryText,AutoSize=true,DialogResult=DialogResult.Yes,Tag="primary"};buttons.Controls.Add(yes);form.AcceptButton=yes;form.Shown+=delegate{yes.Select();};}else{form.Shown+=delegate{no.Select();};}
    layout.Controls.Add(buttons,0,1);form.Controls.Add(layout);palette.Apply(form);palette.WindowChrome(form);return owner==null?form.ShowDialog():form.ShowDialog(owner);
   }
  }
 }
 public sealed class ArchiveDialog : Form {
  private readonly string account,body;
  private readonly List<Dictionary<string,object>> messages;
  private readonly LocalClient client=new LocalClient();
  private readonly JavaScriptSerializer serializer=new JavaScriptSerializer {MaxJsonLength=2000000};
  private readonly ComboBox folder=new OutlookCombo {Dock=DockStyle.Fill,DropDownStyle=ComboBoxStyle.DropDownList,AutoCompleteSource=AutoCompleteSource.ListItems,AutoCompleteMode=AutoCompleteMode.SuggestAppend};
  private readonly ToolTip tips=new ToolTip();
  private readonly TextBox newName=new TextBox {Dock=DockStyle.Fill,MaxLength=100};
  private readonly Label destinationPreview=new Label {AutoSize=true,Font=UiType.Strong(),Margin=new Padding(0,8,0,4)};
  private readonly Label operationPreview=new Label {AutoSize=true,Margin=new Padding(0,0,0,8)};
  private readonly Label confidenceBadge=new ConfidenceIndicator {AutoSize=true,Font=UiType.Caption(),Padding=new Padding(8,3,8,3),Margin=new Padding(12,0,0,0)};
  private readonly LinkLabel detailsLink=new LinkLabel {Text="Ver detalhes",AutoSize=true,Margin=new Padding(0,0,0,0)};
  private readonly Label info=new Label {Dock=DockStyle.Fill,AutoSize=true,Text="A identificar a pasta…"};
  private readonly CheckBox markRead=new CheckBox {Text="Marcar como lidos ao mover",AutoSize=true,Margin=new Padding(0,0,0,12)};
  private readonly Button confirm=new OutlookButton {Text="Confirmar e mover",AutoSize=true,Enabled=false};
  private readonly Button refresh=new OutlookButton {Text="Atualizar sugestão",AutoSize=true};
  private readonly Button cancel=new OutlookButton {Text="Cancelar",AutoSize=true,DialogResult=DialogResult.Cancel};
  private Dictionary<string,object> proposal;
  private bool moving,loading,wholeConversation,manualChoice;
  private readonly ListBox list=new OutlookMailList {Dock=DockStyle.Fill,MinimumSize=new Size(0,0)};
  private readonly Label selectionSummary=new Label {AutoSize=true,Tag="muted",Margin=new Padding(0,8,12,8)};
  private readonly Button conversationButton=new OutlookButton {Text="Incluir conversa",AutoSize=true};
  public Func<bool> ConversationAvailable {get;set;}
  public Func<Dictionary<string,object>> ConversationSnapshot {get;set;}
  private readonly string seedMid,seedSubject,seedSender;
  private readonly OutlookProgress progress=new OutlookProgress {Dock=DockStyle.Bottom,Height=3,MarqueeAnimationSpeed=0,Visible=false};
  private const string Base="https://localhost:38479";
  public ArchiveDialog(string account,List<Dictionary<string,object>> messages,string body) {
   this.account=account;this.messages=messages;this.body=body;seedMid=S(messages[0],"internetMessageId");seedSubject=S(messages[0],"subject");seedSender=S(messages[0],"senderEmail");
   Text="Arquivar · Liberdade195";Width=760;Height=740;MinimumSize=new Size(680,740);StartPosition=FormStartPosition.CenterScreen;ShowInTaskbar=false;Font=UiType.Body();AutoScaleMode=AutoScaleMode.Dpi;Icon=ArchiveIcon.Create();
   var shell=new TableLayoutPanel {Dock=DockStyle.Fill,Padding=new Padding(24,20,24,16),ColumnCount=1,RowCount=3};shell.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));shell.RowStyles.Add(new RowStyle(SizeType.AutoSize));shell.RowStyles.Add(new RowStyle(SizeType.Percent,100));shell.RowStyles.Add(new RowStyle(SizeType.AutoSize));
   var header=new TableLayoutPanel {Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=1,RowCount=2,Margin=new Padding(0,0,0,16)};header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));header.RowStyles.Add(new RowStyle(SizeType.AutoSize));header.RowStyles.Add(new RowStyle(SizeType.AutoSize));
   header.AutoSize=false;header.Height=100;header.RowStyles.Clear();header.RowStyles.Add(new RowStyle(SizeType.Absolute,56));header.RowStyles.Add(new RowStyle(SizeType.Absolute,44));
   header.Controls.Add(new Label {Text="Arquivar emails",AutoSize=true,Font=UiType.Title(),Margin=new Padding(0,0,0,8)},0,0);
   var titleLabel=(Label)header.GetControlFromPosition(0,0);titleLabel.Margin=new Padding(0,0,0,8);
   header.Layout+=delegate{int titleHeight=titleLabel.GetPreferredSize(new Size(Math.Max(100,header.ClientSize.Width),0)).Height+titleLabel.Margin.Vertical;int rowHeight=Math.Max(titleHeight,56);if(header.RowStyles[0].Height!=rowHeight)header.RowStyles[0].Height=rowHeight;int total=rowHeight+(int)header.RowStyles[1].Height;if(header.Height!=total)header.Height=total;};
   selectionSummary.Font=UiType.Caption();selectionSummary.Text=messages.Count==1?"1 email selecionado":messages.Count+" emails selecionados";selectionSummary.Margin=new Padding(0,7,16,5);
   var selectionHeader=new FlowLayoutPanel {AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,Dock=DockStyle.Top,Margin=new Padding(0),WrapContents=true};selectionHeader.Controls.Add(selectionSummary);conversationButton.Visible=false;selectionHeader.Controls.Add(conversationButton);var viewEmails=new LinkLabel {Text="Ver emails",AutoSize=true,Margin=new Padding(12,7,0,5)};selectionHeader.Controls.Add(viewEmails);viewEmails.LinkClicked+=delegate{ThemedPrompt.Show(this,String.Join(Environment.NewLine+Environment.NewLine,messages.Select((m,i)=>(i+1)+". "+S(m,"subject"))),"Emails incluídos · "+messages.Count,false);};header.Controls.Add(selectionHeader,0,1);shell.Controls.Add(header,0,0);
   var scroll=new Panel {Dock=DockStyle.Fill,AutoScroll=false,Margin=new Padding(0)};
   var layout=new TableLayoutPanel {Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=1,RowCount=3,Padding=new Padding(0,0,0,0)};layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
   for(int row=0;row<3;row++)layout.RowStyles.Add(row==0?new RowStyle(SizeType.Absolute,72):new RowStyle(SizeType.AutoSize));scroll.Controls.Add(layout);shell.Controls.Add(scroll,0,1);
   list.Margin=new Padding(0,0,0,4);foreach(var m in messages.Take(2))list.Items.Add(S(m,"subject"));layout.Controls.Add(new OutlookField(list,true),0,0);
   var stateStorage=new Panel {Visible=false,Name="HiddenState"};stateStorage.Controls.Add(folder);stateStorage.Controls.Add(newName);stateStorage.Controls.Add(info);Controls.Add(stateStorage);
   info.Dock=DockStyle.Top;info.AutoSize=true;info.Padding=new Padding(0);info.Margin=new Padding(0,10,0,0);info.Tag="muted";info.Visible=false;
   var card=new TableLayoutPanel {AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,Dock=DockStyle.Top,ColumnCount=1,RowCount=4,Margin=new Padding(0)};card.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));for(int i=0;i<4;i++)card.RowStyles.Add(new RowStyle(SizeType.AutoSize));
   var cardHeading=new FlowLayoutPanel {AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,Dock=DockStyle.Top,Margin=new Padding(0),WrapContents=true};cardHeading.Controls.Add(new Label {Text="Sugestão de arquivo",AutoSize=true,Font=UiType.Strong(),Margin=new Padding(0,3,0,0)});cardHeading.Controls.Add(confidenceBadge);card.Controls.Add(cardHeading,0,0);card.Controls.Add(destinationPreview,0,1);card.Controls.Add(operationPreview,0,2);var cardActions=new FlowLayoutPanel {AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,Dock=DockStyle.Top,Margin=new Padding(0),WrapContents=false};var editLink=new LinkLabel {Text="Alterar destino",AutoSize=true,Margin=new Padding(0,0,20,0)};cardActions.Controls.Add(editLink);cardActions.Controls.Add(detailsLink);var alternativesLink=new LinkLabel {Text="Alternativas",AutoSize=true,Margin=new Padding(20,0,0,0)};cardActions.Controls.Add(alternativesLink);alternativesLink.LinkClicked+=delegate{if(!loading&&!moving)ShowAlternatives();};card.Controls.Add(cardActions,0,3);editLink.LinkClicked+=delegate{if(!loading&&!moving)EditDestination();};
   var cardFrame=new OutlookField(card,false) {AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,Padding=new Padding(12),Margin=new Padding(0,16,0,8)};layout.Controls.Add(cardFrame,0,1);
   card.AutoSize=false;card.Dock=DockStyle.Top;cardFrame.AutoSize=false;bool sizingCard=false;
   Action sizeCard=delegate{if(sizingCard)return;sizingCard=true;try{int height=0;for(int row=0;row<4;row++){var content=card.GetControlFromPosition(0,row);int h=content.GetPreferredSize(new Size(Math.Max(100,card.ClientSize.Width-content.Margin.Horizontal),0)).Height+content.Margin.Vertical;card.RowStyles[row].SizeType=SizeType.Absolute;card.RowStyles[row].Height=h;height+=h;}card.Height=height;cardFrame.Height=height+cardFrame.Padding.Vertical;}finally{sizingCard=false;}};card.Layout+=delegate{sizeCard();};destinationPreview.TextChanged+=delegate{sizeCard();};operationPreview.TextChanged+=delegate{sizeCard();};confidenceBadge.TextChanged+=delegate{sizeCard();};sizeCard();
   detailsLink.LinkClicked+=delegate{ThemedPrompt.Show(this,info.Text,"Detalhes da sugestão",false);};
   var footer=new TableLayoutPanel {Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=1,RowCount=5,Margin=new Padding(0,12,0,0)};footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));footer.RowStyles.Add(new RowStyle(SizeType.AutoSize));footer.RowStyles.Add(new RowStyle(SizeType.Absolute,1));footer.RowStyles.Add(new RowStyle(SizeType.AutoSize));footer.RowStyles.Add(new RowStyle(SizeType.AutoSize));
   var line=new Panel {Dock=DockStyle.Fill,Margin=new Padding(0)};markRead.Margin=new Padding(0,0,0,16);footer.Controls.Add(markRead,0,0);footer.Controls.Add(line,0,1);
   var actions=new TableLayoutPanel {Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=2,RowCount=1,Padding=new Padding(0,16,0,0),Margin=new Padding(0)};actions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));actions.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
   refresh.Text="Reanalisar com IA";refresh.Anchor=AnchorStyles.Left;refresh.Margin=new Padding(0);actions.Controls.Add(refresh,0,0);
   var buttons=new FlowLayoutPanel {AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,Dock=DockStyle.Fill,FlowDirection=FlowDirection.RightToLeft,Margin=new Padding(0),WrapContents=false};cancel.Margin=new Padding(8,0,0,0);confirm.Margin=new Padding(0);buttons.Controls.Add(cancel);buttons.Controls.Add(confirm);actions.Controls.Add(buttons,1,0);footer.Controls.Add(actions,0,2);
   var hint=new Label {Font=UiType.Caption(),Text="Só os emails apresentados serão movidos, após confirmação.",AutoSize=true,Tag="muted",Margin=new Padding(0,12,0,0)};footer.Controls.Add(hint,0,3);footer.RowStyles.Add(new RowStyle(SizeType.AutoSize));
   var tools=new FlowLayoutPanel {AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,Dock=DockStyle.Top,Margin=new Padding(0,8,0,0)};var historyLink=new LinkLabel {Text="Histórico e desfazer",AutoSize=true,Margin=new Padding(0,0,20,0),Font=UiType.Caption()};var memoryLink=new LinkLabel {Text="Aprendizagem",AutoSize=true,Margin=new Padding(0),Font=UiType.Caption()};tools.Controls.Add(historyLink);tools.Controls.Add(memoryLink);var examplesLink=new LinkLabel {Text="Exemplos do arquivo",AutoSize=true,Font=UiType.Caption(),Margin=new Padding(20,0,0,0)};tools.Controls.Add(examplesLink);footer.Controls.Add(tools,0,4);shell.Controls.Add(footer,0,2);
   historyLink.LinkClicked+=delegate{if(!loading&&!moving){bool changed;using(var manager=new ArchiveManager(account,true,folder.Items.Cast<object>().Select(Convert.ToString).ToArray(),Post,PostOperation)){manager.SuggestedSender=seedSender;manager.ShowDialog(this);changed=manager.Changed;}if(changed)Close();}};memoryLink.LinkClicked+=async delegate{if(!loading&&!moving){bool changed;using(var manager=new ArchiveManager(account,false,folder.Items.Cast<object>().Select(Convert.ToString).ToArray(),Post,PostOperation)){manager.SuggestedSender=seedSender;manager.ShowDialog(this);changed=manager.Changed;}if(changed)await LoadProposal();}};
   Controls.Add(shell);Controls.Add(progress);CancelButton=cancel;
   examplesLink.LinkClicked+=async delegate{if(!loading&&!moving){bool changed;using(var manager=new ExamplesManager(account,Post,PostOperation)){manager.ShowDialog(this);changed=manager.Changed;}if(changed&&!manualChoice)await LoadProposal();}};
   folder.AccessibleName="Pasta de destino";newName.AccessibleName="Nova subpasta, opcional";list.AccessibleName="Emails a arquivar";info.AccessibleName="Sugestão de arquivo";folder.TabIndex=0;newName.TabIndex=1;markRead.TabIndex=2;info.TabStop=false;list.TabStop=false;
   folder.SelectedIndexChanged+=delegate{tips.SetToolTip(folder,Convert.ToString(folder.SelectedItem));folder.Invalidate();UpdateDestinationPreview();};newName.TextChanged+=delegate{UpdateDestinationPreview();};markRead.CheckedChanged+=delegate{UpdateDestinationPreview();};
   Action wrapLabels=delegate{int available=Math.Max(100,scroll.ClientSize.Width-SystemInformation.VerticalScrollBarWidth-4);info.MaximumSize=new Size(Math.Max(100,available-24),0);destinationPreview.MaximumSize=new Size(Math.Max(100,available-24),0);operationPreview.MaximumSize=new Size(Math.Max(100,available-24),0);hint.MaximumSize=new Size(Math.Max(100,shell.ClientSize.Width-shell.Padding.Horizontal),0);};scroll.SizeChanged+=delegate{wrapLabels();};wrapLabels();
   confirm.Tag="primary";var palette=OfficePalette.Current();palette.Apply(this);line.BackColor=palette.Border;conversationButton.Padding=new Padding(6,1,6,1);conversationButton.Margin=new Padding(0);palette.WindowChrome(this);NativeTheme.Apply(scroll);NativeTheme.Apply(list);NativeTheme.Apply(folder);NativeTheme.Apply(markRead);
   Action<Control> cardColors=null;cardColors=delegate(Control c){c.BackColor=palette.Surface;foreach(Control child in c.Controls)cardColors(child);};cardColors(card);confidenceBadge.BackColor=palette.Background;confidenceBadge.ForeColor=palette.Text;detailsLink.LinkColor=palette.Dark?Color.FromArgb(96,190,255):palette.Accent;detailsLink.ActiveLinkColor=palette.Accent;detailsLink.VisitedLinkColor=detailsLink.LinkColor;viewEmails.LinkColor=detailsLink.LinkColor;viewEmails.ActiveLinkColor=detailsLink.ActiveLinkColor;viewEmails.VisitedLinkColor=detailsLink.LinkColor;editLink.LinkColor=detailsLink.LinkColor;editLink.ActiveLinkColor=detailsLink.ActiveLinkColor;editLink.VisitedLinkColor=detailsLink.LinkColor;confidenceBadge.BackColor=palette.Surface;confidenceBadge.ForeColor=palette.Muted;historyLink.LinkColor=detailsLink.LinkColor;historyLink.ActiveLinkColor=detailsLink.ActiveLinkColor;historyLink.VisitedLinkColor=detailsLink.LinkColor;memoryLink.LinkColor=detailsLink.LinkColor;memoryLink.ActiveLinkColor=detailsLink.ActiveLinkColor;memoryLink.VisitedLinkColor=detailsLink.LinkColor;examplesLink.LinkColor=detailsLink.LinkColor;examplesLink.ActiveLinkColor=detailsLink.ActiveLinkColor;examplesLink.VisitedLinkColor=detailsLink.LinkColor;alternativesLink.LinkColor=detailsLink.LinkColor;alternativesLink.ActiveLinkColor=detailsLink.ActiveLinkColor;alternativesLink.VisitedLinkColor=detailsLink.LinkColor;
   conversationButton.Click+=async delegate {wholeConversation=true;await LoadProposal();};
   Shown+=async delegate {if(messages.Count==1&&ConversationAvailable!=null){try{conversationButton.Visible=ConversationAvailable();}catch{conversationButton.Visible=false;}}await LoadProposal();};refresh.Click+=async delegate {await Reconsider();};confirm.Click+=async delegate {await ConfirmMove();};
   FormClosing+=delegate(object sender,FormClosingEventArgs e){if(moving)e.Cancel=true;};
  }
  private void EditDestination(){
   using(var form=new Form {Text="Alterar destino",Width=720,Height=350,MinimumSize=new Size(600,350),StartPosition=FormStartPosition.CenterParent,ShowInTaskbar=false,Font=UiType.Body(),Icon=ArchiveIcon.Create(),AutoScaleMode=AutoScaleMode.Dpi}){
    var grid=new TableLayoutPanel {Dock=DockStyle.Fill,Padding=new Padding(24),ColumnCount=1,RowCount=5};grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));for(int i=0;i<4;i++)grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));grid.RowStyles.Add(new RowStyle(SizeType.Percent,100));
    var choice=new OutlookCombo {DropDownStyle=ComboBoxStyle.DropDownList,Dock=DockStyle.Fill};choice.Items.AddRange(folder.Items.Cast<object>().ToArray());choice.SelectedItem=folder.SelectedItem;choice.AccessibleName="Pasta de destino";
    var name=new TextBox {Text=newName.Text,MaxLength=100,Dock=DockStyle.Fill,AccessibleName="Nova subpasta, opcional"};
    grid.Controls.Add(new Label {Text="Pasta de destino",AutoSize=true,Margin=new Padding(0,0,0,8)},0,0);grid.Controls.Add(new OutlookField(choice,false),0,1);grid.Controls.Add(new Label {Text="Nova subpasta (opcional)",AutoSize=true,Margin=new Padding(0,16,0,8)},0,2);grid.Controls.Add(new OutlookField(name,false),0,3);
    var actions=new FlowLayoutPanel {AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,Dock=DockStyle.Bottom,FlowDirection=FlowDirection.RightToLeft,Margin=new Padding(0),Padding=new Padding(0,16,0,0)};var no=new OutlookButton {Text="Cancelar",AutoSize=true,DialogResult=DialogResult.Cancel};var yes=new OutlookButton {Text="Aplicar",AutoSize=true,DialogResult=DialogResult.OK,Tag="primary"};actions.Controls.Add(no);actions.Controls.Add(yes);grid.Controls.Add(actions,0,4);form.Controls.Add(grid);form.AcceptButton=yes;form.CancelButton=no;var palette=OfficePalette.Current();palette.Apply(form);palette.WindowChrome(form);NativeTheme.Apply(choice);
    if(form.ShowDialog(this)==DialogResult.OK){folder.SelectedItem=choice.SelectedItem;newName.Text=name.Text;manualChoice=true;UpdateDestinationPreview();}
   }
  }
  private void ShowAlternatives(){
   if(proposal==null)return;var suggestion=(Dictionary<string,object>)proposal["suggestion"];object raw;if(!suggestion.TryGetValue("options",out raw)||!(raw is object[])||((object[])raw).Length<2){ThemedPrompt.Show(this,"Não há outras pastas com correspondência suficiente. Pode alterar o destino ou pedir uma reanálise.","Alternativas",false);return;}
   using(var form=new Form {Text="Destinos possíveis",Width=900,Height=390,MinimumSize=new Size(740,350),StartPosition=FormStartPosition.CenterParent,ShowInTaskbar=false,Font=UiType.Body(),Icon=ArchiveIcon.Create()}){
    var layout=new TableLayoutPanel {Dock=DockStyle.Fill,Padding=new Padding(20),ColumnCount=1,RowCount=2};layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));layout.RowStyles.Add(new RowStyle(SizeType.Percent,100));layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
    var grid=new DataGridView {Dock=DockStyle.Fill,ReadOnly=true,AllowUserToAddRows=false,AllowUserToDeleteRows=false,MultiSelect=false,RowHeadersVisible=false,SelectionMode=DataGridViewSelectionMode.FullRowSelect,AutoSizeColumnsMode=DataGridViewAutoSizeColumnsMode.Fill,AutoSizeRowsMode=DataGridViewAutoSizeRowsMode.AllCells,EnableHeadersVisualStyles=false};grid.Columns.Add("path","Destino");grid.Columns.Add("reason","Motivo");grid.DefaultCellStyle.WrapMode=DataGridViewTriState.True;foreach(Dictionary<string,object> option in (object[])raw){int row=grid.Rows.Add(S(option,"path")+(S(option,"newName").Length>0?"/"+S(option,"newName"):""),S(option,"reason"));grid.Rows[row].Tag=option;}layout.Controls.Add(grid,0,0);
    var actions=new FlowLayoutPanel {Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,FlowDirection=FlowDirection.RightToLeft,Padding=new Padding(0,12,0,0)};var no=new OutlookButton {Text="Cancelar",AutoSize=true,DialogResult=DialogResult.Cancel};var yes=new OutlookButton {Text="Usar destino",AutoSize=true,DialogResult=DialogResult.OK,Tag="primary"};actions.Controls.Add(no);actions.Controls.Add(yes);layout.Controls.Add(actions,0,1);form.Controls.Add(layout);form.AcceptButton=yes;form.CancelButton=no;var p=OfficePalette.Current();p.Apply(form);p.WindowChrome(form);grid.BackgroundColor=p.Surface;grid.GridColor=p.Border;grid.DefaultCellStyle.BackColor=p.Surface;grid.DefaultCellStyle.ForeColor=p.Text;grid.DefaultCellStyle.SelectionBackColor=p.Accent;grid.DefaultCellStyle.SelectionForeColor=p.AccentText;grid.ColumnHeadersDefaultCellStyle.BackColor=p.Background;grid.ColumnHeadersDefaultCellStyle.ForeColor=p.Text;NativeTheme.Apply(grid);
    if(form.ShowDialog(this)==DialogResult.OK&&grid.SelectedRows.Count>0){var option=(Dictionary<string,object>)grid.SelectedRows[0].Tag;folder.SelectedItem=S(option,"path");newName.Text=S(option,"newName");manualChoice=true;info.Text="Alternativa escolhida manualmente. "+S(option,"reason");SetConfidence(S(option,"confidence"));UpdateDestinationPreview();}
   }
  }
  private void SetConfidence(string confidence){
   var p=OfficePalette.Current();confidenceBadge.AccessibleName="Confiança "+confidence;confidenceBadge.Text=confidence=="alta"?"Alta":confidence=="média"?"Média":"Baixa";((ConfidenceIndicator)confidenceBadge).Level=confidence=="alta"?3:confidence=="média"?2:1;confidenceBadge.Invalidate();
   confidenceBadge.ForeColor=p.HighContrast?p.Text:confidence=="alta"?(p.Dark?Color.FromArgb(146,195,83):Color.FromArgb(16,108,16)):confidence=="média"?(p.Dark?Color.FromArgb(255,200,61):Color.FromArgb(138,87,0)):p.Muted;
   tips.SetToolTip(confidenceBadge,"Confiança "+confidence+" na sugestão. Avaliação por regras ou IA; não representa uma percentagem de certeza.");
  }
  private void UpdateDestinationPreview(){
   string path=Convert.ToString(folder.SelectedItem),name=newName.Text.Trim();if(String.IsNullOrEmpty(path)){destinationPreview.Text="A identificar a pasta…";operationPreview.Text="";return;}
   destinationPreview.Text=(path+(name.Length>0?"/"+name:"")).Replace("/","  ›  ");
   operationPreview.Text=(name.Length>0?"＋ Criar a subpasta «"+name+"»":"Pasta existente")+"  ·  "+messages.Count+(messages.Count==1?" email":" emails")+(markRead.Checked?"  ·  Marcar como lidos":"");
  }
  public static string S(Dictionary<string,object> d,string key){object value;return d.TryGetValue(key,out value)&&value!=null?Convert.ToString(value):"";}
  private async Task<Dictionary<string,object>> Post(string route,object data) {
   // WebClient consumes the Content-Type entry on every UploadString call.
   client.Headers[HttpRequestHeader.ContentType]="application/json";
   try {var text=await client.UploadStringTaskAsync(new Uri(Base+"/api/"+route),"POST",serializer.Serialize(data));return (Dictionary<string,object>)serializer.DeserializeObject(text);}
   catch(WebException e){if(e.Response!=null){using(var reader=new StreamReader(e.Response.GetResponseStream())){try{var d=(Dictionary<string,object>)serializer.DeserializeObject(reader.ReadToEnd());throw new InvalidOperationException(S(d,"error"));}catch(InvalidOperationException){throw;}catch{}}}throw new InvalidOperationException("Não foi possível comunicar com o serviço local de arquivo.");}
  }
  private async Task<Dictionary<string,object>> PostOperation(string route,object data,string operationId,Action<string,int,int> report){
   var request=Post(route,data);
   while(!request.IsCompleted){await Task.WhenAny(request,Task.Delay(300));if(request.IsCompleted)break;
    try{using(var statusClient=new LocalClient()){statusClient.Encoding=Encoding.UTF8;statusClient.Headers["Origin"]=Base;statusClient.Headers["X-Lib195-Token"]=client.Headers["X-Lib195-Token"];statusClient.Headers[HttpRequestHeader.ContentType]="application/json";var raw=await statusClient.UploadStringTaskAsync(new Uri(Base+"/api/operation-status"),"POST",serializer.Serialize(new {operationId=operationId}));var status=(Dictionary<string,object>)serializer.DeserializeObject(raw);int done=Convert.ToInt32(status["done"]),total=Convert.ToInt32(status["total"]);string phase=S(status,"phase");if(report!=null)report(phase,done,total);else{progress.Report(done,total);operationPreview.Text=(phase=="validating"?"A validar ":phase=="indexing"?"A ler pastas ":phase=="restoring"?"A repor ":"A mover ")+done+" de "+total;}}}catch{}
   }
   return await request;
  }
  private async Task LoadProposal(){
   if(loading||moving)return;loading=true;confirm.Enabled=false;refresh.Enabled=false;conversationButton.Enabled=false;info.Text="A ligar ao Outlook…";operationPreview.Text=info.Text;confidenceBadge.Text="";progress.Visible=true;progress.MarqueeAnimationSpeed=25;folder.Enabled=false;newName.Enabled=false;
   string notice="";
   try {
    client.Encoding=Encoding.UTF8;client.Headers.Clear();
    string page=await client.DownloadStringTaskAsync(new Uri(Base+"/taskpane.html"));
    var token=Regex.Match(page,"name=\"lib195-token\" content=\"([a-f0-9]{64})\"");if(!token.Success)throw new InvalidOperationException("Não foi possível validar o serviço local.");
    client.Headers["Origin"]=Base;client.Headers["X-Lib195-Token"]=token.Groups[1].Value;client.Headers[HttpRequestHeader.ContentType]="application/json";
    info.Text="A analisar os emails e a procurar a pasta sugerida…";operationPreview.Text="A procurar a pasta sugerida…";
    if(wholeConversation){
     Dictionary<string,object> nativeSnapshot=null;
     try{if(ConversationSnapshot!=null){operationPreview.Text="A recolher a conversa…";nativeSnapshot=ConversationSnapshot();nativeSnapshot["contextBody"]=body.Length>3500?body.Substring(0,3500):body;}proposal=await Post("analyze-conversation",new {nativeSnapshot=nativeSnapshot,account=account,internetMessageId=seedMid,subject=seedSubject,previousProposalId=proposal==null?null:S(proposal,"proposalId"),path=Convert.ToString(folder.SelectedItem),newName=newName.Text.Trim(),userChoice=manualChoice});}
     catch(InvalidOperationException e){if(messages.Count!=1||e.Message!="Não existem outros emails nesta conversa e nesta conta.")throw;wholeConversation=false;conversationButton.Visible=false;notice="Esta conversa só tem este email. Pode arquivá-lo individualmente.";}
     if(!wholeConversation)proposal=await Post("analyze",new {account=account,internetMessageId=seedMid,subject=seedSubject,mailData=new {senderEmail=seedSender,body=body,attachments=new string[0]}});
     if(wholeConversation){
     messages.Clear();foreach(Dictionary<string,object> m in (object[])proposal["messages"])messages.Add(m);
     list.Items.Clear();foreach(var m in messages.Take(2))list.Items.Add(S(m,"subject"));selectionSummary.Text=messages.Count+" emails da conversa"+(S(proposal,"visualSelectionSupported")=="False"?"":" · "+S(proposal,"visualSelected")+" selecionados no Outlook");conversationButton.Text="Atualizar conversa";}
    }
    else if(messages.Count>1)proposal=await Post("analyze-batch",new {account=account,messages=messages});
    else proposal=await Post("analyze",new {account=account,internetMessageId=S(messages[0],"internetMessageId"),subject=S(messages[0],"subject"),mailData=new {senderEmail=seedSender,body=body,attachments=new string[0]}});
    var suggestion=(Dictionary<string,object>)proposal["suggestion"];
    var paths=((object[])proposal["folders"]).Select(f=>S((Dictionary<string,object>)f,"path")).OrderBy(p=>p,StringComparer.CurrentCultureIgnoreCase).ToArray();
    folder.Items.Clear();folder.Items.AddRange(paths);folder.SelectedItem=S(suggestion,"path");newName.Text=S(suggestion,"newName");info.Text=(notice.Length>0?notice+Environment.NewLine:"")+S(suggestion,"reason")+Environment.NewLine+"Confiança: "+S(suggestion,"confidence");if(wholeConversation&&S(proposal,"visualSelectionSupported")=="False")info.Text+=Environment.NewLine+"O Outlook não permite destacar os restantes nesta vista. Todos os "+messages.Count+" emails acima estão incluídos no arquivo.";confirm.Text="Confirmar e mover"+(messages.Count>1?" "+messages.Count+" emails":"");SetConfidence(S(suggestion,"confidence"));UpdateDestinationPreview();confirm.Enabled=true;
   }catch(Exception e){proposal=null;info.Text=e.Message;operationPreview.Text="Não foi possível obter a sugestão.";}finally{loading=false;refresh.Enabled=true;conversationButton.Enabled=true;folder.Enabled=true;newName.Enabled=true;progress.MarqueeAnimationSpeed=0;progress.Visible=false;}
  }
  private async Task Reconsider(){
   if(loading||moving)return;if(proposal==null){await LoadProposal();return;}loading=true;confirm.Enabled=false;refresh.Enabled=false;conversationButton.Enabled=false;progress.Visible=true;progress.MarqueeAnimationSpeed=25;operationPreview.Text="A reanalisar com IA…";
   try{var result=await Post("reconsider",new {proposalId=S(proposal,"proposalId"),path=Convert.ToString(folder.SelectedItem),newName=newName.Text.Trim(),userChoice=manualChoice});var suggestion=(Dictionary<string,object>)result["suggestion"];proposal["proposalId"]=result["proposalId"];proposal["suggestion"]=suggestion;manualChoice=false;folder.SelectedItem=S(suggestion,"path");newName.Text=S(suggestion,"newName");info.Text=S(suggestion,"reason");SetConfidence(S(suggestion,"confidence"));UpdateDestinationPreview();ThemedPrompt.Show(this,info.Text,"Segunda análise",false);}
   catch(Exception e){UpdateDestinationPreview();ThemedPrompt.Show(this,e.Message,"Segunda análise não concluída",false);}
   finally{loading=false;confirm.Enabled=proposal!=null&&folder.SelectedItem!=null;refresh.Enabled=true;conversationButton.Enabled=true;progress.MarqueeAnimationSpeed=0;progress.Visible=false;}
  }
  private async Task ConfirmMove(){
   if(moving||proposal==null||folder.SelectedItem==null)return;
   string target=Convert.ToString(folder.SelectedItem),name=newName.Text.Trim();
   string question=(name.Length>0?"Criar «"+name+"» em «"+target+"» e mover ":"Mover ")+(messages.Count==1?"este email":"os "+messages.Count+" emails apresentados na lista")+(name.Length>0?" para lá?":" para «"+target+"»?");
   if(markRead.Checked)question+=Environment.NewLine+"Marcar também como lidos.";
   if(ThemedPrompt.Show(this,question,"Confirmar arquivo",true)!=DialogResult.Yes)return;
   bool closeAfterResult=false;
   moving=true;confirm.Enabled=false;refresh.Enabled=false;cancel.Enabled=false;folder.Enabled=false;newName.Enabled=false;markRead.Enabled=false;info.Text="A mover "+messages.Count+" email(s)…";operationPreview.Text=info.Text;
   try {
    string operationId=Guid.NewGuid().ToString();progress.Visible=true;progress.MarqueeAnimationSpeed=25;
    var result=await PostOperation("confirm",new {operationId=operationId,proposalId=S(proposal,"proposalId"),internetMessageId=messages.Count==1?S(messages[0],"internetMessageId"):null,confirmed=true,userChoice=manualChoice,markRead=markRead.Checked,path=target,newName=name},operationId,null);
    int readWarnings=result.ContainsKey("readWarnings")?Convert.ToInt32(result["readWarnings"]):0;
    string historyNotice=result.ContainsKey("historyWarning")?Environment.NewLine+"Aviso: o histórico não ficou completo. Verifique antes de repetir o movimento.":"";
    string readNotice=readWarnings>0?Environment.NewLine+readWarnings+" email(s) arquivados, mas não foi possível marcá-los como lidos.":markRead.Checked?Environment.NewLine+"Marcados como lidos.":"";
    if(result.ContainsKey("batch")){
     int moved=Convert.ToInt32(result["moved"]),failed=Convert.ToInt32(result["failed"]),skipped=Convert.ToInt32(result["skipped"]);
     string summary=moved+" de "+messages.Count+" emails movidos."+(skipped>0?" "+skipped+" já estavam na pasta.":"");
     if(failed>0){summary+="\n\nNão movidos:";foreach(Dictionary<string,object> r in (object[])result["results"])if(S(r,"status")=="failed")summary+="\n• "+S(r,"subject")+": "+S(r,"error");}
     info.Text=summary+readNotice+historyNotice;ThemedPrompt.Show(this,info.Text,"Resultado do arquivo",false);closeAfterResult=failed==0&&readWarnings==0&&!result.ContainsKey("historyWarning");
    }else{info.Text="Email arquivado em "+S(result,"path")+readNotice+historyNotice;ThemedPrompt.Show(this,info.Text,"Arquivo concluído",false);closeAfterResult=readWarnings==0&&!result.ContainsKey("historyWarning");}
    proposal=null;
   }catch(Exception e){proposal=null;info.Text=e.Message;ThemedPrompt.Show(this,e.Message,"Arquivo não concluído",false);}
   finally{progress.MarqueeAnimationSpeed=0;progress.Visible=false;moving=false;markRead.Enabled=true;cancel.Enabled=true;cancel.Text="Fechar";folder.Enabled=true;newName.Enabled=true;if(closeAfterResult)Close();}
  }
  protected override void Dispose(bool disposing){if(disposing){client.Dispose();tips.Dispose();}base.Dispose(disposing);}
 }
}








