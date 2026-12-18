using System;
using System.IO;
using System.Linq;
using System.Drawing;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using System.Diagnostics;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace Suye {
 internal sealed partial class MainForm : Form {
    const string Origin="https://suye.local/";
    static readonly string[] Labels={"PDF 文件","文字文档","电子表格","演示文稿","图片","文本和 Markdown"};
    static readonly string[] Kinds={"pdf","word","sheet","slides","image","text"};
    static readonly string[] Patterns={"pdf","doc docx docm dot dotx dotm odt ott rtf wps wpt","xlsx xls xlsm xlsb xlt xltx xltm ods ots csv tsv et ett","ppt pptx pptm pps ppsx ppsm pot potx potm odp otp dps dpt","png jpg jpeg bmp gif webp","txt log md markdown"};
    static string Kind(string ext) {
      for(int i=0;i<Kinds.Length;i++) if(Patterns[i].Split(' ').Contains(ext)) return Kinds[i];
      return null;
    }
    class Document {
      public string Id=Guid.NewGuid().ToString("N"),Source,Type,Dir,Resource,Stamp,Ext,Printed;
      public readonly CancellationTokenSource Cancel=new CancellationTokenSource();
      public string TextHash;
      public bool Converting,Stale,Missing;
    }
    readonly WebView2 view=new WebView2();
    readonly Dictionary<string,Document> docs=new Dictionary<string,Document>();
    readonly JavaScriptSerializer serializer=new JavaScriptSerializer{MaxJsonLength=67108864};
    readonly string session=Path.Combine(Path.GetTempPath(),"SuyeOffice",Guid.NewGuid().ToString("N"));
    readonly string[] arguments;
    readonly SemaphoreSlim conversions=new SemaphoreSlim(2);
    readonly System.Windows.Forms.Timer timer=new System.Windows.Forms.Timer{Interval=2400};
    FileStream export;
    int exportSize;
    FormWindowState previousState;
    Rectangle previousBounds;
    bool fullscreen;

    void SetFullscreen(bool value) {
      if(fullscreen==value)return;
      fullscreen=value;
      if(value){
        previousState=WindowState;
        previousBounds=WindowState==FormWindowState.Normal?Bounds:RestoreBounds;
        var screen=Screen.FromControl(this);
        WindowState=FormWindowState.Normal;
        FormBorderStyle=FormBorderStyle.None;
        Bounds=screen.Bounds;
      }else{
        FormBorderStyle=FormBorderStyle.Sizable;
        Bounds=previousBounds;
        WindowState=previousState;
      }
      view.Focus();
    }
    bool closing,ready,allowQuit;
    [System.Runtime.InteropServices.DllImport("dwmapi.dll")]
    static extern int DwmSetWindowAttribute(IntPtr window, int attribute, ref int value, int size);
    void SetTheme(bool dark) {
      int enabled=dark?1:0;
      DwmSetWindowAttribute(Handle,20,ref enabled,sizeof(int));
      BackColor=dark?Color.FromArgb(28,32,41):Color.White;
      view.DefaultBackgroundColor=BackColor;
    }
    CoreWebView2 Core { get{return view.CoreWebView2;} }

    public MainForm(string[] args) {
      arguments=args;
      Icon=Icon.ExtractAssociatedIcon(Application.ExecutablePath);
      Text="homeffice办公";
      StartPosition=FormStartPosition.CenterScreen;
      BackColor=Color.White;
      float scale;
      using(var g=CreateGraphics()) scale=Math.Max(1,g.DpiX/96f);
      Size bounds=Screen.FromControl(this).WorkingArea.Size;
      MinimumSize=new Size((int)(780*scale),(int)(550*scale));
      Size=new Size(Math.Min((int)(1180*scale),bounds.Width-32),Math.Min((int)(808*scale),bounds.Height-32));
      view.Dock=DockStyle.Fill;
      Controls.Add(view);
      timer.Tick+=delegate{ CheckFiles(); };
      Shown+=Init;
    }
    async void Init(object sender, EventArgs ev) {
      try {
        Directory.CreateDirectory(session);
        var env=await CoreWebView2Environment.CreateAsync(null,Path.Combine(Program.Root,"WebView"));
        if(closing)return;
        await view.EnsureCoreWebView2Async(env);
        if(closing)return;
        var s=Core.Settings;
        s.IsZoomControlEnabled=false; s.AreBrowserAcceleratorKeysEnabled=false;
        s.AreDefaultContextMenusEnabled=false; s.AreDevToolsEnabled=false;
        s.IsStatusBarEnabled=false; s.IsSwipeNavigationEnabled=false; s.IsPinchZoomEnabled=false;
        s.IsGeneralAutofillEnabled=false; s.IsPasswordAutosaveEnabled=false;
        Core.SetVirtualHostNameToFolderMapping("suye.local",Path.Combine(Program.Assets,"www"),CoreWebView2HostResourceAccessKind.Deny);
        // A separate origin isolates imported document HTML from the native shell.
        Core.SetVirtualHostNameToFolderMapping("homeffice-editor.invalid",Path.Combine(Program.Assets,"www"),CoreWebView2HostResourceAccessKind.DenyCors);
        Core.AddWebResourceRequestedFilter("https://suye-document.invalid/file/*",CoreWebView2WebResourceContext.All);
        Core.WebResourceRequested+=Serve;
        Core.NavigationStarting+=(a,e)=>{ e.Cancel=e.Uri!=Origin+"index.html"; };
        Core.NewWindowRequested+=(a,e)=>{e.Handled=true;};
        Core.PermissionRequested+=(a,e)=>{e.State=CoreWebView2PermissionState.Deny;};
        Core.DownloadStarting+=(a,e)=>{e.Cancel=true;};
        Core.WebMessageReceived+=Message;
        Core.Navigate(Origin+"index.html");
        view.Focus();
      } catch(Exception e) {
        if(!closing) {MessageBox.Show(this,"请检查 Microsoft Edge WebView2 运行时。\n"+e.GetBaseException().Message,"启动失败"); Close();}
      }
    }
    void Send(object payload) { if(!closing && ready) Core.PostWebMessageAsJson(serializer.Serialize(payload)); }
    void Notify(string message) { Send(new {action="toast",message}); }
    void Serve(object sender,CoreWebView2WebResourceRequestedEventArgs e) {
      Document d;
      string key=new Uri(e.Request.Uri).AbsolutePath.Substring(6);
      bool layout=key.EndsWith("-layout",StringComparison.Ordinal);
      bool editing=key.EndsWith("-edit",StringComparison.Ordinal);
      if(layout)key=key.Substring(0,key.Length-7);
      if(editing)key=key.Substring(0,key.Length-5);
      if(docs.TryGetValue(key,out d) && d.Resource!=null && e.Request.Method=="GET") {
        try {
          var stream=new FileStream(editing?EditorSnapshot(d):layout?d.Printed:d.Resource,FileMode.Open,FileAccess.Read,FileShare.ReadWrite | FileShare.Delete);
          e.Response=Core.Environment.CreateWebResourceResponse(stream,200,"OK","Access-Control-Allow-Origin: https://suye.local\r\nCache-Control: no-store\r\nContent-Type: application/octet-stream\r\nX-Content-Type-Options: nosniff\r\nContent-Length: "+stream.Length);
          return;
        } catch(IOException){} catch(UnauthorizedAccessException){} catch(ArgumentException){}
      }
      e.Response=Core.Environment.CreateWebResourceResponse(null,404,"Not found","");
    }
    static string Get(Dictionary<string,object> data,string key) {
      object value;return data.TryGetValue(key,out value) && value!=null?value.ToString():"";
    }
    void Message(object sender,CoreWebView2WebMessageReceivedEventArgs e) {
      if(closing||e.Source!=Origin+"index.html")return;
      Dictionary<string,object> data;
      try { data=serializer.Deserialize<Dictionary<string,object>>(e.WebMessageAsJson); }
      catch(Exception) { Notify("应用未能读取操作请求，请重试。");return; }
      if(data==null)return;
      string cmd=Get(data,"cmd"),id=Get(data,"id"),arg=Get(data,"arg");
      var dropped=cmd=="drop"?e.AdditionalObjects.OfType<CoreWebView2File>().Select(f=>f.Path).ToArray():null;
      BeginInvoke(new Action(delegate {
        if(closing)return;
        Document d;docs.TryGetValue(id,out d);
        try {
          switch(cmd) {
            case "ready":
              if(ready)return;
              ready=true; timer.Start();
              Send(new{action="ready",office=Conversion.IsAvailable});
              foreach(string path in arguments)Open(path,"");break;
            case "title": Text=(arg.Length>0?Path.GetFileName(arg)+"  —  ":"")+"homeffice办公";break;
            case "theme": SetTheme(arg=="dark"); break;
            case "fullscreen": SetFullscreen(arg=="on");break;
            case "template": CreateFromTemplate(arg);break;
            case "open": Pick(arg,Get(data,"intent"));break;
            case "drop": foreach(var path in dropped)Open(path,"");break;
            case "recent": Open(arg,Get(data,"intent"));break;
            case "close": if(d!=null)Release(d);else CancelEditor(id);break;
            case "beginEdit": case "editorStart": case "editorChunk": case "editorEnd": case "editorCancel":
              EditorCommand(cmd,id,arg,data);break;
            case "alternate": if(d!=null)OtherApplication(d);break;
            case "correct": if(d!=null)CorrectExtension(d);break;
            case "layout": if(d!=null)ConvertDocument(d,false);break;
            case "folder": if(d!=null&&File.Exists(d.Source)) Process.Start("explorer.exe","/select,\""+d.Source+"\"");else Notify("找不到原文件。");break;
            case "export": if(d!=null)ConvertDocument(d,true);break;
            case "cancelPdf":
              if(export!=null)export.Dispose();
              export=null;break;
            case "startPdf":
              if(export!=null)export.Dispose();
              export=null;
              if(!Int32.TryParse(arg,out exportSize) || exportSize<1 || exportSize>536870912)
                  throw new InvalidOperationException("生成的 PDF 大小无效或超过 512 MB。");
              export=new FileStream(Path.Combine(session,Guid.NewGuid().ToString("N")+".pdf"),
                  FileMode.CreateNew,FileAccess.ReadWrite,FileShare.None,65536,FileOptions.DeleteOnClose);
              Send(new{action="pdfReady",offset=0});break;
            case "chunk": if(export!=null) {
                byte[] b=Convert.FromBase64String(arg);
                if(b.Length==0 || b.Length>393216 || export.Length+b.Length>exportSize)
                  throw new InvalidOperationException("PDF 数据分块异常，请重试。");
                export.Write(b,0,b.Length);
                Send(new{action="pdfReady",offset=export.Length});
              }break;
            case "endPdf":
              if(export!=null) {
                using(var buffer=export) {
                  export=null;buffer.Position=0;
                  if(buffer.Length!=exportSize)throw new InvalidOperationException("PDF 数据不完整，请重试。");
                  bool saved=SavePdf(buffer,arg,d==null?null:d.Source);
                  Send(new{action="pdfSaved",saved});
                }
              }break;
            case "textSave": SaveText(d,arg,Get(data,"text"),Get(data,"key"));break;
            case "quit": allowQuit=true; Close();break;
          }
        } catch(Exception ex) {
          if(cmd=="textSave") Send(new{action="textSaved",key=Get(data,"key"),saved=false});
          if(cmd=="startPdf"||cmd=="endPdf"||cmd=="chunk") {if(export!=null) export.Dispose();export=null;Send(new{action="pdfSaved",saved=false});}
          Notify("操作失败，"+ex.Message);
        }
      }));
    }
  }
}
