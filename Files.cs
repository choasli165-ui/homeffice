using System;
using System.IO;
using System.Linq;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace Suye {
 internal sealed partial class MainForm {
    void Pick(string kind,string intent) {
      string[] groups=Patterns.Select(p=>String.Join(";",p.Split(' ').Select(ext=>"*."+ext))).ToArray();
      string filter="全部支持的文件|"+String.Join(";",groups);
      for(int i=0;i<Kinds.Length;i++)filter+="|"+Labels[i]+"|"+groups[i];
      filter+="|所有文件（自动识别）|*.*";
      using(var box=new OpenFileDialog{Filter=filter,FilterIndex=Array.IndexOf(Kinds,kind)+2,Multiselect=true,Title="选择本地文件",RestoreDirectory=true}){
        if(box.ShowDialog(this)==DialogResult.OK)foreach(string file in box.FileNames)Open(file,intent);
      }
    }
    static string Stamp(FileInfo info) {return info.LastWriteTimeUtc.Ticks.ToString()+"/"+info.Length;}
    void CheckFiles(){
      if(!ContainsFocus)return;
      foreach(Document d in docs.Values){
        if(d.Stale||d.Source.StartsWith(@"\\"))continue;
        try {
          var info=new FileInfo(d.Source);
          if(info.Exists && Stamp(info)!=d.Stamp) {
            d.Stale=true;Send(new{action="changed",id=d.Id});
          }
        }catch(IOException){}catch(UnauthorizedAccessException){}
      }
    }
    void Open(string path,string intent) {
      try {
        var f=new FileInfo(path);
        if(!f.Exists){Notify("找不到文件，可能已移动或删除。");return;}
        foreach(Document old in docs.Values)if(String.Equals(old.Source,f.FullName,StringComparison.OrdinalIgnoreCase)){
          Send(new{action="focus",id=old.Id,intent});return;
        }
        if(f.Length>536870912){Notify("单个文件大小不能超过 512 MB。");return;}
        string suffix=f.Extension.TrimStart('.').ToLowerInvariant();
        string detected=Detect.Identify(f.FullName);
        string ext=(detected==null||detected=="encrypted")?suffix:detected, type=Kind(ext);
        if(type==null){Notify("未能识别文件内容。请用原软件导出为 PDF 或标准文档格式。");return;}
        if(type=="text" && f.Length>8*1024*1024){Notify("文本大于 8 MB，请使用专门的文本编辑器。");return;}
        var d=new Document{Source=f.FullName,Type=type,Stamp=Stamp(f),Ext=ext,Resource=f.FullName};
        d.Dir=Path.Combine(session,d.Id.Substring(0,12));
        docs.Add(d.Id,d);
        Send(new{action="opened",id=d.Id,path=d.Source,name=f.Name,size=f.Length,ext,kind=type,intent,suffix});
        if(detected=="encrypted")Send(new{action="error",id=d.Id,message="此文件已加密，请使用编辑器输入密码，或通过原软件保存未加密副本。"});
        else Send(new{action="load",id=d.Id});
      }catch(Exception ex){Notify("打开失败，"+ex.Message);}
    }
    async void ConvertDocument(Document d,bool save) {
      if(d.Converting){Notify("文件正在转换，请稍候。");return;}
      d.Converting=true;
      if(save)Send(new{action="exporting",id=d.Id,busy=true});
      var token=d.Cancel.Token;
      try {
        if(d.Type!="word"&&d.Type!="sheet"&&d.Type!="slides")throw new InvalidOperationException("不支持此类型的转换。");
        if(Stamp(new FileInfo(d.Source))!=d.Stamp)throw new InvalidOperationException("源文件已更改，请刷新后再试。");
        string pdf=d.Printed;
        if(!File.Exists(pdf)) {
          await conversions.WaitAsync(token);
          try{
            pdf=await Task.Run(()=>LocalPreview(d,token),token);
          } finally { conversions.Release(); }
        }
        if(closing||token.IsCancellationRequested)return;
        d.Printed=pdf;
        if(save) {
          using(var source=File.OpenRead(pdf)){
            if(SavePdf(source,Path.GetFileNameWithoutExtension(d.Source)+".pdf",d.Source))Notify("PDF 已保存。");
          }
        }else {
          Send(new{action="layout",id=d.Id});
        }
      }catch(OperationCanceledException){}
      catch(Exception ex) {
        if(!token.IsCancellationRequested) {
          if(save)Notify(ex.Message);
          else Send(new{action="layoutError",id=d.Id,message=ex.Message});
        }
      }finally{
        d.Converting=false;
        if(save)Send(new{action="exporting",id=d.Id,busy=false});
        if(token.IsCancellationRequested)Clean(d.Dir);
      }
    }
    static void Clean(string dir) {
      try{ if(Directory.Exists(dir))Directory.Delete(dir,true); }catch(IOException){}catch(UnauthorizedAccessException){}
    }
    void Release(Document d) {
      d.Cancel.Cancel();docs.Remove(d.Id);if(!d.Converting)Clean(d.Dir);
    }
    protected override void OnFormClosing(FormClosingEventArgs e){
      if(!allowQuit&&ready&&e.CloseReason==CloseReason.UserClosing&&!closing) {
        e.Cancel=true;Send(new{action="beforeQuit"});return;
      }
      closing=true;timer.Stop();
      foreach(var d in docs.Values.ToList())Release(d);
      Clean(session);
      base.OnFormClosing(e);
    }
  }
}
