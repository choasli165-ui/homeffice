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
    void UpdateFileState(Document d) {
      var info=new FileInfo(d.Source);
      bool missing=!info.Exists;
      bool stale=missing || Stamp(info)!=d.Stamp;
      if(!stale && d.Stale && d.TextHash!=null)stale=ReadTextDigest(d.Source)!=d.TextHash;
      if(stale==d.Stale && missing==d.Missing)return;
      d.Stale=stale;
      d.Missing=missing;
      Send(new{action="changed",id=d.Id,missing,restored=!stale});
    }
    void CheckFiles(){
      if(!ContainsFocus)return;
      foreach(Document d in docs.Values){
        if(d.Source.StartsWith(@"\\") || EditorSaving(d))continue;
        try {
          UpdateFileState(d);
        }catch(IOException){}catch(UnauthorizedAccessException){}
      }
    }
    void Open(string path,string intent) {
      try {
        var f=new FileInfo(path);
        CheckEditorTarget(f.FullName);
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
        if(type=="text")d.TextHash=ReadTextDigest(f.FullName);
        d.Dir=Path.Combine(session,d.Id.Substring(0,12));
        docs.Add(d.Id,d);
        Send(new{action="opened",id=d.Id,path=d.Source,name=f.Name,size=f.Length,ext,kind=type,intent,suffix,locked=detected=="encrypted"});
        if(detected=="encrypted")Send(new{action="error",id=d.Id,message="此 Office 文档已加密。请用原软件输入密码，另存未加密的副本后再打开。"});
        else Send(new{action="load",id=d.Id});
      }catch(Exception ex){Notify("打开失败，"+ex.Message);}
    }
    static void CheckSource(Document d) {
      var info=new FileInfo(d.Source);
      if(!info.Exists)throw new InvalidOperationException("原文件已移动或删除，请重新打开。");
      if(Stamp(info)!=d.Stamp)throw new InvalidOperationException("源文件已更改，请刷新后再试。");
    }
    int pendingConversions;
    bool waitingForConversions;
    async void ConvertDocument(Document d,bool save) {
      if(d.Converting || EditorSaving(d) || editorLoading.Contains(d)){
        if(save)Notify("文件正在转换，请稍候。");
        else Send(new{action="layoutError",id=d.Id,message="文件正在转换，请稍候。"});
        return;
      }
      d.Converting=true;
      pendingConversions++;
      if(save)Send(new{action="exporting",id=d.Id,busy=true});
      var token=d.Cancel.Token;
      try {
        if(d.Type!="word"&&d.Type!="sheet"&&d.Type!="slides")throw new InvalidOperationException("不支持此类型的转换。");
        CheckSource(d);
        string pdf=d.Printed;
        if(!Conversion.ValidPdf(pdf)) {
          await conversions.WaitAsync(token);
          try{
            pdf=await Task.Run(()=>LocalPreview(d,token),token);
          } finally { conversions.Release(); }
        }
        if(closing||token.IsCancellationRequested)return;
        CheckSource(d);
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
        if(token.IsCancellationRequested){Clean(d.Dir);d.Cancel.Dispose();}
        pendingConversions--;
        FinishPendingClose();
      }
    }
    static void Clean(string dir) {
      try{ if(Directory.Exists(dir))Directory.Delete(dir,true); }catch(IOException){}catch(UnauthorizedAccessException){}
    }
    void Release(Document d) {
      docs.Remove(d.Id);
      CancelEditor(d.Id);
      editorSources.Remove(d);
      d.Cancel.Cancel();
      if(!d.Converting && !editorLoading.Contains(d)){Clean(d.Dir);d.Cancel.Dispose();}
    }
    void FinishPendingClose() {
      if(waitingForConversions && pendingConversions==0 && pendingEditorJobs==0 && !IsDisposed)
        BeginInvoke(new Action(Close));
    }
    protected override void OnFormClosing(FormClosingEventArgs e){
      if(!allowQuit&&ready&&e.CloseReason==CloseReason.UserClosing&&!closing) {
        e.Cancel=true;Send(new{action="beforeQuit"});return;
      }
      closing=true;timer.Stop();
      foreach(var d in docs.Values.ToList())Release(d);
      // Let cancelled workers finish releasing their private Office profiles
      // before the message loop exits. Include conversions from already closed tabs.
      foreach(string id in editorTransfers.Keys.ToArray())CancelEditor(id);
      if(!waitingForConversions && (pendingConversions!=0 || pendingEditorJobs!=0) &&
         e.CloseReason!=CloseReason.WindowsShutDown && e.CloseReason!=CloseReason.TaskManagerClosing){
        waitingForConversions=true;
        e.Cancel=true;
        // A stalled network read is not interruptible. Do not trap the user on exit.
        timer.Interval=3500;
        timer.Tick+=delegate{timer.Stop();Close();};
        timer.Start();
        return;
      }
      if(export!=null){export.Dispose();export=null;}
      Clean(session);
      base.OnFormClosing(e);
    }
  }
}
