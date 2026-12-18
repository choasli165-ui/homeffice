using System;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using System.Threading;
using System.Security.Cryptography;
using System.Runtime.InteropServices;

namespace Suye {
 internal sealed partial class MainForm {
    // PDFs are immutable for this session. Keep the cache local and bounded.
    readonly object cacheLock=new object();
    string LocalPreview(Document d, CancellationToken token) {
      string hash;
      using(var src=new FileStream(d.Source,FileMode.Open,FileAccess.Read,FileShare.Read))
      using(var sha=SHA256.Create()) {
        byte[] b=new byte[131072];int n;
        while((n=src.Read(b,0,b.Length))>0) {
          token.ThrowIfCancellationRequested();
          sha.TransformBlock(b,0,n,b,0);
        }
        sha.TransformFinalBlock(b,0,0);
        hash=BitConverter.ToString(sha.Hash).Replace("-","").ToLowerInvariant()+"."+d.Ext+".pdf";
        string cached=Path.Combine(session,hash);
        string target=Path.Combine(d.Dir,"layout.pdf");
        Directory.CreateDirectory(d.Dir);
        if(File.Exists(target))File.Delete(target);
        lock(cacheLock) {
          if(File.Exists(cached)) {
            File.Copy(cached,target);File.SetLastWriteTimeUtc(cached,DateTime.UtcNow);
            return target;
          }
        }
        string pdf=Conversion.ConvertToPdf(d.Source,d.Dir,token,"."+d.Ext);
        File.Move(pdf,target);
        token.ThrowIfCancellationRequested();
        try {
          lock(cacheLock) {
            if(!File.Exists(cached)&&new FileInfo(target).Length<=67108864) {
              File.Copy(target,cached);
              long bytes=0;int count=0;
              foreach(var entry in new DirectoryInfo(session).GetFiles("*.pdf").OrderByDescending(f=>f.LastWriteTimeUtc)) {
                bytes+=entry.Length;count++;
                if(count>12||bytes>134217728)entry.Delete();
              }
            }
          }
        }catch(IOException){}catch(UnauthorizedAccessException){}
        return target;
      }
    }
    [StructLayout(LayoutKind.Sequential,CharSet=CharSet.Unicode)]
    struct OpenAsInfo {public string Path; public string Class; public uint Flags;}
    [DllImport("shell32.dll",CharSet=CharSet.Unicode,ExactSpelling=true)]
    static extern int SHOpenWithDialog(IntPtr hwnd,ref OpenAsInfo info);
    void OtherApplication(Document d) {
      string original=Path.GetExtension(d.Source).TrimStart('.').ToLowerInvariant();
      if(Kind(original)==null || !File.Exists(d.Source)) {Notify("请先保存扩展名正确的副本。");return;}
      var options=new OpenAsInfo{Path=d.Source,Flags=4};
      SHOpenWithDialog(Handle,ref options);
    }
    void CorrectExtension(Document d) {
      if(Kind(d.Ext)==null)return;
      using(var dialog=new SaveFileDialog{Title="保留原件，另存匹配格式的副本",Filter=d.Ext.ToUpperInvariant()+" 文件|*."+d.Ext,DefaultExt=d.Ext,FileName=Path.ChangeExtension(Path.GetFileName(d.Source),d.Ext),RestoreDirectory=true,InitialDirectory=Path.GetDirectoryName(d.Source)}) {
        if(dialog.ShowDialog(this)!=DialogResult.OK)return;
        if(SameDocumentPath(dialog.FileName,d.Source)||!String.Equals(Path.GetExtension(dialog.FileName),"."+d.Ext,StringComparison.OrdinalIgnoreCase))throw new IOException("请使用正确的扩展名及新的文件名。");
        if(Stamp(new FileInfo(d.Source))!=d.Stamp)throw new IOException("源文件已更新，请刷新后再试。");
        using(var stream=File.OpenRead(d.Source))SaveAtomically(dialog.FileName,stream,null);
        Open(dialog.FileName,"");
      }
    }
 }
}
