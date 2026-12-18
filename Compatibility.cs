using System;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using System.Threading;
using System.Runtime.InteropServices;

namespace Suye {
 internal sealed partial class MainForm {
    // PDFs are immutable for this session. Keep the cache local and bounded.
    readonly object cacheLock=new object();
    string LocalPreview(Document d, CancellationToken token) {
      token.ThrowIfCancellationRequested();
      CheckSource(d);
      // Export streams are independent of this cache and may still be writing.
      string cacheDir=Path.Combine(session,"cache");
      string cached=null;
      string target=Path.Combine(d.Dir,"preview.pdf");
      Directory.CreateDirectory(d.Dir);
      if(File.Exists(target))File.Delete(target);
      string pdf=Conversion.ConvertToPdf(d.Source,d.Dir,token,"."+d.Ext,digest=>{
        cached=Path.Combine(cacheDir,digest+"."+d.Ext+".pdf");
        lock(cacheLock) {
          token.ThrowIfCancellationRequested();
          try {
            if(Conversion.ValidPdf(cached)) {
              File.SetLastWriteTimeUtc(cached,DateTime.UtcNow);
              File.Copy(cached,target);
              return target;
            }
            if(File.Exists(cached))File.Delete(cached);
          }catch(IOException){}catch(UnauthorizedAccessException){}
          // A failed copy must not prevent a fresh conversion.
          if(File.Exists(target))File.Delete(target);
          return null;
        }
      });
      token.ThrowIfCancellationRequested();
      try {
        lock(cacheLock) {
          if(!File.Exists(cached)&&new FileInfo(pdf).Length<=67108864) {
            // Publish a cache entry only after all bytes are on disk.
            Directory.CreateDirectory(cacheDir);
            using(var input=File.OpenRead(pdf))SaveAtomically(cached,input,null);
            long bytes=0;int count=0;
            foreach(var entry in new DirectoryInfo(cacheDir).GetFiles("*.pdf").OrderByDescending(f=>f.LastWriteTimeUtc)) {
              bytes+=entry.Length;count++;
              if(count>12||bytes>134217728)entry.Delete();
            }
          }
        }
      }catch(IOException){}catch(UnauthorizedAccessException){}
      return pdf;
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
        CheckDestination(dialog.FileName,null);
        using(var stream=File.OpenRead(d.Source)){
          CheckSource(d);
          SaveAtomically(dialog.FileName,stream,null);
        }
        Open(dialog.FileName,"");
      }
    }
 }
}
