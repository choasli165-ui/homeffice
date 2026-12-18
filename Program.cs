using System;
using System.IO;
using System.IO.Compression;
using System.Windows.Forms;
using System.Reflection;
using System.Runtime.InteropServices;

[assembly:AssemblyTitle("homeffice办公")]
[assembly:AssemblyDescription("homeffice办公 · 本地文档工作台")]
[assembly:AssemblyProduct("homeffice办公")]
[assembly:AssemblyVersion("2.0.0.0")]

namespace Suye {
  static class Program {
    // Keep the original profile and origin so upgrades retain local history and preferences.
    public static readonly string Root = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SuyeOffice");
    public static string Assets;
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)] static extern bool SetDllDirectory(string directory);

    [STAThread]
    static void Main(string[] args) {
      Application.EnableVisualStyles();
      Application.SetCompatibleTextRenderingDefault(false);
      try {
        Directory.CreateDirectory(Root);
        var app = Assembly.GetExecutingAssembly();
        Assets = Path.Combine(Root, "app-" + app.ManifestModule.ModuleVersionId.ToString("N"));
        if (!Directory.Exists(Assets)) {
          string staging = Assets + "-" + Guid.NewGuid().ToString("N");
          try {
            using(var stream=app.GetManifestResourceStream("bundle.zip"))
            using(var zip=new ZipArchive(stream)) zip.ExtractToDirectory(staging);
            try { Directory.Move(staging,Assets); }
            catch(IOException) { if(!Directory.Exists(Assets)) throw; }
          } finally { if (Directory.Exists(staging)) Directory.Delete(staging,true); }
        }
        SetDllDirectory(Assets);
        AppDomain.CurrentDomain.AssemblyResolve += delegate(object sender,ResolveEventArgs e) {
          string name = new AssemblyName(e.Name).Name;
          if (name=="Microsoft.Web.WebView2.Core" || name=="Microsoft.Web.WebView2.WinForms")
            return Assembly.LoadFrom(Path.Combine(Assets,name+".dll"));
          return null;
        };
        Start(args);
      } catch(Exception e) { MessageBox.Show("未能启动homeffice办公。\n"+e.GetBaseException().Message,"homeffice办公",MessageBoxButtons.OK,MessageBoxIcon.Warning); }
    }
    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
    static void Start(string[] args) { Application.Run(new MainForm(args)); }
  }
}
