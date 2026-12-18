using System;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using Microsoft.Win32;

namespace Suye
{
    internal static class Conversion
    {
        public static bool IsAvailable { get { return FindOffice() != null; } }

        public static string FindOffice()
        {
            foreach (string name in new[] { "ProgramW6432", "ProgramFiles", "ProgramFiles(x86)" })
            {
                string folder = Environment.GetEnvironmentVariable(name);
                if (String.IsNullOrWhiteSpace(folder)) continue;
                string path = Path.Combine(folder, @"LibreOffice\program\soffice.exe");
                if (File.Exists(path)) return path;
            }
            try
            {
                string path = Registry.GetValue(
                    @"HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\soffice.exe",
                    "", null) as string;
                if (File.Exists(path)) return path;
            }
            catch (System.Security.SecurityException) { }
            catch (UnauthorizedAccessException) { }
            return null;
        }

        // A private profile avoids desktop sessions and the startup DNS lookups
        // of the crash reporter. Don't compile an OpenCL cache on every preview.
        const string Profile = @"<?xml version=""1.0"" encoding=""UTF-8""?>
<oor:items xmlns:oor=""http://openoffice.org/2001/registry"" xmlns:xs=""http://www.w3.org/2001/XMLSchema"" xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"">
<item oor:path=""/org.openoffice.Office.Common/Misc""><prop oor:name=""UseOpenCL"" oor:op=""fuse""><value>false</value></prop></item>
<item oor:path=""/org.openoffice.Office.Common/Misc""><prop oor:name=""CrashReport"" oor:op=""fuse""><value>false</value></prop></item>
<item oor:path=""/org.openoffice.Office.Common/Security/Scripting"">
 <prop oor:name=""DisableMacrosExecution"" oor:op=""fuse""><value>true</value></prop>
 <prop oor:name=""MacroSecurityLevel"" oor:op=""fuse""><value>3</value></prop>
 <prop oor:name=""BlockUntrustedRefererLinks"" oor:op=""fuse""><value>true</value></prop>
 <prop oor:name=""DisableActiveContent"" oor:op=""fuse""><value>true</value></prop>
</item>
<item oor:path=""/org.openoffice.Office.Writer/Content/Update""><prop oor:name=""Link"" oor:op=""fuse""><value>2</value></prop></item>
<item oor:path=""/org.openoffice.Office.Calc/Content/Update""><prop oor:name=""Link"" oor:op=""fuse""><value>1</value></prop></item>
<item oor:path=""/org.openoffice.Office.Jobs/Jobs/org.openoffice.Office.Jobs:Job['UpdateCheck']/Arguments"">
 <prop oor:name=""AutoCheckEnabled"" oor:type=""xs:boolean"" oor:op=""fuse""><value>false</value></prop>
</item>
</oor:items>";

        public static string ConvertToPdf(string source, string outputDirectory, CancellationToken cancellation,
                                          string actualExtension = null, Func<string, string> reusePreview = null)
        {
            return ConvertLocal(source,outputDirectory,cancellation,actualExtension,reusePreview,"pdf");
        }

        internal static string ConvertForEditor(string source,string directory,string ext,string target,CancellationToken token)
        {
            if (target!="docx" && target!="xlsx" && target!="pptx")
                throw new InvalidOperationException("不支持的兼容转换目标。");
            return ConvertLocal(source,directory,token,"."+ext,null,target);
        }

        static string ConvertLocal(string source,string outputDirectory,CancellationToken cancellation,
                                   string actualExtension,Func<string,string> reusePreview,string target)
        {
            cancellation.ThrowIfCancellationRequested();
            string exe = FindOffice();
            if (exe == null)
                throw new InvalidOperationException("需要本机的 LibreOffice 才能预览此格式。请安装 LibreOffice 后重试。");

            string ext = actualExtension ?? Path.GetExtension(source).ToLowerInvariant();
            if (ext.Length < 2 || ext.Length > 6 || ext.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
                throw new InvalidDataException("无法识别文件格式。");

            string root = Path.GetFullPath(outputDirectory);
            string scratch = Path.Combine(root, "lo-" + Guid.NewGuid().ToString("N").Substring(0, 12));
            // LO expands the profile by more than 120 characters for its own files.
            // Keep the document inside the caller's directory even for long paths.
            string profile = scratch.Length < 119 ? Path.Combine(scratch, "p")
                : Path.Combine(Path.GetTempPath(), "SuyeOffice", "lo-" + Guid.NewGuid().ToString("N"));
            string copy = Path.Combine(scratch, "document" + ext);
            string generated = Path.Combine(scratch, "document."+target);
            string result = Path.Combine(root, target=="pdf" ? "preview.pdf" : "editable."+target);
            try
            {
                Directory.CreateDirectory(scratch);
                // A snapshot prevents lock files beside the original. Its fixed name
                // also avoids passing arbitrary punctuation to the LO command parser.
                string digest = CopyDocument(source, copy, ext, cancellation);
                cancellation.ThrowIfCancellationRequested();
                if (reusePreview != null)
                {
                    string cached = reusePreview(digest);
                    if (cached != null) return cached;
                }
                Directory.CreateDirectory(Path.Combine(profile, "user"));
                File.WriteAllText(Path.Combine(profile, "user", "registrymodifications.xcu"),
                                  Profile, new UTF8Encoding(false));
                cancellation.ThrowIfCancellationRequested();
                string args = "\"-env:UserInstallation=" + new Uri(profile).AbsoluteUri +
                    "\" -env:CrashDumpEnable=false --headless --nologo --nodefault --norestore --nofirststartwizard" +
                    " --convert-to " + target + " --outdir \"" + scratch + "\" \"" + copy + "\"";
                int exitCode = Run(exe, args, cancellation);
                cancellation.ThrowIfCancellationRequested();
                if (exitCode != 0 || !File.Exists(generated) ||
                    (target=="pdf" ? !ValidPdf(generated) : Detect.Identify(generated)!=target))
                    throw new InvalidDataException("未能生成预览。请检查文件是否已加密、损坏，或与扩展名不符。");
                File.Move(generated, result);
                return result;
            }
            finally
            {
                // The owner also cleans its private output directory on tab close.
                Clean(profile);
                Clean(scratch);
            }
        }

        static void Clean(string directory)
        {
            try { Directory.Delete(directory, true); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        // Hash the exact bytes sent to LibreOffice, in one pass. Release the source
        // before starting the converter so a long layout never blocks normal edits.
        static string CopyDocument(string source, string copy, string ext, CancellationToken cancellation)
        {
            using (FileStream input = new FileStream(source, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (FileStream output = new FileStream(copy, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            using (var sha = SHA256.Create())
            {
                if (input.Length > 536870912) throw new InvalidDataException("单个文件大小不能超过 512 MB。");
                byte[] buf = new byte[131072];
                int count = input.Read(buf, 0, buf.Length);
                if (count == 0) throw new InvalidDataException("这个文件是空的，无法预览。");
                switch (ext)
                {
                    case ".docx": case ".docm": case ".xlsx": case ".xlsm":
                    case ".pptx": case ".pptm": case ".odt": case ".ods": case ".odp":
                        if (count >= 4 && buf[0] == 0xd0 && buf[1] == 0xcf && buf[2] == 0x11 && buf[3] == 0xe0)
                            throw new InvalidDataException("此文档可能已加密或格式不符。请先另存为未加密的文档再打开。");
                        if (count < 4 || buf[0] != 'P' || buf[1] != 'K' || buf[2] != 3 || buf[3] != 4)
                            throw new InvalidDataException("文档格式与扩展名不符，或文件已损坏。");
                        break;
                }
                do
                {
                    cancellation.ThrowIfCancellationRequested();
                    output.Write(buf, 0, count);
                    sha.TransformBlock(buf, 0, count, buf, 0);
                } while ((count = input.Read(buf, 0, buf.Length)) != 0);
                sha.TransformFinalBlock(buf, 0, 0);
                return BitConverter.ToString(sha.Hash).Replace("-", "").ToLowerInvariant();
            }
        }

        internal static bool ValidPdf(string path)
        {
            if (!File.Exists(path)) return false;
            using (var file = File.OpenRead(path))
                return file.Length > 8 && file.ReadByte() == '%' && file.ReadByte() == 'P' &&
                       file.ReadByte() == 'D' && file.ReadByte() == 'F' && file.ReadByte() == '-';
        }

        // soffice launches soffice.bin. Assign the suspended launcher to a private
        // Windows job before resuming it so cancel, timeout and app exit can only
        // kill this conversion's process tree (and cannot orphan soffice.bin).
        static int Run(string exe, string args, CancellationToken cancellation)
        {
            const uint CreateSuspended = 4, CreateNoWindow = 0x08000000;
            const uint KillOnJobClose = 0x2000, WaitTimeout = 258;
            const int ExtendedLimitInformation = 9;
            var info = new StartupInfo { cb = Marshal.SizeOf(typeof(StartupInfo)) };
            var process = new ProcessInfo();
            var limits = new JobLimits { LimitFlags = KillOnJobClose };
            IntPtr job = CreateJobObject(IntPtr.Zero, null);
            if (job == IntPtr.Zero) throw new Win32Exception();
            try
            {
                if (!SetInformationJobObject(job, ExtendedLimitInformation, ref limits, Marshal.SizeOf(limits)))
                    throw new Win32Exception();
                var command = new StringBuilder("\"" + exe + "\" " + args);
                if (!CreateProcess(exe, command, IntPtr.Zero, IntPtr.Zero, false, CreateSuspended | CreateNoWindow,
                                   IntPtr.Zero, Path.GetDirectoryName(exe), ref info, out process))
                    throw new Win32Exception();
                if (!AssignProcessToJobObject(job, process.Handle))
                {
                    var failure = new Win32Exception();
                    TerminateProcess(process.Handle, 1);
                    throw failure;
                }
                cancellation.ThrowIfCancellationRequested();
                if (ResumeThread(process.Thread) == UInt32.MaxValue) throw new Win32Exception();
                var elapsed = Stopwatch.StartNew();
                for (;;)
                {
                    uint wait = WaitForSingleObject(process.Handle, 80);
                    if (wait == 0) break;
                    if (wait != WaitTimeout) throw new Win32Exception();
                    cancellation.ThrowIfCancellationRequested();
                    if (elapsed.Elapsed.TotalMinutes > 3)
                        throw new TimeoutException("生成预览超过 3 分钟，已停止。请检查文件大小或稍后重试。");
                }
                int code;
                if (!GetExitCodeProcess(process.Handle, out code)) throw new Win32Exception();
                return code;
            }
            finally
            {
                CloseHandle(job);
                if (process.Thread != IntPtr.Zero) CloseHandle(process.Thread);
                if (process.Handle != IntPtr.Zero)
                {
                    WaitForSingleObject(process.Handle, 2000);
                    CloseHandle(process.Handle);
                }
            }
        }

        [StructLayout(LayoutKind.Sequential)]
        struct StartupInfo
        {
            public int cb;
            public IntPtr Reserved, Desktop, Title;
            public uint X, Y, Width, Height, XChars, YChars, Fill, Flags;
            public ushort Show, ReservedSize;
            public IntPtr Reserved2, Input, Output, Error;
        }
        [StructLayout(LayoutKind.Sequential)]
        struct ProcessInfo { public IntPtr Handle, Thread; public uint ProcessId, ThreadId; }
        [StructLayout(LayoutKind.Sequential)]
        struct JobLimits
        {
            public long ProcessTime, JobTime;
            public uint LimitFlags;
            public UIntPtr MinWorkingSet, MaxWorkingSet;
            public uint ActiveProcesses;
            public UIntPtr Affinity;
            public uint Priority, Scheduling;
            public ulong ReadOps, WriteOps, OtherOps, ReadBytes, WriteBytes, OtherBytes;
            public UIntPtr ProcessMemory, JobMemory, PeakProcessMemory, PeakJobMemory;
        }

        const string Kernel = "kernel32.dll";
        [DllImport(Kernel, CharSet = CharSet.Unicode, SetLastError = true)]
        static extern bool CreateProcess(string exe, StringBuilder args, IntPtr sa, IntPtr ta, bool inherit,
            uint flags, IntPtr env, string cwd, ref StartupInfo startup, out ProcessInfo process);
        [DllImport(Kernel, CharSet = CharSet.Unicode, SetLastError = true)]
        static extern IntPtr CreateJobObject(IntPtr attributes, string name);
        [DllImport(Kernel, SetLastError = true)]
        static extern bool SetInformationJobObject(IntPtr job, int type, ref JobLimits limits, int length);
        [DllImport(Kernel, SetLastError = true)]
        static extern bool AssignProcessToJobObject(IntPtr job, IntPtr process);
        [DllImport(Kernel, SetLastError = true)]
        static extern uint ResumeThread(IntPtr thread);
        [DllImport(Kernel, SetLastError = true)]
        static extern uint WaitForSingleObject(IntPtr handle, uint timeout);
        [DllImport(Kernel, SetLastError = true)]
        static extern bool GetExitCodeProcess(IntPtr process, out int code);
        [DllImport(Kernel)] static extern bool TerminateProcess(IntPtr process, uint code);
        [DllImport(Kernel)] static extern bool CloseHandle(IntPtr handle);
    }
}
