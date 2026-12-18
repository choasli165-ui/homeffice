using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Collections.Generic;
using System.Windows.Forms;

namespace Suye
{
    internal sealed partial class MainForm
    {
        static int checks;

        static void Check(bool condition, string name)
        {
            if (!condition) throw new Exception("FAIL: " + name);
            Console.WriteLine("PASS: " + name);
            checks++;
        }

        static void Reject<T>(Action operation, string name) where T : Exception
        {
            try { operation(); }
            catch (T) { Check(true, name); return; }
            throw new Exception("Unexpected success: " + name);
        }

        sealed class ExternalEdit : MemoryStream
        {
            readonly string path;
            public ExternalEdit(string path) : base(new byte[] { 1, 2, 3 }) { this.path = path; }
            public override int Read(byte[] buffer, int offset, int count)
            {
                if (Position == 0) File.WriteAllText(path, "created elsewhere");
                return base.Read(buffer, offset, count);
            }
        }

        void TestText(string root)
        {
            string path = Path.Combine(root, "有空格 1.md");
            File.WriteAllText(path, "one", new UTF8Encoding(true));
            Open(path, "");
            var doc = docs.Values.Single();
            SaveText(doc, "", "two", doc.Id);
            SaveText(doc, "", "three", doc.Id);
            Check(HasUtf8Bom(path) && File.ReadAllText(path) == "three", "repeat save preserves UTF-8 BOM");
            DateTime time = File.GetLastWriteTimeUtc(path);
            File.WriteAllText(path, "other", new UTF8Encoding(true));
            File.SetLastWriteTimeUtc(path, time);
            Check(Stamp(new FileInfo(path)) == doc.Stamp, "simulate matching metadata");
            Reject<InvalidOperationException>(() => SaveText(doc, "", "overwrite", doc.Id), "same-size external edit");
            Check(File.ReadAllText(path) == "other", "external edit survives");
            Check(!Directory.EnumerateFiles(root, "*.tmp").Any(), "failed save removes staging file");
            Release(doc);

            Open(path, "");
            doc = docs.Values.Single();
            File.Move(path, path + ".old");
            UpdateFileState(doc);
            Check(doc.Stale && doc.Missing, "moved file detected");
            Reject<InvalidOperationException>(() => SaveText(doc, "", "lost", doc.Id), "missing file is not recreated");
            File.Move(path + ".old", path);
            UpdateFileState(doc);
            Check(!doc.Stale && !doc.Missing, "restored file detected");
            string second = Path.Combine(root, "second.txt");
            File.WriteAllText(second, "two", new UTF8Encoding(false));
            Open(second, "");
            Reject<InvalidOperationException>(() => CheckDestination(second.ToUpperInvariant(), doc), "another open tab");
            var other = docs.Values.Single(x => x != doc);
            SaveText(other, "", "edited", other.Id);
            Check(!HasUtf8Bom(second) && File.ReadAllText(second) == "edited", "UTF-8 without BOM");
            Reject<EncoderFallbackException>(() => SaveText(other, "", "\ud800", other.Id), "invalid Unicode");
            using (var locked = File.OpenRead(second))
                Reject<IOException>(() => SaveText(other, "", "collision", other.Id), "file locked by reader");
            Check(File.ReadAllText(second) == "edited" && !Directory.EnumerateFiles(root, "*.tmp").Any(),
                  "locked file remains intact");
            string alt = Path.Combine(root, "other.txt");
            using (var stream = new ExternalEdit(alt))
                Reject<IOException>(() => SaveAtomically(alt, stream, null), "new file appeared during save");
            Check(File.ReadAllText(alt) == "created elsewhere", "new file preserved");
            File.WriteAllText(alt, "target");
            using (var stream = new ExternalEdit(alt))
                Reject<InvalidOperationException>(() => SaveAtomically(alt, stream, null), "destination changed during save");
            Release(doc);
            Release(other);
        }

        static void WaitFor(Func<bool> complete)
        {
            var sw = Stopwatch.StartNew();
            while (!complete() && sw.ElapsedMilliseconds < 60000)
            {
                Application.DoEvents();
                Thread.Sleep(5);
            }
            if (!complete()) throw new TimeoutException();
        }

        static void WaitFor(Task task)
        {
            WaitFor(() => task.IsCompleted);
            task.GetAwaiter().GetResult();
        }

        // Valid blank page with a padded content stream that spans three messages.
        static byte[] LargePdf()
        {
            string[] objects = {
                "<< /Type /Catalog /Pages 2 0 R >>",
                "<< /Type /Pages /Count 1 /Kids [ 3 0 R ] >>",
                "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << >> /Contents 4 0 R >>",
                "<< /Length 900000 >>\nstream\n" + new string(' ',900000) + "\nendstream"
            };
            var pdf = new StringBuilder("%PDF-1.7\n");
            var xref = new StringBuilder("xref\n0 5\n0000000000 65535 f \n");
            for (int i=0; i<objects.Length; i++)
            {
                xref.Append(pdf.Length.ToString("D10")).Append(" 00000 n \n");
                pdf.Append(i+1).Append(" 0 obj\n").Append(objects[i]).Append("\nendobj\n");
            }
            int offset = pdf.Length;
            pdf.Append(xref).Append("trailer\n<< /Size 5 /Root 1 0 R >>\nstartxref\n").Append(offset).Append("\n%%EOF\n");
            return Encoding.ASCII.GetBytes(pdf.ToString());
        }

        EditorTransfer Stage(string id, string name, string mode, byte[] bytes)
        {
            var job = StartEditorSave(id, Guid.NewGuid().ToString("N"), name, mode, bytes.Length.ToString());
            for (int n = 0; n < bytes.Length; n += 393216)
                AppendEditorChunk(job, n.ToString(), Convert.ToBase64String(bytes, n, Math.Min(393216, bytes.Length-n)));
            ValidateEditorOutput(job);
            return job;
        }

        void TestEditor(string root)
        {
            var targets = new[] {"会议纪要.docx", "收支预算.xlsx", "项目汇报.pptx", "简报.pdf"};
            foreach (var name in targets)
            {
                string ext = Path.GetExtension(name).TrimStart('.');
                string copy = Path.Combine(root, name);
                byte[] bytes = ext == "pdf"
                    ? LargePdf()
                    : File.ReadAllBytes(Path.Combine("templates",name));
                string id = "draft_" + ext;
                var job = Stage(id, name, "save", bytes);
                WaitFor(CommitEditorSave(job, copy));
                CancelEditor(id);
                var d = docs[id];
                Check(d.Type == Kind(ext) && d.Ext == ext && d.Source == copy &&
                      File.ReadAllBytes(copy).SequenceEqual(bytes), ext + " new tab becomes a saved file");
                WaitFor(BeginEditing(id, ""));
                Check(EditorSnapshot(d) != copy && File.ReadAllBytes(EditorSnapshot(d)).SequenceEqual(bytes),
                      ext + " snapshot readback");
                job = Stage(id, name, "save", bytes);
                Check(CanOverwrite(job), ext + " repeat save binds to new file");
                WaitFor(CommitEditorSave(job, copy));
                CancelEditor(id);
                DateTime time = File.GetLastWriteTimeUtc(copy);
                byte[] modified = bytes.ToArray();
                modified[10] ^= 1;
                File.WriteAllBytes(copy, modified);
                File.SetLastWriteTimeUtc(copy, time);
                job = Stage(id, name, "save", bytes);
                Reject<InvalidOperationException>(() => WaitFor(CommitEditorSave(job,copy)),
                                                 ext + " same-size external edit");
                CancelEditor(id);
                Check(File.ReadAllBytes(copy).SequenceEqual(modified),ext + " external edit preserved");
                Release(d);

                File.WriteAllBytes(copy,bytes);
                Open(copy,"");
                d = docs.Values.Single();
                WaitFor(BeginEditing(d.Id, ""));
                File.WriteAllBytes(copy, modified);
                Check(File.ReadAllBytes(EditorSnapshot(d)).SequenceEqual(bytes), ext + " immutable import snapshot");
                job = Stage(d.Id, name,"save",bytes);
                Reject<InvalidOperationException>(() => WaitFor(CommitEditorSave(job,copy)), ext + " import overwrite denied");
                var other = Path.Combine(root, "副本-" + name);
                WaitFor(CommitEditorSave(job,other));
                CancelEditor(d.Id);
                Check(d.Source == other && d.Resource == other && d.Printed == null &&
                      File.ReadAllBytes(copy).SequenceEqual(modified), ext + " saved copy replaces tab binding only");
                if (ext == "docx")
                {
                    string text = Path.Combine(root,"导出.txt");
                    job = Stage(d.Id,"导出.txt","export", Encoding.UTF8.GetBytes("派生文件"));
                    WaitFor(CommitEditorSave(job,text));
                    CancelEditor(d.Id);
                    Check(File.ReadAllText(text) == "派生文件" && d.Source == other, "derived export does not rebind");
                    Open(copy,"");
                    job = Stage(d.Id,name,"as",bytes);
                    Reject<InvalidOperationException>(() => WaitFor(CommitEditorSave(job,copy)),"editor cannot replace an open tab");
                    CancelEditor(d.Id);
                    Release(docs.Values.Single(x=>x!=d));
                }
                Release(d);
                Check(!Directory.Exists(d.Dir) && !editorSources.ContainsKey(d), ext + " scratch cleanup");
            }

            var sample = Path.Combine(root,targets[0]);
            var payload = File.ReadAllBytes(Path.Combine("templates",targets[0]));
            File.WriteAllBytes(sample,payload);
            Open(sample,"");
            var template = docs.Values.Single();
            MarkCreated(sample);
            WaitFor(BeginEditing(template.Id,""));
            var transfer = Stage(template.Id,targets[0],"save",payload);
            Check(CanOverwrite(transfer), "fresh template copy permits save");
            CancelEditor(template.Id);
            var update = File.ReadAllBytes(Path.Combine("templates","工作周报.docx"));
            var message = new Dictionary<string,object> {
                {"key","write"}, {"name",targets[0]}, {"mode","save"}, {"offset",0}
            };
            EditorCommand("editorStart",template.Id,update.Length.ToString(),message);
            EditorCommand("editorCancel",template.Id,"",new Dictionary<string,object> {{"key","late"}});
            Check(EditorSaving(template), "late message cannot cancel a newer write");
            EditorCommand("editorChunk",template.Id,Convert.ToBase64String(update),message);
            EditorCommand("editorEnd",template.Id,"",message);
            WaitFor(()=>!EditorSaving(template));
            Check(File.ReadAllBytes(sample).SequenceEqual(update) && EditorSnapshot(template)==null,
                "native begin-chunk-end commits generated package and invalidates snapshot");
            WaitFor(BeginEditing(template.Id,""));
            Check(File.ReadAllBytes(EditorSnapshot(template)).SequenceEqual(update),"editor reopens updated data");
            Reject<InvalidOperationException>(() => StartEditorSave(template.Id,"m","macro.docm","save","100"), "macros cannot be overwritten");
            Reject<InvalidOperationException>(() => StartEditorSave(template.Id,"s","wrong.xlsx","save","100"), "cross-format save rejected");
            Reject<InvalidOperationException>(() => StartEditorSave(template.Id,"p","..\\test.pdf","export","10"), "filename traversal rejected");
            Reject<InvalidOperationException>(() => WaitFor(BeginEditing(template.Id,"pptx")), "wrong conversion rejected");
            transfer = StartEditorSave(template.Id,"broken",targets[0],"save","10");
            Reject<InvalidOperationException>(()=>AppendEditorChunk(transfer,"1","AQ=="),"out-of-order chunk");
            Reject<InvalidOperationException>(()=>ValidateEditorOutput(transfer),"truncated transfer");
            AppendEditorChunk(transfer,"0",Convert.ToBase64String(new byte[10]));
            Reject<InvalidDataException>(()=>ValidateEditorOutput(transfer),"invalid package blocked");
            string part = transfer.Buffer.Name;
            Release(template);
            Check(!File.Exists(part) && !editorTransfers.Any(),"closing tab cancels pending transfer");
            transfer = StartEditorSave("create","test","new.docx","save","20");
            part = transfer.Buffer.Name;
            EditorCommand("editorCancel","create","",new Dictionary<string,object> {{"key","test"}});
            Check(!File.Exists(part) && !editorTransfers.Any(),"virtual tab cancellation");
            Open(sample,"");
            var cancelled = docs.Values.Single();
            var opening = BeginEditing(cancelled.Id,"");
            Release(cancelled);
            WaitFor(()=>opening.IsCompleted);
            Check(pendingEditorJobs==0 && !Directory.Exists(cancelled.Dir) && !editorSources.ContainsKey(cancelled),
                  "closing during snapshot creation removes only the cancelled tab");
            Check(!Directory.EnumerateFiles(root,"*.tmp").Any(),"editor leaves no staging files");
        }

        void TestConversion(string root)
        {
            string path = Path.Combine(root, "book #2.rtf");
            File.WriteAllText(path, @"{\rtf1\ansi Local test}", Encoding.ASCII);
            Open(path, "");
            var d = docs.Values.Single();
            WaitFor(BeginEditing(d.Id,"docx"));
            Check(Detect.Identify(EditorSnapshot(d)) == "docx" && !editorSources[d].Created &&
                  Detect.Identify(path) == "rtf", "optional editor conversion protects the legacy source");
            string first = LocalPreview(d, d.Cancel.Token);
            Check(Conversion.ValidPdf(first), "LibreOffice generated a PDF");
            byte[] expected = File.ReadAllBytes(first);
            Release(d);
            Open(path, "");
            d = docs.Values.Single();
            string cached = Directory.GetFiles(Path.Combine(session, "cache"), "*.pdf").Single();
            DateTime before = DateTime.UtcNow.AddDays(-1);
            File.SetLastWriteTimeUtc(cached, before);
            string second = LocalPreview(d, d.Cancel.Token);
            Check(File.ReadAllBytes(second).SequenceEqual(expected) && File.GetLastWriteTimeUtc(cached) > before,
                  "cache reused after tab close");
            File.AppendAllText(path, "changed");
            Reject<InvalidOperationException>(() => LocalPreview(d, d.Cancel.Token), "queued conversion checks source");
            Release(d);
            Open(path, "");
            d = docs.Values.Single();
            ConvertDocument(d, false);
            Thread.Sleep(180);
            Release(d);
            var sw = Stopwatch.StartNew();
            while (pendingConversions != 0 && sw.ElapsedMilliseconds < 5000)
            {
                Application.DoEvents();
                Thread.Sleep(10);
            }
            Check(pendingConversions == 0 && !Directory.Exists(d.Dir), "cancel releases job and scratch directory");
        }

        [STAThread]
        static int Main(string[] args)
        {
            try
            {
                using (var form = new MainForm(new string[0]))
                {
                    string root = Path.Combine(form.session, "fixtures");
                    Directory.CreateDirectory(root);
                    try
                    {
                        form.TestText(root);
                        form.TestEditor(root);
                        if (args.Contains("--office")) form.TestConversion(root);
                    }
                    finally
                    {
                        foreach (var doc in form.docs.Values.ToArray()) form.Release(doc);
                        Clean(form.session);
                    }
                    Check(!Directory.Exists(form.session), "session removed");
                }
                Console.WriteLine("PASS: {0} file safety checks.", checks);
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine(ex);
                return 1;
            }
        }
    }
}
