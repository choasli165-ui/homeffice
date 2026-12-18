using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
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

        void TestConversion(string root)
        {
            string path = Path.Combine(root, "book #2.rtf");
            File.WriteAllText(path, @"{\rtf1\ansi Local test}", Encoding.ASCII);
            Open(path, "");
            var d = docs.Values.Single();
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
