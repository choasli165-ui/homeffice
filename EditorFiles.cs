using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace Suye
{
    internal sealed partial class MainForm
    {
        // Editor frames only see the snapshot, never a writable file handle.
        // The first save of an imported document must create a separate file.
        sealed class EditorSource
        {
            public string Snapshot, Directory, Hash;
            public bool Created;
        }
        readonly Dictionary<Document, EditorSource> editorSources = new Dictionary<Document, EditorSource>();
        readonly HashSet<Document> editorLoading = new HashSet<Document>();
        int pendingEditorJobs;

        void MarkCreated(string path)
        {
            var doc = docs.Values.FirstOrDefault(d => SameDocumentPath(d.Source, path));
            if (doc != null) editorSources[doc] = new EditorSource { Created = true };
        }

        string EditorSnapshot(Document d)
        {
            EditorSource source;
            return editorSources.TryGetValue(d, out source) ? source.Snapshot : null;
        }

        const int MaxEditorBytes = 512 * 1024 * 1024;
        static readonly string[] EditorFormats = { "docx", "xlsx", "pptx", "pdf" };
        static readonly string[] ExtraExports = { "png", "zip", "txt", "html", "csv" };

        static EditorSource PrepareEditor(Document d, string directory, string target, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            Directory.CreateDirectory(directory);
            CheckSource(d);
            if (target.Length != 0)
            {
                // Conversion already isolates the input. Use its output as our
                // snapshot instead of copying a large legacy file twice.
                string converted = Conversion.ConvertForEditor(d.Source, directory, d.Ext, target, token);
                CheckSource(d);
                return new EditorSource { Directory = directory, Snapshot = converted };
            }
            string path = Path.Combine(directory, "input." + d.Ext);
            var result = new EditorSource { Directory = directory };
            using (var input = new FileStream(d.Source, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (var output = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            using (var hash = SHA256.Create())
            {
                if (input.Length > MaxEditorBytes) throw new IOException("文件超过内置编辑器大小上限。");
                byte[] block = new byte[131072];
                int n;
                while ((n = input.Read(block, 0, block.Length)) != 0)
                {
                    token.ThrowIfCancellationRequested();
                    hash.TransformBlock(block, 0, n, block, 0);
                    output.Write(block, 0, n);
                }
                hash.TransformFinalBlock(block, 0, 0);
                result.Hash = Convert.ToBase64String(hash.Hash);
            }
            token.ThrowIfCancellationRequested();
            CheckSource(d);
            result.Snapshot = path;
            return result;
        }

        async Task BeginEditing(string id, string target)
        {
            Document doc;
            if (!docs.TryGetValue(id, out doc)) throw new IOException("找不到要编辑的文件，请重新打开。");
            if (target.Length != 0 && (!EditorFormats.Contains(target) || target == "pdf" ||
                                       target == doc.Ext || Kind(target) != doc.Type))
                throw new InvalidOperationException("不支持此编辑转换格式。");
            if (doc.Converting || EditorSaving(doc) || !editorLoading.Add(doc))
                throw new InvalidOperationException("此文件正在处理中，请稍后重试。");
            var token = doc.Cancel.Token;
            string directory = Path.Combine(doc.Dir, "edit-" + Guid.NewGuid().ToString("N"));
            pendingEditorJobs++;
            try
            {
                if (target.Length != 0) await conversions.WaitAsync(token);
                EditorSource source;
                try { source = await Task.Run(() => PrepareEditor(doc, directory, target, token), token); }
                finally { if (target.Length != 0) conversions.Release(); }
                token.ThrowIfCancellationRequested();
                long size = new FileInfo(source.Snapshot).Length;
                if (size > MaxEditorBytes) throw new IOException("生成的文件过大，未能启动编辑。");
                EditorSource previous;
                if (editorSources.TryGetValue(doc, out previous))
                {
                    source.Created = previous.Created && target.Length == 0;
                    if (previous.Directory != null) Clean(previous.Directory);
                }
                editorSources[doc] = source;
                Send(new { action="editReady", id, size, ext = target.Length == 0 ? doc.Ext : target });
            }
            catch { Clean(directory); throw; }
            finally
            {
                editorLoading.Remove(doc);
                if (token.IsCancellationRequested) { Clean(doc.Dir); doc.Cancel.Dispose(); }
                pendingEditorJobs--;
                FinishPendingClose();
            }
        }

        // Transfers are indexed by tab id and correlated with an operation key.
        // A cancelled or late chunk cannot append to another tab's output.
        sealed class EditorTransfer : IDisposable
        {
            public string Id, Key, Name, Mode, Ext, Target;
            public int Size;
            public FileStream Buffer;
            public Document Doc;
            public bool Finishing;
            public SHA256 Digest;
            public void Dispose()
            {
                if (Digest != null) Digest.Dispose();
                Buffer.Dispose();
            }
        }
        readonly Dictionary<string, EditorTransfer> editorTransfers = new Dictionary<string, EditorTransfer>();

        bool EditorSaving(Document doc) { return editorTransfers.ContainsKey(doc.Id); }

        void CheckEditorTarget(string path)
        {
            if (editorTransfers.Values.Any(job => SameDocumentPath(job.Target, path)))
                throw new InvalidOperationException("目标文件正在保存，请稍后再试。");
        }

        void CancelEditor(string id)
        {
            EditorTransfer job;
            if (editorTransfers.TryGetValue(id, out job) && !job.Finishing)
            {
                editorTransfers.Remove(id);
                job.Dispose();
            }
        }

        EditorTransfer StartEditorSave(string id, string key, string name, string mode, string length)
        {
            int size;
            if (id.Length == 0 || id.Length > 96 || id.EndsWith("-layout") || id.EndsWith("-edit") ||
                id.Any(c => !Char.IsLetterOrDigit(c) && c != '-' && c != '_') ||
                key.Length < 1 || key.Length > 128)
                throw new InvalidOperationException("无法识别保存请求。");
            if (name.Length == 0 || name.Length > 255 || name.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
                throw new InvalidOperationException("文件名无效，请修改后重试。");
            string ext = Path.GetExtension(name).TrimStart('.').ToLowerInvariant();
            if ((mode != "save" && mode != "as" && mode != "export") ||
                (!EditorFormats.Contains(ext) && !(mode == "export" && ExtraExports.Contains(ext))))
                throw new InvalidOperationException("不支持此保存格式。");
            if (!Int32.TryParse(length, out size) || size > MaxEditorBytes || size < 0 ||
                (size == 0 && ext != "txt" && ext != "csv"))
                throw new InvalidOperationException("文件大小无效或超过 512 MB。");
            Document doc;
            docs.TryGetValue(id, out doc);
            if (editorTransfers.ContainsKey(id) || (doc != null && (doc.Converting || editorLoading.Contains(doc))))
                throw new InvalidOperationException("文件正在处理中，请稍候。");
            if (doc != null && mode != "export" && Kind(ext) != doc.Type)
                throw new InvalidOperationException("目标类型与当前文档不匹配，请使用导出功能。");
            string path = Path.Combine(session, Guid.NewGuid().ToString("N") + ".part");
            var job = new EditorTransfer {
                Id=id, Key=key, Name=name, Mode=mode, Size=size, Ext=ext, Doc=doc,
                Buffer = new FileStream(path, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.Read,
                                        65536, FileOptions.DeleteOnClose)
            };
            if (mode != "export") job.Digest = SHA256.Create();
            editorTransfers.Add(id, job);
            return job;
        }

        static void AppendEditorChunk(EditorTransfer job, string offset, string data)
        {
            int position;
            if (!Int32.TryParse(offset, out position) || position != job.Buffer.Length ||
                data.Length == 0 || data.Length > 524288)
                throw new InvalidOperationException("保存数据分块序号或大小不符。");
            byte[] bytes = Convert.FromBase64String(data);
            if (bytes.Length < 1 || position + bytes.Length > job.Size)
                throw new InvalidOperationException("保存数据长度不符。");
            job.Buffer.Write(bytes, 0, bytes.Length);
            // Compute the digest in flight, without rereading the temporary file.
            if (job.Digest != null) job.Digest.TransformBlock(bytes,0,bytes.Length,bytes,0);
        }

        static void ValidateEditorOutput(EditorTransfer job)
        {
            var stream = job.Buffer;
            if (stream.Length != job.Size) throw new InvalidOperationException("数据还未传输完整，请重新保存。");
            stream.Flush();
            if (job.Digest != null) job.Digest.TransformFinalBlock(new byte[0], 0, 0);
            if ((EditorFormats.Contains(job.Ext) || job.Ext == "png") && Detect.Identify(stream.Name) != job.Ext)
                throw new InvalidDataException("生成内容与文件格式不符，未保存。");
            if (job.Ext == "pdf")
            {
                byte[] end = new byte[(int)Math.Min(4096, stream.Length)];
                stream.Position = stream.Length - end.Length;
                if (stream.Read(end, 0, end.Length) != end.Length ||
                    !System.Text.Encoding.ASCII.GetString(end).Contains("%%EOF"))
                    throw new InvalidDataException("PDF 文件末尾不完整，未保存。");
            }
            stream.Position = 0;
        }

        bool CanOverwrite(EditorTransfer job)
        {
            EditorSource source;
            return job.Mode == "save" && job.Doc != null &&
                editorSources.TryGetValue(job.Doc, out source) && source.Created && source.Hash != null &&
                job.Ext == job.Doc.Ext &&
                String.Equals(Path.GetExtension(job.Doc.Source), "." + job.Ext, StringComparison.OrdinalIgnoreCase);
        }

        string ChooseEditorTarget(EditorTransfer job)
        {
            if (CanOverwrite(job)) return job.Doc.Source;
            string suggested = job.Name;
            if (job.Doc != null && String.Equals(Path.GetFileName(job.Doc.Source), suggested, StringComparison.OrdinalIgnoreCase))
                suggested = Path.GetFileNameWithoutExtension(suggested) + " - 副本." + job.Ext;
            using (var dialog = new SaveFileDialog {
                Title = job.Mode == "export" ? "导出文件" : "另存为",
                FileName = suggested, DefaultExt = job.Ext, Filter = job.Ext.ToUpperInvariant() + " 文件|*." + job.Ext,
                CheckPathExists = true, RestoreDirectory = true, AddExtension = true, OverwritePrompt = true
            })
            {
                if (job.Doc != null) dialog.InitialDirectory = Path.GetDirectoryName(job.Doc.Source);
                return dialog.ShowDialog(this) == DialogResult.OK ? dialog.FileName : null;
            }
        }

        async Task CommitEditorSave(EditorTransfer job, string target)
        {
            if (!String.Equals(Path.GetExtension(target), "." + job.Ext, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("请使用 ." + job.Ext + " 扩展名。");
            bool same = job.Doc != null && SameDocumentPath(target, job.Doc.Source);
            if (same && !CanOverwrite(job))
                throw new InvalidOperationException("请另选文件名，避免覆盖导入的原件。");
            CheckDestination(target, same ? job.Doc : null);
            string previous = same ? editorSources[job.Doc].Hash : null;
            job.Target = target;
            await Task.Run(() => SaveAtomically(target, job.Buffer, same ? job.Doc : null, previous));
            if (closing || job.Mode == "export") return;
            string hash = Convert.ToBase64String(job.Digest.Hash);
            string stamp = Stamp(new FileInfo(target));
            var doc = job.Doc;
            if (doc == null)
            {
                doc = new Document { Id = job.Id, Dir = Path.Combine(session, Guid.NewGuid().ToString("N")) };
                docs.Add(job.Id,doc);
            }
            else
            {
                if (!docs.ContainsKey(job.Id)) return;
                EditorSource previousSource;
                if (editorSources.TryGetValue(doc, out previousSource) && previousSource.Directory != null)
                    Clean(previousSource.Directory);
            }
            doc.Source = doc.Resource = target;
            doc.Stamp = stamp;
            doc.Ext = job.Ext;
            doc.Type = Kind(job.Ext);
            doc.Printed = null;
            doc.Stale = doc.Missing = false;
            editorSources[doc] = new EditorSource { Created = true, Hash = hash };
        }

        async Task FinishEditorSave(EditorTransfer job)
        {
            job.Finishing = true;
            pendingEditorJobs++;
            try
            {
                ValidateEditorOutput(job);
                string path = ChooseEditorTarget(job);
                if (path == null)
                {
                    Send(new { action="editorSaved", id=job.Id, key=job.Key, saved=false });
                    return;
                }
                await CommitEditorSave(job, path);
                Send(new {action="editorSaved", id=job.Id, key=job.Key, saved=true, path, name=Path.GetFileName(path),
                          size=job.Size, kind=Kind(job.Ext), ext=job.Ext, mode=job.Mode});
            }
            finally
            {
                pendingEditorJobs--;
                editorTransfers.Remove(job.Id);
                job.Dispose();
                FinishPendingClose();
            }
        }

        async void EditorCommand(string cmd, string id, string arg, Dictionary<string,object> data)
        {
            string key = Get(data,"key");
            if (cmd == "beginEdit")
            {
                try { await BeginEditing(id, arg); }
                catch (Exception ex) { Send(new {action="editError", id, message=ex.Message}); }
                return;
            }

            EditorTransfer job = null;
            try
            {
                if (cmd == "editorStart")
                    job = StartEditorSave(id,key,Get(data,"name"),Get(data,"mode"),arg);
                else
                {
                    EditorTransfer active;
                    if (!editorTransfers.TryGetValue(id, out active) || active.Key != key || active.Finishing)
                        throw new InvalidOperationException("保存任务已结束，请重试。");
                    job = active;
                    if (cmd == "editorChunk") AppendEditorChunk(job,Get(data,"offset"),arg);
                    else if (cmd == "editorEnd") { await FinishEditorSave(job); return; }
                    else
                    {
                        CancelEditor(id);
                        Send(new {action="editorSaved", id, key, saved=false});
                        return;
                    }
                }
                Send(new {action="editorReady", id, key, offset=job.Buffer.Length});
            }
            catch (Exception ex)
            {
                if (job != null) CancelEditor(id);
                Send(new { action="editorSaved", id, key, saved=false, message=ex.Message });
            }
        }
    }
}
