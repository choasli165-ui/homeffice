using System;
using System.Diagnostics;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Windows.Forms;

namespace Suye
{
    internal sealed partial class MainForm : Form
    {
        void Edit(Document d, string kind)
        {
            string exe = Conversion.FindOffice();
            if (String.IsNullOrEmpty(exe))
                throw new InvalidOperationException("未找到 LibreOffice。请安装后再新建或编辑文档。");
            string args;
            if (d == null)
            {
                switch (kind)
                {
                    case "word": args = "--writer"; break;
                    case "sheet": args = "--calc"; break;
                    case "slides": args = "--impress"; break;
                    default: throw new InvalidOperationException("无法新建这种类型的文件。");
                }
            }
            else
            {
                if (d.Type != "word" && d.Type != "sheet" && d.Type != "slides" && d.Type != "pdf")
                    throw new InvalidOperationException("此文件不支持在 LibreOffice 中编辑。");
                if (!File.Exists(d.Source))
                    throw new FileNotFoundException("找不到原文件，请确认文件未被移动或删除。");
                args = "-o \"" + Path.GetFullPath(d.Source) + "\"";
            }
            var start = new ProcessStartInfo(exe, args) {
                UseShellExecute = false, WorkingDirectory = Path.GetDirectoryName(exe)
            };
            try
            {
                using (Process process = Process.Start(start))
                {
                    if (process == null) throw new InvalidOperationException("未能启动 LibreOffice。");
                }
            }
            catch (System.ComponentModel.Win32Exception ex)
            {
                throw new InvalidOperationException("未能启动 LibreOffice，请检查安装是否完整。", ex);
            }
        }

        static bool SameDocumentPath(string a, string b)
        {
            return !String.IsNullOrEmpty(a) && !String.IsNullOrEmpty(b)
                && String.Equals(Path.GetFullPath(a), Path.GetFullPath(b), StringComparison.OrdinalIgnoreCase);
        }

        void CheckDestination(string path, Document original)
        {
            foreach (Document open in docs.Values)
                if (open != original && SameDocumentPath(open.Source, path))
                    throw new InvalidOperationException("目标文件已在其他标签页中打开。请另选文件名或先关闭该标签页。");
        }

        static string TextDigest(Stream stream)
        {
            using (var hash = SHA256.Create())
                return Convert.ToBase64String(hash.ComputeHash(stream));
        }

        static string ReadTextDigest(string path)
        {
            // Previewing a live log should still work while another program appends to it.
            using (var input = new FileStream(path, FileMode.Open, FileAccess.Read,
                                              FileShare.ReadWrite | FileShare.Delete))
            using (var hash = SHA256.Create())
            {
                long remaining = input.Length;
                if (remaining > 8 * 1024 * 1024)
                    throw new IOException("文本大于 8 MB，请使用专门的文本编辑器。");
                var buffer = new byte[65536];
                while (remaining > 0)
                {
                    int count = input.Read(buffer, 0, (int)Math.Min(remaining, buffer.Length));
                    if (count == 0) throw new IOException("文件正在修改，请稍后重试。");
                    hash.TransformBlock(buffer, 0, count, buffer, 0);
                    remaining -= count;
                }
                hash.TransformFinalBlock(buffer, 0, 0);
                return Convert.ToBase64String(hash.Hash);
            }
        }

        static bool HasUtf8Bom(string path)
        {
            using (var file = File.OpenRead(path))
                return file.ReadByte() == 0xef && file.ReadByte() == 0xbb && file.ReadByte() == 0xbf;
        }

        // Write to the same volume, verify the source just before replacing, and
        // never truncate an existing file if writing the new content fails.
        static void SaveAtomically(string dest, Stream source, Document original)
        {
            string temp = Path.Combine(Path.GetDirectoryName(dest), ".homeffice-" + Guid.NewGuid().ToString("N") + ".tmp");
            bool owned = false;
            try
            {
                var before = new FileInfo(dest);
                string expected = before.Exists ? Stamp(before) : null;
                using (var output = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    owned = true;
                    if (source.CanSeek) source.Position = 0;
                    source.CopyTo(output);
                    output.Flush(true);
                }
                var info = new FileInfo(dest);
                if (original != null)
                {
                    const string changed = "原文件已在其他位置修改或删除。请另存为新文件，以免覆盖更改。";
                    if (!info.Exists || original.Stamp != Stamp(info))
                        throw new InvalidOperationException(changed);
                    // Some editors preserve both byte count and timestamp. Deny writes
                    // while checking the actual bytes, but allow our atomic replace.
                    using (var current = new FileStream(dest, FileMode.Open, FileAccess.Read,
                                                        FileShare.Read | FileShare.Delete))
                    {
                        if (TextDigest(current) != original.TextHash)
                            throw new InvalidOperationException(changed);
                        File.Replace(temp, dest, null);
                    }
                }
                else if (expected != null)
                {
                    if (!info.Exists || Stamp(info) != expected)
                        throw new InvalidOperationException("目标文件在保存期间发生了变化，请重新选择保存位置。");
                    File.Replace(temp, dest, null);
                }
                else File.Move(temp, dest);
                owned = false;
            }
            catch (UnauthorizedAccessException ex)
            {
                throw new IOException("没有写入权限，或文件已设为只读。请另选保存位置。", ex);
            }
            catch (IOException ex)
            {
                throw new IOException("保存失败。请检查文件是否被占用、路径是否有效及磁盘空间是否充足。", ex);
            }
            finally
            {
                if (owned)
                {
                    try { File.Delete(temp); }
                    catch (IOException) { }
                    catch (UnauthorizedAccessException) { }
                }
            }
        }

        bool SavePdf(Stream stream, string suggested, string original)
        {
            if (stream == null || !stream.CanRead || (stream.CanSeek && stream.Length == 0))
                throw new InvalidOperationException("没有可导出的 PDF 内容。");
            string name = Path.GetFileName(suggested ?? "");
            if (String.IsNullOrWhiteSpace(name)) name = "文档";
            using (var dialog = new SaveFileDialog {
                Title = "另存为 PDF", Filter = "PDF 文档 (*.pdf)|*.pdf",
                FileName = Path.ChangeExtension(name, ".pdf"), DefaultExt = "pdf", AddExtension = true,
                RestoreDirectory = true, CheckPathExists = true, OverwritePrompt = true
            })
            {
                if (!String.IsNullOrEmpty(original)) dialog.InitialDirectory = Path.GetDirectoryName(original);
                if (dialog.ShowDialog(this) != DialogResult.OK) return false;
                string dest = dialog.FileName;
                if (!String.Equals(Path.GetExtension(dest), ".pdf", StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("请使用 .pdf 扩展名保存。");
                if (SameDocumentPath(dest, original))
                    throw new InvalidOperationException("请另选文件名，避免覆盖原文件。");
                CheckDestination(dest, null);
                SaveAtomically(dest, stream, null);
                return true;
            }
        }

        static int TextFormatIndex(string path)
        {
            switch (Path.GetExtension(path).ToLowerInvariant())
            {
                case ".txt": return 1;
                case ".md": return 2;
                case ".markdown": return 3;
                case ".log": return 4;
                default: return 0;
            }
        }

        void SaveText(Document doc, string arg, string text, string key)
        {
            if (doc != null && (doc.Type != "text" || TextFormatIndex(doc.Source) == 0))
                throw new InvalidOperationException("仅支持保存 TXT、Markdown 和 LOG 文本文件。");
            if (!String.IsNullOrEmpty(arg) && arg != "as")
                throw new InvalidOperationException("无法识别保存方式。");
            var utf8 = new UTF8Encoding(false, true);
            if (text == null) text = String.Empty;
            int textSize = utf8.GetByteCount(text);
            if (textSize > 8 * 1024 * 1024)
                throw new InvalidOperationException("文本超过 8 MB，无法保存。请分成较小的文件。");
            string dest = doc == null ? null : doc.Source;
            if (doc == null || arg == "as")
            {
                using (var dialog = new SaveFileDialog {
                    Title = "保存文本文件", FileName = doc == null ? "未命名.txt" :
                        Path.GetFileNameWithoutExtension(doc.Source) + " - 副本" + Path.GetExtension(doc.Source),
                    Filter = "文本文档 (*.txt)|*.txt|Markdown (*.md)|*.md|Markdown (*.markdown)|*.markdown|日志 (*.log)|*.log",
                    FilterIndex = doc == null ? 1 : TextFormatIndex(doc.Source),
                    AddExtension = true, RestoreDirectory = true, CheckPathExists = true, OverwritePrompt = true
                })
                {
                    if (doc != null) dialog.InitialDirectory = Path.GetDirectoryName(doc.Source);
                    if (dialog.ShowDialog(this) != DialogResult.OK)
                    {
                        Send(new { action = "textSaved", key, saved = false });
                        return;
                    }
                    dest = dialog.FileName;
                }
            }
            if (TextFormatIndex(dest) == 0)
                throw new InvalidOperationException("请使用 .txt、.md、.markdown 或 .log 扩展名保存。");
            bool same = doc != null && SameDocumentPath(dest, doc.Source);
            if (same && arg == "as")
                throw new InvalidOperationException("另存为副本时请使用新文件名，以免覆盖原文件。");
            CheckDestination(dest, doc);
            if (same && !File.Exists(dest))
                throw new InvalidOperationException("原文件已移动或删除。请另存为新文件。");
            bool bom = same && HasUtf8Bom(dest);
            int size = textSize + (bom ? 3 : 0);
            if (size > 8 * 1024 * 1024)
                throw new InvalidOperationException("文本超过 8 MB，无法保存。请分成较小的文件。");
            byte[] bytes = new byte[size];
            if (bom) Encoding.UTF8.GetPreamble().CopyTo(bytes, 0);
            utf8.GetBytes(text, 0, text.Length, bytes, bom ? 3 : 0);
            using (var input = new MemoryStream(bytes, false))
            {
                SaveAtomically(dest, input, same ? doc : null);
                if (same)
                {
                    input.Position = 0;
                    doc.TextHash = TextDigest(input);
                    doc.Stamp = Stamp(new FileInfo(dest));
                    doc.Stale = doc.Missing = false;
                }
            }
            Send(new { action = "textSaved", key, saved = true, path = dest, size = bytes.Length });
        }
    }
}
