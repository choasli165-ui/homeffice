using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml;

namespace Suye
{
    // A routing hint, not a validator. Never extract packages or follow document links.
    internal static class Detect
    {
        public static string Identify(string fullPath)
        {
            try
            {
                using (var file = new FileStream(fullPath, FileMode.Open, FileAccess.Read,
                                                 FileShare.ReadWrite | FileShare.Delete))
                {
                    var b = new byte[(int)Math.Min(file.Length, 1032)];
                    if (b.Length < 4 || !ReadAt(file, 0, b)) return null;
                    uint magic = U32(b, 0);
                    if (magic == 0x04034b50) return Package(file);
                    if (magic == 0xe011cfd0 && b.Length >= 512 && U32(b, 4) == 0xe11ab1a1)
                        return new Compound(file, b).Type();
                    if (magic == 0x474e5089 && b.Length >= 8 && U32(b, 4) == 0x0a1a0a0d) return "png";
                    if (b[0] == 0xff && b[1] == 0xd8 && b[2] == 0xff) return "jpg";
                    if (Is(b, 0, "GIF87a") || Is(b, 0, "GIF89a")) return "gif";
                    if (Is(b, 0, "RIFF") && Is(b, 8, "WEBP")) return "webp";
                    if (Is(b, 0, "BM") && b.Length >= 26 && U32(b, 10) >= 26 && U32(b, 10) <= file.Length
                        && U32(b, 14) >= 12 && U32(b, 14) <= 124) return "bmp";
                    int p = (magic & 0xffffff) == 0xbfbbef ? 3 : 0;
                    while (p < b.Length && (b[p] == 32 || b[p] == 13 || b[p] == 10 || b[p] == 9)) ++p;
                    if (Is(b, p, "{\\rtf")) return "rtf";
                    // Some producers prepend a BOM, print job header or other small prefix.
                    for (int n = 0; n < 1024 && n + 8 <= b.Length; n++)
                        if (b[n] == '%' && Is(b, n, "%PDF-") && (b[n+5] == '1' || b[n+5] == '2') &&
                            b[n+6] == '.' && b[n+7] >= '0' && b[n+7] <= '9') return "pdf";
                    if ((p < b.Length && b[p] == '<') || U16(b, 0) == 0xfeff || U16(b, 0) == 0xfffe)
                    {
                        var xml = new byte[(int)Math.Min(file.Length, 16384)];
                        if (!ReadAt(file, 0, xml)) return null;
                        using (var r = Xml(xml))
                            if (r.MoveToContent() == XmlNodeType.Element && r.LocalName == "Workbook"
                                && r.NamespaceURI == "urn:schemas-microsoft-com:office:spreadsheet") return "xls";
                    }
                }
            }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
            catch (InvalidDataException) { }
            catch (XmlException) { }
            catch (ArgumentException) { }
            catch (NotSupportedException) { }
            catch (OverflowException) { }
            catch (System.Security.SecurityException) { }
            return null;
        }

        static bool Is(byte[] data, int pos, string s)
        {
            if (pos + s.Length > data.Length) return false;
            for (int i = 0; i < s.Length; ++i) if (data[pos + i] != s[i]) return false;
            return true;
        }

        static int U16(byte[] b, int n) { return BitConverter.ToUInt16(b, n); }
        static uint U32(byte[] b, int n) { return BitConverter.ToUInt32(b, n); }

        static bool ReadAt(Stream file, long offset, byte[] data)
        {
            if (offset < 0 || offset > file.Length - data.Length) return false;
            file.Position = offset;
            int count;
            for (int i = 0; i < data.Length; i += count)
            {
                count = file.Read(data, i, data.Length - i);
                if (count == 0) return false;
            }
            return true;
        }

        static XmlReader Xml(byte[] data)
        {
            return XmlReader.Create(new MemoryStream(data, false), new XmlReaderSettings {
                XmlResolver = null, DtdProcessing = DtdProcessing.Prohibit,
                MaxCharactersInDocument = 524288, IgnoreComments = true, CloseInput = true
            });
        }

        // Reject very large, split or ZIP64 central directories before ZipArchive
        // enumerates entries. Normal Office files only need a few KB of metadata.
        static bool SmallDirectory(Stream file)
        {
            if (file.Length < 22) return false;
            var tail = new byte[(int)Math.Min(file.Length, 65535 + 22)];
            long start = file.Length - tail.Length;
            if (!ReadAt(file, start, tail)) return false;
            for (int i = tail.Length - 22; i >= 0; --i)
            {
                if (tail[i] != 'P' || U32(tail, i) != 0x06054b50) continue;
                int count = U16(tail, i + 10);
                long bytes = U32(tail, i + 12);
                return i + 22 + U16(tail, i + 20) == tail.Length && U32(tail, i + 4) == 0 &&
                       count > 0 && count <= 16384 && count == U16(tail, i + 8) &&
                       bytes >= count * 46 && bytes <= 4194304 &&
                       U32(tail, i + 16) + bytes == start + i;
            }
            return false;
        }

        static byte[] Metadata(ZipArchiveEntry entry, int limit)
        {
            if (entry == null || entry.Length <= 0 || entry.Length > limit ||
                entry.CompressedLength > limit + 1024) return null;
            // Do not rely on the ZIP's reported uncompressed size as an inflater limit.
            byte[] data = new byte[(int)entry.Length];
            using (Stream s = entry.Open())
            {
                int count;
                for (int i = 0; i < data.Length; i += count)
                {
                    count = s.Read(data, i, data.Length - i);
                    if (count == 0) return null;
                }
                return s.ReadByte() < 0 ? data : null;
            }
        }

        static string Package(Stream file)
        {
            if (!SmallDirectory(file)) return null;
            file.Position = 0;
            using (var zip = new ZipArchive(file, ZipArchiveMode.Read, true))
            {
                var mime = Metadata(zip.GetEntry("mimetype"), 256);
                if (mime != null)
                {
                    switch (Encoding.ASCII.GetString(mime).Trim())
                    {
                        case "application/vnd.oasis.opendocument.text":
                        case "application/vnd.oasis.opendocument.text-template": return "odt";
                        case "application/vnd.oasis.opendocument.spreadsheet":
                        case "application/vnd.oasis.opendocument.spreadsheet-template": return "ods";
                        case "application/vnd.oasis.opendocument.presentation":
                        case "application/vnd.oasis.opendocument.presentation-template": return "odp";
                    }
                }
                // Match the actual main part only. Embedded workbooks and VBA
                // in other packages are not evidence of the top-level document type.
                if (zip.GetEntry("xl/workbook.bin") != null) return "xlsb";
                string part, fallback;
                if (zip.GetEntry("word/document.xml") != null)
                {
                    part = "/word/document.xml";
                    fallback = zip.GetEntry("word/vbaProject.bin") != null ? "docm" : "docx";
                }
                else if (zip.GetEntry("xl/workbook.xml") != null)
                {
                    part = "/xl/workbook.xml";
                    fallback = zip.GetEntry("xl/vbaProject.bin") != null ? "xlsm" : "xlsx";
                }
                else if (zip.GetEntry("ppt/presentation.xml") != null)
                {
                    part = "/ppt/presentation.xml";
                    fallback = zip.GetEntry("ppt/vbaProject.bin") != null ? "pptm" : "pptx";
                }
                else return null;

                var types = Metadata(zip.GetEntry("[Content_Types].xml"), 524288);
                if (types == null) return fallback;
                using (var r = Xml(types))
                {
                    while (r.Read())
                    {
                        if (r.NodeType != XmlNodeType.Element || r.LocalName != "Override" ||
                            r.GetAttribute("PartName") != part) continue;
                        string type = (r.GetAttribute("ContentType") ?? "").ToLowerInvariant();
                        bool macro = type.Contains("macroenabled");
                        bool template = type.Contains(".template.");
                        if (part == "/word/document.xml")
                            return template ? (macro ? "dotm" : "dotx") : (macro ? "docm" : "docx");
                        if (part == "/xl/workbook.xml")
                            return template ? (macro ? "xltm" : "xltx") : (macro ? "xlsm" : "xlsx");
                        if (template) return macro ? "potm" : "potx";
                        if (type.Contains(".slideshow.")) return macro ? "ppsm" : "ppsx";
                        return macro ? "pptm" : "pptx";
                    }
                }
                return fallback;
            }
        }

        // Read only root-level entries in the OLE compound file. Looking for a
        // byte string anywhere would confuse embedded objects with their parent.
        sealed class Compound
        {
            readonly Stream file;
            readonly byte[] header;
            readonly List<byte[]> pages = new List<byte[]>();
            readonly HashSet<uint> visited = new HashSet<uint>();
            int size, budget = 192;
            uint next;

            public Compound(Stream file, byte[] header) { this.file = file; this.header = header; }

            byte[] Sector(uint id)
            {
                if (--budget < 0 || id >= 0xfffffffa) throw new InvalidDataException();
                byte[] data = new byte[size];
                if (!ReadAt(file, ((long)id + 1) * size, data)) throw new InvalidDataException();
                return data;
            }

            uint Next(uint id)
            {
                // Locate the FAT sector in the header or the chained DIFAT.
                int per = size / 4;
                uint page = id / (uint)per;
                if (page >= U32(header, 44)) throw new InvalidDataException();
                uint fat;
                if (page < 109) fat = U32(header, 76 + (int)page * 4);
                else
                {
                    page -= 109;
                    uint index = U32(header, 68);
                    for (;;)
                    {
                        byte[] table = Sector(index);
                        if (page < per - 1) { fat = U32(table, (int)page * 4); break; }
                        page -= (uint)(per - 1);
                        index = U32(table, size - 4);
                    }
                }
                return U32(Sector(fat), (int)(id % per) * 4);
            }

            byte[] Entry(uint id, out int offset)
            {
                int per = size / 128;
                long page = id / per;
                if (page >= 64) throw new InvalidDataException();
                while (page >= pages.Count)
                {
                    if (pages.Count != 0) next = Next(next);
                    if (!visited.Add(next)) throw new InvalidDataException();
                    pages.Add(Sector(next));
                }
                offset = (int)(id % per) * 128;
                return pages[(int)page];
            }

            public string Type()
            {
                if (U16(header, 28) != 0xfffe) return null;
                int version = U16(header, 26), shift = U16(header, 30);
                if (version == 3 && shift == 9) size = 512;
                else if (version == 4 && shift == 12) size = 4096;
                else return null;
                next = U32(header, 48);
                int p;
                byte[] root = Entry(0, out p);
                if (root[66] != 5) return null;
                var queue = new Stack<uint>();
                var seen = new HashSet<uint>();
                queue.Push(U32(root, 76));
                string result = null;
                while (queue.Count != 0)
                {
                    uint id = queue.Pop();
                    if (id == UInt32.MaxValue || !seen.Add(id)) continue;
                    byte[] data = Entry(id, out p);
                    queue.Push(U32(data, p + 68));
                    queue.Push(U32(data, p + 72));
                    if (data[p + 66] != 2) continue;
                    int length = U16(data, p + 64);
                    if (length < 2 || length > 64 || (length & 1) != 0) continue;
                    switch (Encoding.Unicode.GetString(data, p, length - 2).ToUpperInvariant())
                    {
                        case "ENCRYPTEDPACKAGE": return "encrypted";
                        case "WORDDOCUMENT": result = "doc"; break;
                        case "WORKBOOK": case "BOOK": result = "xls"; break;
                        case "POWERPOINT DOCUMENT": result = "ppt"; break;
                    }
                }
                return result;
            }
        }
    }
}
