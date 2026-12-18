using System;
using System.IO;
using System.IO.Compression;
using System.Text;
using Suye;

// Compile together with Detect.cs and reference System.IO.Compression.dll.
// Optional command-line arguments are paths to known-good document samples.
class DetectTest
{
    static int count;
    static string dir;
    static readonly Encoding Utf8 = new UTF8Encoding(false);

    static void Check(byte[] content, string expected, string name)
    {
        string path = Path.Combine(dir, name);
        File.WriteAllBytes(path, content);
        string actual = Detect.Identify(path);
        if (actual != expected)
            throw new Exception(name + " expected " + (expected ?? "null") + ", got " + (actual ?? "null"));
        count++;
        File.Delete(path);
    }

    static void Add(ZipArchive zip, string path, string body)
    {
        using (var writer = new StreamWriter(zip.CreateEntry(path).Open(), Utf8)) writer.Write(body);
    }

    static byte[] Package(string part, string type)
    {
        using (var s = new MemoryStream())
        {
            using (var zip = new ZipArchive(s, ZipArchiveMode.Create, true))
            {
                Add(zip, part, "<root/>");
                Add(zip, "[Content_Types].xml", "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'>" +
                    "<Override PartName='/embed/object.xml' ContentType='unrelated.template.macroEnabled'/>" +
                    "<Override PartName='/" + part + "' ContentType='application/vnd." + type + "'/></Types>");
            }
            return s.ToArray();
        }
    }

    static byte[] Compound(string name)
    {
        var b = new byte[1024];
        Action<int, uint> put = (p, n) => Array.Copy(BitConverter.GetBytes(n), 0, b, p, 4);
        put(0, 0xe011cfd0); put(4, 0xe11ab1a1);
        b[26] = 3; b[28] = 254; b[29] = 255; b[30] = 9;
        b[512 + 66] = 5;
        put(512 + 76, 1);
        // Root entry 1 is a storage whose embedded child is not a root stream.
        b[640 + 66] = 1; put(640 + 68, UInt32.MaxValue); put(640 + 72, 2); put(640 + 76, 3);
        Action<int, string> stream = (p, value) => {
            Encoding.Unicode.GetBytes(value).CopyTo(b, p);
            b[p + 64] = (byte)(value.Length * 2 + 2);
            b[p + 66] = 2;
            put(p + 68, UInt32.MaxValue); put(p + 72, UInt32.MaxValue);
        };
        stream(768, name);
        stream(896, "WordDocument");
        return b;
    }

    static void Main(string[] args)
    {
        dir = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "suye-detect-" + Guid.NewGuid().ToString("N"))).FullName;
        try
        {
            Check(Utf8.GetBytes("prefix\r\n%PDF-1.7\r\n"), "pdf", "文件.wps");
            Check(Utf8.GetBytes("{\\rtf1\\ansi}"), "rtf", "通知.docx");
            Check(Utf8.GetBytes("<?xml version='1.0'?><Workbook xmlns='urn:schemas-microsoft-com:office:spreadsheet'/>"), "xls", "表格.et");
            Check(Utf8.GetBytes("<!DOCTYPE x [<!ENTITY x 'content'>]><Workbook xmlns='urn:schemas-microsoft-com:office:spreadsheet'/>"), null, "invalid.xls");
            Check(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 }, "png", "image.abc");
            Check(new byte[] { 255, 216, 255, 224 }, "jpg", "image.abc");
            Check(Utf8.GetBytes("GIF89a"), "gif", "image.abc");
            Check(Utf8.GetBytes("RIFF....WEBP"), "webp", "image.abc");
            byte[] bmp = new byte[54];
            bmp[0] = 66; bmp[1] = 77; bmp[10] = 54; bmp[14] = 40;
            Check(bmp, "bmp", "image.abc");
            Check(Compound("WordDocument"), "doc", "文件.wps");
            Check(Compound("Workbook"), "xls", "表格.et");
            Check(Compound("Book"), "xls", "表格.et");
            Check(Compound("PowerPoint Document"), "ppt", "幻灯片.dps");
            Check(Compound("EncryptedPackage"), "encrypted", "locked.docx");
            Check(Compound("Unknown"), null, "embedded.doc");
            byte[] broken = Compound("Workbook");
            broken[512 + 76] = 254;
            Check(broken, null, "bad-chain.xls");
            Check(new byte[0], null, "empty.pdf");
            Check(new byte[] { 80, 75, 3, 4, 20, 0 }, null, "broken.docx");
            Check(Package("other.xml", "wrong"), null, "ordinary.zip");
            Check(Package("word/document.xml", "openxmlformats-officedocument.wordprocessingml.document.main+xml"), "docx", "a.wps");
            Check(Package("word/document.xml", "ms-word.document.macroEnabled.main+xml"), "docm", "a.wps");
            Check(Package("word/document.xml", "openxmlformats-officedocument.wordprocessingml.template.main+xml"), "dotx", "a.wps");
            Check(Package("word/document.xml", "ms-word.template.macroEnabledTemplate.main+xml"), "dotm", "a.wps");
            Check(Package("xl/workbook.bin", "ms-excel.sheet.binary.macroEnabled.main"), "xlsb", "a.et");
            Check(Package("xl/workbook.xml", "openxmlformats-officedocument.spreadsheetml.sheet.main+xml"), "xlsx", "a.et");
            Check(Package("xl/workbook.xml", "ms-excel.sheet.macroEnabled.main+xml"), "xlsm", "a.et");
            Check(Package("xl/workbook.xml", "openxmlformats-officedocument.spreadsheetml.template.main+xml"), "xltx", "a.et");
            Check(Package("xl/workbook.xml", "ms-excel.template.macroEnabled.main+xml"), "xltm", "a.et");
            Check(Package("ppt/presentation.xml", "openxmlformats-officedocument.presentationml.presentation.main+xml"), "pptx", "a.dps");
            Check(Package("ppt/presentation.xml", "ms-powerpoint.presentation.macroEnabled.main+xml"), "pptm", "a.dps");
            Check(Package("ppt/presentation.xml", "openxmlformats-officedocument.presentationml.slideshow.main+xml"), "ppsx", "a.dps");
            Check(Package("ppt/presentation.xml", "ms-powerpoint.slideshow.macroEnabled.main+xml"), "ppsm", "a.dps");
            Check(Package("ppt/presentation.xml", "openxmlformats-officedocument.presentationml.template.main+xml"), "potx", "a.dps");
            Check(Package("ppt/presentation.xml", "ms-powerpoint.template.macroEnabled.main+xml"), "potm", "a.dps");
            foreach (string arg in args)
            {
                string ext = Path.GetExtension(arg).TrimStart('.').ToLowerInvariant();
                if (ext == "jpeg") ext = "jpg";
                Check(File.ReadAllBytes(arg), ext, "renamed.bin");
            }
            Console.WriteLine("PASS: " + count + " routing checks (" + args.Length + " real samples).");
        }
        finally
        {
            if (Directory.GetFileSystemEntries(dir).Length == 0) Directory.Delete(dir);
        }
    }
}
