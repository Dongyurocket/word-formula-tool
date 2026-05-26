using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using System.Xml;

internal class Program
{
    private static readonly XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace m = "http://schemas.openxmlformats.org/officeDocument/2006/math";

    private static int Main(string[] args)
    {
        if (args.Length < 2) return 2;
        string input = Path.GetFullPath(args[0]);
        string output = Path.GetFullPath(args[1]);
        File.Copy(input, output, true);

        int angleFixed = 0;
        int astarFixed = 0;

        using (ZipArchive archive = ZipFile.Open(output, ZipArchiveMode.Update))
        {
            foreach (ZipArchiveEntry entry in archive.Entries.ToList())
            {
                if (!entry.FullName.StartsWith("word/", StringComparison.OrdinalIgnoreCase) || !entry.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                XDocument doc;
                using (Stream stream = entry.Open())
                {
                    doc = XDocument.Load(stream, LoadOptions.PreserveWhitespace);
                }

                bool changed = false;
                foreach (XElement t in doc.Descendants(m + "t"))
                {
                    string value = t.Value;
                    if (value.Contains("∘"))
                    {
                        t.Value = value.Replace("∘", "°");
                        angleFixed++;
                        changed = true;
                    }
                }

                foreach (XElement omath in doc.Descendants(m + "oMath").ToList())
                {
                    string mathText = string.Concat(omath.Descendants(m + "t").Select(x => x.Value)).Trim('\u200b', ' ', '\r', '\n', '\t');
                    if (mathText == "∗" || mathText == "*")
                    {
                        XElement previousRun = omath.ElementsBeforeSelf(w + "r").LastOrDefault();
                        XElement previousText = previousRun == null ? null : previousRun.Descendants(w + "t").LastOrDefault();
                        if (previousText != null && previousText.Value.EndsWith("A", StringComparison.Ordinal))
                        {
                            previousText.Value = previousText.Value.Substring(0, previousText.Value.Length - 1) + "A*";
                            omath.Remove();
                            astarFixed++;
                            changed = true;
                        }
                    }
                }

                if (changed)
                {
                    string temp = entry.FullName;
                    entry.Delete();
                    ZipArchiveEntry replacement = archive.CreateEntry(temp, CompressionLevel.Optimal);
                    using (Stream stream = replacement.Open())
                    using (XmlWriterNoDeclaration writer = new XmlWriterNoDeclaration(stream))
                    {
                        doc.Save(writer);
                    }
                }
            }
        }

        Console.WriteLine("angleFixed=" + angleFixed);
        Console.WriteLine("astarFixed=" + astarFixed);
        return 0;
    }

    private sealed class XmlWriterNoDeclaration : StringWriter
    {
        private readonly Stream stream;
        public XmlWriterNoDeclaration(Stream stream) : base(new StringBuilder()) { this.stream = stream; }
        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                byte[] bytes = Encoding.UTF8.GetBytes(ToString());
                stream.Write(bytes, 0, bytes.Length);
            }
            base.Dispose(disposing);
        }
        public override Encoding Encoding { get { return new UTF8Encoding(false); } }
    }
}

