using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using System.Xml;
using System.Xml.Linq;
using System.Xml.Xsl;
using MTSDKDN;
using System.Linq;

namespace ConvertEquations
{
    internal class ConvertOmmlToMathType
    {
        private const string PkgNs = "http://schemas.microsoft.com/office/2006/xmlPackage";
        private const string OmmlNs = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        private const string MathMlNs = "http://www.w3.org/1998/Math/MathML";

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool SetDllDirectory(string lpPathName);

        [STAThread]
        private static int Main(string[] args)
        {
            if (args.Length < 3)
            {
                Console.Error.WriteLine("Usage: ConvertOmmlToMathType.exe <input.docx> <output.docx> <OMML2MML.XSL> [limit]");
                return 2;
            }

            string inputPath = Path.GetFullPath(args[0]);
            string outputPath = Path.GetFullPath(args[1]);
            string xslPath = Path.GetFullPath(args[2]);
            int limit = 0;
            if (args.Length >= 4)
            {
                int.TryParse(args[3], out limit);
            }

            string mathTypeDllDir = Environment.Is64BitProcess
                ? @"C:\Program Files (x86)\MathType\System\64"
                : @"C:\Program Files (x86)\MathType\System\32";
            SetDllDirectory(mathTypeDllDir);

            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine("Input not found: " + inputPath);
                return 2;
            }
            if (!File.Exists(xslPath))
            {
                Console.Error.WriteLine("XSL not found: " + xslPath);
                return 2;
            }

            Directory.CreateDirectory(Path.GetDirectoryName(outputPath));
            File.Copy(inputPath, outputPath, true);

            XslCompiledTransform transform = new XslCompiledTransform();
            transform.Load(xslPath);

            dynamic word = null;
            dynamic doc = null;
            ConvertEquation converter = new ConvertEquation();
            List<int> failed = new List<int>();
            int converted = 0;
            int originalCount = 0;

            try
            {
                Type wordType = Type.GetTypeFromProgID("Word.Application");
                if (wordType == null)
                {
                    Console.Error.WriteLine("Word.Application COM server was not found.");
                    return 3;
                }

                word = Activator.CreateInstance(wordType);
                word.Visible = false;
                word.DisplayAlerts = 0;

                doc = word.Documents.Open(outputPath, false, false, false);
                originalCount = (int)doc.OMaths.Count;
                Console.WriteLine("Found " + originalCount + " OMML equations.");

                int minimumIndex = 1;
                if (limit > 0 && limit < originalCount)
                {
                    minimumIndex = originalCount - limit + 1;
                }

                for (int i = originalCount; i >= minimumIndex; i--)
                {
                    try
                    {
                        dynamic omath = doc.OMaths.Item(i);
                        string ommlXml = ExtractFirstOmml((string)omath.Range.WordOpenXML);
                        string mathml = ConvertOmmlToMathMl(ommlXml, transform);
                        mathml = PreprocessMathMl(mathml);

                        int insertAt = (int)omath.Range.Start;
                        dynamic replaceRange = omath.Range;
                        replaceRange.Delete();

                        bool ok = converter.Convert(
                            new EquationInputFileText(mathml, ClipboardFormats.cfMML),
                            new EquationOutputClipboardText());

                        if (!ok)
                        {
                            TryUndo(word);
                            failed.Add(i);
                            Console.Error.WriteLine("Conversion failed at equation " + i + ".");
                            continue;
                        }

                        dynamic insertRange = doc.Range(insertAt, insertAt);
                        insertRange.Select();
                        Thread.Sleep(50);
                        PasteWithRetry(word, 3);
                        Clipboard.Clear();
                        converted++;

                        if (converted % 10 == 0 || converted == originalCount || i == minimumIndex)
                        {
                            Console.WriteLine("Converted " + converted + " equation(s).");
                        }
                    }
                    catch (Exception ex)
                    {
                        failed.Add(i);
                        Console.Error.WriteLine("Error at equation " + i + ": " + ex.Message);
                    }
                }

                doc.Save();
                int remaining = (int)doc.OMaths.Count;
                Console.WriteLine("Remaining OMML equations in output: " + remaining);
            }
            finally
            {
                if (doc != null)
                {
                    try { doc.Close(false); }
                    catch { }
                    try { Marshal.FinalReleaseComObject(doc); }
                    catch { }
                }
                if (word != null)
                {
                    try { word.Quit(false); }
                    catch { }
                    try { Marshal.FinalReleaseComObject(word); }
                    catch { }
                }
            }

            if (failed.Count > 0)
            {
                Console.Error.WriteLine("Failed equation indexes: " + string.Join(",", failed.ToArray()));
                return 1;
            }

            Console.WriteLine("Done. Output: " + outputPath);
            return 0;
        }

        private static void PasteWithRetry(dynamic word, int attempts)
        {
            Exception last = null;
            for (int attempt = 1; attempt <= attempts; attempt++)
            {
                try
                {
                    word.Selection.Paste();
                    return;
                }
                catch (Exception ex)
                {
                    last = ex;
                    Thread.Sleep(250 * attempt);
                }
            }

            TryUndo(word);
            throw new InvalidOperationException("Word paste failed after " + attempts + " attempt(s).", last);
        }

        private static void TryUndo(dynamic word)
        {
            try
            {
                word.Undo();
            }
            catch
            {
            }
        }

        private static string ExtractFirstOmml(string wordOpenXml)
        {
            XmlDocument doc = new XmlDocument();
            doc.PreserveWhitespace = true;
            doc.LoadXml(wordOpenXml);

            XmlNamespaceManager nsmgr = new XmlNamespaceManager(doc.NameTable);
            nsmgr.AddNamespace("pkg", PkgNs);
            nsmgr.AddNamespace("m", OmmlNs);

            XmlNode node = doc.SelectSingleNode("//m:oMath", nsmgr);
            if (node == null)
            {
                throw new InvalidOperationException("No m:oMath node was found in the selected WordOpenXML.");
            }

            return node.OuterXml;
        }

        private static string ConvertOmmlToMathMl(string ommlXml, XslCompiledTransform transform)
        {
            XmlDocument omml = new XmlDocument();
            omml.PreserveWhitespace = true;
            omml.LoadXml(ommlXml);

            StringBuilder raw = new StringBuilder();
            XmlWriterSettings settings = new XmlWriterSettings();
            settings.OmitXmlDeclaration = true;
            settings.ConformanceLevel = ConformanceLevel.Fragment;

            using (XmlNodeReader reader = new XmlNodeReader(omml.DocumentElement))
            using (XmlWriter writer = XmlWriter.Create(raw, settings))
            {
                transform.Transform(reader, null, writer);
            }

            XDocument parsed = XDocument.Parse(raw.ToString());
            XElement root = RemovePrefixes(parsed.Root);
            root.SetAttributeValue("xmlns", MathMlNs);
            WrapTopLevelMathNodes(root);
            NormalizeGb310xMathMl(root);

            StringBuilder clean = new StringBuilder();
            XmlWriterSettings cleanSettings = new XmlWriterSettings();
            cleanSettings.OmitXmlDeclaration = true;
            cleanSettings.Encoding = new UTF8Encoding(false);
            using (XmlWriter writer = XmlWriter.Create(clean, cleanSettings))
            {
                root.WriteTo(writer);
            }
            return clean.ToString();
        }

        private static void NormalizeGb310xMathMl(XElement root)
        {
            NormalizeMathText(root, "CTI");
            NormalizeMathText(root, "RMSE");
            NormalizeMathText(root, "SSIM");
            NormalizeMathText(root, "km");
            NormalizeMathText(root, "min");
            NormalizeMathText(root, "sin");
            NormalizeMathText(root, "cos");
            NormalizeMathText(root, "min");
            NormalizeMathText(root, "max");
            NormalizeMathText(root, "arctan2");
            NormalizeMathText(root, "E");
            NormalizeMathText(root, "N");

            RemoveSpaceOnlyTokens(root);
            RemoveTerminalPunctuation(root);
        }

        private static void RemoveSpaceOnlyTokens(XElement root)
        {
            foreach (XElement element in root.Descendants().ToList())
            {
                if (element.Name.LocalName != "mo" && element.Name.LocalName != "mtext")
                {
                    continue;
                }

                string value = element.Value;
                if (string.IsNullOrEmpty(value))
                {
                    continue;
                }

                bool hasProblemSpace = false;
                bool onlySpace = true;
                foreach (char ch in value)
                {
                    if (ch == '\u200b' || ch == '\u2005' || ch == '\u2001' || ch == '\u2003')
                    {
                        hasProblemSpace = true;
                    }
                    if (!char.IsWhiteSpace(ch) && ch != '\u200b')
                    {
                        onlySpace = false;
                        break;
                    }
                }

                if (onlySpace && hasProblemSpace)
                {
                    element.Remove();
                }
            }
        }

        private static void NormalizeMathText(XElement root, string token)
        {
            List<XElement> elements = new List<XElement>(root.Descendants().Where(e => e.Name.LocalName == "mi" || e.Name.LocalName == "mtext"));
            for (int i = 0; i <= elements.Count - token.Length; i++)
            {
                StringBuilder joined = new StringBuilder();
                for (int j = 0; j < token.Length; j++)
                {
                    joined.Append(elements[i + j].Value);
                }

                if (!string.Equals(joined.ToString(), token, StringComparison.Ordinal))
                {
                    continue;
                }

                XElement first = elements[i];
                first.Name = XName.Get("mtext", MathMlNs);
                first.Value = token;
                first.SetAttributeValue("mathvariant", null);
                for (int j = 1; j < token.Length; j++)
                {
                    elements[i + j].Remove();
                }
            }
        }

        private static void RemoveTerminalPunctuation(XElement root)
        {
            XElement last = root.Descendants().LastOrDefault(e => e.Name.LocalName == "mo" && (e.Value == "." || e.Value == ","));
            if (last == null)
            {
                return;
            }

            bool hasContentAfter = last.ElementsAfterSelf().Any(e => !string.IsNullOrWhiteSpace(e.Value));
            XElement parent = last.Parent;
            while (!hasContentAfter && parent != null && parent != root)
            {
                hasContentAfter = parent.ElementsAfterSelf().Any(e => !string.IsNullOrWhiteSpace(e.Value));
                parent = parent.Parent;
            }
            if (!hasContentAfter)
            {
                last.Remove();
            }
        }

        private static void WrapTopLevelMathNodes(XElement root)
        {
            List<XNode> nodes = new List<XNode>(root.Nodes());
            int elementCount = 0;
            foreach (XNode node in nodes)
            {
                if (node is XElement)
                {
                    elementCount++;
                }
            }
            if (elementCount <= 1)
            {
                return;
            }

            root.RemoveNodes();
            XElement row = new XElement(XName.Get("mrow", MathMlNs));
            foreach (XNode node in nodes)
            {
                row.Add(node);
            }
            root.Add(row);
        }

        private static XElement RemovePrefixes(XElement element)
        {
            XElement copy = new XElement(element.Name.Namespace + element.Name.LocalName);
            foreach (XAttribute attr in element.Attributes())
            {
                if (attr.IsNamespaceDeclaration)
                {
                    continue;
                }
                copy.Add(new XAttribute(attr.Name, attr.Value));
            }

            foreach (XNode node in element.Nodes())
            {
                XElement child = node as XElement;
                if (child != null)
                {
                    copy.Add(RemovePrefixes(child));
                }
                else
                {
                    copy.Add(node);
                }
            }
            return copy;
        }

        private static string PreprocessMathMl(string mathml)
        {
            string result = mathml;
            result = result.Replace("∆", "&#x0394;");
            result = result.Replace("<mo><</mo>", "<mo>&#x003C;</mo>");
            result = result.Replace("<mo>></mo>", "<mo>&#x003E;</mo>");
            result = result.Replace("<mo>⪈</mo>", "<mo>&#x2269;</mo>");
            result = result.Replace("<mo>⪇</mo>", "<mo>&#x2268;</mo>");
            result = result.Replace("<mo>≢</mo>", "<mo>&#x2260;</mo>");
            result = result.Replace("<mo>⊝</mo>", "<mo>&#x2296;</mo>");
            result = result.Replace("<mo>·</mo>", "<mo>&#x22C5;</mo>");
            result = result.Replace("<mo>⋅</mo>", "<mo>&#x22C5;</mo>");
            result = result.Replace("<mo>&nbsp;</mo>", "");
            result = result.Replace("<mtext>&#x00A1;&#x00CE;</mtext>", "<mo>&#x2225;</mo>");
            return result;
        }
    }
}
