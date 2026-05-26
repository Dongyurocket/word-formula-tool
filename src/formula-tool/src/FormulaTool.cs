using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;
using System.Xml;
using System.Xml.Linq;
using System.Xml.Xsl;
using ConvertEquations;
using MTSDKDN;

namespace FormulaTool
{
    internal static class Program
    {
        private const string ToolVersion = "1.0.1";

        [STAThread]
        private static int Main(string[] args)
        {
            Console.OutputEncoding = Encoding.UTF8;
            Console.InputEncoding = Encoding.UTF8;

            try
            {
                if (args.Length == 0)
                {
                    return RunDoubleClickMode();
                }

                if (args[0] == "-h" || args[0] == "--help" || args[0] == "help")
                {
                    PrintHelp();
                    return 0;
                }

                CommandLine options = CommandLine.Parse(args);
                switch (options.Command)
                {
                    case "convert":
                        return ConvertCommand(options);
                    case "check":
                        return CheckCommand(options);
                    case "fix":
                        return FixCommand(options);
                    case "verify":
                        return VerifyCommand(options);
                    default:
                        Console.Error.WriteLine("Unknown command: " + options.Command);
                        PrintHelp();
                        return 2;
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine(ex.GetType().FullName + ": " + ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                return 1;
            }
        }

        private static int RunDoubleClickMode()
        {
            Application.EnableVisualStyles();
            using (OpenFileDialog dialog = new OpenFileDialog())
            {
                dialog.Title = "选择要转换的 Word 文档";
                dialog.Filter = "Word documents (*.docx)|*.docx";
                dialog.Multiselect = false;
                if (dialog.ShowDialog() != DialogResult.OK)
                {
                    return 0;
                }

                string input = dialog.FileName;
                string directory = Path.GetDirectoryName(input);
                string stem = Path.GetFileNameWithoutExtension(input);
                string output = Path.Combine(directory, stem + "_mathtype_fixed.docx");
                string report = Path.Combine(directory, "gb310x_formula_check.md");

                CommandLine options = new CommandLine
                {
                    Command = "convert",
                    InputPath = input,
                    OutputPath = output,
                    ReportPath = report,
                    LogPath = Path.Combine(directory, "conversion_log.json"),
                    ConfigPath = FindDefaultConfig(),
                    WorkDir = Path.Combine(directory, "formula-tool-work"),
                    EnableGb310x = true,
                    EnableMathType = true,
                    BackupOriginal = true,
                    Verify = true,
                    RenderPdf = true
                };

                int exitCode = ConvertCommand(options);
                string message = exitCode == 0
                    ? "转换完成。" + Environment.NewLine + output + Environment.NewLine + report
                    : "转换完成但存在错误或警告，请查看报告。" + Environment.NewLine + report;
                MessageBox.Show(message, "Formula Tool", MessageBoxButtons.OK, exitCode == 0 ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
                return exitCode;
            }
        }

        private static int ConvertCommand(CommandLine options)
        {
            if (string.IsNullOrEmpty(options.OutputPath))
            {
                options.OutputPath = Path.Combine(
                    Path.GetDirectoryName(Path.GetFullPath(options.InputPath)),
                    Path.GetFileNameWithoutExtension(options.InputPath) + "_mathtype_fixed.docx");
            }

            options.EnableGb310x = true;
            options.EnableMathType = true;
            options.Verify = true;

            ToolContext context = PrepareContext(options);
            ConversionRun run = ProcessDocument(context, writeOutput: true, convertToMathType: true);
            WriteArtifacts(context, run);
            PrintSummary(run);
            return run.HasErrors ? 1 : 0;
        }

        private static int CheckCommand(CommandLine options)
        {
            options.EnableGb310x = true;
            options.EnableMathType = false;
            options.Verify = true;

            ToolContext context = PrepareContext(options);
            ConversionRun run = ProcessDocument(context, writeOutput: false, convertToMathType: false);
            WriteArtifacts(context, run);
            PrintSummary(run);
            return run.HasErrors ? 1 : 0;
        }

        private static int FixCommand(CommandLine options)
        {
            if (string.IsNullOrEmpty(options.OutputPath))
            {
                options.OutputPath = Path.Combine(
                    Path.GetDirectoryName(Path.GetFullPath(options.InputPath)),
                    Path.GetFileNameWithoutExtension(options.InputPath) + "_gb310x_omml.docx");
            }

            options.EnableGb310x = true;
            options.EnableMathType = false;
            options.Verify = true;

            ToolContext context = PrepareContext(options);
            ConversionRun run = ProcessDocument(context, writeOutput: true, convertToMathType: false);
            WriteArtifacts(context, run);
            PrintSummary(run);
            return run.HasErrors ? 1 : 0;
        }

        private static int VerifyCommand(CommandLine options)
        {
            options.EnableGb310x = true;
            options.EnableMathType = false;
            options.Verify = true;

            ToolContext context = PrepareContext(options);
            ConversionRun run = new ConversionRun
            {
                ToolVersion = ToolVersion,
                InputPath = context.InputPath,
                OutputPath = context.InputPath,
                StartedAt = DateTime.Now,
                CompletedAt = DateTime.Now
            };
            Verifier.VerifyPackage(context.InputPath, run);
            Verifier.VerifyWordOpen(context.InputPath, run);
            if (options.RenderPdf)
            {
                Verifier.VerifyPdfRender(context.InputPath, context.WorkDir, run);
            }
            WriteArtifacts(context, run);
            PrintSummary(run);
            return run.HasErrors ? 1 : 0;
        }

        private static ToolContext PrepareContext(CommandLine options)
        {
            if (string.IsNullOrEmpty(options.InputPath))
            {
                throw new ArgumentException("Input .docx path is required.");
            }

            string input = Path.GetFullPath(options.InputPath);
            if (!File.Exists(input))
            {
                throw new FileNotFoundException("Input .docx not found.", input);
            }

            string output = string.IsNullOrEmpty(options.OutputPath) ? null : Path.GetFullPath(options.OutputPath);
            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            string configPath = string.IsNullOrEmpty(options.ConfigPath) ? FindDefaultConfig() : Path.GetFullPath(options.ConfigPath);
            string xslPath = string.IsNullOrEmpty(options.XslPath) ? FindDefaultXsl() : Path.GetFullPath(options.XslPath);
            string reportPath = string.IsNullOrEmpty(options.ReportPath)
                ? Path.Combine(Path.GetDirectoryName(output ?? input), "gb310x_formula_check.md")
                : Path.GetFullPath(options.ReportPath);
            string logPath = string.IsNullOrEmpty(options.LogPath)
                ? Path.Combine(Path.GetDirectoryName(output ?? input), "conversion_log.json")
                : Path.GetFullPath(options.LogPath);
            string workDir = string.IsNullOrEmpty(options.WorkDir)
                ? Path.Combine(Path.GetDirectoryName(output ?? input), "formula-tool-work")
                : Path.GetFullPath(options.WorkDir);

            Directory.CreateDirectory(workDir);
            Directory.CreateDirectory(Path.GetDirectoryName(reportPath));
            Directory.CreateDirectory(Path.GetDirectoryName(logPath));
            if (!string.IsNullOrEmpty(output))
            {
                Directory.CreateDirectory(Path.GetDirectoryName(output));
            }

            RuleConfig config = RuleConfig.Load(configPath);
            config.BackupOriginal = options.NoBackup ? false : (options.BackupOriginal || config.BackupOriginal);

            return new ToolContext
            {
                InputPath = input,
                OutputPath = output,
                ReportPath = reportPath,
                LogPath = logPath,
                WorkDir = workDir,
                XslPath = xslPath,
                Config = config,
                Options = options,
                BaseDir = baseDir
            };
        }

        private static ConversionRun ProcessDocument(ToolContext context, bool writeOutput, bool convertToMathType)
        {
            if (!File.Exists(context.XslPath))
            {
                throw new FileNotFoundException("OMML2MML.XSL not found.", context.XslPath);
            }

            ConversionRun run = new ConversionRun
            {
                ToolVersion = ToolVersion,
                InputPath = context.InputPath,
                OutputPath = writeOutput ? context.OutputPath : null,
                StartedAt = DateTime.Now,
                ConfigPath = context.Options.ConfigPath,
                XslPath = context.XslPath
            };

            string scanSource = context.InputPath;
            if (writeOutput)
            {
                if (context.Config.BackupOriginal)
                {
                    string backup = Path.Combine(Path.GetDirectoryName(context.InputPath),
                        Path.GetFileNameWithoutExtension(context.InputPath) + ".backup.docx");
                    File.Copy(context.InputPath, backup, true);
                    run.BackupPath = backup;
                }
                File.Copy(context.InputPath, context.OutputPath, true);
                scanSource = context.OutputPath;
            }

            XslCompiledTransform transform = new XslCompiledTransform();
            transform.Load(context.XslPath);

            List<FormulaRecord> records = DocxScanner.Scan(scanSource, transform, context.Config, context.WorkDir, run);
            run.Formulas.AddRange(records);

            if (writeOutput)
            {
                OmmlPackageFixer.Apply(scanSource, records, run, warnAboutOmmlOnlyFix: !convertToMathType);
            }

            if (writeOutput && convertToMathType)
            {
                MathTypeWriter.ConvertInWord(scanSource, transform, context.Config, context.WorkDir, run, context.Options.Limit);
            }

            if (context.Options.Verify)
            {
                string target = writeOutput ? context.OutputPath : context.InputPath;
                Verifier.VerifyPackage(target, run);
                Verifier.VerifyWordOpen(target, run);
                if (context.Options.RenderPdf)
                {
                    Verifier.VerifyPdfRender(target, context.WorkDir, run);
                }
                if (convertToMathType)
                {
                    if (run.RemainingOmmlCount > 0)
                    {
                        if (context.Options.Limit > 0)
                        {
                            run.Warn("Converted document still contains OMML formulas because --limit was used: " + run.RemainingOmmlCount);
                        }
                        else
                        {
                            run.Error("Converted document still contains OMML formulas: " + run.RemainingOmmlCount);
                        }
                    }
                    if (run.OleObjectCount >= 0 && run.OleObjectCount < run.ConvertedToMathTypeCount)
                    {
                        run.Error("MathType OLE count (" + run.OleObjectCount + ") is smaller than converted formula count (" + run.ConvertedToMathTypeCount + ").");
                    }
                }
            }

            run.CompletedAt = DateTime.Now;
            return run;
        }

        private static void WriteArtifacts(ToolContext context, ConversionRun run)
        {
            ReportWriter.WriteMarkdown(context.ReportPath, run);
            ReportWriter.WriteJson(context.LogPath, run);
        }

        private static void PrintSummary(ConversionRun run)
        {
            Console.WriteLine("Formula Tool " + ToolVersion);
            Console.WriteLine("Input: " + run.InputPath);
            if (!string.IsNullOrEmpty(run.OutputPath))
            {
                Console.WriteLine("Output: " + run.OutputPath);
            }
            Console.WriteLine("OMML scanned: " + run.OriginalOmmlCount);
            Console.WriteLine("MathType converted: " + run.ConvertedToMathTypeCount);
            Console.WriteLine("GB fixes: " + run.AutoFixCount);
            Console.WriteLine("Warnings: " + run.WarningCount);
            Console.WriteLine("Errors: " + run.ErrorCount);
        }

        private static string FindDefaultConfig()
        {
            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            string[] candidates =
            {
                Path.Combine(baseDir, "formula-rules.json"),
                Path.Combine(baseDir, "config", "formula-rules.json"),
                Path.Combine(Directory.GetCurrentDirectory(), "formula-rules.json"),
                Path.GetFullPath(Path.Combine(baseDir, "..", "..", "src", "formula-tool", "formula-rules.json"))
            };
            return candidates.FirstOrDefault(File.Exists) ?? candidates[0];
        }

        private static string FindDefaultXsl()
        {
            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            string[] candidates =
            {
                Path.Combine(baseDir, "OMML2MML.XSL"),
                Path.Combine(baseDir, "third_party", "omml2mml", "OMML2MML.XSL"),
                Path.Combine(Directory.GetCurrentDirectory(), "OMML2MML.XSL"),
                Path.GetFullPath(Path.Combine(baseDir, "..", "..", "src", "formula-tool", "third_party", "omml2mml", "OMML2MML.XSL"))
            };
            return candidates.FirstOrDefault(File.Exists) ?? candidates[0];
        }

        private static void PrintHelp()
        {
            Console.WriteLine("Formula Tool " + ToolVersion);
            Console.WriteLine();
            Console.WriteLine("Usage:");
            Console.WriteLine("  formula-tool convert input.docx --gb310x --mathtype --out output.docx --report report.md");
            Console.WriteLine("  formula-tool check input.docx --report gb310x_formula_check.md");
            Console.WriteLine("  formula-tool fix input.docx --out output_omml.docx");
            Console.WriteLine("  formula-tool verify input.docx --render-pdf");
            Console.WriteLine();
            Console.WriteLine("Options:");
            Console.WriteLine("  --out <path>          Output DOCX.");
            Console.WriteLine("  --report <path>       Markdown report path.");
            Console.WriteLine("  --log <path>          JSON log path.");
            Console.WriteLine("  --config <path>       Rule configuration JSON.");
            Console.WriteLine("  --xsl <path>          OMML2MML.XSL path.");
            Console.WriteLine("  --work-dir <path>     Intermediate output directory.");
            Console.WriteLine("  --no-backup           Do not create input.backup.docx.");
            Console.WriteLine("  --render-pdf          Verify LibreOffice PDF rendering.");
            Console.WriteLine("  --limit <n>           Convert only last n equations in Word/MathType pass.");
        }
    }

    internal sealed class CommandLine
    {
        public string Command;
        public string InputPath;
        public string OutputPath;
        public string ReportPath;
        public string LogPath;
        public string ConfigPath;
        public string XslPath;
        public string WorkDir;
        public bool EnableGb310x;
        public bool EnableMathType;
        public bool BackupOriginal;
        public bool NoBackup;
        public bool Verify;
        public bool RenderPdf;
        public int Limit;

        public static CommandLine Parse(string[] args)
        {
            CommandLine options = new CommandLine();
            options.Command = args.Length > 0 ? args[0].ToLowerInvariant() : "";

            int i = 1;
            while (i < args.Length)
            {
                string arg = args[i];
                if (!arg.StartsWith("--", StringComparison.Ordinal))
                {
                    if (string.IsNullOrEmpty(options.InputPath))
                    {
                        options.InputPath = arg;
                    }
                    else
                    {
                        throw new ArgumentException("Unexpected argument: " + arg);
                    }
                    i++;
                    continue;
                }

                string key = arg.Substring(2).ToLowerInvariant();
                switch (key)
                {
                    case "gb310x":
                        options.EnableGb310x = true;
                        i++;
                        break;
                    case "mathtype":
                        options.EnableMathType = true;
                        i++;
                        break;
                    case "no-backup":
                        options.BackupOriginal = false;
                        options.NoBackup = true;
                        i++;
                        break;
                    case "render-pdf":
                        options.RenderPdf = true;
                        i++;
                        break;
                    case "verify":
                        options.Verify = true;
                        i++;
                        break;
                    case "out":
                        options.OutputPath = RequireValue(args, ref i, key);
                        break;
                    case "report":
                        options.ReportPath = RequireValue(args, ref i, key);
                        break;
                    case "log":
                        options.LogPath = RequireValue(args, ref i, key);
                        break;
                    case "config":
                        options.ConfigPath = RequireValue(args, ref i, key);
                        break;
                    case "xsl":
                        options.XslPath = RequireValue(args, ref i, key);
                        break;
                    case "work-dir":
                        options.WorkDir = RequireValue(args, ref i, key);
                        break;
                    case "limit":
                        int limit;
                        if (!int.TryParse(RequireValue(args, ref i, key), out limit))
                        {
                            throw new ArgumentException("--limit must be an integer.");
                        }
                        options.Limit = limit;
                        break;
                    default:
                        throw new ArgumentException("Unknown option: " + arg);
                }
            }

            return options;
        }

        private static string RequireValue(string[] args, ref int index, string key)
        {
            if (index + 1 >= args.Length)
            {
                throw new ArgumentException("--" + key + " requires a value.");
            }
            string value = args[index + 1];
            index += 2;
            return value;
        }
    }

    internal sealed class ToolContext
    {
        public string InputPath;
        public string OutputPath;
        public string ReportPath;
        public string LogPath;
        public string WorkDir;
        public string XslPath;
        public string BaseDir;
        public RuleConfig Config;
        public CommandLine Options;
    }

    internal sealed class RuleConfig
    {
        public List<string> UprightFunctions = new List<string> { "sin", "cos", "tan", "log", "ln", "exp", "max", "min", "arctan2" };
        public List<string> UprightAbbreviations = new List<string> { "RMSE", "SSIM", "CTI" };
        public List<string> Units = new List<string> { "m", "km", "s", "min", "kg", "K", "Pa", "N", "J", "W" };
        public Dictionary<string, string> ReplaceSymbols = new Dictionary<string, string> { { "∘", "°" } };
        public List<string> RemoveSpaceChars = new List<string> { "\u200B", "\u2001", "\u2003", "\u2005" };
        public bool AutoFix = true;
        public bool BackupOriginal = true;

        public static RuleConfig Load(string path)
        {
            RuleConfig config = new RuleConfig();
            if (string.IsNullOrEmpty(path) || !File.Exists(path))
            {
                return config;
            }

            string json = File.ReadAllText(path, Encoding.UTF8);
            config.UprightFunctions = ReadStringArray(json, "uprightFunctions", config.UprightFunctions);
            config.UprightAbbreviations = ReadStringArray(json, "uprightAbbreviations", config.UprightAbbreviations);
            config.Units = ReadStringArray(json, "units", config.Units);
            config.RemoveSpaceChars = ReadStringArray(json, "removeSpaceChars", config.RemoveSpaceChars).Select(UnescapeJsonValue).ToList();
            config.ReplaceSymbols = ReadStringMap(json, "replaceSymbols", config.ReplaceSymbols);
            config.AutoFix = ReadBool(json, "autoFix", config.AutoFix);
            config.BackupOriginal = ReadBool(json, "backupOriginal", config.BackupOriginal);
            return config;
        }

        private static bool ReadBool(string json, string key, bool fallback)
        {
            Match match = Regex.Match(json, "\"" + Regex.Escape(key) + "\"\\s*:\\s*(true|false)", RegexOptions.IgnoreCase);
            return match.Success ? string.Equals(match.Groups[1].Value, "true", StringComparison.OrdinalIgnoreCase) : fallback;
        }

        private static List<string> ReadStringArray(string json, string key, List<string> fallback)
        {
            Match match = Regex.Match(json, "\"" + Regex.Escape(key) + "\"\\s*:\\s*\\[(.*?)\\]", RegexOptions.Singleline);
            if (!match.Success)
            {
                return new List<string>(fallback);
            }

            List<string> values = new List<string>();
            foreach (Match item in Regex.Matches(match.Groups[1].Value, "\"((?:\\\\.|[^\"])*)\""))
            {
                values.Add(UnescapeJsonValue(item.Groups[1].Value));
            }
            return values.Count == 0 ? new List<string>(fallback) : values;
        }

        private static Dictionary<string, string> ReadStringMap(string json, string key, Dictionary<string, string> fallback)
        {
            Match match = Regex.Match(json, "\"" + Regex.Escape(key) + "\"\\s*:\\s*\\{(.*?)\\}", RegexOptions.Singleline);
            if (!match.Success)
            {
                return new Dictionary<string, string>(fallback);
            }

            Dictionary<string, string> map = new Dictionary<string, string>();
            foreach (Match item in Regex.Matches(match.Groups[1].Value, "\"((?:\\\\.|[^\"])*)\"\\s*:\\s*\"((?:\\\\.|[^\"])*)\""))
            {
                map[UnescapeJsonValue(item.Groups[1].Value)] = UnescapeJsonValue(item.Groups[2].Value);
            }
            return map.Count == 0 ? new Dictionary<string, string>(fallback) : map;
        }

        private static string UnescapeJsonValue(string value)
        {
            return Regex.Replace(value, "\\\\u([0-9a-fA-F]{4})", m => ((char)Convert.ToInt32(m.Groups[1].Value, 16)).ToString())
                .Replace("\\\"", "\"")
                .Replace("\\\\", "\\");
        }
    }

    internal sealed class ConversionRun
    {
        public string ToolVersion;
        public string InputPath;
        public string OutputPath;
        public string BackupPath;
        public string ConfigPath;
        public string XslPath;
        public DateTime StartedAt;
        public DateTime CompletedAt;
        public int OriginalOmmlCount;
        public int ConvertedToMathTypeCount;
        public int RemainingOmmlCount = -1;
        public int OleObjectCount = -1;
        public int SpecialSpaceCount;
        public int ReplacementCharCount;
        public int AutoFixCount;
        public int WarningCount;
        public int ErrorCount;
        public int PdfPageCount = -1;
        public int WordPageCount = -1;
        public readonly List<FormulaRecord> Formulas = new List<FormulaRecord>();
        public readonly List<string> Warnings = new List<string>();
        public readonly List<string> Errors = new List<string>();

        public bool HasErrors { get { return ErrorCount > 0 || Errors.Count > 0; } }

        public void Warn(string message)
        {
            Warnings.Add(message);
            WarningCount++;
        }

        public void Error(string message)
        {
            Errors.Add(message);
            ErrorCount++;
        }
    }

    internal sealed class FormulaRecord
    {
        public int Index;
        public string PartName;
        public string Source = "OMML";
        public string OmmlPath;
        public string MathMlPath;
        public bool MathmlSanitized;
        public bool ConvertedToMathType;
        public readonly List<string> GbFixes = new List<string>();
        public readonly List<string> Warnings = new List<string>();
        public readonly List<string> Errors = new List<string>();
        public string TextBefore;
        public string TextAfter;
    }

    internal static class DocxScanner
    {
        private static readonly XNamespace M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        public static List<FormulaRecord> Scan(string docxPath, XslCompiledTransform transform, RuleConfig config, string workDir, ConversionRun run)
        {
            string mathmlDir = Path.Combine(workDir, "mathml_gb310x");
            string ommlDir = Path.Combine(workDir, "omml_source");
            Directory.CreateDirectory(mathmlDir);
            Directory.CreateDirectory(ommlDir);

            List<FormulaRecord> formulas = new List<FormulaRecord>();
            using (ZipArchive archive = ZipFile.OpenRead(docxPath))
            {
                foreach (ZipArchiveEntry entry in archive.Entries.OrderBy(e => e.FullName))
                {
                    if (!IsWordXmlPart(entry.FullName))
                    {
                        continue;
                    }

                    XDocument doc;
                    using (Stream stream = entry.Open())
                    {
                        doc = XDocument.Load(stream, LoadOptions.PreserveWhitespace);
                    }

                    foreach (XElement omath in doc.Descendants(M + "oMath"))
                    {
                        FormulaRecord record = new FormulaRecord();
                        record.Index = formulas.Count + 1;
                        record.PartName = entry.FullName;
                        record.TextBefore = NormalizeFormulaText(string.Concat(omath.Descendants(M + "t").Select(t => t.Value)));

                        string ommlXml = omath.ToString(SaveOptions.DisableFormatting);
                        record.OmmlPath = Path.Combine(ommlDir, "eq" + record.Index.ToString("000") + ".omml.xml");
                        File.WriteAllText(record.OmmlPath, ommlXml, Encoding.UTF8);

                        try
                        {
                            XElement math = OmmlToMathmlConverter.Convert(ommlXml, transform);
                            MathmlSanitizer.Sanitize(math, config, record);
                            Gb310xRuleEngine.Apply(math, config, record);
                            record.TextAfter = NormalizeFormulaText(string.Concat(math.Descendants().Where(e => e.Name.LocalName == "mi" || e.Name.LocalName == "mo" || e.Name.LocalName == "mn" || e.Name.LocalName == "mtext").Select(e => e.Value)));

                            record.MathMlPath = Path.Combine(mathmlDir, "eq" + record.Index.ToString("000") + ".xml");
                            File.WriteAllText(record.MathMlPath, XmlUtil.ToXml(math), new UTF8Encoding(false));
                            record.MathmlSanitized = true;
                        }
                        catch (Exception ex)
                        {
                            record.Errors.Add(ex.Message);
                            run.Error("Equation " + record.Index + " MathML conversion failed: " + ex.Message);
                        }

                        formulas.Add(record);
                    }
                }
            }

            run.OriginalOmmlCount = formulas.Count;
            run.AutoFixCount = formulas.Sum(f => f.GbFixes.Count);
            run.WarningCount += formulas.Sum(f => f.Warnings.Count);
            run.ErrorCount += formulas.Sum(f => f.Errors.Count);
            return formulas;
        }

        private static bool IsWordXmlPart(string name)
        {
            if (!name.StartsWith("word/", StringComparison.OrdinalIgnoreCase) || !name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            string file = Path.GetFileName(name).ToLowerInvariant();
            return file == "document.xml"
                || file.StartsWith("header")
                || file.StartsWith("footer")
                || file == "footnotes.xml"
                || file == "endnotes.xml"
                || file == "comments.xml";
        }

        public static string NormalizeFormulaText(string value)
        {
            if (value == null)
            {
                return "";
            }
            return Regex.Replace(value, "[\\r\\n\\t\\a\\v\\u200B\\u2001\\u2003\\u2005]+", " ").Trim();
        }
    }

    internal static class OmmlToMathmlConverter
    {
        private const string MathMlNs = "http://www.w3.org/1998/Math/MathML";

        public static XElement Convert(string ommlXml, XslCompiledTransform transform)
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
            root.Name = XName.Get(root.Name.LocalName, MathMlNs);
            root.SetAttributeValue("xmlns", MathMlNs);
            NormalizeNamespaces(root);
            WrapTopLevelMathNodes(root);
            return root;
        }

        private static void NormalizeNamespaces(XElement element)
        {
            element.Name = XName.Get(element.Name.LocalName, MathMlNs);
            foreach (XElement child in element.Elements())
            {
                NormalizeNamespaces(child);
            }
        }

        private static XElement RemovePrefixes(XElement element)
        {
            XElement copy = new XElement(element.Name.Namespace + element.Name.LocalName);
            foreach (XAttribute attr in element.Attributes())
            {
                if (!attr.IsNamespaceDeclaration)
                {
                    copy.Add(new XAttribute(attr.Name, attr.Value));
                }
            }
            foreach (XNode node in element.Nodes())
            {
                XElement child = node as XElement;
                copy.Add(child != null ? RemovePrefixes(child) : node);
            }
            return copy;
        }

        private static void WrapTopLevelMathNodes(XElement root)
        {
            List<XNode> nodes = root.Nodes().ToList();
            int elementCount = nodes.Count(n => n is XElement);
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
    }

    internal static class MathmlSanitizer
    {
        public static void Sanitize(XElement root, RuleConfig config, FormulaRecord record)
        {
            foreach (XElement element in root.DescendantsAndSelf().ToList())
            {
                if (!element.HasElements)
                {
                    string original = element.Value;
                    string value = original;
                    bool removedRiskSpace = false;
                    foreach (string space in config.RemoveSpaceChars)
                    {
                        if (!string.IsNullOrEmpty(space) && value.Contains(space))
                        {
                            value = value.Replace(space, "");
                            removedRiskSpace = true;
                        }
                    }
                    foreach (KeyValuePair<string, string> pair in config.ReplaceSymbols)
                    {
                        if (value.Contains(pair.Key))
                        {
                            value = value.Replace(pair.Key, pair.Value);
                        }
                    }
                    if (value != original)
                    {
                        if (removedRiskSpace && value.Length == 0 && (element.Name.LocalName == "mo" || element.Name.LocalName == "mtext"))
                        {
                            element.Remove();
                        }
                        else
                        {
                            element.Value = value;
                        }
                        record.GbFixes.Add(removedRiskSpace ? "remove-special-space" : "sanitize-special-character");
                    }
                }
            }

            RemoveSpaceOnlyTokens(root, record);
            RemoveTerminalPunctuation(root, record);
            PreprocessMathTypeRiskCharacters(root, record);
        }

        private static void RemoveSpaceOnlyTokens(XElement root, FormulaRecord record)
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
                bool containsRiskSpace = value.IndexOf('\u200B') >= 0 || value.IndexOf('\u2001') >= 0 || value.IndexOf('\u2003') >= 0 || value.IndexOf('\u2005') >= 0;
                if (containsRiskSpace && value.All(ch => char.IsWhiteSpace(ch) || ch == '\u200B' || ch == '\u2001' || ch == '\u2003' || ch == '\u2005'))
                {
                    element.Remove();
                    record.GbFixes.Add("remove-space-only-token");
                }
            }
        }

        private static void RemoveTerminalPunctuation(XElement root, FormulaRecord record)
        {
            XElement last = root.Descendants().LastOrDefault(e => e.Name.LocalName == "mo" && (e.Value == "." || e.Value == "," || e.Value == "，" || e.Value == "。"));
            if (last == null)
            {
                return;
            }

            bool hasContentAfter = HasContentAfter(last, root);
            if (!hasContentAfter)
            {
                last.Remove();
                record.GbFixes.Add("remove-terminal-punctuation");
            }
        }

        private static bool HasContentAfter(XElement element, XElement root)
        {
            XElement current = element;
            while (current != null && current != root)
            {
                if (current.ElementsAfterSelf().Any(e => !string.IsNullOrWhiteSpace(e.Value)))
                {
                    return true;
                }
                current = current.Parent;
            }
            return false;
        }

        private static void PreprocessMathTypeRiskCharacters(XElement root, FormulaRecord record)
        {
            Dictionary<string, string> replacements = new Dictionary<string, string>
            {
                { "∆", "\u0394" },
                { "⪈", "\u2269" },
                { "⪇", "\u2268" },
                { "≢", "\u2260" },
                { "⊝", "\u2296" },
                { "·", "\u22C5" },
                { "⋅", "\u22C5" }
            };

            foreach (XElement element in root.DescendantsAndSelf())
            {
                if (element.HasElements)
                {
                    continue;
                }
                string value = element.Value;
                string changed = value;
                foreach (KeyValuePair<string, string> replacement in replacements)
                {
                    changed = changed.Replace(replacement.Key, replacement.Value);
                }
                if (changed != value)
                {
                    element.Value = changed;
                    record.GbFixes.Add("mathtype-character-map");
                }
            }
            NormalizeHatAccents(root, record);
        }

        private static void NormalizeHatAccents(XElement root, FormulaRecord record)
        {
            foreach (XElement mover in root.Descendants().Where(e => e.Name.LocalName == "mover").ToList())
            {
                List<XElement> children = mover.Elements().ToList();
                if (children.Count != 2)
                {
                    continue;
                }
                XElement accent = children[1];
                if (accent.Name.LocalName != "mo" || accent.Value != "^")
                {
                    continue;
                }

                XElement baseElement = UnwrapSingleMrow(children[0]);
                XElement replacement = new XElement(XName.Get("msup", mover.Name.NamespaceName),
                    new XElement(baseElement),
                    new XElement(XName.Get("mo", mover.Name.NamespaceName), "^"));
                mover.ReplaceWith(replacement);
                record.GbFixes.Add("normalize-hat-accent");
            }
        }

        private static XElement UnwrapSingleMrow(XElement element)
        {
            XElement current = element;
            while (current.Name.LocalName == "mrow" && current.Elements().Count() == 1 && !current.Nodes().OfType<XText>().Any(t => !string.IsNullOrWhiteSpace(t.Value)))
            {
                current = current.Elements().First();
            }
            return current;
        }
    }

    internal static class Gb310xRuleEngine
    {
        private const string MathMlNs = "http://www.w3.org/1998/Math/MathML";

        public static void Apply(XElement root, RuleConfig config, FormulaRecord record)
        {
            if (!config.AutoFix)
            {
                record.Warnings.Add("autoFix disabled; GB 310x checks were reported only.");
                return;
            }

            foreach (string token in config.UprightFunctions.Distinct().OrderByDescending(s => s.Length))
            {
                NormalizeMathText(root, token, "function-upright", record);
            }
            foreach (string token in config.UprightAbbreviations.Distinct().OrderByDescending(s => s.Length))
            {
                NormalizeMathText(root, token, "abbreviation-upright", record);
            }
            foreach (string token in config.Units.Distinct().OrderByDescending(s => s.Length))
            {
                NormalizeMathText(root, token, "unit-upright", record, requireIdentifierBoundary: true);
            }

            ReportLikelyManualItems(root, record);
        }

        private static void NormalizeMathText(XElement root, string token, string fixName, FormulaRecord record, bool requireIdentifierBoundary = false)
        {
            List<XElement> elements = root.Descendants().Where(e => e.Name.LocalName == "mi" || e.Name.LocalName == "mtext").ToList();
            for (int i = 0; i <= elements.Count - token.Length; i++)
            {
                if (elements.Skip(i).Take(token.Length).Any(e => e.Parent == null))
                {
                    continue;
                }

                StringBuilder joined = new StringBuilder();
                for (int j = 0; j < token.Length; j++)
                {
                    joined.Append(elements[i + j].Value);
                }
                if (!string.Equals(joined.ToString(), token, StringComparison.Ordinal))
                {
                    continue;
                }
                if (requireIdentifierBoundary && IsInsideIdentifier(elements, i, token.Length))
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
                record.GbFixes.Add(fixName + ":" + token);
            }
        }

        private static bool IsInsideIdentifier(List<XElement> elements, int start, int length)
        {
            XElement previous = start > 0 ? elements[start - 1] : null;
            XElement next = start + length < elements.Count ? elements[start + length] : null;
            bool previousIdentifier = previous != null && IsIdentifierText(previous.Value);
            bool nextIdentifier = next != null && IsIdentifierText(next.Value);
            return previousIdentifier || nextIdentifier;
        }

        private static bool IsIdentifierText(string value)
        {
            if (string.IsNullOrEmpty(value))
            {
                return false;
            }
            return value.Any(ch => char.IsLetter(ch) || (ch >= '\u0370' && ch <= '\u03FF') || (ch >= '\u4e00' && ch <= '\u9fff'));
        }

        private static void ReportLikelyManualItems(XElement root, FormulaRecord record)
        {
            foreach (XElement sub in root.Descendants().Where(e => e.Name.LocalName == "msub"))
            {
                string text = string.Concat(sub.Descendants().Where(e => e.Name.LocalName == "mi" || e.Name.LocalName == "mtext").Select(e => e.Value));
                if (Regex.IsMatch(text, "[\u4e00-\u9fff]"))
                {
                    record.Warnings.Add("中文说明性下标需要人工确认正体/斜体: " + text);
                }
            }

            string flat = string.Concat(root.Descendants().Where(e => !e.HasElements).Select(e => e.Value));
            if (Regex.IsMatch(flat, "\\d(?:m|km|s|min|kg|K|Pa|N|J|W)\\b"))
            {
                record.Warnings.Add("数值与单位之间可能缺少空格: " + flat);
            }
            if (flat.Contains("→") || flat.Contains("\u20D7"))
            {
                record.Warnings.Add("矢量样式可能需要人工确认粗斜体。");
            }
        }
    }

    internal static class OmmlPackageFixer
    {
        private static readonly XNamespace M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private static readonly char[] RiskSpaceChars = { '\u200B', '\u2001', '\u2003', '\u2005' };

        public static void Apply(string docxPath, List<FormulaRecord> records, ConversionRun run, bool warnAboutOmmlOnlyFix)
        {
            int sanitizedXmlValues = 0;
            using (ZipArchive archive = ZipFile.Open(docxPath, ZipArchiveMode.Update))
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
                    foreach (XElement element in doc.Descendants().Where(e => !e.HasElements).ToList())
                    {
                        string original = element.Value;
                        string value = SanitizeText(original);
                        if (value != original)
                        {
                            element.Value = value;
                            changed = true;
                            sanitizedXmlValues++;
                        }
                    }

                    foreach (XAttribute attribute in doc.Descendants().SelectMany(e => e.Attributes()).Where(a => !a.IsNamespaceDeclaration).ToList())
                    {
                        string original = attribute.Value;
                        string value = SanitizeText(original);
                        if (value != original)
                        {
                            attribute.Value = value;
                            changed = true;
                            sanitizedXmlValues++;
                        }
                    }

                    foreach (XElement omath in doc.Descendants(M + "oMath").ToList())
                    {
                        string mathText = DocxScanner.NormalizeFormulaText(string.Concat(omath.Descendants(M + "t").Select(x => x.Value)));
                        if (mathText == "∗" || mathText == "*")
                        {
                            XElement previousRun = omath.ElementsBeforeSelf(W + "r").LastOrDefault();
                            XElement previousText = previousRun == null ? null : previousRun.Descendants(W + "t").LastOrDefault();
                            if (previousText != null && previousText.Value.EndsWith("A", StringComparison.Ordinal))
                            {
                                previousText.Value = previousText.Value.Substring(0, previousText.Value.Length - 1) + "A*";
                                omath.Remove();
                                changed = true;
                            }
                        }
                    }

                    if (changed)
                    {
                        ReplaceEntry(archive, entry, doc);
                    }
                }
            }

            if (sanitizedXmlValues > 0)
            {
                run.Warn("Removed special spaces or normalized symbols in " + sanitizedXmlValues + " package XML value(s).");
            }
            if (warnAboutOmmlOnlyFix)
            {
                run.Warn("fix command normalizes OMML text in-place; MathML-level style changes are reported and used for MathType conversion.");
            }
        }

        private static string SanitizeText(string value)
        {
            if (string.IsNullOrEmpty(value))
            {
                return value;
            }

            foreach (char ch in RiskSpaceChars)
            {
                value = value.Replace(ch.ToString(), "");
            }
            return value.Replace("∘", "°");
        }

        private static void ReplaceEntry(ZipArchive archive, ZipArchiveEntry entry, XDocument doc)
        {
            string name = entry.FullName;
            entry.Delete();
            ZipArchiveEntry replacement = archive.CreateEntry(name, CompressionLevel.Optimal);
            XmlWriterSettings settings = new XmlWriterSettings();
            settings.OmitXmlDeclaration = true;
            settings.Encoding = new UTF8Encoding(false);
            using (Stream stream = replacement.Open())
            using (XmlWriter writer = XmlWriter.Create(stream, settings))
            {
                doc.Save(writer);
            }
        }
    }

    internal static class MathTypeWriter
    {
        private const string PkgNs = "http://schemas.microsoft.com/office/2006/xmlPackage";
        private const string OmmlNs = "http://schemas.openxmlformats.org/officeDocument/2006/math";

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool SetDllDirectory(string lpPathName);

        public static void ConvertInWord(string docxPath, XslCompiledTransform transform, RuleConfig config, string workDir, ConversionRun run, int limit)
        {
            string mathTypeDllDir = Environment.Is64BitProcess
                ? @"C:\Program Files (x86)\MathType\System\64"
                : @"C:\Program Files (x86)\MathType\System\32";
            if (Directory.Exists(mathTypeDllDir))
            {
                SetDllDirectory(mathTypeDllDir);
            }
            else if (Directory.Exists(@"C:\Program Files (x86)\MathType\System"))
            {
                SetDllDirectory(@"C:\Program Files (x86)\MathType\System");
            }

            Type wordType = Type.GetTypeFromProgID("Word.Application");
            if (wordType == null)
            {
                run.Error("Word.Application COM server was not found. MathType conversion requires desktop Word.");
                return;
            }

            dynamic word = null;
            dynamic doc = null;
            ConvertEquation converter = new ConvertEquation();
            List<int> failed = new List<int>();

            try
            {
                word = Activator.CreateInstance(wordType);
                word.Visible = false;
                word.DisplayAlerts = 0;
                doc = word.Documents.Open(docxPath, false, false, false);

                int originalCount = (int)doc.OMaths.Count;
                run.OriginalOmmlCount = Math.Max(run.OriginalOmmlCount, originalCount);
                int minimumIndex = 1;
                if (run.Formulas.Count > 0 && run.Formulas.Count != originalCount)
                {
                    run.Warn("Package scan counted " + run.Formulas.Count + " equations, Word OMaths counted " + originalCount + ". Word conversion only sees main document story ranges.");
                }

                if (limit > 0 && limit < originalCount)
                {
                    minimumIndex = originalCount - limit + 1;
                }

                for (int i = originalCount; i >= minimumIndex; i--)
                {
                    try
                    {
                        dynamic omath = doc.OMaths.Item(i);
                        if (TryCollapseAStar(doc, omath, run))
                        {
                            continue;
                        }
                        string ommlXml = ExtractFirstOmml((string)omath.Range.WordOpenXML);
                        XElement math = OmmlToMathmlConverter.Convert(ommlXml, transform);
                        FormulaRecord record = run.Formulas.FirstOrDefault(f => f.Index == i);
                        FormulaRecord workingRecord = record ?? new FormulaRecord { Index = i, Source = "OMML" };
                        if (record != null)
                        {
                            workingRecord = new FormulaRecord { Index = i, Source = record.Source, PartName = record.PartName };
                        }
                        MathmlSanitizer.Sanitize(math, config, workingRecord);
                        Gb310xRuleEngine.Apply(math, config, workingRecord);
                        string mathml = XmlUtil.ToXml(math);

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
                            workingRecord.Errors.Add("MathType SDK conversion failed.");
                            if (record != null)
                            {
                                record.Errors.Add("MathType SDK conversion failed.");
                            }
                            run.Error("MathType SDK conversion failed at equation " + i + ".");
                            continue;
                        }

                        dynamic insertRange = doc.Range(insertAt, insertAt);
                        insertRange.Select();
                        Thread.Sleep(80);
                        PasteWithRetry(word, 4);
                        Clipboard.Clear();

                        if (record == null)
                        {
                            record = workingRecord;
                        }
                        record.ConvertedToMathType = true;
                        run.ConvertedToMathTypeCount++;
                        if (!run.Formulas.Contains(record))
                        {
                            run.Formulas.Add(record);
                        }
                    }
                    catch (Exception ex)
                    {
                        failed.Add(i);
                        run.Error("Error at equation " + i + ": " + ex.Message);
                    }
                }

                RetryComAction(() => doc.Save(), "Word document save");
                run.RemainingOmmlCount = RetryComValue(() => (int)doc.OMaths.Count, "Word OMath count");
            }
            finally
            {
                if (doc != null)
                {
                    try { doc.Close(false); } catch { }
                    try { Marshal.FinalReleaseComObject(doc); } catch { }
                }
                if (word != null)
                {
                    try { word.Quit(false); } catch { }
                    try { Marshal.FinalReleaseComObject(word); } catch { }
                }
            }

            PostProcessResidualStarOmml(docxPath, run);
        }

        private static bool TryCollapseAStar(dynamic doc, dynamic omath, ConversionRun run)
        {
            string text = DocxScanner.NormalizeFormulaText((string)omath.Range.Text);
            string wordOpenXml = "";
            try { wordOpenXml = (string)omath.Range.WordOpenXML; } catch { }
            if (!(text == "*" || text == "∗" || wordOpenXml.Contains("\u200B")))
            {
                return false;
            }

            int start = (int)omath.Range.Start;
            int end = (int)omath.Range.End;
            int lookStart = Math.Max(0, start - 8);
            dynamic before = doc.Range(lookStart, start);
            string beforeText = before.Text ?? "";
            int aOffset = beforeText.LastIndexOf('A');
            if (aOffset >= 0)
            {
                try
                {
                    dynamic replace = doc.Range(lookStart + aOffset, end);
                    replace.Text = "A*";
                    run.Warn("Collapsed an A* algorithm marker that had been split into a standalone formula.");
                    return true;
                }
                catch
                {
                }
            }

            if (text == "*" || text == "∗")
            {
                try
                {
                    dynamic replaceFormula = doc.Range(start, end);
                    replaceFormula.Text = "*";
                    run.Warn("Converted a zero-width-star formula marker to plain text.");
                    return true;
                }
                catch
                {
                    try
                    {
                        omath.Range.Select();
                        dynamic app = doc.Application;
                        app.Selection.TypeText("*");
                        run.Warn("Converted a zero-width-star formula marker to plain text via selection.");
                        return true;
                    }
                    catch
                    {
                    }
                }
            }

            return false;
        }

        private static void PostProcessResidualStarOmml(string docxPath, ConversionRun run)
        {
            XNamespace m = "http://schemas.openxmlformats.org/officeDocument/2006/math";
            XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            int converted = 0;

            using (ZipArchive archive = ZipFile.Open(docxPath, ZipArchiveMode.Update))
            {
                foreach (ZipArchiveEntry entry in archive.Entries.ToList())
                {
                    if (!entry.FullName.StartsWith("word/", StringComparison.OrdinalIgnoreCase) || !entry.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    XDocument document;
                    using (Stream stream = entry.Open())
                    {
                        document = XDocument.Load(stream, LoadOptions.PreserveWhitespace);
                    }

                    bool changed = false;
                    foreach (XElement omath in document.Descendants(m + "oMath").ToList())
                    {
                        string text = DocxScanner.NormalizeFormulaText(string.Concat(omath.Descendants(m + "t").Select(t => t.Value)));
                        if (text != "*" && text != "∗")
                        {
                            continue;
                        }

                        omath.ReplaceWith(new XElement(w + "r", new XElement(w + "t", "*")));
                        converted++;
                        changed = true;
                    }

                    foreach (XElement para in document.Descendants(m + "oMathPara").ToList())
                    {
                        if (!para.Descendants(m + "oMath").Any() && !para.Descendants(w + "t").Any())
                        {
                            para.Remove();
                            changed = true;
                        }
                    }

                    if (changed)
                    {
                        string name = entry.FullName;
                        entry.Delete();
                        ZipArchiveEntry replacement = archive.CreateEntry(name, CompressionLevel.Optimal);
                        XmlWriterSettings settings = new XmlWriterSettings();
                        settings.OmitXmlDeclaration = true;
                        settings.Encoding = new UTF8Encoding(false);
                        using (Stream stream = replacement.Open())
                        using (XmlWriter writer = XmlWriter.Create(stream, settings))
                        {
                            document.Save(writer);
                        }
                    }
                }
            }

            if (converted > 0)
            {
                run.Warn("Converted " + converted + " residual plain-star OMML marker(s) to normal text after Word save.");
            }
        }

        private static void RetryComAction(Action action, string operation)
        {
            RetryComValue<object>(() =>
            {
                action();
                return null;
            }, operation);
        }

        private static T RetryComValue<T>(Func<T> action, string operation)
        {
            Exception last = null;
            for (int attempt = 1; attempt <= 8; attempt++)
            {
                try
                {
                    return action();
                }
                catch (COMException ex)
                {
                    last = ex;
                    Thread.Sleep(300 * attempt);
                }
            }
            throw new InvalidOperationException(operation + " failed after retries.", last);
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
            throw new InvalidOperationException("Word paste failed after " + attempts + " attempts.", last);
        }

        private static void TryUndo(dynamic word)
        {
            try { word.Undo(); } catch { }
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
                throw new InvalidOperationException("No m:oMath node found in selected WordOpenXML.");
            }
            return node.OuterXml;
        }
    }

    internal static class Verifier
    {
        private static readonly XNamespace M = "http://schemas.openxmlformats.org/officeDocument/2006/math";

        public static void VerifyPackage(string docxPath, ConversionRun run)
        {
            int omml = 0;
            int ole = 0;
            int specialSpaces = 0;
            int replacement = 0;

            using (ZipArchive archive = ZipFile.OpenRead(docxPath))
            {
                foreach (ZipArchiveEntry entry in archive.Entries)
                {
                    if (entry.FullName.StartsWith("word/", StringComparison.OrdinalIgnoreCase) && entry.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                    {
                        string text;
                        using (StreamReader reader = new StreamReader(entry.Open(), Encoding.UTF8, true))
                        {
                            text = reader.ReadToEnd();
                        }
                        specialSpaces += CountAny(text, new[] { '\u200B', '\u2001', '\u2003', '\u2005' });
                        replacement += text.Count(ch => ch == '\uFFFD');
                        try
                        {
                            XDocument doc = XDocument.Parse(text, LoadOptions.PreserveWhitespace);
                            omml += doc.Descendants(M + "oMath").Count();
                        }
                        catch
                        {
                        }
                    }
                    if (entry.FullName.StartsWith("word/embeddings/", StringComparison.OrdinalIgnoreCase))
                    {
                        ole++;
                    }
                }
            }

            run.RemainingOmmlCount = omml;
            run.OleObjectCount = ole;
            run.SpecialSpaceCount = specialSpaces;
            run.ReplacementCharCount = replacement;

            if (specialSpaces > 0)
            {
                run.Error("Special space characters remain: " + specialSpaces);
            }
            if (replacement > 0)
            {
                run.Error("Replacement characters remain: " + replacement);
            }
        }

        public static void VerifyWordOpen(string docxPath, ConversionRun run)
        {
            Type wordType = Type.GetTypeFromProgID("Word.Application");
            if (wordType == null)
            {
                run.Warn("Word.Application COM server not found; skipped Word open verification.");
                return;
            }

            dynamic word = null;
            dynamic doc = null;
            try
            {
                word = Activator.CreateInstance(wordType);
                word.Visible = false;
                word.DisplayAlerts = 0;
                doc = word.Documents.Open(docxPath, false, true, false);
                try
                {
                    run.WordPageCount = (int)doc.ComputeStatistics(2);
                }
                catch
                {
                }
            }
            catch (Exception ex)
            {
                run.Error("Word open verification failed: " + ex.Message);
            }
            finally
            {
                if (doc != null) { try { doc.Close(false); } catch { } try { Marshal.FinalReleaseComObject(doc); } catch { } }
                if (word != null) { try { word.Quit(false); } catch { } try { Marshal.FinalReleaseComObject(word); } catch { } }
            }
        }

        public static void VerifyPdfRender(string docxPath, string workDir, ConversionRun run)
        {
            string soffice = FindExecutable("soffice.com") ?? FindExecutable("soffice.exe");
            if (soffice == null)
            {
                run.Warn("LibreOffice soffice was not found; skipped PDF render verification.");
                return;
            }

            string renderDir = Path.Combine(workDir, "render_check");
            Directory.CreateDirectory(renderDir);

            ProcessStartInfo psi = new ProcessStartInfo();
            psi.FileName = soffice;
            psi.Arguments = "--headless --convert-to pdf --outdir \"" + renderDir + "\" \"" + docxPath + "\"";
            psi.UseShellExecute = false;
            psi.RedirectStandardOutput = true;
            psi.RedirectStandardError = true;
            psi.CreateNoWindow = true;
            using (Process process = Process.Start(psi))
            {
                process.WaitForExit(120000);
                if (!process.HasExited)
                {
                    try { process.Kill(); } catch { }
                    run.Error("LibreOffice PDF export timed out.");
                    return;
                }
                if (process.ExitCode != 0)
                {
                    run.Error("LibreOffice PDF export failed: " + process.StandardError.ReadToEnd());
                    return;
                }
            }

            string pdf = Path.Combine(renderDir, Path.GetFileNameWithoutExtension(docxPath) + ".pdf");
            if (!File.Exists(pdf))
            {
                run.Error("LibreOffice did not create PDF: " + pdf);
                return;
            }

            string copy = Path.Combine(Path.GetDirectoryName(docxPath), "render_check.pdf");
            try { File.Copy(pdf, copy, true); } catch { }
            run.PdfPageCount = CountPdfPages(pdf);
            if (run.WordPageCount > 0 && run.PdfPageCount > 0 && run.WordPageCount != run.PdfPageCount)
            {
                run.Warn("PDF page count (" + run.PdfPageCount + ") differs from Word page count (" + run.WordPageCount + ").");
            }
        }

        private static int CountAny(string text, char[] chars)
        {
            int count = 0;
            foreach (char ch in text)
            {
                if (chars.Contains(ch))
                {
                    count++;
                }
            }
            return count;
        }

        private static string FindExecutable(string name)
        {
            string path = Environment.GetEnvironmentVariable("PATH") ?? "";
            foreach (string dir in path.Split(Path.PathSeparator))
            {
                try
                {
                    string candidate = Path.Combine(dir.Trim(), name);
                    if (File.Exists(candidate))
                    {
                        return candidate;
                    }
                }
                catch
                {
                }
            }
            string libre = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "LibreOffice", "program", name);
            return File.Exists(libre) ? libre : null;
        }

        private static int CountPdfPages(string pdfPath)
        {
            byte[] bytes = File.ReadAllBytes(pdfPath);
            string text = Encoding.ASCII.GetString(bytes);
            return Regex.Matches(text, @"/Type\s*/Page\b").Count;
        }
    }

    internal static class ReportWriter
    {
        public static void WriteMarkdown(string path, ConversionRun run)
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("# GB 310x Formula Check Report");
            sb.AppendLine();
            sb.AppendLine("- Tool version: " + run.ToolVersion);
            sb.AppendLine("- Started: " + run.StartedAt.ToString("yyyy-MM-dd HH:mm:ss"));
            sb.AppendLine("- Completed: " + run.CompletedAt.ToString("yyyy-MM-dd HH:mm:ss"));
            sb.AppendLine("- Input: `" + run.InputPath + "`");
            if (!string.IsNullOrEmpty(run.OutputPath)) sb.AppendLine("- Output: `" + run.OutputPath + "`");
            if (!string.IsNullOrEmpty(run.BackupPath)) sb.AppendLine("- Backup: `" + run.BackupPath + "`");
            sb.AppendLine();
            sb.AppendLine("## Summary");
            sb.AppendLine();
            sb.AppendLine("| Item | Value |");
            sb.AppendLine("| --- | ---: |");
            sb.AppendLine("| Original OMML formulas | " + run.OriginalOmmlCount + " |");
            sb.AppendLine("| Converted MathType formulas | " + run.ConvertedToMathTypeCount + " |");
            sb.AppendLine("| Remaining OMML formulas | " + run.RemainingOmmlCount + " |");
            sb.AppendLine("| Embedded OLE objects | " + run.OleObjectCount + " |");
            sb.AppendLine("| Special spaces | " + run.SpecialSpaceCount + " |");
            sb.AppendLine("| Replacement chars | " + run.ReplacementCharCount + " |");
            sb.AppendLine("| Automatic fixes | " + run.AutoFixCount + " |");
            sb.AppendLine("| Warnings | " + run.WarningCount + " |");
            sb.AppendLine("| Errors | " + run.ErrorCount + " |");
            if (run.WordPageCount > 0) sb.AppendLine("| Word pages | " + run.WordPageCount + " |");
            if (run.PdfPageCount > 0) sb.AppendLine("| PDF pages | " + run.PdfPageCount + " |");
            sb.AppendLine();

            if (run.Errors.Count > 0)
            {
                sb.AppendLine("## Errors");
                sb.AppendLine();
                foreach (string error in run.Errors)
                {
                    sb.AppendLine("- " + error);
                }
                sb.AppendLine();
            }

            if (run.Warnings.Count > 0)
            {
                sb.AppendLine("## Warnings");
                sb.AppendLine();
                foreach (string warning in run.Warnings)
                {
                    sb.AppendLine("- " + warning);
                }
                sb.AppendLine();
            }

            sb.AppendLine("## Formula Details");
            sb.AppendLine();
            sb.AppendLine("| # | Part | Sanitized | MathType | Fixes | Warnings | Errors | Text |");
            sb.AppendLine("| ---: | --- | --- | --- | --- | --- | --- | --- |");
            foreach (FormulaRecord formula in run.Formulas)
            {
                sb.Append("| ").Append(formula.Index)
                    .Append(" | ").Append(EscapePipe(formula.PartName))
                    .Append(" | ").Append(formula.MathmlSanitized ? "yes" : "no")
                    .Append(" | ").Append(formula.ConvertedToMathType ? "yes" : "no")
                    .Append(" | ").Append(EscapePipe(string.Join(", ", formula.GbFixes.ToArray())))
                    .Append(" | ").Append(EscapePipe(string.Join("; ", formula.Warnings.ToArray())))
                    .Append(" | ").Append(EscapePipe(string.Join("; ", formula.Errors.ToArray())))
                    .Append(" | ").Append(EscapePipe(formula.TextAfter ?? formula.TextBefore))
                    .AppendLine(" |");
            }

            sb.AppendLine();
            sb.AppendLine("## Acknowledgements");
            sb.AppendLine();
            sb.AppendLine("Thanks to `chang-shuai/omml2mml` for the OMML to MathML XSLT reference and `scalad/MathML2MathTypeEquation` for the MathML to MathType conversion reference.");
            File.WriteAllText(path, sb.ToString(), new UTF8Encoding(false));
        }

        public static void WriteJson(string path, ConversionRun run)
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("{");
            JsonProp(sb, "toolVersion", run.ToolVersion, 2, true);
            JsonProp(sb, "inputPath", run.InputPath, 2, true);
            JsonProp(sb, "outputPath", run.OutputPath, 2, true);
            JsonProp(sb, "backupPath", run.BackupPath, 2, true);
            JsonProp(sb, "startedAt", run.StartedAt.ToString("o"), 2, true);
            JsonProp(sb, "completedAt", run.CompletedAt.ToString("o"), 2, true);
            JsonProp(sb, "originalOmmlCount", run.OriginalOmmlCount, 2, true);
            JsonProp(sb, "convertedToMathTypeCount", run.ConvertedToMathTypeCount, 2, true);
            JsonProp(sb, "remainingOmmlCount", run.RemainingOmmlCount, 2, true);
            JsonProp(sb, "oleObjectCount", run.OleObjectCount, 2, true);
            JsonProp(sb, "specialSpaceCount", run.SpecialSpaceCount, 2, true);
            JsonProp(sb, "replacementCharCount", run.ReplacementCharCount, 2, true);
            JsonProp(sb, "autoFixCount", run.AutoFixCount, 2, true);
            Indent(sb, 2).AppendLine("\"formulas\": [");
            for (int i = 0; i < run.Formulas.Count; i++)
            {
                FormulaRecord f = run.Formulas[i];
                Indent(sb, 4).AppendLine("{");
                JsonProp(sb, "index", f.Index, 6, true);
                JsonProp(sb, "source", f.Source, 6, true);
                JsonProp(sb, "partName", f.PartName, 6, true);
                JsonProp(sb, "mathmlSanitized", f.MathmlSanitized, 6, true);
                JsonProp(sb, "convertedToMathType", f.ConvertedToMathType, 6, true);
                JsonArray(sb, "gbFixes", f.GbFixes, 6, true);
                JsonArray(sb, "warnings", f.Warnings, 6, true);
                JsonArray(sb, "errors", f.Errors, 6, false);
                Indent(sb, 4).Append("}");
                sb.AppendLine(i == run.Formulas.Count - 1 ? "" : ",");
            }
            Indent(sb, 2).AppendLine("]");
            sb.AppendLine("}");
            File.WriteAllText(path, sb.ToString(), new UTF8Encoding(false));
        }

        private static void JsonProp(StringBuilder sb, string name, string value, int indent, bool comma)
        {
            Indent(sb, indent).Append("\"").Append(name).Append("\": ");
            if (value == null) sb.Append("null");
            else sb.Append("\"").Append(JsonEscape(value)).Append("\"");
            sb.AppendLine(comma ? "," : "");
        }

        private static void JsonProp(StringBuilder sb, string name, int value, int indent, bool comma)
        {
            Indent(sb, indent).Append("\"").Append(name).Append("\": ").Append(value).AppendLine(comma ? "," : "");
        }

        private static void JsonProp(StringBuilder sb, string name, bool value, int indent, bool comma)
        {
            Indent(sb, indent).Append("\"").Append(name).Append("\": ").Append(value ? "true" : "false").AppendLine(comma ? "," : "");
        }

        private static void JsonArray(StringBuilder sb, string name, List<string> values, int indent, bool comma)
        {
            Indent(sb, indent).Append("\"").Append(name).Append("\": [");
            for (int i = 0; i < values.Count; i++)
            {
                if (i > 0) sb.Append(", ");
                sb.Append("\"").Append(JsonEscape(values[i])).Append("\"");
            }
            sb.Append("]").AppendLine(comma ? "," : "");
        }

        private static StringBuilder Indent(StringBuilder sb, int spaces)
        {
            return sb.Append(new string(' ', spaces));
        }

        private static string JsonEscape(string value)
        {
            if (value == null) return "";
            StringBuilder sb = new StringBuilder(value.Length);
            foreach (char ch in value)
            {
                switch (ch)
                {
                    case '\\':
                        sb.Append("\\\\");
                        break;
                    case '"':
                        sb.Append("\\\"");
                        break;
                    case '\b':
                        sb.Append("\\b");
                        break;
                    case '\f':
                        sb.Append("\\f");
                        break;
                    case '\n':
                        sb.Append("\\n");
                        break;
                    case '\r':
                        sb.Append("\\r");
                        break;
                    case '\t':
                        sb.Append("\\t");
                        break;
                    default:
                        if (char.IsControl(ch))
                        {
                            sb.Append("\\u").Append(((int)ch).ToString("x4"));
                        }
                        else
                        {
                            sb.Append(ch);
                        }
                        break;
                }
            }
            return sb.ToString();
        }

        private static string EscapePipe(string value)
        {
            if (string.IsNullOrEmpty(value)) return "";
            return value.Replace("|", "\\|").Replace("\r", " ").Replace("\n", " ");
        }
    }

    internal static class XmlUtil
    {
        public static string ToXml(XElement element)
        {
            StringBuilder sb = new StringBuilder();
            XmlWriterSettings settings = new XmlWriterSettings();
            settings.OmitXmlDeclaration = true;
            settings.Encoding = new UTF8Encoding(false);
            using (XmlWriter writer = XmlWriter.Create(sb, settings))
            {
                element.WriteTo(writer);
            }
            return sb.ToString();
        }
    }
}
