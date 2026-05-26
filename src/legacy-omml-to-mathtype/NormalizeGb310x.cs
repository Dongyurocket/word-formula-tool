using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;

internal class Program
{
    [STAThread]
    private static int Main(string[] args)
    {
        string input = Path.GetFullPath(args[0]);
        string output = Path.GetFullPath(args[1]);
        File.Copy(input, output, true);
        dynamic word = null;
        dynamic doc = null;
        int angleFixed = 0;
        int astarFixed = 0;
        try
        {
            Type wordType = Type.GetTypeFromProgID("Word.Application");
            word = Activator.CreateInstance(wordType);
            word.Visible = false;
            word.DisplayAlerts = 0;
            doc = word.Documents.Open(output, false, false, false);

            for (int i = doc.OMaths.Count; i >= 1; i--)
            {
                dynamic range = doc.OMaths.Item(i).Range;
                string text = range.Text;
                if (text != null && text.Contains("∘"))
                {
                    range.Text = text.Replace("∘", "°");
                    angleFixed++;
                }
            }

            for (int i = doc.OMaths.Count; i >= 1; i--)
            {
                dynamic omath = doc.OMaths.Item(i);
                string text = Clean(omath.Range.Text);
                if (text == "∗" || text == "*" || text == "​ ∗" || text.EndsWith("∗"))
                {
                    int start = (int)omath.Range.Start;
                    int end = (int)omath.Range.End;
                    int lookStart = Math.Max(0, start - 8);
                    dynamic before = doc.Range(lookStart, start);
                    string beforeText = before.Text ?? "";
                    int aOffset = beforeText.LastIndexOf('A');
                    if (aOffset >= 0)
                    {
                        dynamic replace = doc.Range(lookStart + aOffset, end);
                        replace.Text = "A*";
                        astarFixed++;
                    }
                }
            }

            doc.Save();
            Console.WriteLine("angleFixed=" + angleFixed);
            Console.WriteLine("astarFixed=" + astarFixed);
            Console.WriteLine("remainingOMath=" + doc.OMaths.Count);
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine(ex.GetType().FullName + ": " + ex.Message);
            return 1;
        }
        finally
        {
            if (doc != null) { try { doc.Close(false); } catch { } try { Marshal.FinalReleaseComObject(doc); } catch { } }
            if (word != null) { try { word.Quit(false); } catch { } try { Marshal.FinalReleaseComObject(word); } catch { } }
        }
        return 0;
    }

    private static string Clean(string value)
    {
        if (value == null) return string.Empty;
        return Regex.Replace(value, "[\\r\\a\\v\\u200b\\s]+", " ").Trim();
    }
}
