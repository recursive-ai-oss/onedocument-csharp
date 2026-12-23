using System.Text;
using System.Text.Json;
using RecursiveAI.OneDocument.Diagnostics;
using RecursiveAI.OneDocument.IO;
using RecursiveAI.OneDocument.Spreadsheets;
using RecursiveAI.OneDocument.Spreadsheets.Calc;

namespace RecursiveAI.OneDocument.Cli;

/// <summary>
/// The <c>onedocument</c> tool: a thin shell over the <see cref="Office"/> statics. Each command prints its result on standard output,
/// the defects it met on standard error (with their locations), and exits 0 on success, 1 when the input could not be processed and
/// 2 on a usage error. <c>--json</c> prints one JSON object instead. An option that is unknown, repeated, has a value the command does
/// not take or does not apply to the output is a usage error, and so is an output that would replace the input with another format.
/// </summary>
internal static class Program
{
    private const string Usage =
        "usage: onedocument --version\n" +
        "       onedocument detect <file> [--json]\n" +
        "       onedocument extract <file> [-o <out.txt>] [--json]\n" +
        "       onedocument recalc <workbook> [-o <out.xlsx>] [--full] [--threads <n>] [--json]\n" +
        TemplateCommand.Usage +
        InspectCommand.Usage +
        RenderCommand.Usage;

    private static int Main(string[] args) => Invoke(args, Console.Error);

    /// <summary>Runs one command line, turning anything it throws into an <c>error:</c> line and an exit code.</summary>
    internal static int Invoke(string[] args, TextWriter error)
    {
        try
        {
            return Dispatch(args, error);
        }
        catch (ArgumentException ex)
        {
            error.WriteLine("error: " + ex.Message);
            return 2;
        }
        catch (Exception ex)
        {
            error.WriteLine("error: " + ex.Message);
            return 1;
        }
    }

    private static int Dispatch(string[] args, TextWriter error)
    {
        if (args is ["--version"] or ["-v"])
        {
            // The assembly version is the package version without any pre-release suffix.
            Version? version = typeof(Program).Assembly.GetName().Version;
            Console.Out.WriteLine("onedocument " + (version is null ? "unknown" : version.ToString(3)));
            return 0;
        }

        if (args.Length >= 2 && args[0] == "detect")
        {
            return Run(args, "detect", Detect, error);
        }

        if (args.Length >= 2 && args[0] == "extract")
        {
            return Run(args, "extract", Extract, error);
        }

        if (args.Length >= 2 && args[0] == "recalc")
        {
            return Run(args, "recalc", Recalc, error);
        }

        if (args.Length >= 2 && args[0] == "inspect")
        {
            return InspectCommand.Inspect(args[1..], error);
        }

        if (args.Length >= 3 && args[0] == "sanitize")
        {
            return InspectCommand.Sanitize(args[1..], error);
        }

        if (args.Length >= 2 && args[0] == "template")
        {
            return TemplateCommand.Run(args[1..], error);
        }

        if (args.Length >= 2 && args[0] == "render")
        {
            return RenderCommand.Run(args[1..], error);
        }

        if (args.Length >= 2 && args[0] == "convert")
        {
            return RenderCommand.Convert(args[1..], error);
        }

        error.Write(Usage);
        return 2;
    }

    private sealed record Options(string File, string? Output, bool Json, bool Full = false, int Threads = 0);

    private static int Run(string[] args, string command, Func<Options, DefectCollection, int> body, TextWriter error)
    {
        string? file = null;
        string? output = null;
        bool json = false;
        bool full = false;
        int threads = -1;
        for (int i = 1; i < args.Length; i++)
        {
            switch (args[i])
            {
                case "--json":
                    json = true;
                    break;
                case "-o" or "--output" when command is "extract" or "recalc" && output is null && i + 1 < args.Length:
                    output = args[++i];
                    break;
                case "--full" when command == "recalc":
                    full = true;
                    break;
                case "--threads" when command == "recalc" && threads < 0 && i + 1 < args.Length && int.TryParse(args[i + 1], out int n) && n >= 0:
                    threads = n;
                    i++;
                    break;
                default:
                    if (file is not null || args[i].StartsWith('-'))
                    {
                        error.Write(Usage);
                        return 2;
                    }

                    file = args[i];
                    break;
            }
        }

        if (file is null)
        {
            error.Write(Usage);
            return 2;
        }

        if (output is not null)
        {
            // extract writes plain text, so its input is never a place for it; recalc may rewrite its input in the same format.
            if (command == "recalc" && !OutputFile.NamesFormat(output))
            {
                return OutputFile.UnknownExtension(error, output);
            }

            if (!OutputFile.HasDirectory(output))
            {
                return OutputFile.MissingDirectory(error, output);
            }

            if (OutputFile.IsSameFile(output, file) && (command == "extract" || !OutputFile.KeepsFormat(file, output)))
            {
                return OutputFile.WouldReplaceInput(error, output, file);
            }
        }

        var options = new Options(file, output, json, full, Math.Max(threads, 0));
        var defects = new DefectCollection();
        try
        {
            int code = body(options, defects);
            PrintDefects(error, defects);
            return code;
        }
        catch (Exception ex) when (ex is OfficeException or IOException or UnauthorizedAccessException)
        {
            PrintDefects(error, defects);
            Failure(error, options, ex);
            return 1;
        }
    }

    private static int Detect(Options o, DefectCollection defects)
    {
        OfficeFormat format = Office.Detect(o.File);
        if (o.Json)
        {
            WriteJson(w =>
            {
                w.WriteString("file", o.File);
                w.WriteString("format", format.ToString());
            });
        }
        else
        {
            Console.WriteLine(format);
        }

        return 0;
    }

    private static int Extract(Options o, DefectCollection defects)
    {
        var context = new OpenContext(defects: defects);
        if (o.Json)
        {
            using var text = new StringWriter(System.Globalization.CultureInfo.InvariantCulture);
            Office.ExtractText(o.File, text, context);
            if (o.Output is not null)
            {
                WriteFile(o.Output, text.ToString());
            }

            WriteJson(w =>
            {
                w.WriteString("file", o.File);
                w.WriteString("format", Office.Detect(o.File).ToString());
                if (o.Output is null)
                {
                    w.WriteString("text", text.ToString());
                }
                else
                {
                    w.WriteString("output", o.Output);
                }

                WriteDefects(w, defects);
            });
        }
        else if (o.Output is not null)
        {
            AtomicFile.Write(o.Output, s =>
            {
                using var writer = new StreamWriter(s, new UTF8Encoding(false), 4096, leaveOpen: true);
                Office.ExtractText(o.File, writer, context);
            });
        }
        else
        {
            using var writer = new StreamWriter(Console.OpenStandardOutput(), new UTF8Encoding(false), 4096);
            Office.ExtractText(o.File, writer, context);
        }

        return 0;
    }

    private static int Recalc(Options o, DefectCollection defects)
    {
        var context = new OpenContext(defects: defects);
        // Windows cannot rename over a file that is open, and a workbook keeps its file open while it is used. One that is written
        // back to its own file is read into memory first; Save() releases the file by itself, except for a binary workbook.
        bool ownFile = o.Output is null ? Office.Detect(o.File) == OfficeFormat.Xlsb : OutputFile.IsSameFile(o.Output, o.File);
        using Workbook wb = ownFile ? Workbook.Open(new MemoryStream(File.ReadAllBytes(o.File)), context) : Workbook.Open(o.File, context);
        RecalcResult r = wb.Recalculate(new RecalcOptions { Full = o.Full, MaxDegreeOfParallelism = o.Threads });
        if (o.Output is not null)
        {
            wb.SaveAs(o.Output);
        }
        else if (ownFile)
        {
            wb.SaveAs(o.File, wb.Format);
        }
        else
        {
            wb.Save();
        }

        if (o.Json)
        {
            WriteJson(w =>
            {
                w.WriteString("file", o.File);
                w.WriteNumber("formulas", r.Formulas);
                w.WriteNumber("evaluated", r.Evaluated);
                w.WriteNumber("levels", r.Levels);
                w.WriteNumber("passes", r.Passes);
                w.WriteNumber("circular", r.CircularCells);
                w.WriteNumber("spillErrors", r.SpillErrors);
                w.WriteString("output", o.Output ?? o.File);
                WriteDefects(w, defects);
            });
        }
        else
        {
            Console.WriteLine($"{r.Evaluated} of {r.Formulas} formulas calculated in {r.Levels} levels; {r.CircularCells} circular, {r.SpillErrors} #SPILL!");
        }

        return 0;
    }

    private static void WriteFile(string path, string text) =>
        AtomicFile.Write(path, s => s.Write(new UTF8Encoding(false).GetBytes(text)));

    private static void PrintDefects(TextWriter error, DefectCollection defects)
    {
        foreach (Defect d in defects)
        {
            error.WriteLine($"{d.Severity.ToString().ToLowerInvariant()} {d.Code}{CliText.At(d.Location)}: {d.Message}");
        }

        if (defects.Overflow > 0)
        {
            error.WriteLine($"{defects.Overflow} more defects were not recorded.");
        }
    }

    private static void Failure(TextWriter error, Options o, Exception ex)
    {
        if (o.Json)
        {
            WriteJson(w =>
            {
                w.WriteString("file", o.File);
                w.WriteStartObject("error");
                if (ex is OfficeException oe)
                {
                    w.WriteString("code", oe.Defect.Code);
                    w.WriteString("kind", oe.Defect.Kind.ToString());
                    w.WriteString("location", oe.Location.ToString());
                }

                w.WriteString("message", ex.Message);
                w.WriteEndObject();
            });
        }
        else if (ex is OfficeException oe)
        {
            error.WriteLine($"error {oe.Defect.Code}{CliText.At(oe.Location)}: {ex.Message}");
        }
        else
        {
            error.WriteLine("error: " + ex.Message);
        }
    }

    private static void WriteDefects(Utf8JsonWriter w, DefectCollection defects)
    {
        w.WriteStartArray("defects");
        foreach (Defect d in defects)
        {
            w.WriteStartObject();
            w.WriteString("code", d.Code);
            w.WriteString("kind", d.Kind.ToString());
            w.WriteString("severity", d.Severity.ToString());
            w.WriteString("location", d.Location.ToString());
            w.WriteString("message", d.Message);
            w.WriteEndObject();
        }

        w.WriteEndArray();
    }

    private static void WriteJson(Action<Utf8JsonWriter> fill)
    {
        using Stream stdout = Console.OpenStandardOutput();
        using (var w = new Utf8JsonWriter(stdout, new JsonWriterOptions { Indented = false, Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping }))
        {
            w.WriteStartObject();
            fill(w);
            w.WriteEndObject();
        }

        stdout.WriteByte((byte)'\n');
    }
}
