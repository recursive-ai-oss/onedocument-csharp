using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using SharpFuzz;

namespace RecursiveAI.OneDocument.Fuzz;

// One fuzz executable, one target per parser. The target is chosen by the ONEDOCUMENT_FUZZ_TARGET environment variable because
// libFuzzer's .NET host starts the program without command-line arguments.
//
// To add a target: write a static method `Run(ReadOnlySpan<byte> data)` that lets only OfficeException escape (a typed rejection
// of the input is the correct outcome; anything else is a finding), add one line to `Targets` below, and a line for its maximum
// input length to run.sh.
//
// Without a libFuzzer host there are two local modes:
//   replay <target> <file>...          runs saved inputs once each (reproduces a finding)
//   seeds <target> <out dir>           writes starting inputs for a target (used by run.sh)
internal static class Program
{
    private delegate void Target(ReadOnlySpan<byte> data);

    private static readonly Dictionary<string, Target> Targets = new()
    {
        ["sniff"] = SniffTarget.Run,
        ["opc"] = OpcTarget.Run,
        ["cfb"] = CfbTarget.Run,
        ["xml"] = XmlTarget.RunTokenizer,
        ["markup"] = XmlTarget.RunTree,
        ["fieldinstr"] = FieldsTarget.RunInstruction,
        ["fields"] = FieldsTarget.RunHub,
        ["text"] = TextTarget.Run,
        ["revisions"] = RevisionTarget.Run,
        ["stories"] = StoriesTarget.Run,
        ["pptx"] = PptxTarget.Run,
        ["ppt"] = PptTarget.Run,
        ["sdt"] = SdtTarget.RunDocument,
        ["sdtpath"] = SdtTarget.RunPath,
        ["numfmt"] = NumFmtTarget.RunParse,
        ["numfmtfmt"] = NumFmtTarget.RunFormat,
        ["sheet"] = SheetTarget.RunSheet,
        ["sst"] = SheetTarget.RunSst,
        ["wbpart"] = SheetTarget.RunWorkbookPart,
        ["stream"] = StreamTarget.RunRead,
        ["streamwrite"] = StreamTarget.RunWrite,
        ["csv"] = CsvTarget.Run,
        ["styles"] = StyleTarget.RunStyles,
        ["sheetfeat"] = StyleTarget.RunSheetFeatures,
        ["table"] = StyleTarget.RunTable,
        ["pivot"] = PivotTarget.Run,
        ["formula"] = FormulaTarget.RunParse,
        ["formulaeval"] = FormulaTarget.RunEval,
        ["finfuncs"] = FinFuncsTarget.Run,
        ["statfuncs"] = StatFuncsTarget.Run,
        ["funcs"] = FuncsTarget.Run,
        ["lookups"] = LookupTarget.Run,
        ["template"] = TemplateTarget.Run,
        ["mailmerge"] = MailMergeTarget.Run,
        ["richtext"] = RichTextTarget.Run,
        ["math"] = MathTarget.Run,
        ["smartart"] = SmartArtTarget.Run,
        ["sheetrender"] = SheetRenderTarget.Run,
        ["rtf"] = RtfTarget.Run,
        ["rtftree"] = RtfTarget.RunTree,
        ["html"] = HtmlTarget.Run,
        ["doc"] = DocTarget.Run,
        ["sprm"] = DocTarget.RunSprm,
        ["xls"] = XlsTarget.Run,
        ["ptg"] = XlsTarget.RunPtg,
        ["encinfo"] = EncryptionTarget.RunInfo,
        ["filepass"] = EncryptionTarget.RunFilePass,
        ["olepropset"] = OleTarget.RunPropertySet,
        ["oleobject"] = OleTarget.RunObject,
        ["xml2003"] = Xml2003Target.Run,
        ["markdown"] = MarkdownTarget.Run,
        ["markdownparse"] = MarkdownTarget.RunParse,
        ["xlsb"] = XlsbTarget.Run,
        ["xlscursor"] = XlsTarget.RunCursor,
        ["xlsbcursor"] = XlsbTarget.RunCursor,
        ["odfpkg"] = OdfTarget.RunPackage,
        ["odt"] = OdfTarget.Run,
        ["odp"] = OdpTarget.Run,
        ["ods"] = OdsTarget.Run,
        ["openformula"] = OdsTarget.RunFormula,
        ["vbacompress"] = VbaTarget.RunDecompress,
        ["vbadir"] = VbaTarget.RunDir,
        ["vbaproject"] = VbaTarget.RunProject,
        ["vbaremove"] = VbaTarget.RunRemove,
        ["chart"] = ChartTarget.RunChart,
        ["drawing"] = ChartTarget.RunDrawing,
        ["docparts"] = DocPartsTarget.Run,
        ["docxlayout"] = LayoutTargets.RunDocx,
        ["pptxlayout"] = LayoutTargets.RunPptx,
        ["xlsxprint"] = SheetRenderTarget.RunWorkbook,
        ["metafile"] = MetafileTarget.Run,
        ["checkzip"] = CheckTargets.RunZip,
        ["checkpicture"] = CheckTargets.RunPicture,
        ["checkmetafile"] = CheckTargets.RunMetafile,
        ["operations"] = OperationsTarget.Run,
    };

    private static int Main(string[] args)
    {
        if (args.Length > 2 && args[0] == "replay")
        {
            return Replay(args);
        }

        if (args.Length > 2 && args[0] == "seeds")
        {
            return args[1] switch
            {
                "sniff" => SniffTarget.WriteSeeds(args[2]),
                "opc" => OpcTarget.WriteSeeds(args[2]),
                "cfb" => CfbTarget.WriteSeeds(args[2]),
                "xml" or "markup" => XmlTarget.WriteSeeds(args[2]),
                "fieldinstr" or "fields" => FieldsTarget.WriteSeeds(args[2]),
                "text" => TextTarget.WriteSeeds(args[2]),
                "revisions" => RevisionTarget.WriteSeeds(args[2]),
                "stories" => StoriesTarget.WriteSeeds(args[2]),
                "pptx" => PptxTarget.WriteSeeds(args[2]),
                "ppt" => PptTarget.WriteSeeds(args[2]),
                "sdt" or "sdtpath" => SdtTarget.WriteSeeds(args[2]),
                "numfmt" or "numfmtfmt" => NumFmtTarget.WriteSeeds(args[2]),
                "sheet" or "sst" or "wbpart" => SheetTarget.WriteSeeds(args[2]),
                "stream" or "streamwrite" => StreamTarget.WriteSeeds(args[2]),
                "csv" => CsvTarget.WriteSeeds(args[2]),
                "styles" or "sheetfeat" or "table" => StyleTarget.WriteSeeds(args[2]),
                "pivot" => PivotTarget.WriteSeeds(args[2]),
                "formula" or "formulaeval" => FormulaTarget.WriteSeeds(args[2]),
                "finfuncs" => FinFuncsTarget.WriteSeeds(args[2]),
                "statfuncs" => StatFuncsTarget.WriteSeeds(args[2]),
                "funcs" => FuncsTarget.WriteSeeds(args[2]),
                "lookups" => LookupTarget.WriteSeeds(args[2]),
                "template" => TemplateTarget.WriteSeeds(args[2]),
                "mailmerge" => MailMergeTarget.WriteSeeds(args[2]),
                "richtext" => RichTextTarget.WriteSeeds(args[2]),
                "math" => MathTarget.WriteSeeds(args[2]),
                "smartart" => SmartArtTarget.WriteSeeds(args[2]),
                "sheetrender" => SheetRenderTarget.WriteSeeds(args[2]),
                "rtf" or "rtftree" => RtfTarget.WriteSeeds(args[2]),
                "html" => HtmlTarget.WriteSeeds(args[2]),
                "doc" => DocTarget.WriteSeeds(args[2]),
                "sprm" => DocTarget.WriteSprmSeeds(args[2]),
                "xls" or "ptg" or "xlscursor" => XlsTarget.WriteSeeds(args[2]),
                "encinfo" or "filepass" => EncryptionTarget.WriteSeeds(args[2]),
                "olepropset" or "oleobject" => OleTarget.WriteSeeds(args[2]),
                "xml2003" => Xml2003Target.WriteSeeds(args[2]),
                "markdown" or "markdownparse" => MarkdownTarget.WriteSeeds(args[2]),
                "xlsb" or "xlsbcursor" => XlsbTarget.WriteSeeds(args[2]),
                "odfpkg" or "odt" => OdfTarget.WriteSeeds(args[2]),
                "odp" => OdpTarget.WriteSeeds(args[2]),
                "ods" => OdsTarget.WriteSeeds(args[2], formulas: false),
                "openformula" => OdsTarget.WriteSeeds(args[2], formulas: true),
                "chart" => ChartTarget.WriteChartSeeds(args[2]),
                "drawing" => ChartTarget.WriteDrawingSeeds(args[2]),
                "docparts" => DocPartsTarget.WriteSeeds(args[2]),
                "docxlayout" => LayoutTargets.WriteDocxSeeds(args[2]),
                "pptxlayout" => LayoutTargets.WritePptxSeeds(args[2]),
                "xlsxprint" => SheetRenderTarget.WriteWorkbookSeeds(args[2]),
                "metafile" or "checkmetafile" => MetafileTarget.WriteSeeds(args[2]),
                "checkzip" => CheckTargets.WriteZipSeeds(args[2]),
                "checkpicture" => CheckTargets.WritePictureSeeds(args[2]),
                "operations" => OperationsTarget.WriteSeeds(args[2]),
                "vbacompress" or "vbadir" or "vbaproject" or "vbaremove" => VbaTarget.WriteSeeds(args[2]),
                _ => 2,
            };
        }

        string? name = Environment.GetEnvironmentVariable("ONEDOCUMENT_FUZZ_TARGET") ?? (args.Length > 0 ? args[0] : null);
        if (name is null || !Targets.TryGetValue(name, out Target? target))
        {
            Console.Error.WriteLine("usage: set ONEDOCUMENT_FUZZ_TARGET to one of: " + string.Join(", ", Targets.Keys));
            return 2;
        }

        Fuzzer.LibFuzzer.Run(data => target(data));
        return 0;
    }

    private static int Replay(string[] args)
    {
        if (!Targets.TryGetValue(args[1], out Target? target))
        {
            Console.Error.WriteLine("unknown target " + args[1]);
            return 2;
        }

        int failures = 0;
        foreach (string f in args.Skip(2))
        {
            var sw = Stopwatch.StartNew();
            try
            {
                target(File.ReadAllBytes(f));
                Console.WriteLine($"ok {f} ({sw.Elapsed.TotalSeconds:F2}s)");
            }
#pragma warning disable CA1031 // Replay reports any escaping exception as a failure.
            catch (Exception ex)
#pragma warning restore CA1031
            {
                failures++;
                Console.WriteLine($"FAIL {f}: {ex}");
            }
        }

        return failures == 0 ? 0 : 1;
    }
}
