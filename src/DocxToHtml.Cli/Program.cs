using System.Text;
using System.Text.Json;
using DocxToHtml;

return Run(args);

static int Run(string[] args)
{
    string? input = null, output = null, report = null, title = null, language = null;
    string mode = "files";
    bool full = false, overwrite = false, stdout = false, infer = true, semantic = false;
    try
    {
        for (int i = 0; i < args.Length; i++)
        {
            string Value() => ++i < args.Length ? args[i] : throw new ArgumentException("Missing option value.");
            switch (args[i])
            {
                case "--output": case "-o": output = Value(); break;
                case "--report": report = Value(); break;
                case "--mode": mode = Value(); break;
                case "--title": title = Value(); break;
                case "--language": language = Value(); break;
                case "--full-document": full = true; break;
                case "--overwrite": overwrite = true; break;
                case "--stdout": stdout = true; break;
                case "--no-inference": infer = false; break;
                case "--semantic-formatting": semantic = true; break;
                case "--help": Usage(); return 0;
                default:
                    if (args[i].StartsWith('-') || input is not null) throw new ArgumentException("Unknown option or multiple inputs.");
                    input = args[i];
                    break;
            }
        }
        if (input is null || mode is not ("files" or "inline" or "zip") || (stdout && (output is not null || mode != "inline")) ||
            (!stdout && output is null) || (output is not null && Path.GetFullPath(input) == Path.GetFullPath(output)) ||
            (report is not null && (Path.GetFullPath(report) == Path.GetFullPath(input) ||
             (output is not null && Path.GetFullPath(report) == Path.GetFullPath(output)))))
            throw new ArgumentException("Invalid arguments.");
    }
    catch (ArgumentException ex) { Console.Error.WriteLine(ex.Message); Usage(); return 2; }

    try
    {
        if ((output is not null && new FileInfo(output).LinkTarget is not null) || (report is not null && new FileInfo(report).LinkTarget is not null))
            throw new IOException("Output paths cannot be symbolic links.");
        if (report is not null && File.Exists(report) && !overwrite) throw new IOException("Report exists; use --overwrite.");
        var result = new Converter().ConvertFile(input!, new ConversionOptions { InferHeadings = infer, InferTypedLists = infer, InferListContinuations = infer, InferTableSemantics = infer, SemanticBoldItalic = semantic });
        var export = new ExportOptions { FullDocument = full, Language = language, Title = title, Overwrite = overwrite };
        foreach (var diagnostic in result.Diagnostics) Console.Error.WriteLine($"{diagnostic.Severity} {diagnostic.Code}: {diagnostic.Message} ({diagnostic.Location})");
        if (stdout) Console.Out.Write(Exporter.InlineHtml(result, export));
        else if (mode == "files") Exporter.WriteFiles(result, output!, export);
        else
        {
            var bytes = mode == "zip" ? Exporter.Zip(result, export) : Encoding.UTF8.GetBytes(Exporter.InlineHtml(result, export));
            using var file = new FileStream(output!, overwrite ? FileMode.Create : FileMode.CreateNew, FileAccess.Write);
            file.Write(bytes);
        }
        if (report is not null)
        {
            using var file = new FileStream(report, overwrite ? FileMode.Create : FileMode.CreateNew, FileAccess.Write);
            JsonSerializer.Serialize(file, result.Diagnostics, new JsonSerializerOptions { WriteIndented = true });
        }
        return 0;
    }
    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidDataException or System.Xml.XmlException or DocumentFormat.OpenXml.Packaging.OpenXmlPackageException or OperationCanceledException or FormatException)
    {
        Console.Error.WriteLine(ex.Message);
        return 1;
    }
}

static void Usage() => Console.Error.WriteLine("Usage: docx-to-html INPUT.docx --output PATH [--mode files|inline|zip] [--full-document] [--title TITLE] [--language LANG] [--report PATH] [--overwrite] [--no-inference] [--semantic-formatting]\n       docx-to-html INPUT.docx --stdout --mode inline");
