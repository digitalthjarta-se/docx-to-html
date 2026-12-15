using System.Text;
using System.Text.Json;
using DocxToHtml;
using DocxToHtml.Cli;

return Run(args);

static int Run(string[] args)
{
    CliOptions? options;
    try { options = CliOptions.Parse(args); }
    catch (ArgumentException ex)
    {
        Console.Error.WriteLine(ex.Message);
        CliOptions.PrintUsage();
        return 2;
    }
    if (options is null)
    {
        CliOptions.PrintUsage();
        return 0;
    }
    try
    {
        Execute(options);
        return 0;
    }
    catch (Exception ex) when (IsConversionFailure(ex))
    {
        Console.Error.WriteLine(ex.Message);
        return 1;
    }
}

static bool IsConversionFailure(Exception ex) => ex is IOException or UnauthorizedAccessException or InvalidDataException
    or System.Xml.XmlException or DocumentFormat.OpenXml.Packaging.OpenXmlPackageException or OperationCanceledException or FormatException;

static void Execute(CliOptions options)
{
    if (IsSymbolicLink(options.Output) || IsSymbolicLink(options.Report)) throw new IOException("Output paths cannot be symbolic links.");
    if (!options.Overwrite && FileExists(options.Report)) throw new IOException("Report exists; use --overwrite.");
    var result = new Converter().ConvertFile(options.Input, options.ToConversionOptions());
    foreach (var diagnostic in result.Diagnostics)
        Console.Error.WriteLine($"{diagnostic.Severity} {diagnostic.Code}: {diagnostic.Message} ({diagnostic.Location})");
    WriteOutput(options, result, options.ToExportOptions());
    if (options.Report is not null) WriteReport(options.Report, options.Overwrite, result);
}

static bool FileExists(string? path) => path is not null && File.Exists(path);

static bool IsSymbolicLink(string? path) => path is not null && new FileInfo(path).LinkTarget is not null;

static void WriteOutput(CliOptions options, ConversionResult result, ExportOptions export)
{
    if (options.Stdout) Console.Out.Write(Exporter.InlineHtml(result, export));
    else if (options.Mode == "files") Exporter.WriteFiles(result, options.Output!, export);
    else
    {
        var bytes = options.Mode == "zip" ? Exporter.Zip(result, export) : Encoding.UTF8.GetBytes(Exporter.InlineHtml(result, export));
        using var file = CreateFile(options.Output!, options.Overwrite);
        file.Write(bytes);
    }
}

static void WriteReport(string path, bool overwrite, ConversionResult result)
{
    using var file = CreateFile(path, overwrite);
    JsonSerializer.Serialize(file, result.Diagnostics, new JsonSerializerOptions { WriteIndented = true });
}

static FileStream CreateFile(string path, bool overwrite) =>
    new(path, overwrite ? FileMode.Create : FileMode.CreateNew, FileAccess.Write);
