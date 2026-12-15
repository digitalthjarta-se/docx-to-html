using DocxToHtml;

namespace DocxToHtml.Cli;

/// <summary>Command-line options, parsed and validated before any file is touched.</summary>
internal sealed class CliOptions
{
    private static readonly HashSet<string> Modes = new(StringComparer.Ordinal) { "files", "inline", "zip" };

    private static readonly Dictionary<string, Action<CliOptions>> Flags = new(StringComparer.Ordinal)
    {
        ["--full-document"] = o => o.FullDocument = true,
        ["--overwrite"] = o => o.Overwrite = true,
        ["--stdout"] = o => o.Stdout = true,
        ["--no-inference"] = o => o.Infer = false,
        ["--semantic-formatting"] = o => o.SemanticFormatting = true,
    };

    private static readonly Dictionary<string, Action<CliOptions, string>> ValueOptions = new(StringComparer.Ordinal)
    {
        ["--output"] = (o, value) => o.Output = value,
        ["-o"] = (o, value) => o.Output = value,
        ["--report"] = (o, value) => o.Report = value,
        ["--mode"] = (o, value) => o.Mode = value,
        ["--title"] = (o, value) => o.Title = value,
        ["--language"] = (o, value) => o.Language = value,
        ["--style-classes"] = (o, value) => o.StyleClasses = value,
    };

    public string Input { get; private set; } = "";
    public string? Output { get; private set; }
    public string? Report { get; private set; }
    public string? Title { get; private set; }
    public string? Language { get; private set; }
    public string Mode { get; private set; } = "files";
    public bool FullDocument { get; private set; }
    public bool Overwrite { get; private set; }
    public bool Stdout { get; private set; }
    public bool Infer { get; private set; } = true;
    public bool SemanticFormatting { get; private set; }
    public string? StyleClasses { get; private set; }
    private IReadOnlyDictionary<string, string>? StyleClassMappings { get; set; }

    private bool HasInput { get; set; }

    /// <summary>Returns null when help was requested.</summary>
    public static CliOptions? Parse(string[] args)
    {
        var options = new CliOptions();
        for (int i = 0; i < args.Length; i++)
        {
            if (args[i] == "--help") return null;
            if (Flags.TryGetValue(args[i], out var set)) set(options);
            else if (ValueOptions.TryGetValue(args[i], out var assign)) assign(options, NextValue(args, ref i));
            else options.SetInput(args[i]);
        }
        if (!options.IsValid()) throw new ArgumentException("Invalid arguments.");
        options.LoadStyleClasses();
        return options;
    }

    public static void PrintUsage() => Console.Error.WriteLine(
        "Usage: docx-to-html INPUT.docx --output PATH [--mode files|inline|zip] [--full-document] [--title TITLE] [--language LANG] [--report PATH] [--overwrite] [--no-inference] [--semantic-formatting] [--style-classes MAP.json]\n" +
        "       docx-to-html INPUT.docx --stdout --mode inline");

    public ConversionOptions ToConversionOptions() => new()
    {
        InferHeadings = Infer,
        InferTypedLists = Infer,
        InferListContinuations = Infer,
        InferTableSemantics = Infer,
        SemanticBoldItalic = SemanticFormatting,
        StyleClassMappings = StyleClassMappings
    };

    public ExportOptions ToExportOptions() => new() { FullDocument = FullDocument, Language = Language, Title = Title, Overwrite = Overwrite };

    private static string NextValue(string[] args, ref int index) =>
        ++index < args.Length ? args[index] : throw new ArgumentException("Missing option value.");

    private void LoadStyleClasses()
    {
        if (StyleClasses is null) return;
        string json;
        try { json = File.ReadAllText(StyleClasses); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            throw new ArgumentException("Cannot read style class map: " + ex.Message, ex);
        }
        StyleClassMappings = StyleClassMap.Parse(json);
    }

    private void SetInput(string argument)
    {
        if (argument.StartsWith('-') || HasInput) throw new ArgumentException("Unknown option or multiple inputs.");
        Input = argument;
        HasInput = true;
    }

    private bool IsValid() => HasInput && Modes.Contains(Mode) && HasValidDestination() && !HasConflictingPaths();

    private bool HasValidDestination() => Stdout ? Output is null && Mode == "inline" : Output is not null;

    private bool HasConflictingPaths() => SamePath(Input, Output) || SamePath(Report, Input) || SamePath(Report, Output);

    private static bool SamePath(string? first, string? second) =>
        first is not null && second is not null && Path.GetFullPath(first) == Path.GetFullPath(second);
}
