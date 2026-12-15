using System.IO.Compression;
using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Xml.Linq;

namespace DocxToHtml;

public sealed record ExportOptions
{
    public bool FullDocument { get; init; }
    public string? Language { get; init; }
    public string? Title { get; init; }
    public bool Overwrite { get; init; }
}

public static class Exporter
{
    private static readonly string[] InlineImagePrefixes =
        ["data:image/png;base64,", "data:image/jpeg;base64,", "data:image/gif;base64,", "data:image/webp;base64,"];

    public static string Html(ConversionResult result, ExportOptions? options = null, Func<ConversionAsset, string>? assetUrl = null)
    {
        options ??= new();
        var root = new XElement(result.Tree);
        MapImageSources(root, result.Assets, assetUrl);
        var output = new StringBuilder();
        if (options.FullDocument) AppendDocumentStart(output, options);
        HtmlWriter.Write(output, root.Nodes());
        if (options.FullDocument) output.Append("</body></html>");
        return output.ToString();
    }

    private static void MapImageSources(XElement root, IEnumerable<ConversionAsset> assets, Func<ConversionAsset, string>? assetUrl)
    {
        var byName = assets.ToDictionary(a => a.Name, StringComparer.Ordinal);
        foreach (var image in root.Descendants("img"))
        {
            var src = (string?)image.Attribute("src");
            if (src is null || !byName.TryGetValue(src, out var asset)) throw new InvalidDataException("Unknown image asset.");
            var mapped = assetUrl?.Invoke(asset) ?? src;
            if (!SafeAssetUrl(mapped)) throw new InvalidDataException("Unsafe asset URL.");
            image.SetAttributeValue("src", mapped);
        }
    }

    private static void AppendDocumentStart(StringBuilder output, ExportOptions options)
    {
        output.Append("<!doctype html><html");
        if (options.Language is not null) output.Append(" lang=\"").Append(HtmlEncoder.Default.Encode(options.Language)).Append('"');
        output.Append("><head><meta charset=\"utf-8\">");
        if (options.Title is not null) output.Append("<title>").Append(HtmlEncoder.Default.Encode(options.Title)).Append("</title>");
        output.Append("</head><body>");
    }

    public static string InlineHtml(ConversionResult result, ExportOptions? options = null) =>
        Html(result, options, a => "data:" + a.MediaType + ";base64," + Convert.ToBase64String(a.Bytes.AsSpan()));

    public static void WriteFiles(ConversionResult result, string outputPath, ExportOptions? options = null)
    {
        options ??= new();
        var plan = OutputPlan.Create(result, outputPath);
        if (plan.UsesSymbolicLink()) throw new IOException("Output paths cannot be symbolic links.");
        if (!options.Overwrite && plan.HasExistingOutput())
            throw new IOException("An output file already exists; enable overwrite to replace it.");
        var html = Html(result, options, plan.AssetUrl);
        Commit(plan, html, options.Overwrite);
    }

    private sealed record OutputFile(ConversionAsset Asset, string Path);

    private sealed record OutputPlan(string Path, string Directory, string AssetDirectoryName, List<OutputFile> Files)
    {
        public string AssetDirectory => System.IO.Path.Combine(Directory, AssetDirectoryName);

        public static OutputPlan Create(ConversionResult result, string outputPath)
        {
            var path = System.IO.Path.GetFullPath(outputPath);
            var directory = System.IO.Path.GetDirectoryName(path)!;
            if (!System.IO.Directory.Exists(directory)) throw new DirectoryNotFoundException(directory);
            var assetDirectoryName = System.IO.Path.GetFileNameWithoutExtension(path) + ".assets";
            var assetDirectory = System.IO.Path.Combine(directory, assetDirectoryName);
            var files = result.Assets.Select(a => new OutputFile(a, System.IO.Path.Combine(assetDirectory, System.IO.Path.GetFileName(a.Name)))).ToList();
            return new OutputPlan(path, directory, assetDirectoryName, files);
        }

        public bool UsesSymbolicLink() =>
            new FileInfo(Path).LinkTarget is not null || new DirectoryInfo(AssetDirectory).LinkTarget is not null ||
            Files.Any(f => new FileInfo(f.Path).LinkTarget is not null);

        public bool HasExistingOutput() => File.Exists(Path) || Files.Any(f => File.Exists(f.Path));

        public string AssetUrl(ConversionAsset asset) =>
            Uri.EscapeDataString(AssetDirectoryName) + "/" + Uri.EscapeDataString(System.IO.Path.GetFileName(asset.Name));
    }

    /// <summary>Writes every file to a temporary name first, then moves them into place.</summary>
    private static void Commit(OutputPlan plan, string html, bool overwrite)
    {
        var staged = new List<(string Temporary, string Destination)>();
        try
        {
            foreach (var file in plan.Files)
                Stage(staged, plan.Directory, file.Path, stream => stream.Write(file.Asset.Bytes.AsSpan()));
            Stage(staged, plan.Directory, plan.Path, stream =>
            {
                using var writer = new StreamWriter(stream, new UTF8Encoding(false));
                writer.Write(html);
            });
            if (plan.Files.Count > 0) Directory.CreateDirectory(plan.AssetDirectory);
            foreach (var file in staged) File.Move(file.Temporary, file.Destination, overwrite);
        }
        finally
        {
            foreach (var file in staged.Where(file => File.Exists(file.Temporary))) File.Delete(file.Temporary);
        }
    }

    private static void Stage(List<(string Temporary, string Destination)> staged, string directory, string destination, Action<Stream> write)
    {
        var temporary = Path.Combine(directory, ".docx-to-html-" + Guid.NewGuid().ToString("N") + ".tmp");
        staged.Add((temporary, destination));
        using var stream = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write);
        write(stream);
    }

    public static byte[] Zip(ConversionResult result, ExportOptions? options = null)
    {
        using var output = new MemoryStream();
        using (var zip = new ZipArchive(output, ZipArchiveMode.Create, true))
        {
            Add(zip, "index.html", Encoding.UTF8.GetBytes(Html(result, options)));
            foreach (var asset in result.Assets) Add(zip, asset.Name, asset.Bytes.ToArray());
            Add(zip, "report.json", Encoding.UTF8.GetBytes(JsonSerializer.Serialize(result.Diagnostics, new JsonSerializerOptions { WriteIndented = true })));
        }
        return output.ToArray();
    }

    private static void Add(ZipArchive zip, string name, byte[] bytes)
    {
        var entry = zip.CreateEntry(name, CompressionLevel.NoCompression);
        entry.LastWriteTime = new DateTimeOffset(1980, 1, 1, 0, 0, 0, TimeSpan.Zero);
        using var target = entry.Open();
        target.Write(bytes);
    }

    private static bool SafeAssetUrl(string url)
    {
        if (HasUnsafeUrlCharacters(url)) return false;
        if (InlineImagePrefixes.Any(prefix => url.StartsWith(prefix, StringComparison.Ordinal))) return true;
        if (Uri.TryCreate(url, UriKind.Absolute, out var uri)) return uri.Scheme is "http" or "https";
        return IsRelativeAssetPath(url);
    }

    private static bool HasUnsafeUrlCharacters(string url) =>
        string.IsNullOrWhiteSpace(url) || url.Any(char.IsControl) || url.StartsWith("//", StringComparison.Ordinal) || url.Contains('\\');

    private static bool IsRelativeAssetPath(string url) =>
        !url.StartsWith('/') && !url.Contains(':') && !url.Split('/').Any(segment => segment == "..");
}
