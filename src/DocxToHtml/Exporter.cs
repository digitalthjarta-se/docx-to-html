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
    public static string Html(ConversionResult result, ExportOptions? options = null, Func<ConversionAsset, string>? assetUrl = null)
    {
        options ??= new();
        var root = new XElement(result.Tree);
        var byName = result.Assets.ToDictionary(a => a.Name, StringComparer.Ordinal);
        foreach (var image in root.Descendants("img"))
        {
            var src = (string?)image.Attribute("src");
            if (src is null || !byName.TryGetValue(src, out var asset)) throw new InvalidDataException("Unknown image asset.");
            var mapped = assetUrl?.Invoke(asset) ?? src;
            if (!SafeAssetUrl(mapped)) throw new InvalidDataException("Unsafe asset URL.");
            image.SetAttributeValue("src", mapped);
        }
        var output = new StringBuilder();
        if (options.FullDocument)
        {
            output.Append("<!doctype html><html");
            if (options.Language is not null) output.Append(" lang=\"").Append(HtmlEncoder.Default.Encode(options.Language)).Append('"');
            output.Append("><head><meta charset=\"utf-8\">");
            if (options.Title is not null) output.Append("<title>").Append(HtmlEncoder.Default.Encode(options.Title)).Append("</title>");
            output.Append("</head><body>");
        }
        foreach (var node in root.Nodes()) Renderer.WriteHtml(output, node);
        if (options.FullDocument) output.Append("</body></html>");
        return output.ToString();
    }

    public static string InlineHtml(ConversionResult result, ExportOptions? options = null) =>
        Html(result, options, a => "data:" + a.MediaType + ";base64," + Convert.ToBase64String(a.Bytes.AsSpan()));

    public static void WriteFiles(ConversionResult result, string outputPath, ExportOptions? options = null)
    {
        options ??= new();
        var path = Path.GetFullPath(outputPath);
        var directory = Path.GetDirectoryName(path)!;
        if (!Directory.Exists(directory)) throw new DirectoryNotFoundException(directory);
        var assetDirName = Path.GetFileNameWithoutExtension(path) + ".assets";
        var assetDir = Path.Combine(directory, assetDirName);
        var files = result.Assets.Select(a => (Asset: a, Path: Path.Combine(assetDir, Path.GetFileName(a.Name)))).ToList();
        if (new FileInfo(path).LinkTarget is not null || new DirectoryInfo(assetDir).LinkTarget is not null ||
            files.Any(f => new FileInfo(f.Path).LinkTarget is not null))
            throw new IOException("Output paths cannot be symbolic links.");
        if (!options.Overwrite && (File.Exists(path) || files.Any(f => File.Exists(f.Path))))
            throw new IOException("An output file already exists; enable overwrite to replace it.");
        var html = Html(result, options, a => Uri.EscapeDataString(assetDirName) + "/" + Uri.EscapeDataString(Path.GetFileName(a.Name)));
        var staged = new List<(string Temporary, string Destination)>();
        try
        {
            foreach (var file in files)
            {
                var temporary = Path.Combine(directory, ".docx-to-html-" + Guid.NewGuid().ToString("N") + ".tmp");
                staged.Add((temporary, file.Path));
                using var stream = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write);
                stream.Write(file.Asset.Bytes.AsSpan());
            }
            var htmlTemporary = Path.Combine(directory, ".docx-to-html-" + Guid.NewGuid().ToString("N") + ".tmp");
            staged.Add((htmlTemporary, path));
            using (var stream = new FileStream(htmlTemporary, FileMode.CreateNew, FileAccess.Write))
            using (var writer = new StreamWriter(stream, new UTF8Encoding(false))) writer.Write(html);
            if (files.Count > 0) Directory.CreateDirectory(assetDir);
            foreach (var file in staged) File.Move(file.Temporary, file.Destination, options.Overwrite);
        }
        finally
        {
            foreach (var file in staged)
                if (File.Exists(file.Temporary)) File.Delete(file.Temporary);
        }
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
        if (string.IsNullOrWhiteSpace(url) || url.Any(char.IsControl) || url.StartsWith("//", StringComparison.Ordinal) || url.Contains('\\')) return false;
        if (new[] { "data:image/png;base64,", "data:image/jpeg;base64,", "data:image/gif;base64,", "data:image/webp;base64," }.Any(prefix => url.StartsWith(prefix, StringComparison.Ordinal))) return true;
        if (Uri.TryCreate(url, UriKind.Absolute, out var uri)) return uri.Scheme is "http" or "https";
        return !url.StartsWith('/') && !url.Contains(':') && !url.Split('/').Any(s => s == "..");
    }
}
