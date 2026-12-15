using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace DocxToHtml;

public sealed class Converter
{
    internal static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    internal static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace Pkg = "http://schemas.microsoft.com/office/2006/xmlPackage";

    public ConversionResult ConvertFile(string path, ConversionOptions? options = null, CancellationToken cancellationToken = default)
    {
        using var stream = File.OpenRead(path);
        return ConvertStream(stream, options, cancellationToken);
    }

    // The caller retains ownership of stream.
    public ConversionResult ConvertStream(Stream stream, ConversionOptions? options = null, CancellationToken cancellationToken = default)
    {
        options ??= new();
        Validate(options);
        using var data = new MemoryStream();
        CopyBounded(stream, data, options.MaxPackageBytes, cancellationToken);
        data.Position = 0;
        var parts = ReadPackage(data, options, cancellationToken);
        data.Position = 0;
        using (WordprocessingDocument.Open(data, false)) { }
        return ConvertParts(parts, options, cancellationToken);
    }

    public ConversionResult ConvertFlatOpc(string xml, ConversionOptions? options = null, CancellationToken cancellationToken = default)
    {
        options ??= new();
        Validate(options);
        var root = Parse(xml, options).Root;
        if (root?.Name != Pkg + "package") throw new InvalidDataException("Expected a Flat OPC package.");
        var parts = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        foreach (var part in root.Elements(Pkg + "part"))
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (parts.Count >= options.MaxParts) throw new InvalidDataException("Package part limit exceeded.");
            var name = NormalizePart((string?)part.Attribute(Pkg + "name") ?? throw new InvalidDataException("Missing part name."));
            var xmlData = part.Element(Pkg + "xmlData")?.Elements().SingleOrDefault();
            var binary = part.Element(Pkg + "binaryData")?.Value;
            byte[] bytes = xmlData is not null ? System.Text.Encoding.UTF8.GetBytes(xmlData.ToString(SaveOptions.DisableFormatting)) :
                binary is not null ? Convert.FromBase64String(binary) : throw new InvalidDataException("Missing Flat OPC part data.");
            if (bytes.LongLength > options.MaxPackageBytes || parts.Values.Sum(p => (long)p.Length) + bytes.LongLength > options.MaxPackageBytes)
                throw new InvalidDataException("Package size limit exceeded.");
            if (!parts.TryAdd(name, bytes)) throw new InvalidDataException("Duplicate package part.");
        }
        return ConvertParts(parts, options, cancellationToken);
    }

    public ConversionResult ConvertXml(string xml, IEnumerable<SupportingPart>? supportingParts = null, ConversionOptions? options = null, CancellationToken cancellationToken = default)
    {
        options ??= new();
        Validate(options);
        var parts = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        if (supportingParts is not null)
        {
            long total = 0;
            foreach (var part in supportingParts)
            {
                cancellationToken.ThrowIfCancellationRequested();
                total += part.Bytes.LongLength;
                if (parts.Count >= options.MaxParts || total > options.MaxPackageBytes) throw new InvalidDataException("Supporting part limit exceeded.");
                if (!parts.TryAdd(NormalizePart(part.Name), (byte[])part.Bytes.Clone())) throw new InvalidDataException("Duplicate part.");
            }
        }
        var root = Parse(xml, options).Root ?? throw new InvalidDataException("Missing XML root.");
        return Render(root, parts, options, cancellationToken);
    }

    private static ConversionResult ConvertParts(Dictionary<string, byte[]> parts, ConversionOptions options, CancellationToken token)
    {
        if (!parts.TryGetValue("word/document.xml", out var xml)) throw new InvalidDataException("Missing word/document.xml.");
        return Render(Parse(System.Text.Encoding.UTF8.GetString(xml), options).Root!, parts, options, token);
    }

    private static ConversionResult Render(XElement root, Dictionary<string, byte[]> parts, ConversionOptions options, CancellationToken token)
    {
        if (root.Name != W + "document" && root.Name != W + "body" && root.Name != W + "p" && root.Name != W + "tbl")
            throw new InvalidDataException("Expected a WordprocessingML document, body, paragraph, or table.");
        return new Renderer(parts, options, token).Convert(root);
    }

    internal static XDocument Parse(string xml, ConversionOptions options)
    {
        if (xml.Length > options.MaxXmlCharacters) throw new InvalidDataException("XML character limit exceeded.");
        using var text = new StringReader(xml);
        using var reader = XmlReader.Create(text, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = options.MaxXmlCharacters });
        var doc = XDocument.Load(reader);
        if (doc.Root is not null && doc.Root.DescendantsAndSelf().Any(e => e.Ancestors().Take(options.MaxXmlDepth).Count() >= options.MaxXmlDepth))
            throw new InvalidDataException("XML depth limit exceeded.");
        return doc;
    }

    private static Dictionary<string, byte[]> ReadPackage(Stream input, ConversionOptions options, CancellationToken token)
    {
        var parts = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        long total = 0;
        using var archive = new ZipArchive(input, ZipArchiveMode.Read, true);
        foreach (var entry in archive.Entries)
        {
            token.ThrowIfCancellationRequested();
            if (entry.FullName.EndsWith('/')) continue;
            if (parts.Count >= options.MaxParts || entry.Length > options.MaxPackageBytes - total) throw new InvalidDataException("Package resource limit exceeded.");
            total += entry.Length;
            var name = NormalizePart(entry.FullName);
            using var source = entry.Open();
            using var target = new MemoryStream();
            CopyBounded(source, target, entry.Length, token);
            if (!parts.TryAdd(name, target.ToArray())) throw new InvalidDataException("Duplicate package part.");
        }
        return parts;
    }

    private static void CopyBounded(Stream source, Stream target, long limit, CancellationToken token)
    {
        var buffer = new byte[81920];
        long count = 0;
        int n;
        while ((n = source.Read(buffer, 0, buffer.Length)) != 0)
        {
            token.ThrowIfCancellationRequested();
            count += n;
            if (count > limit) throw new InvalidDataException("Input size limit exceeded.");
            target.Write(buffer, 0, n);
        }
    }

    internal static string NormalizePart(string name)
    {
        name = name.TrimStart('/');
        if (name.Length == 0 || name.Contains('\\') || name.Split('/').Any(s => s is "" or "." or ".."))
            throw new InvalidDataException("Invalid package part name.");
        return name;
    }

    private static void Validate(ConversionOptions o)
    {
        if (o.MaxPackageBytes <= 0 || o.MaxXmlCharacters <= 0 || o.MaxParts <= 0 || o.MaxXmlDepth <= 0 || o.MaxAssetBytes <= 0)
            throw new ArgumentOutOfRangeException(nameof(o), "Resource limits must be positive.");
    }
}
