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
        cancellationToken.ThrowIfCancellationRequested();
        using var data = new MemoryStream();
        CopyBounded(stream, data, options.MaxPackageBytes, cancellationToken);
        if (data.Length >= 8 && data.GetBuffer().AsSpan(0, 8).SequenceEqual(new byte[] { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 }))
            throw new InvalidDataException("Encrypted or legacy binary documents are not supported; provide an unencrypted DOCX.");
        data.Position = 0;
        var parts = ReadPackage(data, options, cancellationToken);
        data.Position = 0;
        using var document = WordprocessingDocument.Open(data, false);
        var main = document.MainDocumentPart ?? throw new InvalidDataException("DOCX has no main document part.");
        return ConvertParts(parts, options, cancellationToken, NormalizePart(main.Uri.OriginalString));
    }

    public ConversionResult ConvertFlatOpc(string xml, ConversionOptions? options = null, CancellationToken cancellationToken = default)
    {
        options ??= new();
        Validate(options);
        cancellationToken.ThrowIfCancellationRequested();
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
        cancellationToken.ThrowIfCancellationRequested();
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
        return Render(root, parts, "word/document.xml", options, cancellationToken);
    }

    private static ConversionResult ConvertParts(Dictionary<string, byte[]> parts, ConversionOptions options, CancellationToken token, string? sdkMainPart = null)
    {
        string main = "word/document.xml";
        if (parts.TryGetValue("_rels/.rels", out var packageRelationships))
        {
            XNamespace rel = "http://schemas.openxmlformats.org/package/2006/relationships";
            var relationship = Parse(packageRelationships, options).Root?.Elements(rel + "Relationship")
                .FirstOrDefault(e => ((string?)e.Attribute("Type"))?.EndsWith("/officeDocument", StringComparison.Ordinal) == true);
            if (relationship is not null)
            {
                if ((string?)relationship.Attribute("TargetMode") == "External") throw new InvalidDataException("External document part is not supported.");
                main = ResolvePart("", (string?)relationship.Attribute("Target") ?? throw new InvalidDataException("Missing document target."));
            }
        }
        if (sdkMainPart is not null && !string.Equals(main, sdkMainPart, StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("Document package relationships are inconsistent.");
        if (!parts.TryGetValue(main, out var xml)) throw new InvalidDataException("Missing document part.");
        return Render(Parse(xml, options).Root!, parts, main, options, token);
    }

    private static ConversionResult Render(XElement root, Dictionary<string, byte[]> parts, string mainPart, ConversionOptions options, CancellationToken token)
    {
        if (root.Name.NamespaceName == "http://schemas.microsoft.com/office/word/2003/wordml")
            throw new InvalidDataException("Word 2003 XML is not supported; provide WordprocessingML or DOCX.");
        if (root.Name != W + "document" && root.Name != W + "body" && root.Name != W + "p" && root.Name != W + "tbl")
            throw new InvalidDataException("Expected a WordprocessingML document, body, paragraph, or table.");
        return new Renderer(parts, mainPart, options, token).Convert(root);
    }

    internal static XDocument Parse(string xml, ConversionOptions options)
    {
        if (xml.Length > options.MaxXmlCharacters) throw new InvalidDataException("XML character limit exceeded.");
        return ReadXml(() => XmlReader.Create(new StringReader(xml), XmlSettings(options)), options);
    }

    internal static XDocument Parse(byte[] xml, ConversionOptions options)
    {
        return ReadXml(() => XmlReader.Create(new MemoryStream(xml, writable: false), XmlSettings(options)), options);
    }

    private static XmlReaderSettings XmlSettings(ConversionOptions options) =>
        new() { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = options.MaxXmlCharacters, CloseInput = true };

    private static XDocument ReadXml(Func<XmlReader> createReader, ConversionOptions options)
    {
        using (var preflight = createReader())
            while (preflight.Read())
                if (preflight.NodeType == XmlNodeType.Element && preflight.Depth >= options.MaxXmlDepth)
                    throw new InvalidDataException("XML depth limit exceeded.");
        using var reader = createReader();
        return XDocument.Load(reader);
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

    internal static string ResolvePart(string source, string target)
    {
        if (string.IsNullOrEmpty(target) || target.Contains('\\') || target.Contains('?') || target.Contains('#') ||
            target.StartsWith("//", StringComparison.Ordinal) || (!target.StartsWith('/') && Uri.TryCreate(target, UriKind.Absolute, out _)))
            throw new InvalidDataException("Invalid package relationship target.");
        var segments = new List<string>();
        if (!target.StartsWith('/'))
            segments.AddRange(source.Split('/').SkipLast(1).Where(s => s.Length > 0));
        foreach (var segment in Uri.UnescapeDataString(target).TrimStart('/').Split('/'))
        {
            if (segment == ".") continue;
            if (segment == "..")
            {
                if (segments.Count == 0) throw new InvalidDataException("Package relationship escapes the package.");
                segments.RemoveAt(segments.Count - 1);
            }
            else if (segment.Length == 0 || segment.Contains('\\') || segment.Contains('/')) throw new InvalidDataException("Invalid package relationship target.");
            else segments.Add(segment);
        }
        return NormalizePart(string.Join('/', segments));
    }

    private static void Validate(ConversionOptions o)
    {
        if (o.MaxPackageBytes <= 0 || o.MaxXmlCharacters <= 0 || o.MaxParts <= 0 || o.MaxXmlDepth <= 0 || o.MaxTableColumns <= 0 || o.MaxAssetBytes <= 0 || o.MaxInferenceWork <= 0)
            throw new ArgumentOutOfRangeException(nameof(o), "Resource limits must be positive.");
        if (o.InlineStyleMappings is not null && o.InlineStyleMappings.Any(entry =>
            string.IsNullOrWhiteSpace(entry.Key) || (entry.Value & ~(InlineSemanticStyle.Strong | InlineSemanticStyle.Emphasis)) != 0))
            throw new ArgumentException("Inline style mappings must have nonempty style identifiers and supported semantic values.", nameof(o));
    }
}
