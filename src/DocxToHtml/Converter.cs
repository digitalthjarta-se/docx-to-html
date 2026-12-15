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
        var settings = Prepare(options, cancellationToken);
        using var data = new MemoryStream();
        CopyBounded(stream, data, settings.MaxPackageBytes, cancellationToken);
        if (IsLegacyBinary(data))
            throw new InvalidDataException("Encrypted or legacy binary documents are not supported; provide an unencrypted DOCX.");
        data.Position = 0;
        var parts = ReadPackage(data, settings, cancellationToken);
        data.Position = 0;
        using var document = WordprocessingDocument.Open(data, false);
        var main = document.MainDocumentPart ?? throw new InvalidDataException("DOCX has no main document part.");
        return ConvertParts(parts, settings, cancellationToken, NormalizePart(main.Uri.OriginalString));
    }

    public ConversionResult ConvertFlatOpc(string xml, ConversionOptions? options = null, CancellationToken cancellationToken = default)
    {
        var settings = Prepare(options, cancellationToken);
        var root = Parse(xml, settings).Root;
        if (root?.Name != Pkg + "package") throw new InvalidDataException("Expected a Flat OPC package.");
        var parts = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        long total = 0;
        foreach (var part in root.Elements(Pkg + "part"))
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (parts.Count >= settings.MaxParts) throw new InvalidDataException("Package part limit exceeded.");
            var name = NormalizePart((string?)part.Attribute(Pkg + "name") ?? throw new InvalidDataException("Missing part name."));
            var bytes = FlatOpcPartData(part);
            total += bytes.LongLength;
            if (bytes.LongLength > settings.MaxPackageBytes || total > settings.MaxPackageBytes)
                throw new InvalidDataException("Package size limit exceeded.");
            if (!parts.TryAdd(name, bytes)) throw new InvalidDataException("Duplicate package part.");
        }
        return ConvertParts(parts, settings, cancellationToken);
    }

    public ConversionResult ConvertXml(string xml, IEnumerable<SupportingPart>? supportingParts = null, ConversionOptions? options = null, CancellationToken cancellationToken = default)
    {
        var settings = Prepare(options, cancellationToken);
        var parts = CopySupportingParts(supportingParts, settings, cancellationToken);
        var root = Parse(xml, settings).Root ?? throw new InvalidDataException("Missing XML root.");
        return Render(root, new RenderInput(parts, "word/document.xml", settings, cancellationToken));
    }

    private static ConversionOptions Prepare(ConversionOptions? options, CancellationToken token)
    {
        options ??= new();
        Validate(options);
        token.ThrowIfCancellationRequested();
        return options;
    }

    private static bool IsLegacyBinary(MemoryStream data) =>
        data.Length >= 8 && data.GetBuffer().AsSpan(0, 8).SequenceEqual(LegacyBinarySignature);

    private static readonly byte[] LegacyBinarySignature = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

    private static byte[] FlatOpcPartData(XElement part)
    {
        var xmlData = part.Element(Pkg + "xmlData")?.Elements().SingleOrDefault();
        if (xmlData is not null) return System.Text.Encoding.UTF8.GetBytes(xmlData.ToString(SaveOptions.DisableFormatting));
        var binary = part.Element(Pkg + "binaryData")?.Value ?? throw new InvalidDataException("Missing Flat OPC part data.");
        return Convert.FromBase64String(binary);
    }

    private static Dictionary<string, byte[]> CopySupportingParts(IEnumerable<SupportingPart>? supportingParts, ConversionOptions options, CancellationToken token)
    {
        var parts = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        long total = 0;
        foreach (var part in supportingParts ?? [])
        {
            token.ThrowIfCancellationRequested();
            total += part.Bytes.LongLength;
            if (parts.Count >= options.MaxParts || total > options.MaxPackageBytes) throw new InvalidDataException("Supporting part limit exceeded.");
            if (!parts.TryAdd(NormalizePart(part.Name), (byte[])part.Bytes.Clone())) throw new InvalidDataException("Duplicate part.");
        }
        return parts;
    }

    private static ConversionResult ConvertParts(Dictionary<string, byte[]> parts, ConversionOptions options, CancellationToken token, string? sdkMainPart = null)
    {
        string main = MainPartName(parts, options);
        if (sdkMainPart is not null && !string.Equals(main, sdkMainPart, StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("Document package relationships are inconsistent.");
        if (!parts.TryGetValue(main, out var xml)) throw new InvalidDataException("Missing document part.");
        return Render(Parse(xml, options).Root!, new RenderInput(parts, main, options, token));
    }

    private static string MainPartName(Dictionary<string, byte[]> parts, ConversionOptions options)
    {
        if (!parts.TryGetValue("_rels/.rels", out var packageRelationships)) return DefaultMainPart;
        XNamespace rel = "http://schemas.openxmlformats.org/package/2006/relationships";
        var relationship = Parse(packageRelationships, options).Root?.Elements(rel + "Relationship")
            .FirstOrDefault(e => WordXml.HasRelationshipType(e, "officeDocument"));
        if (relationship is null) return DefaultMainPart;
        if (WordXml.IsExternal(relationship)) throw new InvalidDataException("External document part is not supported.");
        return ResolvePart("", (string?)relationship.Attribute("Target") ?? throw new InvalidDataException("Missing document target."));
    }

    private const string DefaultMainPart = "word/document.xml";

    private static readonly HashSet<XName> SupportedRoots = [W + "document", W + "body", W + "p", W + "tbl"];

    private sealed record RenderInput(Dictionary<string, byte[]> Parts, string MainPart, ConversionOptions Options, CancellationToken Token);

    private static ConversionResult Render(XElement root, RenderInput input)
    {
        if (root.Name.NamespaceName == "http://schemas.microsoft.com/office/word/2003/wordml")
            throw new InvalidDataException("Word 2003 XML is not supported; provide WordprocessingML or DOCX.");
        if (!SupportedRoots.Contains(root.Name))
            throw new InvalidDataException("Expected a WordprocessingML document, body, paragraph, or table.");
        return new Renderer(input.Parts, input.MainPart, input.Options, input.Token).Convert(root);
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
        if (name.Contains('\\') || name.Split('/').Any(s => s is "" or "." or ".."))
            throw new InvalidDataException("Invalid package part name.");
        return name;
    }

    private static readonly char[] ForbiddenTargetCharacters = ['\\', '?', '#'];

    internal static string ResolvePart(string source, string target)
    {
        if (!IsPackageTarget(target)) throw new InvalidDataException("Invalid package relationship target.");
        var segments = target.StartsWith('/') ? [] : source.Split('/').SkipLast(1).Where(s => s.Length > 0).ToList();
        foreach (var segment in Uri.UnescapeDataString(target).TrimStart('/').Split('/')) ApplySegment(segments, segment);
        return NormalizePart(string.Join('/', segments));
    }

    private static bool IsPackageTarget(string target)
    {
        if (string.IsNullOrEmpty(target) || target.IndexOfAny(ForbiddenTargetCharacters) >= 0) return false;
        if (target.StartsWith("//", StringComparison.Ordinal)) return false;
        return target.StartsWith('/') || !Uri.TryCreate(target, UriKind.Absolute, out _);
    }

    private static void ApplySegment(List<string> segments, string segment)
    {
        if (segment == ".") return;
        if (segment != "..")
        {
            if (segment.Length == 0 || segment.IndexOfAny(['\\', '/']) >= 0) throw new InvalidDataException("Invalid package relationship target.");
            segments.Add(segment);
            return;
        }
        if (segments.Count == 0) throw new InvalidDataException("Package relationship escapes the package.");
        segments.RemoveAt(segments.Count - 1);
    }

    private static void Validate(ConversionOptions o)
    {
        if (!HasPositiveLimits(o)) throw new ArgumentOutOfRangeException(nameof(o), "Resource limits must be positive.");
        if (o.InlineStyleMappings?.Any(IsInvalidStyleMapping) == true)
            throw new ArgumentException("Inline style mappings must have nonempty style identifiers and supported semantic values.", nameof(o));
        if (o.StyleClassMappings is { } classes) StyleClassMap.Validate(classes);
    }

    private static bool HasPositiveLimits(ConversionOptions o) =>
        new[] { o.MaxPackageBytes, o.MaxXmlCharacters, o.MaxParts, o.MaxXmlDepth, o.MaxTableColumns, o.MaxAssetBytes, o.MaxInferenceWork }.All(limit => limit > 0);

    private static bool IsInvalidStyleMapping(KeyValuePair<string, InlineSemanticStyle> entry) =>
        string.IsNullOrWhiteSpace(entry.Key) || (entry.Value & ~(InlineSemanticStyle.Strong | InlineSemanticStyle.Emphasis)) != 0;
}
