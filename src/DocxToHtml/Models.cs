using System.Collections.Immutable;
using System.Xml.Linq;

namespace DocxToHtml;

public enum DiagnosticSeverity { Info, Warning, Error }

[Flags]
public enum InlineSemanticStyle { None = 0, Strong = 1, Emphasis = 2 }

public sealed record ConversionDiagnostic(string Code, DiagnosticSeverity Severity, string Message, string? Part = null, string? Location = null);

public sealed class ConversionAsset
{
    public string Name { get; }
    public string MediaType { get; }
    public ImmutableArray<byte> Bytes { get; }
    internal ConversionAsset(string name, string mediaType, byte[] bytes) =>
        (Name, MediaType, Bytes) = (name, mediaType, ImmutableArray.CreateRange(bytes));
}

public sealed class ConversionResult
{
    public string Html { get; }
    public ImmutableArray<ConversionAsset> Assets { get; }
    public ImmutableArray<ConversionDiagnostic> Diagnostics { get; }
    internal XElement Tree { get; }
    internal ConversionResult(string html, XElement tree, IEnumerable<ConversionAsset> assets, IEnumerable<ConversionDiagnostic> diagnostics) =>
        (Html, Tree, Assets, Diagnostics) = (html, new XElement(tree), assets.ToImmutableArray(), diagnostics.ToImmutableArray());
}

public sealed record ConversionOptions
{
    public bool InferTypedLists { get; init; } = true;
    public bool InferListContinuations { get; init; } = true;
    public bool InferHeadings { get; init; } = true;
    public bool InferTableSemantics { get; init; } = true;
    public IReadOnlyDictionary<int, TableMapping>? TableMappings { get; init; }
    public bool SemanticBoldItalic { get; init; }
    public IReadOnlyDictionary<string, InlineSemanticStyle>? InlineStyleMappings { get; init; }
    public IReadOnlyDictionary<string, string>? StyleClassMappings { get; init; }
    public long MaxPackageBytes { get; init; } = 100 * 1024 * 1024;
    public long MaxXmlCharacters { get; init; } = 10 * 1024 * 1024;
    public int MaxParts { get; init; } = 1000;
    public int MaxXmlDepth { get; init; } = 128;
    public int MaxTableColumns { get; init; } = 4096;
    public long MaxAssetBytes { get; init; } = 20 * 1024 * 1024;
    public long MaxInferenceWork { get; init; } = 1_000_000;
}

public sealed record TableMapping(int? HeaderRows = null, int? FooterRows = null, bool? FirstColumnHeaders = null);

public sealed record SupportingPart(string Name, string MediaType, byte[] Bytes);
