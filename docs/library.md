# Library

```sh
dotnet add package Digitalthjarta.DocxToHtml
```

Everything is in the `DocxToHtml` namespace. The API has two steps:

1. **Convert.** `Converter` reads the document and returns a `ConversionResult`: an HTML fragment, the images (`Assets`) and `Diagnostics`. Nothing is written anywhere.
2. **Export.** `Exporter` turns the result into what you need: files on disk, one self-contained HTML string, a zip, or HTML that points at images you host yourself.

```csharp
using DocxToHtml;

var converter = new Converter();
ConversionResult result = converter.ConvertFile("report.docx");

Exporter.WriteFiles(result, "report.html");          // report.html + report.assets/
string html = Exporter.InlineHtml(result);           // images as data: URLs
byte[] zip = Exporter.Zip(result);                   // index.html, assets/, report.json
```

`Converter` has no state. Create one and reuse it, also from several threads.

## Input

| Method | Input |
|---|---|
| `ConvertFile(path)` | A `.docx` file on disk. |
| `ConvertStream(stream)` | Any readable stream: upload, blob storage, `MemoryStream`. The stream is not closed. |
| `ConvertFlatOpc(xml)` | Flat OPC XML, the single-file format Word writes as *Word XML Document (\*.xml)*. |
| `ConvertXml(xml, supportingParts)` | Raw WordprocessingML (`w:document`, `w:body`, `w:p` or `w:tbl`), mainly for tests and generated content. |

Every method takes an optional `ConversionOptions` and `CancellationToken`.

```csharp
await using var stream = File.OpenRead("report.docx");
var result = converter.ConvertStream(stream, options, cancellationToken);
```

The whole document is read into memory, up to `MaxPackageBytes` (100 MiB by default). The conversion itself is synchronous and CPU bound.

## Output

### Files on disk

```csharp
Exporter.WriteFiles(result, "wwwroot/reports/annual-2026.html", new ExportOptions
{
    FullDocument = true,         // <!doctype html><html>…
    Title = "Annual report 2026",
    Language = "en",
    Overwrite = true,            // default false: IOException if a file exists
});
```

Images go to `wwwroot/reports/annual-2026.assets/` with SHA-256 file names. The folder of the HTML file must exist.

### Images on your own storage or CDN

`Exporter.Html` takes a callback that returns the URL for each image. Upload `result.Assets` wherever you like and return the matching URL:

```csharp
foreach (ConversionAsset asset in result.Assets)
{
    // asset.Name      "assets/2bb8472b…be1.png"
    // asset.MediaType "image/png"
    // asset.Bytes     ImmutableArray<byte>
    await blobContainer.UploadBlobAsync(
        "reports/2026/" + Path.GetFileName(asset.Name),
        BinaryData.FromBytes(asset.Bytes.ToArray()));
}

string html = Exporter.Html(result,
    assetUrl: asset => "https://cdn.example.com/reports/2026/" + Path.GetFileName(asset.Name));
```

The URL is checked: `javascript:` and other unsafe schemes throw `InvalidDataException`.

### The raw fragment

`result.Html` is the HTML fragment with image `src` values set to `asset.Name` (`assets/…png`). Use it as is if you serve the assets under that relative path, or use `Exporter.Html` to rewrite them.

## ASP.NET Core: upload and convert

A minimal API that takes an uploaded `.docx` and returns HTML and diagnostics:

```csharp
using DocxToHtml;

var builder = WebApplication.CreateBuilder(args);
builder.Services.AddSingleton(new ConversionOptions
{
    StyleClassMappings = StyleClassMap.Parse(File.ReadAllText("style-classes.json")),
});
var app = builder.Build();

app.MapPost("/convert", (IFormFile file, ConversionOptions options, CancellationToken cancellationToken) =>
{
    using var stream = file.OpenReadStream();
    try
    {
        var result = new Converter().ConvertStream(stream, options, cancellationToken);
        return Results.Ok(new { html = Exporter.InlineHtml(result), diagnostics = result.Diagnostics });
    }
    catch (InvalidDataException ex)   // not a DOCX, encrypted, too large, …
    {
        return Results.BadRequest(ex.Message);
    }
}).DisableAntiforgery();

app.Run();
```

```sh
curl -F "file=@report.docx" http://localhost:5000/convert
```

`Severity` is serialized as a number unless you add `JsonStringEnumConverter` to the JSON options. Set Kestrel's and the form's body size limits to match `MaxPackageBytes` if you accept large documents.

## Style classes

Map Word style names to CSS classes, from code:

```csharp
var options = new ConversionOptions
{
    StyleClassMappings = new Dictionary<string, string>
    {
        ["Heading 1"] = "report-title",
        ["Fact Box"] = "fact-box",
        ["Key Term"] = "key-term",
        ["Grid Table 4"] = "data-table striped",   // several classes
    },
};
```

or from a JSON file, the same format as the CLI's `--style-classes`:

```csharp
var options = new ConversionOptions
{
    StyleClassMappings = StyleClassMap.Parse(File.ReadAllText("style-classes.json")),
};
```

`StyleClassMap.Parse` and the converter throw `ArgumentException` for invalid maps. Rules and examples are in [Style classes](style-classes.md).

## Diagnostics

Every result carries a list of `ConversionDiagnostic(Code, Severity, Message, Part, Location)`. Codes are stable, so you can act on them:

```csharp
foreach (var d in result.Diagnostics)
    Console.Error.WriteLine($"{d.Severity,-7} {d.Code} {d.Location}");
```

```text
Warning NUMBERING_PATTERN /document[1]/body[1]/p[5]
Warning TABLE_STYLE_PARTIAL /document[1]/body[1]/tbl[1]
```

Typical policies:

```csharp
// Block publishing when images lack alt text.
if (result.Diagnostics.Any(d => d.Code == "IMAGE_ALT_MISSING"))
    throw new InvalidOperationException("Add alt text to all images in Word before publishing.");

// Treat warnings as errors in a build step.
var problems = result.Diagnostics.Where(d => d.Severity >= DiagnosticSeverity.Warning).ToList();

// Find typos in the style map.
var unused = result.Diagnostics.Where(d => d.Code == "STYLE_CLASS_UNMATCHED").Select(d => d.Message);
```

Common codes:

| Code | Meaning |
|---|---|
| `IMAGE_ALT_MISSING` | An image has no alt text in Word. |
| `HEADING_GAP`, `HEADING_REPEATED_H1` | Heading levels skip (h1 → h3) or there are several h1. |
| `HEADING_INFERRED`, `LIST_INFERRED`, `TABLE_HEADER_INFERRED` | Structure was guessed from formatting. Check it. |
| `NUMBERING_PATTERN`, `NUMBERING_FORMAT` | Word list numbering that HTML cannot show exactly. |
| `CONTENT_OMITTED`, `BLOCK_OMITTED`, `INLINE_OMITTED`, `HEADER_FOOTER_OMITTED` | Content that was not converted, such as text boxes. |
| `STYLE_CLASS_UNMATCHED` | A key in the style class map matched no style in this document. |
| `LINK_BLOCKED` | A hyperlink with an unsafe scheme was removed. |

The full list is in the [readme](../readme.md#diagnostics).

## Errors

Diagnostics never throw. Exceptions mean the document could not be converted at all:

| Exception | When |
|---|---|
| `FileNotFoundException`, `IOException`, `UnauthorizedAccessException` | Input cannot be read, or output exists without `Overwrite`. |
| `InvalidDataException` | Not a DOCX, encrypted or legacy `.doc`, a limit exceeded, unsafe asset URL. |
| `System.Xml.XmlException` | Broken XML inside the package, or a DTD. |
| `ArgumentException` | Invalid `ConversionOptions`, for example an invalid style class map or a non-positive limit. |
| `OperationCanceledException` | The cancellation token fired. |

```csharp
try
{
    result = converter.ConvertStream(stream, options, cancellationToken);
}
catch (Exception ex) when (ex is InvalidDataException or System.Xml.XmlException
                              or DocumentFormat.OpenXml.Packaging.OpenXmlPackageException)
{
    logger.LogWarning(ex, "Not a convertible Word document");
}
```

## Options

`ConversionOptions` is an immutable record. Make a base instance and derive variants with `with`:

```csharp
var strict = new ConversionOptions
{
    InferHeadings = false,
    InferTypedLists = false,
    InferListContinuations = false,
    InferTableSemantics = false,
};
var withClasses = strict with { StyleClassMappings = map };
```

| Option | Default | Effect |
|---|---|---|
| `InferHeadings` | `true` | Short, bold, large paragraphs become headings. |
| `InferTypedLists` | `true` | Paragraphs typed as `1.`, `a)`, `-` become lists. |
| `InferListContinuations` | `true` | Indented paragraphs after a list item join that item. |
| `InferTableSemantics` | `true` | Bold first row/column become `th`, bold "Total" row becomes `tfoot`. |
| `SemanticBoldItalic` | `false` | Bold → `<strong>`, italic → `<em>`. |
| `InlineStyleMappings` | none | Character style ID → `Strong`, `Emphasis` or both. |
| `StyleClassMappings` | none | Style name → CSS classes. |
| `TableMappings` | none | Table number → header rows, footer rows, row headers. |
| `MaxPackageBytes` | 100 MiB | Max input size and total unpacked size. |
| `MaxAssetBytes` | 20 MiB | Max size of one image. |
| `MaxParts`, `MaxXmlCharacters`, `MaxXmlDepth`, `MaxTableColumns`, `MaxInferenceWork` | see readme | Protection against hostile files. |

### Character styles as `<strong>` and `<em>`

If your template has character styles that mean emphasis, map their style IDs:

```csharp
var options = new ConversionOptions
{
    InlineStyleMappings = new Dictionary<string, InlineSemanticStyle>
    {
        ["KeyTerm"] = InlineSemanticStyle.Strong,
        ["BookTitle"] = InlineSemanticStyle.Emphasis,
        ["Warning"] = InlineSemanticStyle.Strong | InlineSemanticStyle.Emphasis,
    },
};
```

```html
<span data-docx-size="22" …><strong>net revenue</strong></span>
```

The key is the style ID, which is usually the style name without spaces (*Key Term* → `KeyTerm`). Unlike `StyleClassMappings`, this follows `basedOn` inheritance; map a derived style to `None` to stop it.

### Table headers you know about

When you know the layout of a table, say so. Tables are numbered from 1 in document order, nested tables included:

```csharp
var options = new ConversionOptions
{
    TableMappings = new Dictionary<int, TableMapping>
    {
        [1] = new(HeaderRows: 1, FirstColumnHeaders: true),
        [3] = new(HeaderRows: 2, FooterRows: 1),
    },
};
```

```html
<table><thead><tr><th scope="col" id="docx-t1-h1">…Quarter…</th><th scope="col" id="docx-t1-h2">…Revenue…</th></tr></thead>
<tbody><tr><th scope="row" id="docx-t1-h3">…Q1…</th><td headers="…">…100…</td></tr>…
```

Header rows marked *Repeat as header row* in Word are always headers; you do not need a mapping for them.

### Timeouts

```csharp
using var cts = CancellationTokenSource.CreateLinkedTokenSource(requestAborted);
cts.CancelAfter(TimeSpan.FromSeconds(30));
var result = converter.ConvertStream(stream, options, cts.Token);
```

## Testing your own templates

`ConvertXml` takes WordprocessingML directly, so a unit test does not need a `.docx` file. Pass `styles.xml` as a supporting part to test style mappings:

```csharp
const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
var styles = $"""
    <w:styles xmlns:w="{W}">
      <w:style w:type="paragraph" w:styleId="FactBox"><w:name w:val="Fact Box"/></w:style>
    </w:styles>
    """;
var body = $"""
    <w:body xmlns:w="{W}">
      <w:p><w:pPr><w:pStyle w:val="FactBox"/></w:pPr><w:r><w:t>Fact</w:t></w:r></w:p>
    </w:body>
    """;

var result = new Converter().ConvertXml(body,
    [new SupportingPart("word/styles.xml", "application/xml", Encoding.UTF8.GetBytes(styles))],
    new ConversionOptions { StyleClassMappings = new Dictionary<string, string> { ["Fact Box"] = "fact-box" } });

Assert.Contains("class=\"fact-box\"", result.Html);
```
