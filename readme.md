# DOCX to semantic HTML

A .NET 10 library and command-line tool for converting WordprocessingML to HTML without Word, network access, inline styles, or generated CSS. Conversion is best-effort: inspect diagnostics and review the HTML before publishing. Complex structures and formatting have limitations described below.

## Documentation

- [Getting started](docs/getting-started.md): install, first conversion, what the HTML looks like.
- [Command line](docs/cli.md): all options, output modes, batch conversion, exit codes.
- [Library](docs/library.md): files and streams, ASP.NET Core, image hosting, diagnostics, options.
- [Style classes](docs/style-classes.md): mapping Word styles to CSS classes.
- [HTML output](docs/html-output.md): elements, `data-docx-*` attributes and a starter stylesheet.

## Installation

Both packages are on nuget.org and require .NET 10.

```sh
dotnet add package Digitalthjarta.DocxToHtml               # library
dotnet tool install --global Digitalthjarta.DocxToHtml.Cli # CLI, command: docx-to-html
dotnet tool update --global Digitalthjarta.DocxToHtml.Cli  # update the CLI
```

The installed tool takes the same arguments as the `dotnet run` examples below: `docx-to-html input.docx --output output.html`.

## CLI

```sh
dotnet run --project src/DocxToHtml.Cli -- input.docx --output output.html
dotnet run --project src/DocxToHtml.Cli -- input.docx --output output.zip --mode zip --report report.json
dotnet run --project src/DocxToHtml.Cli -- input.docx --mode inline --stdout > output.html
```

`--mode files` is the default and writes HTML and, when needed, an `output.assets` directory. `--mode inline` embeds images as data URLs; `--mode zip` writes an archive containing `index.html`, assets and `report.json`. `--full-document` adds HTML5 scaffolding; `--language` and `--title` supply optional document metadata. `--semantic-formatting` maps bold/italic to `strong`/`em`; otherwise they are inert metadata. `--no-inference` disables heading, typed-list and table inference. `--style-classes map.json` adds CSS classes from Word style names (see Style classes). Existing files are not overwritten unless `--overwrite` is given. Diagnostics go to stderr; `--stdout` requires inline mode. Exit codes: 0 success (including warnings), 1 conversion/export error, 2 invalid invocation.

## Library

```csharp
using DocxToHtml;

var converter = new Converter();
ConversionResult result = converter.ConvertFile("input.docx");
foreach (var diagnostic in result.Diagnostics)
    Console.Error.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");

Exporter.WriteFiles(result, "output.html");
string selfContained = Exporter.InlineHtml(result);
byte[] archive = Exporter.Zip(result);
```

`ConvertStream` leaves the caller's stream open. `ConvertXml` accepts a WordprocessingML document, body, paragraph or table, optionally with `SupportingPart` values using package-relative paths. `ConvertFlatOpc` accepts a Flat OPC string. The conversion methods accept `ConversionOptions` and a cancellation token; they perform no output writes. `ConversionResult.Html` is a fragment referencing `Assets` by deterministic paths. Assets and diagnostics are immutable. `Exporter.Html` accepts an asset-URL callback for caller-managed hosting, and `ExportOptions` controls full-document output and overwriting.

```csharp
var result = converter.ConvertXml(xml, supportingParts: parts,
    options: new ConversionOptions { InferHeadings = false });
string html = Exporter.Html(result, assetUrl: asset => "https://cdn.example/" + asset.Name);
```

The converter preserves inserted/moved-to content and omits deleted/moved-from content. It recognizes explicit heading outline levels, inherited paragraph styles, common Word numbering, explicit repeated table headers, horizontal and vertical merges (including consistent combined legacy merges), bookmarks, safe links, and embedded PNG/JPEG/GIF/WebP images. Missing image descriptions are reported; only explicit decorative intent generates empty alt text. Word section boundaries and explicit page breaks are retained as inert metadata.

Headings that carry Word numbering are rendered as headings, not list items, with the computed number (for example `1.2`) as visible text in `<span data-docx-list-label>`. Empty paragraphs and formatting spans that Word uses only for spacing are dropped, as are sections left empty. Hidden Word bookmarks (names starting with `_`, such as `_Hlk` and `_GoBack`) are kept only when a link or field refers to them. Diagnostics carry stable codes, severity, part and element location when available; they are advisory, not an accessibility certification.

### Footnotes, endnotes and cross-references

Footnote and endnote references become links (`<a role="doc-noteref" href="#docx-fn-1">`) to the notes, which are collected last in the HTML in `<section data-docx-notes="footnotes" role="doc-endnotes">` (then `"endnotes"`) as an ordered list. Each note has a back link (`role="doc-backlink"`) to its first reference. Notes are numbered in the order they are first referenced. The format and start number come from the final section's `footnotePr`/`endnotePr`, otherwise from document settings; Word's defaults are decimal footnotes and lower-roman endnotes. Custom note marks (`customMarkFollows`) keep their text and do not consume a number. Links and images inside notes use the note part's own relationships. A reference to a note that is not in the package gives `NOTE_MISSING`.

`REF`, `PAGEREF` and `NOTEREF` fields link to their bookmark, with or without `\h`; the displayed result is kept as link text. A `NOTEREF` whose bookmark holds a note reference links straight to the note. Fields and hyperlinks inside another link are not linked again, so table-of-contents page numbers do not produce nested links.

For tables with known semantics, `ConversionOptions.TableMappings` maps a one-based table number in document order (including nested tables) to `new TableMapping(HeaderRows: 2, FooterRows: 1, FirstColumnHeaders: true)`. Omitted mapping fields retain normal detection; explicit repeated Word header rows are never removed by a mapping. Rectangular grids receive deterministic header IDs and `headers` associations; irregular grids are reported for review.

Formatting is represented by a curated set of `data-docx-*` attributes: style, alignment, font, size, color, highlight, underline, bold and italic. Language and direction use HTML `lang` and `dir`. Explicit headings take precedence over inference; deeper levels use `role="heading"` and `aria-level`. Heading gaps and repeated h1 elements are reported.

For character styles with known meaning, set `InlineStyleMappings` to map Word style IDs to `InlineSemanticStyle.Strong`, `Emphasis`, or both. The closest mapped style in the inheritance chain wins; `None` explicitly suppresses an inherited mapping. These mappings are independent of `SemanticBoldItalic`, which also maps visually bold or italic runs.

`data-docx-size` retains Word's half-point value; color is an RGB hex value where resolved. Breaks use `data-docx-break="page"` or `"column"`, paragraph page-break-before uses `data-docx-page-break-before`, and section wrappers have `data-docx-section` and, when supplied, `data-docx-section-break`.

### Style classes

`ConversionOptions.StyleClassMappings` maps Word style names to CSS class names. The CLI takes the same map as a JSON file with `--style-classes map.json`; library callers can use `StyleClassMap.Parse(json)`.

```json
{ "Heading 1": "title", "Fakta ruta": "fact-box", "Viktigt ord": "key-term", "Prislista": "prices" }
```

A key matches a style's name as stored in the document or its style ID, ignoring case and whitespace, so `"Heading 1"`, `"heading 1"` and `"Heading1"` are the same key. In Swedish Word, built-in styles are stored under English names (`heading 1`) with localized IDs (`Rubrik1`), so both `"Heading 1"` and `"Rubrik 1"` work. Paragraph styles (including the default paragraph style) put the class on the paragraph or heading element, character styles on the run's `span`, and table styles on `table`. Only the style applied directly is mapped; inherited (`basedOn`) styles are not. A value may hold several space-separated classes. The converter adds `class` attributes only; it generates no CSS. `data-docx-style` is still emitted. A key that matches no style in the document gives an Info diagnostic `STYLE_CLASS_UNMATCHED`. Empty keys or values, duplicate keys and values containing quotes, `<`, `>`, `&` or control characters are rejected with `ArgumentException` (CLI exit code 2).

### Diagnostics

Diagnostics have a stable code, severity, message, source part, and element path where available. Inference uses `HEADING_INFERRED`, `LIST_INFERRED`, `LIST_CONTINUATION_INFERRED` and `TABLE_*_INFERRED`; heading accessibility issues use `HEADING_GAP` and `HEADING_REPEATED_H1`. Missing or unrepresentable structure uses `STYLE_MISSING`, `STYLE_CYCLE`, `NUMBERING_MISSING`, `NUMBERING_FORMAT`, `NUMBERING_PATTERN`, `LIST_LEVEL_GAP`, `TABLE_GRID_INVALID`, `TABLE_MERGE_*`, `TABLE_COMPLEX_HEADERS`, and `TABLE_STYLE_PARTIAL`. Links, fields and bookmarks use `LINK_BLOCKED`, `FIELD_*` and `BOOKMARK_*`; notes use `NOTE_MISSING`; images use `IMAGE_MISSING`, `IMAGE_UNSUPPORTED` and `IMAGE_ALT_MISSING`. Deferred or unhandled content uses `CONTENT_OMITTED`, `BLOCK_OMITTED`, `INLINE_OMITTED`, `INLINE_WRAPPER_UNSUPPORTED`, and `HEADER_FOOTER_OMITTED`; unresolved package/theme information uses `RELATIONSHIP_UNSUPPORTED` and `THEME_*_UNRESOLVED`. Fatal input, resource and export failures throw exceptions rather than returning a successful result.

## Inference and limits

Inference is deterministic but intentionally conservative and can be disabled. A heading candidate must be a short, bold paragraph between paragraphs, with a font size at least 1.25 times the median of available paragraph sizes. Its rank uses the nearest comparable explicit heading-size anchor when available. Otherwise, candidate sizes form descending clusters: the largest is h1, a size at most 90% of the current cluster's largest starts the next rank, up to level 9. Body ranks are determined across Word section boundaries; table text does not affect them. Typed lists require at least two consecutive markers with matching punctuation and indentation, and consecutive numbers for ordered lists. Common numeric dates, English month names, and month-name dates with a year are excluded; other ambiguous date formats can still need review. An explicitly indented paragraph or table may be attached to a preceding list item when its indentation matches the list level; this is reported. Table header inference requires a short bold first row distinct from data cells; row headers require distinct bold first-column cells. A footer requires a distinct bold last row with a `total`, `sum` or `subtotal` label. Explicit structure takes precedence. These rules cannot prove authorial intent.

By default, package input and total expanded parts are limited to 100 MiB, individual images to 20 MiB, XML to 10 Mi characters, XML depth to 128, part count to 1,000, table columns to 4,096, and structural-block/style traversal work to 1,000,000 units. Positive limits can be adjusted with `ConversionOptions`. DTDs and external entities are prohibited. Conversion never downloads external images or executes embedded content. Export URLs are checked for unsafe schemes, and output paths cannot be symbolic links. Export is not a transaction: an I/O failure can leave files already written.

## Known limitations

- Complex numbering formats and list continuations without corroborating indentation are not fully represented.
- Irregular table grids and some complex merged-cell relationships are not fully supported; affected headers are diagnosed for manual review.
- Formatting resolution covers document defaults, direct and named-style properties and bold/italic toggles, but not every Word theme or inheritance rule.
- Simple and paragraph-contained complex hyperlink fields are recognized; other fields retain displayed text but are not evaluated. Some unsupported inline or embedded constructs can be omitted. Existing raster previews of VML objects are retained where available; object behavior is not.
- Headers/footers, text boxes, equations, pagination and active/vector content are not converted. Omission diagnostics are emitted where detected. Style, numbering, relationship and image recovery is best-effort, not a guarantee of all OOXML variants.
- HTML whitespace collapses normally when displayed without a caller-supplied stylesheet. DOCX visual layout is not reproduced.
- The synthetic test suite covers supported feature families and diagnosed limitations; it does not establish universal DOCX compatibility or accessibility.

Build and run tests with `dotnet build` and `dotnet test`.

## Releasing

Releases are made by hand. Publishing a GitHub release with a tag `vX.Y.Z` (for example `v0.2.0`, or `v0.2.0-beta.1` for a prerelease) on `main` runs `.github/workflows/release.yml`, which builds, tests and packs both packages with version `X.Y.Z`, pushes them to nuget.org and attaches the `.nupkg` files to the release.

1. Check that CI on `main` passed.
2. Choose the version with SemVer. While the version is `0.x`, breaking changes bump minor.
3. On GitHub, open Releases > Draft a new release, create the tag `vX.Y.Z` on `main`, set the title to `vX.Y.Z`, write the release notes and publish. With the GitHub CLI: `gh release create vX.Y.Z --target main --title vX.Y.Z --notes-file notes.md`.
4. Follow the "Release to NuGet" run under Actions. A failed run can be re-run; the push uses `--skip-duplicate`, so packages already published are skipped.

In Claude Code, `/release` collects the changes since the last tag, proposes a version and writes the release notes.

Publishing uses nuget.org Trusted Publishing, so no API key is stored. The repository secret `NUGET_USER` holds the nuget.org user name of the policy creator. The policy on nuget.org must match the workflow exactly: owner `digitalthjarta-se`, repository `docx-to-html`, workflow `release.yml` and an empty environment (the job uses no GitHub environment). A published version cannot be deleted from nuget.org, only unlisted.
