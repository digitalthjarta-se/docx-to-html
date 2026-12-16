# Getting started

DocxToHtml converts Word documents (`.docx`) to clean, semantic HTML. It runs anywhere .NET 10 runs, without Word, Office or network access, and it never writes inline styles or CSS. Your own stylesheet decides how the result looks.

There are two packages:

| Package | What it is | Install |
|---|---|---|
| `Digitalthjarta.DocxToHtml` | Library for your own .NET code | `dotnet add package Digitalthjarta.DocxToHtml` |
| `Digitalthjarta.DocxToHtml.Cli` | .NET tool, command `docx-to-html` | `dotnet tool install --global Digitalthjarta.DocxToHtml.Cli` |

Both require the .NET 10 SDK or runtime.

## Five-minute tour

Install the tool and convert a document:

```sh
dotnet tool install --global Digitalthjarta.DocxToHtml.Cli
docx-to-html report.docx --output report.html
```

You get `report.html` and, if the document has images, a `report.assets/` folder next to it. Warnings are printed to stderr:

```text
Warning NUMBERING_PATTERN: The Word list marker pattern cannot be represented exactly without visual styling. (/document[1]/body[1]/p[5])
```

Warnings do not stop the conversion (exit code 0). They tell you where the HTML may differ from what you see in Word.

The same thing from C#:

```csharp
using DocxToHtml;

var result = new Converter().ConvertFile("report.docx");
Exporter.WriteFiles(result, "report.html");
```

## What the HTML looks like

A Word heading in the style *Heading 1* followed by a normal paragraph becomes:

```html
<h1 data-docx-style="Heading1"><span data-docx-size="28" data-docx-color="376092" data-docx-font="Calibri" lang="en-US" data-docx-bold="true">Annual report 2026</span></h1>
<p><span data-docx-size="22" data-docx-font="Cambria" lang="en-US">This report covers net revenue for all regions.</span></p>
```

- Structure comes from Word: headings become `h1`–`h6`, Word lists become `ul`/`ol`, tables become `table` with `th` where headers can be detected, images become `img` with the alt text from Word.
- Formatting is kept as `data-docx-*` attributes, never as `style=""`. Nothing is shown visually until you write CSS for it.
- The output is a fragment by default. Ask for a complete `<!doctype html>` page with `--full-document` (CLI) or `ExportOptions.FullDocument` (library).

See [HTML output](html-output.md) for the full list of elements and attributes.

## Make Word styles into CSS classes

If your documents use a house template with styles such as *Fact Box* or *Key Term*, map them to CSS classes with a JSON file:

```json
{
  "Heading 1": "report-title",
  "Fact Box": "fact-box",
  "Key Term": "key-term"
}
```

```sh
docx-to-html report.docx --output report.html --style-classes styles.json
```

```html
<p data-docx-style="FactBox" class="fact-box">...</p>
```

See [Style classes](style-classes.md).

## Where to go next

- [Command line](cli.md): every option, output modes, batch conversion, scripting.
- [Library](library.md): converting files and streams, ASP.NET Core, hosting images, diagnostics, options.
- [Style classes](style-classes.md): mapping Word styles to CSS classes, for Word template authors and developers.
- [HTML output](html-output.md): elements, `data-docx-*` attributes and a starter stylesheet.
