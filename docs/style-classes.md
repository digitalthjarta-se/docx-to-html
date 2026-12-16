# Style classes: Word styles to CSS

Word documents written from a template carry their meaning in styles: *Heading 1*, *Quote*, *Fact Box*, *Key Term*. A style class map turns those style names into CSS classes, so the web version can look like your site while the Word document keeps looking like your template.

```json
{
  "Heading 1": "report-title",
  "Fact Box": "fact-box",
  "Key Term": "key-term",
  "Light Grid Accent 1": "data-table striped",
  "Normal": "body-text"
}
```

```sh
docx-to-html report.docx --output report.html --style-classes styles.json
```

```csharp
var options = new ConversionOptions { StyleClassMappings = StyleClassMap.Parse(File.ReadAllText("styles.json")) };
var result = new Converter().ConvertFile("report.docx", options);
```

Result (spans shortened):

```html
<h1 data-docx-style="Heading1" class="report-title"><span …>Annual report 2026</span></h1>
<p class="body-text"><span …>This report covers the </span><span … class="key-term">net revenue</span><span …> for all regions.</span></p>
<p data-docx-style="FactBox" class="fact-box"><span …>Revenue grew in every quarter.</span></p>
<table class="data-table striped">…</table>
```

The converter only adds `class` attributes. You write the CSS:

```css
.report-title { font: 700 2.5rem/1.1 Georgia, serif; }
.fact-box     { border-left: 4px solid #2a6; background: #f3faf5; padding: 1rem; }
.key-term     { font-weight: 600; border-bottom: 1px dotted; }
.data-table   { border-collapse: collapse; }
.striped tbody tr:nth-child(even) { background: #f5f5f5; }
```

## Where the class goes

| Word style type | HTML element that gets the class |
|---|---|
| Paragraph style (including headings) | The `p`, `h1`–`h6` or `div role="heading"` for that paragraph |
| Character style | The `span` around that text |
| Table style | The `table` |

List and numbering styles are not mapped.

## For Word users: finding the style name

The key in the map is the style's name as Word shows it.

- **Word for Windows:** *Home* → the small arrow in the corner of the *Styles* group (or `Ctrl+Alt+Shift+S`) opens the *Styles* pane. Put the cursor in the text: the active style is highlighted. Right-click → *Modify…* shows the exact name.
- **Word for Mac:** *Home* → *Styles Pane*. The current style is shown at the top under *Current style of selected text*.
- **Table styles:** click in the table, then *Table Design* and hover the highlighted style in the gallery.

Tips for template authors:

- Use your own styles for things that should look different on the web (*Fact Box*, *Key Term*, *Price List*). Direct formatting (selecting text and clicking bold or a color) cannot be mapped to a class.
- A paragraph has one paragraph style, and a piece of text can have one character style. That is what can be mapped.
- A style based on another style does not inherit the class. If *Fact Box Warning* is based on *Fact Box*, map both: `"Fact Box": "fact-box", "Fact Box Warning": "fact-box warning"`.

## Matching rules

- Case and whitespace are ignored: `"Heading 1"`, `"heading 1"` and `"Heading1"` are the same key.
- A key matches the style's stored name or its style ID. Both `"Fact Box"` and `"FactBox"` work.
- **Localized Word.** Built-in styles are stored with English names. In Swedish Word, *Rubrik 1* is stored as name `heading 1` with ID `Rubrik1`, so `"Heading 1"` and `"Rubrik 1"` both work. The same applies to other languages: the English name always works, the localized name works when it equals the style ID.
- `"Normal"` maps paragraphs that have no explicit style. That includes ordinary paragraphs inside table cells.
- Only the style applied directly to a paragraph, text or table is mapped, not the styles it is based on.
- A value can hold several classes separated by spaces: `"data-table striped"`. Extra spaces are collapsed.

A key that matches no style in the document is not an error. It gives an Info diagnostic, which is how you find typos:

```text
Info STYLE_CLASS_UNMATCHED: No style named "Fakt Box" was found; its class mapping was not used.
```

The same map is normally used for many documents, so a style that only some documents use is expected to show up here.

## Invalid maps

These are rejected before anything is converted (CLI exit code 2, `ArgumentException` in the library):

| Map | Problem |
|---|---|
| `["title"]`, `null` | Must be a JSON object. |
| `{"Heading 1": 1}` | Values must be strings. |
| `{"Heading 1": ""}`, `{"": "x"}` | Empty key or value. |
| `{"Heading 1": "a", "heading1": "b"}` | Same key twice after ignoring case and whitespace. |
| `{"Heading 1": "a\"b"}`, `"a<b"`, `"a&b"` | Quotes, `<`, `>`, `&` and control characters are not allowed in values. |

Other characters are accepted as is. Use valid CSS class names to be able to select them without escaping.

## Classes and `data-docx-style`

Paragraphs and headings also get `data-docx-style` with the style ID, with or without a map. You can style on that directly:

```css
[data-docx-style="FactBox"] { border-left: 4px solid #2a6; }
```

The class map is useful when you want:

- your own class names, independent of what the template calls the style,
- several classes per style, for example from a CSS framework (`"Quote": "blockquote mb-4"`),
- classes on character styles and table styles, which get no `data-docx-style`,
- one stylesheet for documents from several templates with different style names.

## Example: one map for two templates

The marketing template calls its box *Callout*, the finance template *Fakta ruta*. Both should look the same:

```json
{
  "Callout": "fact-box",
  "Fakta ruta": "fact-box",
  "Heading 1": "page-title"
}
```

`"Heading 1"` covers the built-in heading in both English and Swedish documents, so `"Rubrik 1"` is not needed. If a map has both and both match the same style, the stored name (`heading 1`) wins and `"Rubrik 1"` is reported as `STYLE_CLASS_UNMATCHED`. Each document reports the keys it did not use.
