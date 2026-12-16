# HTML output

The converter writes plain HTML elements for structure and `data-docx-*` attributes for Word formatting. It never writes `style=""` or CSS. This page lists what to expect, so you can write a stylesheet for it.

## Word to HTML

| In Word | In HTML |
|---|---|
| Heading 1–6 (or any paragraph with outline level 1–6) | `h1`–`h6` |
| Heading 7–9 | `div role="heading" aria-level="7"` |
| Numbered headings (*1.2 Background*) | Heading with the number in `<span data-docx-list-label>1.2</span>` |
| Paragraph | `p` |
| Bulleted list | `ul > li` |
| Numbered list | `ol > li`, with `start` and `type="a"`, `"A"`, `"i"` or `"I"` for letter and roman numbering |
| Table | `table`, with `caption` from the table's *Alt Text* title |
| Header row (*Repeat as header row*) | `thead > tr > th scope="col"` |
| Detected or mapped row headers | `th scope="row"`, data cells get `headers="…"` |
| Merged cells | `colspan`, `rowspan` |
| Picture | `img alt="…"` from the picture's *Alt Text*; `alt=""` if marked decorative |
| Hyperlink | `a href="…"`; unsafe schemes are removed |
| Bookmark / cross-reference | `id` on the target, `a href="#…"` on `REF`, `PAGEREF` and `NOTEREF` fields |
| Footnote / endnote | `a role="doc-noteref"` in the text, notes collected last in `section data-docx-notes="footnotes"` |
| Superscript / subscript | `sup` / `sub` |
| Bold / italic | `data-docx-bold` / `data-docx-italic`; `strong` / `em` with `--semantic-formatting` |
| Several Word sections | `section data-docx-section="1"`, `"2"`, … |
| Tracked changes | Insertions kept, deletions dropped |

Not converted: headers and footers, text boxes and shapes, equations, comments, page layout and page numbers. Empty paragraphs used as spacing are dropped.

## Formatting attributes

Spans carry the formatting Word had on that text, after resolving the style and the document defaults:

```html
<span data-docx-size="28" data-docx-color="376092" data-docx-font="Calibri" lang="en-US" data-docx-bold="true">Annual report 2026</span>
```

| Attribute | On | Value |
|---|---|---|
| `data-docx-style` | `p`, headings | Paragraph style ID, for example `Heading1`, `FactBox` |
| `data-docx-align` | `p`, headings | Word alignment: `left`, `center`, `right`, `both` (justified), `start`, `end` |
| `data-docx-size` | `span` | Font size in half-points: `22` = 11 pt, `28` = 14 pt |
| `data-docx-font` | `span` | Font name, theme fonts resolved |
| `data-docx-color` | `span` | Hex RGB without `#`, theme colors resolved: `376092` |
| `data-docx-highlight` | `span` | Word highlight color name: `yellow`, `green`, … |
| `data-docx-underline` | `span` | Word underline type: `single`, `double`, `wave`, … |
| `data-docx-bold`, `data-docx-italic` | `span` | `true` |
| `lang` | `span` | Language from Word, for example `en-US`, `sv-SE` |
| `dir` | `span`, `p` | `rtl` for right-to-left text |
| `data-docx-break` | `br` | `page` or `column` |
| `data-docx-page-break-before` | `p` | `true` |
| `data-docx-section`, `data-docx-section-break` | `section` | Section number and Word section type |
| `class` | `p`, headings, `span`, `table` | From the [style class map](style-classes.md) |

## Starter stylesheet

A minimal stylesheet that shows the most common formatting. Adjust or drop what you do not want; often you want your site's own typography and ignore Word's fonts and sizes completely.

```css
/* Alignment */
[data-docx-align="center"] { text-align: center; }
[data-docx-align="right"], [data-docx-align="end"] { text-align: right; }
[data-docx-align="both"] { text-align: justify; }

/* Bold, italic, underline, highlight (when not using --semantic-formatting) */
[data-docx-bold="true"] { font-weight: bold; }
[data-docx-italic="true"] { font-style: italic; }
[data-docx-underline]:not([data-docx-underline="none"]) { text-decoration: underline; }
[data-docx-underline="double"] { text-decoration-style: double; }
[data-docx-highlight="yellow"] { background: #ff0; }

/* Numbered headings: space between number and text */
[data-docx-list-label] { margin-right: .5em; }

/* Tables */
table { border-collapse: collapse; }
th, td { border: 1px solid #ccc; padding: .25rem .5rem; vertical-align: top; }
td > p, th > p { margin: 0; }

/* Notes */
[data-docx-notes] { border-top: 1px solid #ccc; margin-top: 2rem; font-size: .9em; }

/* Print: keep Word's page breaks */
@media print {
  [data-docx-break="page"] { break-after: page; }
  [data-docx-page-break-before] { break-before: page; }
}
```

CSS cannot use an attribute value as a color, so style the colors your template uses one by one:

```css
[data-docx-color="C00000"] { color: #c00000; }   /* "Dark Red" in Word's palette */
```

## Fragment or full page

By default the output is a fragment, ready to put inside your own page template. With `--full-document` / `ExportOptions.FullDocument = true`:

```html
<!doctype html><html lang="en"><head><meta charset="utf-8"><title>Annual report</title></head><body>…</body></html>
```

There is no `<link rel="stylesheet">`. Add it in your template, or post-process the HTML.

## Inference

Documents written without styles still get structure where the converter can see it from the formatting:

- A short, bold paragraph that is clearly larger than the body text becomes a heading (`HEADING_INFERRED`).
- Paragraphs typed as `1.`, `2.` or `a)`, `b)` or `-` become lists (`LIST_INFERRED`).
- A bold first row becomes `thead`, a bold first column becomes row headers, a bold last row labelled *Total*, *Sum* or *Subtotal* becomes `tfoot`.

Each guess is reported as a Warning. Turn it off with `--no-inference` or the `Infer*` options when you only want what Word stores explicitly. The exact rules are in the [readme](../readme.md#inference-and-limits).
