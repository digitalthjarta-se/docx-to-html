# Command line

The `docx-to-html` command is a .NET tool in the package `Digitalthjarta.DocxToHtml.Cli`.

```sh
dotnet tool install --global Digitalthjarta.DocxToHtml.Cli   # install
dotnet tool update --global Digitalthjarta.DocxToHtml.Cli    # update
dotnet tool uninstall --global Digitalthjarta.DocxToHtml.Cli # remove
```

To pin the version per repository instead of per machine, use a local tool manifest:

```sh
dotnet new tool-manifest              # once, creates dotnet-tools.json
dotnet tool install Digitalthjarta.DocxToHtml.Cli
dotnet tool run docx-to-html report.docx --output report.html
```

After `git clone`, others run `dotnet tool restore` to get the same version.

## Usage

```text
docx-to-html INPUT.docx --output PATH [--mode files|inline|zip] [--full-document] [--title TITLE]
             [--language LANG] [--report PATH] [--overwrite] [--no-inference]
             [--semantic-formatting] [--style-classes MAP.json]
docx-to-html INPUT.docx --stdout --mode inline
```

| Option | Meaning |
|---|---|
| `--output PATH`, `-o PATH` | Where to write. Required unless `--stdout`. |
| `--mode files` | Default. Writes `PATH` plus a `<name>.assets/` folder for images. |
| `--mode inline` | One HTML file, images embedded as `data:` URLs. |
| `--mode zip` | A zip with `index.html`, `assets/` and `report.json`. |
| `--stdout` | Write HTML to standard output. Requires `--mode inline` and no `--output`. |
| `--full-document` | Wrap the fragment in `<!doctype html><html><head>…<body>`. |
| `--title TITLE` | `<title>` of the full document. |
| `--language LANG` | `lang` attribute on `<html>`, for example `en` or `sv`. |
| `--report PATH` | Write all diagnostics as JSON. |
| `--overwrite` | Replace existing output and report files. Without it, existing files are an error. |
| `--no-inference` | Only use structure that Word stores explicitly. No guessing of headings, typed lists or table headers. |
| `--semantic-formatting` | Bold becomes `<strong>`, italic becomes `<em>`. |
| `--style-classes MAP.json` | Add CSS classes from Word style names. See [Style classes](style-classes.md). |
| `--help` | Print usage. |

`--title` and `--language` only take effect together with `--full-document`.

## Output modes

### files (default)

```sh
docx-to-html report.docx --output site/report.html
```

```text
site/
├── report.html
└── report.assets/
    └── 2bb8472b4b3c22a2…be1.png
```

```html
<img src="report.assets/2bb8472b4b3c22a2…be1.png" alt="Bar chart: revenue rose from 100 in Q1 to 120 in Q2">
```

Image file names are the SHA-256 hash of the image, so the same image always gets the same name. The output folder must exist. Files are written to temporary names first and then moved into place.

### inline

```sh
docx-to-html report.docx --mode inline --output report.html
docx-to-html report.docx --mode inline --stdout > report.html
```

Everything in one file. Good for e-mail, previews and pipelines. Large images make the file large.

### zip

```sh
docx-to-html report.docx --mode zip --output report.zip
```

```text
index.html
assets/2bb8472b4b3c22a2…be1.png
report.json
```

## Common recipes

A complete web page with title and language:

```sh
docx-to-html report.docx -o report.html --full-document --title "Annual report 2026" --language en
```

House styles to CSS classes, `<strong>`/`<em>` for bold/italic, and a diagnostics report:

```sh
docx-to-html report.docx -o report.html \
  --style-classes styles.json \
  --semantic-formatting \
  --report report.json \
  --overwrite
```

Only explicit structure, no inference (useful when the documents are well structured and you want predictable output):

```sh
docx-to-html report.docx -o report.html --no-inference
```

Pipe into another tool:

```sh
docx-to-html report.docx --mode inline --stdout 2>/dev/null | npx prettier --parser html
```

## Batch conversion

Bash:

```sh
mkdir -p html
for f in docs/*.docx; do
  [[ $f == */~\$* ]] && continue   # skip Word lock files
  name=$(basename "$f" .docx)
  docx-to-html "$f" -o "html/$name.html" --full-document --title "$name" \
    --style-classes styles.json --report "html/$name.json" --overwrite \
    || echo "FAILED: $f" >&2
done
```

PowerShell:

```powershell
New-Item -ItemType Directory -Force html | Out-Null
Get-ChildItem docs -Filter *.docx | Where-Object Name -notlike '~$*' | ForEach-Object {
  docx-to-html $_.FullName -o "html/$($_.BaseName).html" --full-document --title $_.BaseName `
    --style-classes styles.json --report "html/$($_.BaseName).json" --overwrite
  if ($LASTEXITCODE -ne 0) { Write-Warning "FAILED: $($_.Name)" }
}
```

Word's lock files (`~$report.docx`, present while a document is open in Word) are not valid documents and fail with exit code 1, so both loops skip them.

## Diagnostics and exit codes

Diagnostics are printed to stderr, one per line: severity, code, message and the XML location in the document.

```text
Warning TABLE_STYLE_PARTIAL: Some conditional table style formatting could not be resolved. (/document[1]/body[1]/tbl[1])
Info STYLE_CLASS_UNMATCHED: No style named "Typo style" was found; its class mapping was not used.
```

`--report` writes the same list as JSON. `Severity` is a number: `0` Info, `1` Warning, `2` Error.

```json
[
  {
    "Code": "TABLE_STYLE_PARTIAL",
    "Severity": 1,
    "Message": "Some conditional table style formatting could not be resolved.",
    "Part": "word/document.xml",
    "Location": "/document[1]/body[1]/tbl[1]"
  }
]
```

| Exit code | Meaning |
|---|---|
| 0 | Converted. Warnings may have been printed. |
| 1 | The file could not be converted or written: not a DOCX, encrypted or old binary `.doc`, a size limit exceeded, output exists without `--overwrite`, I/O error. |
| 2 | Invalid command line: unknown option, missing value, input and output are the same file, unreadable or invalid `--style-classes` file. |

Fail a CI job on any Warning or Error with `jq`:

```sh
docx-to-html report.docx -o out/report.html --report out/report.json --overwrite
jq -e 'map(select(.Severity >= 1)) | length == 0' out/report.json
```

## Things that surprise Word users

- Old `.doc` files and password-protected documents are rejected. Save as `.docx` without a password first.
- Headers, footers, text boxes, equations and page layout are not converted. The HTML is the document's content and structure.
- Formatting is kept as `data-docx-*` attributes but is invisible until you add CSS. Without a stylesheet the page uses the browser's default look.
- Image alt text comes from Word's *Alt Text* pane. Images without it produce `IMAGE_ALT_MISSING`. Images marked *decorative* get `alt=""`.
