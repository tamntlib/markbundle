# XLSX Markbundle Spec

Last updated: 2026-06-14

This is the canonical XLSX bundle spec for `markbundle`. It supersedes the older Superpowers design and implementation-plan notes that previously lived under `docs/superpowers/`.

## Goal

`markbundle` converts XLSX workbooks to self-contained Markdown bundle folders and converts those folders back to XLSX workbooks.

The bundle format is designed to be:

- readable by humans and AI agents
- searchable with normal text tools
- friendly to Git diffs
- editable as Markdown where possible
- able to roundtrip important workbook behavior back to XLSX

Markdown is the source of truth for visible cell content and visible annotations whenever it can represent them. Metadata is reserved for formulas, custom dimensions, threaded/special comment fields, hyperlink edge cases, and other information that Markdown cannot fully express.

## CLI Behavior

Export XLSX to a bundle:

```bash
markbundle workbook.xlsx
```

Default output is created in the current working directory:

```text
./workbook.markbundle/
```

With explicit output:

```bash
markbundle workbook.xlsx --output out/custom_bundle
```

Minimal export:

```bash
markbundle workbook.xlsx --minimal
```

Minimal mode still writes Markdown that is useful to read and rebuild approximately, but omits metadata that only serves XLSX fidelity. Markdown-visible content such as cell values, links, comments, images, and whole-cell text styles remains in Markdown. Roundtrip-only details such as formulas, custom dimensions, hyperlink tooltips, and special comment fields are not written to metadata.

Import a bundle back to XLSX:

```bash
markbundle workbook.markbundle
```

Default output strips `.markbundle` and writes:

```text
./workbook.xlsx
```

With explicit output directory:

```bash
markbundle workbook.markbundle --output out
```

With explicit output file:

```bash
markbundle workbook.markbundle --output out/custom.xlsx
```

There is no `--type` option. Bundle type comes from `manifest.json`.

## Overwrite Handling

By default, export and import refuse to overwrite an existing output path without confirmation:

```text
Output exists: workbook.markbundle. Overwrite? [y/N]
```

Use `--force` for non-interactive overwrite:

```bash
markbundle workbook.xlsx --force
markbundle workbook.markbundle --force
```

The conversion functions in `src/markbundle/xlsx.py` are non-interactive. Prompting belongs in the CLI layer in `src/markbundle/__init__.py`.

## Public API

The XLSX implementation lives in `src/markbundle/xlsx.py`.

Public functions used by the CLI and tests:

- `export_xlsx_to_folder(source, destination=None, *, split_sheets=False, minimal=False)`
- `import_folder_to_xlsx(source_dir, destination=None)`
- `default_folder_for_xlsx(source)`
- `default_xlsx_for_folder(source)`
- `bundle_base_name(source)`

The CLI dispatch lives in `src/markbundle/__init__.py`:

- `.xlsx` input dispatches to `export_xlsx_to_folder`
- directory input requires `manifest.json`
- `manifest["type"] == "xlsx"` dispatches to `import_folder_to_xlsx`
- unsupported or missing manifests are rejected with clear Typer errors

## Bundle Layout

Default export uses one combined Markdown file:

```text
workbook.markbundle/
├── index.md
├── manifest.json
└── media/
```

Split-sheet export with `--split-sheets` writes one Markdown file per sheet:

```text
workbook.markbundle/
├── manifest.json
├── media/
└── sheets/
    ├── Summary.md
    └── Details.md
```

`metadata/` is created only when at least one sheet has non-empty metadata.

Managed export cleanup removes prior generated files/folders:

- `manifest.json`
- `index.md`
- legacy `workbook.md`
- `sheets/`
- `metadata/`
- `media/`

Unrelated files in the output directory are preserved.

## Manifest

Each bundle has `manifest.json`:

```json
{
  "source": "workbook.xlsx",
  "type": "xlsx",
  "markdown_mode": "combined",
  "sheets": [
    {
      "name": "Summary",
      "sheet_file": "index.md",
      "sheet_anchor": "sheet1"
    }
  ]
}
```

For split-sheet mode, `sheet_file` points to `sheets/<safe-name>.md` and `sheet_anchor` is omitted.

Unsafe sheet-name characters are replaced in generated file stems, Windows reserved basenames are suffixed with `_`, and duplicate sanitized stems are disambiguated with `-2`, `-3`, and so on.

`metadata_file` is optional and appears only for sheets with non-empty metadata:

```json
{
  "name": "Metadata",
  "sheet_file": "index.md",
  "sheet_anchor": "sheet1",
  "metadata_file": "metadata/Metadata.json"
}
```

During import, `sheet_file`, optional `metadata_file`, metadata image `file` values, and Markdown image `src` values are resolved inside the bundle. Absolute paths and relative paths that escape the bundle directory are rejected.

## Markdown Tables

Each sheet renders as a spreadsheet-style Markdown table:

```md
|  | A | B | C |
| --- | --- | --- | --- |
| 1 | value |  |  |
| 3-34 | abc | abc | abc |
```

Rules:

- The first column is the row label.
- Headers use Excel-style column names.
- Consecutive identical rendered rows are compacted into row ranges like `3-34`.
- Consecutive identical rendered columns are compacted into column ranges like `B-K`.
- Import expands compacted row and column ranges.
- Cell pipes are escaped as `\|`.
- Literal Markdown style markers in cell text are escaped as `\*` and `\~`.
- Literal HTML-like cell values are HTML-escaped.
- Embedded newlines render as `<br>` and import back to newlines.

Combined `index.md` uses short sheet headings and hidden sheet markers:

```md
## Summary
<!-- markbundle:sheet {"anchor":"sheet1","name":"Summary"} -->

|  | A | B |
| --- | --- | --- |
| 1 | Task | Status |
```

The hidden marker is the source of truth for parsing sheet sections during import.

## Text Styles

Whole-cell font styles render as Markdown markers:

| XLSX style | Markdown |
| --- | --- |
| Bold | `**value**` |
| Italic | `*value*` |
| Strikethrough | `~~value~~` |
| Bold + italic + strikethrough | `~~***value***~~` |

Import restores these markers to `cell.font.bold`, `cell.font.italic`, and `cell.font.strike`.

Rich text runs inside a single cell are not represented yet. This phase preserves formatting that applies to the whole cell.

## Hyperlinks

Normal hyperlinks render as Markdown links:

```md
[Example](https://example.com)
[Go to A1](#sheet1-cell-a1)
```

Internal workbook links render to generated sheet/cell anchors. Target cells include hidden anchors when needed:

```html
<a id="sheet1-cell-a1"></a>Target
```

Import restores ordinary hyperlink targets and internal locations from Markdown. Metadata is written only for hyperlink cases Markdown cannot fully express, such as:

- tooltips
- blank hyperlink-only cells
- display/cell-value mismatches
- unrepresentable targets or locations

When a Markdown link label contains style markers, the markers are used only for the cell font, not for the hyperlink display attribute. For example:

```md
[**IN-003 ゾーン / エリア {Zone / Area}**](#sheet8-cell-a4)
```

imports as:

- cell value: `IN-003 ゾーン / エリア {Zone / Area}`
- hyperlink display: `IN-003 ゾーン / エリア {Zone / Area}`
- cell font bold: `true`

This matters for Google Drive import, which may convert XLSX hyperlink display attributes to `HYPERLINK()` formulas.

## Images

Images are extracted from worksheet drawings and relationships. Export writes images under `media/`, disambiguating reused basenames with suffixes such as `-2`.

Basic image anchors and display extents are represented directly in Markdown:

```html
<img src="media/image1.png" alt="image1.png anchored at B2" width="480" data-cx="1143000" data-cy="571500" data-anchor-type="oneCellAnchor">
```

The table cell containing the `<img>` tag is the image anchor cell. `data-cx` and `data-cy` preserve OOXML EMU extents without a JSON sidecar for ordinary images.

Path behavior:

- combined `index.md`: `media/image1.png`
- split `sheets/*.md`: `../media/image1.png`

Import converts EMUs to pixels using `9525` EMUs per pixel and re-embeds images at the Markdown table cell containing the image tag.

## Comments

Standard comments render inline in Markdown and do not require metadata:

```html
<sub>💬 Tam: remember this</sub>
```

Comment values are escaped so authors/text containing HTML, pipes, or newlines do not corrupt the Markdown table. Import restores standard Excel comments from these inline tags.

Google Sheets-style comment wrappers are cleaned when the recognizable standard-comment text has this shape:

```text
======
ID#<comment-id>
<author>    (<timestamp>)
<body>
```

The cleaned comment may keep metadata fields such as `id`, `created_at`, and `source` when those fields cannot be represented directly in Markdown.

## Threaded Comments

Threaded comments are read from XLSX OOXML parts:

- `xl/persons/person.xml`
- `xl/threadedComments/threadedComment*.xml`
- worksheet relationships ending in `/threadedComment`

Threaded comment metadata includes:

- `cell`
- `text`
- `author`
- `id`
- `person_id`
- `done`
- `status`
- `created_at`

Resolved threaded comments render with `[resolved]` and include `person_id` to avoid duplicate-name ambiguity:

```html
<sub>💬 Resolved User ({person-resolved}) [resolved]: Resolved text</sub>
```

Open threaded comments omit the resolved marker:

```html
<sub>💬 Open User ({person-open}): Open text</sub>
```

On import, threaded comment entries are restored as standard Excel comments using the exported `author` and `text`. The importer does not recreate `xl/threadedComments/*`, `xl/persons/person.xml`, or related threaded-comment OOXML relationships.

Legacy Excel compatibility wrapper text is stripped only when it contains the exact known warning string:

```text
Your version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel.
```

## Formulas

Formula cells are exported to per-sheet metadata so Markdown remains readable while import can restore workbook behavior:

```json
{
  "formulas": [
    {
      "cell": "D2",
      "formula": "=SUM(B2:C2)",
      "value": "5",
      "value_type": "n"
    }
  ]
}
```

`value_type` records the cached formula result type from the display workbook when available, using OpenPyXL data type codes such as:

- `n` for numbers
- `s` or `str` for strings
- `b` for booleans
- `e` for errors

Markdown displays the cached/evaluated value. Import reapplies the formula string and patches cached values into the XLSX package so rebuilt workbooks remain readable before spreadsheet recalculation.

When a formula is Excel `HYPERLINK()` and its friendly-name string contains Markdown text-style markers from the visible Markdown cell, import removes those markers from the formula string and cached value, then applies the style through the cell font:

```excel
=HYPERLINK("#gid=...&range=A5","**IN-004**")
```

rebuilds as:

```excel
=HYPERLINK("#gid=...&range=A5","IN-004")
```

with the cell bold flag enabled.

## Dimensions

Each optional sheet metadata file may include a `dimensions` object:

```json
{
  "dimensions": {
    "defaults": {
      "default_row_height": 15.0,
      "default_column_width": 8.43
    },
    "columns": [
      {
        "column": "A",
        "width": 24.0
      },
      {
        "column": "D",
        "width": 10.0,
        "hidden": true
      }
    ],
    "rows": [
      {
        "row": "2-37",
        "height": 28.5
      },
      {
        "row": 40,
        "hidden": true
      }
    ]
  }
}
```

Export behavior:

- Records `default_row_height` when present or when a repeated non-hidden row height is the effective default.
- Records `default_column_width` when present.
- Records column width or hidden state only when meaningful.
- Records row height or hidden state only when meaningful.
- Omits row heights equal to the exported default row height.
- Compacts adjacent row entries with identical custom dimensions into row ranges.
- Does not create row metadata merely because a row contains values.

Import behavior:

- Applies default row height and default column width.
- Applies custom column widths and hidden state.
- Expands row ranges such as `"2-37"`.
- Applies custom row heights and hidden state.
- Leaves row heights unset when no `height` exists, allowing spreadsheet apps to use default/auto behavior.

Metadata files and empty metadata sections are omitted when only default/empty metadata would be written.

## Metadata Policy

Per-sheet metadata is optional. Empty sections are omitted.

Typical metadata keys:

- `formulas`
- `dimensions`
- `comments` for threaded or special comments
- `hyperlinks` for tooltip/blank/unrepresentable hyperlink cases
- `images` only for future image cases not representable by Markdown image tags

The exporter uses complete in-memory metadata to render Markdown, then writes only the compact metadata needed for import.

## Test Fixtures

Fixture pairs live under `tests/data/xlsx/`:

```text
tests/data/xlsx/basic/
tests/data/xlsx/comments/
tests/data/xlsx/images/
tests/data/xlsx/metadata/
tests/data/xlsx/threaded-comments/
```

The fixture builder is:

```bash
uv run tests/fixtures/build_xlsx_fixtures.py
```

It regenerates all fixture XLSX files and their golden `.markbundle` outputs.

## Test Strategy

The main tests live in `tests/test_xlsx_cli.py`.

Golden export tests:

```text
source.xlsx --export--> actual.markbundle
actual.markbundle == expected committed markbundle
```

Golden import tests:

```text
expected.markbundle --import--> rebuilt.xlsx
rebuilt workbook values == source workbook values
```

XLSX files are not compared byte-for-byte because `.xlsx` files are ZIP packages and can differ in package metadata/order while remaining semantically equivalent.

Focused tests cover:

- safe sheet filenames
- Markdown escaping
- whole-cell text styles
- hyperlink display normalization
- workbook close handling
- row and column compaction
- display marker stripping
- comments, images, formulas, dimensions
- path resolution and path escape rejection
- invalid manifests
- overwrite prompts and `--force`
- stale managed output cleanup

## Verification

Run before completing XLSX bundle changes:

```bash
uv run pytest tests/test_xlsx_cli.py -q
uv run pytest -q
git diff --check
```

Expected:

- all tests pass
- `git diff --check` has no output
- docs avoid project-private workbook names, temporary markers, and stale implementation notes
