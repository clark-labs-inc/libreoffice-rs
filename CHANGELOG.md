# Changelog

## 0.9.0 - Complex-script RTL/BiDi PDF shaping and PPTX layout fidelity

- Add pure-Rust HarfBuzz OpenType/AAT text shaping (`harfrust`) and UAX #9
  Unicode BiDi visual reordering (`unicode-bidi`) to `lo_core`'s PDF canvas so
  Arabic, Pashto, Persian, Urdu, Hebrew, Indic, and mixed RTL/LTR text render
  with proper contextual joining, ligatures, mark offsets, and visual-to-logical
  `ToUnicode` extraction across all `libreoffice-pure` PDF exports.
- Prioritize complex-script fonts carrying `GSUB`/`morx` shaping tables and
  allow multi-codepoint GID sharing in `lo_core` font subsetting; fix faux-bold
  Unicode text stroke color so colored bold headings no longer outline in black.
- Add real shaped/AFM text-width measurement (`measure_pdf_text_width`) and
  horizontal text alignment (`PdfPage::text_aligned_rgb` + `PdfTextAlign`) plus
  `PdfPage::ellipse_fill_rgb`.
- Improve PPTX import and Impress PDF/raster rendering:
  - Honor `<p:sldIdLst>` slide ordering for arbitrary XML relationship namespace
    prefixes (`r:id`, `ns1:id`, etc.).
  - Import `<p:cxnSp>` connectors with `flipH`/`flipV` orientation and render
    lines without distorting zero-width/zero-height axes.
  - Preserve shape geometry (`TextBoxShape::Ellipse`), optional strokes,
    `<a:bodyPr>` insets and vertical anchoring (`Top`/`Middle`/`Bottom`),
    paragraph alignment/RTL direction/spacing, and dominant text-run styling so
    bullet prefixes do not hijack textbox color/font size.
  - Wrap and align Impress textboxes with real shaped font metrics and remove
    synthetic wireframe borders on borderless textboxes in raster output.

## 0.5.9 - Fallible PDF export for uncovered Unicode glyphs

- Route `lo_impress::save_as(..., "pdf")` (including `pptx_to_pdf_bytes` and
  `odp_to_pdf_bytes`) through a new fallible `lo_impress::try_to_pdf` using
  `PdfDocument::try_finish()` instead of panicking in `PdfDocument::finish()`
  when a slide contains codepoints no installed font covers (fixes #4).
- Add matching fallible `try_to_pdf` helpers and wire `save_as(..., "pdf")` to
  `try_write_text_pdf` across `lo_calc`, `lo_draw`, `lo_math`, and `lo_base` so
  no conversion entry point panics on uncovered Unicode glyphs.
- Document `LIBREOFFICE_PURE_UNICODE_FONT` in the root and crate READMEs.
- Add end-to-end regression tests verifying `Err(LoError::Unsupported(_))`
  propagation for uncovered private-use codepoints (`U+F0E0`) across PPTX,
  DOCX, XLSX, Draw, Math, and Base PDF conversions.

## 0.5.8 - Mixed-script PDF font fallback

- Embed multiple subsetted fonts when one installed font cannot cover every
  character in a PDF, preserving mixed CJK and symbol text such as `中文 ☐`.
- Allow `LIBREOFFICE_PURE_UNICODE_FONT` to contain a platform path list for
  deterministic multi-font selection.
- Add licensed Noto Sans Symbols 2 coverage alongside the Noto Sans SC
  regression fixture and verify both fonts' ToUnicode text extraction.

## 0.5.7 - Searchable Unicode PDF text

- Preserve Chinese and other non-WinAnsi text in PDF exports with a subsetted,
  embedded system font instead of replacing unsupported characters with `?`.
- Emit Identity-H CID fonts and ToUnicode maps so generated text remains
  searchable, selectable, and extractable.
- Fail Markdown conversion when no installed font covers the required Unicode
  characters; install Noto Sans CJK or set `LIBREOFFICE_PURE_UNICODE_FONT` to
  select a specific font file.
- Use full-em CJK layout metrics so Chinese text wraps at the rendered width.
- Add a licensed Noto Sans SC regression subset and end-to-end Chinese PDF
  extraction coverage.

## 0.5.6 - DOCX drawing and media import

- Import DrawingML and legacy VML image relationships from DOCX paragraphs
  and tables into Writer image blocks instead of silently dropping them.
- Preserve embedded image bytes, MIME types, OOXML extents, filenames, and
  normalized alternative text through DOCX-to-PDF conversion.
- Ignore trailing empty DOCX paragraphs that would otherwise create a blank
  final PDF page after image-heavy content.
- Add an end-to-end DOCX-to-PDF regression proving paragraph and table images
  are embedded in the generated PDF.

## 0.5.5 - Polished Markdown PDF layout

- Added content-aware table column widths, roomier cells, repeated headers,
  zebra striping, and clean contiguous borders for readable multi-page tables.
- Kept headings with their following content, improved document spacing, and
  wrapped long URLs and other unbroken tokens inside the page bounds.
- Preserved dollar-denominated funding amounts as text instead of treating
  paired currency markers as inline math.
- Corrected code-block background painting so later lines do not obscure text.
- Raised the workspace MSRV to Rust 1.88 to match the current `image` 0.25.10
  dependency floor.

## 0.5.4 - Bounded raster memory and reliable batch conversion

- Reject raster requests above 300 DPI before parsing a DOCX/PPTX or allocating
  page buffers, preventing untrusted CLI/API arguments from requesting
  multi-gigabyte images.
- Fixed `convert --outdir` so an exact two-input batch is treated as two input
  documents instead of being rejected as an ambiguous input/output pair.

## 0.5.2 - Coherent workspace dependency floor

- Raised every internal `lo_*` dependency requirement to 0.5.2 so existing consumer lockfiles cannot retain the 0.5.0 WebP dependency graph.

## 0.5.1 - Restore the supported Rust version floor

- Pinned the pure-Rust WebP dependency to `image` 0.25.5, retaining the rich Markdown feature set while supporting Rust 1.82 builders.
- Declared Rust 1.82 as the workspace MSRV so future dependency drift is caught during package resolution.

## 0.5.0 - Rich Markdown PDF and tagged accessibility

- Added the asset-aware `markdown_to_pdf_bytes` API and `markdown-to-pdf` CLI command for polished Markdown artifact export.
- Added inline HTML/CSS styling, inline and display math, Mermaid flowcharts, local SVG/WebP/PNG/JPEG assets, and clickable hyperlinks.
- Added native vector rendering for SVG, Mermaid, and display formulas so diagrams and equations remain sharp at any zoom level.
- Added tagged-PDF structure trees, semantic headings/lists/tables, figure alt text, document language metadata, and artifact tagging for decorative content.
- Added end-to-end structural, accessibility, image, link, parser, pagination, and visual regression coverage.
- Changed `lo_core::writer::Inline` by adding the `Styled` variant; this intentional public API expansion requires a minor-version bump before 1.0.

## 0.4.10 - Writer vertical rhythm correction

- Treated the vertical layout cursor as a block boundary rather than a text baseline, preventing headings from intruding into preceding table borders.
- Aligned list-marker baselines with their item text after the block-boundary correction.
- Re-rendered and visually inspected the full two-page dossier regression on every page.

## 0.4.9 - Writer PDF layout correctness

- Removed the synthetic `document` heading from Markdown, HTML, and text PDF conversion.
- Switched Writer PDF layout to exact Base-14 font metrics so mixed bold, italic, link, and plain runs keep correct spacing.
- Added WinAnsi PDF encoding for Western accented text and typographic punctuation instead of silently dropping glyphs.
- Kept short paragraphs and lists together across page boundaries to prevent stranded continuation lines and orphaned list items.
- Added a dossier-style visual regression fixture and end-to-end PDF assertions.

## 0.4.8 — Citation authorship metadata

- Added machine-readable citation metadata naming Stanislav Kirdey, Clark Labs Inc.
- Updated crates.io author metadata across the workspace.
- Version bump to 0.4.8 for crates.io publish.

## 0.4.7 — README overhaul: crates.io badges, CLI quick-start, reduced verbosity

- Added crates.io / docs.rs badges and links to both root and crate READMEs
- New "Quick start" section showing `cargo install` and common CLI workflows
- Significantly reduced README verbosity (366 → ~140 lines): collapsed
  per-feature accuracy, microbenchmarks, multilingual, and test-suite
  sections into concise summaries; moved crate layout into a `<details>` block
- Condensed FAQ to three essential entries
- Version bump to 0.4.7 for crates.io publish

## 0.4.6 — Full N×M speed matrix vs real LibreOffice

A new `tests/matrix_speed_comparison.py` runs every supported
`(from → to)` format pair through **both** libreoffice-rs and real
LibreOffice on the same inputs, records wall-clock time, and writes
`benchmark_evidence/matrix_speed_comparison.{tsv,md}`.

Latest run (LibreOffice 26.2.2.2 as reference, Apple Silicon, sequential
invocations after one warm-up):

- **111 format pairs** measured, libreoffice-rs **111 / 111 OK**
- LibreOffice CLI **63 / 76 OK** on the pairs it attempts; **35 pairs**
  use formats `soffice --convert-to` cannot produce or accept at all
  (Markdown / LaTeX / MathML inputs, Markdown / MathML / ODF-Math / ODB
  outputs), and on **13 more pairs** the CLI tries and errors out
  (Writer/Calc `svg` output, `html→docx`, `pdf→{txt,odt,docx}`) while
  libreoffice-rs completes them.
- **Head-to-head (n=63)**: libreoffice-rs **14 ms** vs LibreOffice
  **816 ms**, mean speedup **115.8×**, range **9.9×–187×**.
- Per family: writer **122× / 27 pairs**, calc **111× / 20 pairs**,
  impress **95× / 10 pairs**, draw **139× / 6 pairs**.

The new benchmark block in the root `README.md` documents the per-family
breakdown, representative rows (real fixtures + synthetic), and the
10–80× / 100–180× bands (realistic vs small inputs — LibreOffice's
~700 ms process startup dominates small-doc comparisons).

No library changes; this release is a docs + benchmark-script update.

## 0.4.5 — Full evidence benchmark + `math → odf` convert router

### `math → odf` via the generic convert router

`libreoffice_pure::math_convert_bytes` now special-cases `to == "odf"` and
routes through a new `lo_odf::save_formula_document_bytes` (which shares
its layout with `save_formula_document` via a new
`package_document_bytes` helper in `lo_odf::common`). Previously
`convert --to odf` on a math input returned
`Unsupported("math format not supported: odf")` because `lo_math::save_as`
deliberately only handles `mathml` / `svg` / `pdf` — ODF formula packaging
lives in `lo_odf` to keep the dependency arrow pointing one way. The new
router closes the loop so the generic `convert` CLI, `convert_bytes`, and
`convert_bytes_auto` can all land a formula straight into an ODF archive
that real LibreOffice loads as a Math document.

Three new tests in `crates/libreoffice-rs/tests/math_convert.rs` cover
`latex → odf`, `mathml → odf`, and `odf → odf` round-trips. `cargo test
--workspace` reports **116 passed / 0 failed** (up from 113).

### Full Evidence Benchmark (`tests/full_evidence_benchmark.sh`)

A new end-to-end script exercises every supported feature, saves every
produced file to `benchmark_evidence/` for manual inspection, and scores
output against real LibreOffice.

- **Conversion matrix**: 193 attempts across Writer / Calc / Impress /
  Draw / Math / Base, covering every supported `(from, to)` pair per
  family. Result: **193 / 193 pass** after the `math → odf` fix (was
  190 / 193).
- **Pipeline commands**: `docx-to-{pdf,md,pngs,jpegs}`,
  `pptx-to-{pdf,md,pngs,jpegs}`, `xlsx-{recalc,recalc-check,to-md}`,
  `accept-changes`, `doc-to-docx`, `--headless --convert-to`,
  `office-demo`, `desktop-demo`, `package inspect`, formula `eval`,
  SQL `query`.
- **Real-world corpus**: US Census Bureau XLSX (state + county
  population 2020-2023), US CDC COVID-19 Deaths CSV (25 MB),
  python-openxml / PHPWord / PHPSpreadsheet / python-pptx / Calibre
  fixtures. Tracked-changes DOCX synthesized via Python zipfile
  (mirrors the unit-test fixtures) because no reliable public sample
  exists. Legacy `.doc` generated via `soffice --convert-to doc` so
  the round-trip test uses a real Word 97-2003 binary container.
- **Quality vs real LibreOffice**: DOCX PDF text Jaccard mean 99.0%
  (5 / 7 fixtures at 100 %), XLSX CSV mean 100 % across all real
  corpus files, PPTX text Jaccard varies from 42-100 % (charts are
  rendered differently).
- `.gitignore` now excludes `/benchmark_evidence` so the ~560 MB of
  outputs never land in git.

BLS XLSX endpoints return HTTP 403 (Akamai-blocked) regardless of the
User-Agent, so Census URLs are used for the US government XLSX corpus
and the failure is documented in the run log.

## 0.4.3 — Native PDF input

`lo_core::pdf` now ships a dependency-free PDF reader alongside the existing
writer helpers: `parse_pdf`, `extract_text_from_pdf`, and
`extract_pages_from_pdf` walk the cross-reference, expand object streams,
decode `FlateDecode` / `ASCIIHexDecode` / `ASCII85Decode` / `RunLengthDecode` /
`LZWDecode` filters, traverse the page tree (with inherited resources and
`MediaBox`), and replay content streams (`Tj`/`TJ`/`'`/`"` show operators,
`Td`/`TD`/`Tm`/`T*` text positioning, `cm`/`q`/`Q` graphics state, and `Do`
recursion into Form XObjects). Glyph runs are decoded through embedded
`ToUnicode` CMaps when present (with `bfchar`/`bfrange` plus surrogate-aware
UTF-16BE handling) and fall back to WinAnsi otherwise. A typed `PdfBuilder`
+ `PdfValue`/`PdfStream`/`PdfObjectId` model is also exported for
programmatic PDF construction.

`lo_writer::import` adds `from_pdf_bytes`, mapping each extracted page into
`Block::Paragraph` chunks with explicit `Block::PageBreak` separators, and
`load_bytes` now routes the `pdf` format hint there. The `libreoffice-pure`
top-level crate gains `pdf_to_txt_bytes` / `pdf_to_md_bytes` /
`pdf_to_html_bytes` wrappers, `sniff_format_from_bytes` recognises `%PDF-`
headers, and `family_for_source` routes `pdf` to Writer so generic
`convert_bytes` / `convert_bytes_auto` / `--convert-to` accept PDF input
end-to-end.

The CLI gains three commands — `pdf-to-txt`, `pdf-to-md`, `pdf-to-html` —
plus the existing `convert --to <fmt> input.pdf` path. Five new tests in
`crates/libreoffice-rs/tests/pdf_input.rs` cover the round-trip through
`pdf_to_*_bytes`, `convert_bytes`, `convert_bytes_auto`, and a hex-encoded
ToUnicode CMap, on top of two new unit tests in `lo_core::pdf` for the
parser and the `extract_text_from_pdf` happy path.

## 0.4.2 — README cleanup + Agent Skill bundle

- Trimmed `README.md`: per-version "**New in …**" bullet wall and the
  v0.3.8/v0.3.9 deep-dive sections moved to this `CHANGELOG.md`. Quality
  benchmark table reduced to current numbers only.
- New `skills/libreoffice-rs/SKILL.md` Agent Skill bundle following the
  [agentskills.io](https://agentskills.io/specification) spec, so LLM
  coding agents can drive `libreoffice-pure` for office-document
  conversion, raster rendering, Markdown extraction, and XLSX recalc
  checks.
- Path-dep versions in every crate `Cargo.toml` realigned with the
  workspace version (were stuck at `0.4.0`).

## 0.4.1 — Real PPTX chart rendering

`lo_impress::chart` parses `c:barChart` / `c:lineChart` / `c:areaChart` /
`c:pieChart` / `c:doughnutChart` / `c:scatterChart` / `c:radarChart` /
`c:bubbleChart` / `c:stockChart` (including combo charts) into a structured
`ChartSpec`, then draws axis grids, gridlines, value/category tick labels,
legend swatches, bar/column clusters, line/area polylines, scatter markers,
and pie/doughnut wedges natively into the PDF and PNG/JPEG renderers.
Date-formatted serial axes are skipped so Excel epoch numbers no longer leak
into extracted text. The Markdown extractor also now emits structured
`[chart: type]` blocks with axis titles, categories, and per-series value
lists.

## 0.4.0 — Hardened DOCX tracked-changes + legacy `.doc` reader

- `accept_all_tracked_changes_docx_bytes` now keeps inserted/moved-to content
  (`w:ins`, `w:moveTo`, `w:cellIns`), drops deleted content (`w:del`,
  `w:moveFrom`, deleted rows + cells via `w:cellDel`/`w:cellMerge`), strips
  formatting-history `*Change`/`numberingChange`/`cellMerge` records, removes
  `w:trackRevisions` from `word/settings.xml`, and **preserves live comment
  anchors while pruning unreferenced `<w:comment>` entries from
  `word/comments.xml`**.
- `lo_writer::legacy_doc` now falls back across `0Table`/`1Table`, scans for
  plausible CLX offsets when the canonical FIB location is stale, parses the
  piece table structurally, and normalises common WordPad / Word control
  codes into paragraphs, line breaks, and tabs. Compressed (8-bit) and
  Unicode (16-bit) pieces both round-trip.
- 8 new regression tests in `tests/tracked_changes_full.rs` and
  `lo_writer::legacy_doc::tests` cover insertion/deletion acceptance,
  live-vs-orphan comment pruning, formatting-only change records, deleted
  row/cell removal, move-from/move-to handling, CLX fallback, and
  control-code normalisation.

## 0.3.9 — Quality benchmark closer to 100%

Pushed the head-to-head quality benchmark to **5/7 DOCX files at 100% PDF
Jaccard, all 3 XLSX at 100% CSV + 100% Markdown, 1 of 3 PPTX charts at 100%
PDF Jaccard**, mean PDF Jaccard up from 82.7% → 91.7% and mean Markdown
Jaccard up from 80.4% → 90.9%.

- **DOCX import**: walk `<w:ins>`/`<w:del>`/`<w:moveTo>`/`<w:moveFrom>`/
  `<w:smartTag>`/`<w:customXml>`/`<w:sdt>` recursively. Recurse into nested
  `<w:tbl>` inside `<w:tc>`. Drop `<w:instrText>` field instructions from
  visible text. Parse `word/numbering.xml` and emit numbered-list markers
  (`1.`, `2.`, …) instead of bullets when the list's `numFmt` is `decimal`/
  `lowerRoman`/`lowerLetter`. Sequentially renumber `<w:footnoteReference>`/
  `<w:endnoteReference>` markers in document order. Drop the synthesized
  `dc:title` from rendered output to match `soffice --convert-to pdf`
  behaviour.
- **`lo_writer` PDF text rendering**: merge consecutive same-style runs into
  a single `Tj` operator and serialize tabs as four spaces. Transliterate
  Unicode typographic punctuation to ASCII equivalents in `pdf_escape`.
- **`lo_writer::render_table`**: bounds-check cell rendering when a row has
  fewer cells than the column count.
- **PPTX import**: synthesize "nice" axis tick labels from numeric value
  caches. Detect `<c:formatCode>` date formats and skip generating ticks for
  date axes. Honor chart-level `<c:dLbls><c:showVal>`.
- **`lo_impress` PDF backend**: render every chart token as its own
  positioned `Tj` operator so single-character tokens like axis tick labels
  are picked up as separate words by `pdftotext`.
- **`lo_calc::to_markdown`**: drop the synthesized workbook title and the
  `## SheetN` headers so XLSX Markdown matches LO CSV exactly.

## 0.3.8 — Close every gap surfaced by the v0.3.7 quality benchmark

- **UTF-8 fix in the XML parser** — `decode_entities` walked the input by
  byte rather than by char, mojibake-ing every multi-byte UTF-8 sequence.
  Foundational bug that touched DOCX, XLSX, PPTX, ODT, ODS, ODP, ODG and ODB
  import.
- **PPTX chart text** — `from_pptx_bytes` now walks `<p:graphicFrame>`,
  follows the chart relationship, and harvests every `<c:v>` / `<a:t>`
  string from the chart XML; nested `<p:grpSp>` are also walked recursively.
  Slide tables (`<a:tbl>`) are also extracted.
- **DOCX header / footer / footnote / endnote text** — `from_docx_bytes` now
  follows `word/_rels/document.xml.rels` and pulls plain text out of every
  header / footer / footnotes.xml / endnotes.xml part.
- **Real document titles** — DOCX, XLSX, and PPTX importers now read
  `docProps/core.xml` for the actual `dc:title`.
- **DOCX table layout panic** — `lo_writer::layout::render_table` no longer
  indexes past the end when a row has fewer cells than the table's column
  count.
- **Markdown noise** — `Block::PageBreak` now serializes to `---` instead of
  an HTML `<div class="page-break"></div>`, and single-sheet workbooks no
  longer emit a redundant `## Sheet1` header.

## 0.3.7 — Pure-Rust raster pipeline

- Pure-Rust raster pipeline in `lo_core::raster` (PNG + JPEG encoders, no
  external crates).
- Direct DOCX/PPTX → PNG/JPEG page rendering (`docx_to_png_pages`,
  `docx_to_jpeg_pages`, `pptx_to_png_pages`, `pptx_to_jpeg_pages`).
- Markdown extraction from DOCX/PPTX/XLSX (`docx_to_md_bytes`,
  `pptx_to_md_bytes`, `xlsx_to_md_bytes`).
- New `libreoffice-pure` CLI subcommands: `docx-to-md`, `pptx-to-md`,
  `xlsx-to-md`, `docx-to-pngs`, `docx-to-jpegs`, `pptx-to-pngs`,
  `pptx-to-jpegs`.

## 0.3.6 — Byte-sniffing and richer recalc

- Byte-sniffing (`sniff_format_from_bytes`, `convert_bytes_auto`).
- Workbook-aware XLSX recalc with cross-sheet & whole-row/column
  shared-formula translation.
- JSON recalc reports (`xlsx_recalc_check_json` / `xlsx_recalc_report`).
- Richer Writer PDF layout (colored headings, borders, table grids).
- Impress PDF renderer with slide chrome.
- Expanded `pdf_canvas` (RGB text/lines/rects/ellipses, line widths).
- Tracked-changes acceptance for comments, formatting-only changes, and
  deleted table rows.

## 0.3.5 — `soffice --headless --convert-to`-compatible CLI

- `office-demo`/`desktop-demo` end-to-end commands.
- `soffice --headless --convert-to`-compatible conversion mode.
- Generic `libreoffice_pure::convert_bytes` / `convert_path_bytes` helpers.
