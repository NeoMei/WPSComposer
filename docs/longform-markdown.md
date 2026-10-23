# Long-form Markdown and M5 quality lifecycle

WPSComposer uses the protocol-v2 long-form engine by default for public
DOCX/PDF generation. PPTX and XLSX continue to use their existing renderers.
This guide describes the accepted Markdown, native-object behavior, quality
gate, and failure boundaries that are currently implemented.

## Public routing and runtime budget

Normal callers use the unchanged public entry point:

```python
from skills.WPSComposer import generate

path = generate(
    "report.md",
    format="pdf",
    preset="academic",
    timeout=600,
    overwrite=False,
)
```

DOCX/PDF default to `layout_engine: longform`. The deprecated old Writer path
is available only when the source explicitly declares:

```yaml
---
layout_engine: legacy
---
```

There is no automatic fallback to legacy. One absolute timeout covers native
generation, internal PDF export, analysis, optional relayout, optional notice
patch, validation, publication, and cleanup. The default is 600 seconds. The
closed maximum is two full native generations, one notice-only patch, and three
PDF exports. Only the requested public artifact is returned.

Core quality dependencies are `Pillow>=10`, `pypdf>=4`, and
`pdfplumber>=0.11`. They are checked before WPS starts. Windows generation also
requires `pywin32`; macOS requires WPS Office, Node.js 20+, and the installed
locked JSAPI runtime.

## Frontmatter

Common long-form controls include:

```yaml
---
title: 项目技术报告
author: WPSComposer
design: academic
typography_profile: formal
toc: true
title_page: true
heading_numbering: decimal
caption_numbering: auto
figure_index: true
table_index: true
bibliography_include_uncited: false
layout_engine: longform
---
```

`heading_numbering` accepts the controlled schemes supported by the selected
policy. `caption_numbering` accepts `auto`, `global`, or `chapter`. Under
`auto`, objects before the first numbered H1 are global; later objects use the
chapter sequence, and an unnumbered H1 does not reset it.

## Typography, page geometry, and inline text

M5 accepts frontmatter `typography_profile: formal|compact-explainer`.
Omission selects `formal`; invalid values emit a configuration notice and use
the default. Formal preserves the existing FangSong 12 pt body, 1.5 multiple
spacing, 24 pt first-line indent, 22 pt Title and per-level heading styles.
`compact-explainer` explicitly selects Songti 10.5 pt body, 1.6 multiple spacing,
zero first-line indent, and 2.25 pt before/after spacing. Title is 16 pt centered;
H1 is 13.5 pt with 15/7.5 pt before/after, H2 is 11.5 pt with 12/4.5 pt,
and H3–H6 are 11.5 pt with 10/8/6/4 pt before and 4.5 pt after. Compact
headings are bold and left aligned; Latin remains Times New Roman.
See [compact profile and example](../skills/WPSComposer/references/compact-chinese-explainer.md).

Both profiles explicitly request portrait A4 (595.28 × 841.89 pt), with
25.4 mm top/bottom, 30 mm left and 25 mm right margins. Wide-object sections
switch to landscape and restore portrait. `preset` mainly controls default
table styling; it does not choose the typography profile. No content rewriting
is performed, and existing native numbering/TOC/section policies remain intact.

Body, list and heading spans preserve bold, italic, strike, inline code and
Markdown hyperlinks, including paragraphs containing references/citations.
`<small>Source note</small>` is the bounded source-note role: 10 pt, #555555,
normal weight, with unspecified values inherited from the paragraph style.
The source-note role styles literal text; reference/citation field runs inside
`<small>` retain their field semantics and default field formatting. Ordinary
rich lists are supported by Word; structured reference/citation lists are
explicitly rejected by the current Word backend.
Markup is excluded from visible heading/TOC text. Arbitrary HTML/CSS and
per-run CSS size/color declarations are not public Markdown inputs. Unsupported
semantics are rejected explicitly rather than silently flattened.

Native styles carry scalar `lineSpacing` separately from explicit
`lineSpacingRule="multiple"`; 1.5/1.6 are multipliers, not fixed point sizes.
Check effective saved run/paragraph styles and every page of native PDF output;
offline plans do not prove native host acceptance or release publication.

## Figures and tables

```markdown
:::figure {#fig:architecture caption="总体架构" width="full" kind="diagram"}
![总体架构](media/architecture.svg)
:::

:::table {#tab:metrics caption="关键指标" style="three-line" repeat_header=true}
| 指标 | 2025 | 2026 |
|---|---:|---:|
| 时延 | 80 ms | 60 ms |
:::
```

Figure attributes include `#id`, `caption`, `width="auto|column|full|Npt"`,
`orientation="portrait|landscape"`, `kind`, `layout="stack|columns"`, and
`columns=2`. Accepted local media are decoded PNG, JPEG, TIFF, BMP, GIF, and
restricted static SVG. Remote resources, WebP, active SVG, corrupt or oversized
media are rejected before native execution.

Table attributes include `#id`, `caption`, `style="three-line|grid"`,
`orientation`, `merges="A2:A3;B2:C2"`, and `repeat_header`. Merge declarations
are all-or-nothing. Invalid merges preserve the complete grid and emit a local
controlled notice. Landscape tables use an explicit landscape section and the
following section returns to portrait.

## Formulas, references, citations, and bibliography

```markdown
:::equation {#eq:energy fallback_image="media/energy.png"}
E = mc^2
:::

参见 {{ref:fig:architecture}}、公式 {{ref:eq:energy}} 和 {{cite:engine}}。

:::bibliography
[engine] WPSComposer. Long-form quality lifecycle.
:::
```

The formula grammar is a bounded restricted-LaTeX subset. It supports Unicode
variables, scripts, fractions, roots, sums/products/integrals, scalable
delimiters, common Greek/operators/relations, matrices, and cases. It rejects
unknown commands, packages, file/URL/shell access, malformed groups, more than
10,000 Unicode code points, or more than 64 brace levels.

`{{ref:id}}` creates a native reference to a controlled bookmark.
`{{cite:id}}` creates deterministic numeric citations in first-visible order.
`:::bibliography` declares `[id] text` entries; the legacy name
`:::references` remains accepted. Figure, table, and formula visible numbers
use controlled native sequences and can be refreshed after edits.

## Pagination coordinates and deterministic quality checks

Native executors return a pagination map keyed by stable node IDs. PDF page
geometry is normalized into a top-left point coordinate system:

```text
[x0, y0, x1, y1] where 0 <= x0 <= x1 <= page width
                         0 <= y0 <= y1 <= page height
```

Page rotation and CropBox/MediaBox offsets are normalized before analysis.
WPS vendor sentinel coordinates are omitted rather than treated as real
bounds. Node identity comes only from the native pagination map; extracted PDF
text is never guessed back into a Markdown node.

The closed checks cover unexpected blank pages, body overflow, headers/footers
and page-number sequence, orphan headings, caption separation, image fit/DPI,
table fit/header/split behavior, TOC density and spacing, field failures,
bibliography spacing, and final-page utilization. Warning/info or medium/low
confidence findings never mutate content. Only allowlisted high-confidence
findings may trigger the one relayout pass.

## Visible degradation and fatal failures

Missing optional content is not an error: if the source contains no image or
formula, normal layout continues without a notice. When an optional object was
requested but its allowlisted native insertion fails, the engine preserves a
readable result and marks the corresponding position. Examples include
`FORMULA_FALLBACK_IMAGE_UNAVAILABLE`, `FORMULA_MALFORMED`, a missing reference,
or a table merge degradation. A notice never silently replaces unrelated body
content.

Fatal boundaries stop immediately and publish no partial result. They include
`ENGINE_LOST`, engine acquisition failure, protocol or capability mismatch,
unknown native exceptions, rollback failure, required field/index/repagination
failure, staging/hash/cleanup failure, save or export failure, validation or
publication failure, and failure of the terminal readable fallback itself.

## Resource privacy

Private source paths, normalized payload bytes/base64, source and payload hashes,
private staging locators, bookmark maps, field values/hashes, and exception
representations do not enter public plans, evidence reports, or document
notices. Each executor copies resources to a private per-generation staging
area and attempts cleanup on every exit. Cleanup failure is fatal.

## Platform and release status

The macOS path is verified on WPS 12.1.26055 with real generation, PDF export,
reopen/refresh, relayout, notice patching, and a 63-page performance fixture.
On that build, professional formula BuildUp is a structural no-op for the
supported families, so the postcondition correctly uses the marked image/source
ladder instead of claiming native success.

cross-platform acceptance: COMPLETED on 2026-08-24. Windows WPS Office
12.1.0.28043 passed the final clean-checkout post-acceptance M5 COM/UI,
Unicode-code-block, and performance gate three consecutive times; the shared
fixes were already rechecked through three consecutive macOS M5 runs. 0.8.0
released on 2026-08-24 with this long-form route enabled by default for
DOCX/PDF.
