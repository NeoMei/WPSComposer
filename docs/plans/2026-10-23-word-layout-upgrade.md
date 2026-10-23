# Word layout upgrade

User-approved scope: turn the investigated Word layout method into actual WPSComposer engine capability and activate it locally after native macOS WPS acceptance. Preserve formal documents by default. No customer content in distributable fixtures or skill documentation.

## Layout contract

- `typography_profile` front matter: `formal` (default) or `compact-explainer` (explicit opt-in); invalid values produce the existing configuration notice/fallback behavior.
- Formal output keeps current fonts, body 12 pt/1.5 spacing/24 pt indent, Title 22 pt, heading sizes/spacing/alignment, native numbering and section policies.
- Compact profile: 宋体 body/headings; body 10.5 pt, 1.6 spacing, no first-line indent, before/after 2.25 pt; Title 16 pt centered; Heading 1 13.5 pt bold left before15/after7.5; Heading 2 11.5 pt bold left before12/after4.5; deeper headings restrained at 11.5 pt with progressively smaller before spacing. Same existing page margins and numbering selection. No automatic content rewriting.
- All M5 plans explicitly request portrait A4 (595.28 x 841.89 pt); wide-object sections still switch landscape then restore portrait.
- Preserve existing body/list inline emphasis, code, strike and hyperlinks; preserve emphasis with references/citations. Add explicit `<small>来源文字</small>` inline role (10 pt, #555555, normal weight) for body/list/headings. No arbitrary HTML/CSS. Heading visible text and its native numbering remain semantic; markup never enters TOC text. Absent format values inherit the paragraph style.
- Closed native plan schema, actual native text ranges, no direct OOXML authoring. Keep current reference/citation descriptor invariants. Reject unsupported semantics explicitly instead of silent flattening.

## Tasks

1. Typography profile and explicit paper: config/policy/plan, all native backends, meaningful regression tests and existing snapshots. Test first. Preserve formal defaults.
2. Inline formatting end to end: parser/model, heading prefix-safe span normalization, plan/schema, Windows WPS/Word, macOS WPS/Word native helpers. Test first, including no style leakage, emoji offsets, mixed fields and numbering.
3. Documentation and delivery: update current limitations to accurate implemented API, examples and release notes. Full portable suite. Public-API synthetic formal and compact DOCX/PDF generation on real macOS WPS, reopen/conversion, effective XML format/content check and every-page visual review. Bind evidence to candidate code/addin identity, then switch local skill entrypoints to a complete runtime installation with rollback receipt.

Native Windows and native Word acceptance remain unclaimed without those applications. Portable backend tests are separate evidence. Original user sample remains untouched. No remote release requested.

## Preflight interfaces and order

| Pair | Shared files/interfaces | Ordering |
|---|---|---|
| 1/2 | plan.py, semantic.py, windows_executor.py, macos_script.py, writer-longform-v2.js, manifest | sequential implementation and task review; no concurrent edits |
| 1/3 | profile input, defaults, real paper geometry | docs after implemented behavior; independent fixture preparation may run earlier |
| 2/3 | inline input, closed run schema, saved DOCX ranges | docs and native acceptance after integration |

Baseline: HEAD 369f56e42cc3a911a70caf7cbe1da2fdf3586048; 2883 passed / 13 skipped after attaching pinned node_modules. Existing docs-only skill changes copied into candidate, retained for task 3.

## Completed acceptance and authorized publication (2026-10-23)

The original scope above is historical. The user subsequently requested native
Windows validation and publication. Candidate `55058675` completed Windows WPS
and Microsoft Word generation, save/close/reopen, native heading insertion and
deletion, and 18-page visual review. Windows tests: 2937 passed / 47 skipped;
Mac tests: 2943 passed / 13 skipped. Mac native generation, conversion and the
installed skill entrypoints were also verified. Windows GUI clicks remain
unperformed; typography and pagination observations are documented separately.
Release `0.10.0` publishes the accepted runtime with synchronized version
metadata; see [the release notes](../releases/0.10.0.md) for the public acceptance
scope, limitations and installation instructions.
