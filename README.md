# DOCX Template Builder — v0.3

`v0.3` replaces the previous "lines imply table" idea with a geometry/topology stage.

```text
report-spec.yaml
      |
      v
GeometryTopologyAnalyzer
      |
      +-- isolated line(s) ------> separator/band
      +-- box only --------------> framed block
      +-- connected partitions --> grid candidate
      +-- no geometry -----------> semantic/spatial flow
      |
      v
SectionLayoutAnalyzer
      |
      +-- Paragraph
      +-- Include
      +-- FlowWithSeparators
      +-- FramedBlock
      +-- Grid
      +-- FallbackGrid
      |
      v
DOCX + Jinja
```

## Important rule

`LineObject` and `BoxObject` are **never content** and never automatically become table cells.

A table requires topology evidence: anchors in both dimensions, internal partitions and content distributed across multiple regions. A single horizontal rule is classified as a separator/band. A box without partitions is a framed block.

This specifically addresses signature reports where horizontal `LineObject`s are signature lines rather than tables.

## Regression corpus

The supplied `samples/corpus` contains the full set supplied for this migration experiment:
- main report YAML;
- subreport YAML files;
- previous DOCX outputs;
- previous layout plans.

Use it to compare layout decisions across all reports rather than tuning for one report.

## Build

```powershell
dotnet restore
dotnet build -c Release
```

## Single report

```powershell
dotnet run --project .\src\DocxTemplateBuilder.Cli -- `
  build .\samples\policy_315_new_blank_092012.v3.yaml `
  -o .\out\policy.docx `
  --plan .\out\policy.layout.yaml
```

The layout plan now records:
- `geometryRole`;
- confidence;
- X/Y topology anchors;
- evidence;
- decoration object names;
- final layout strategy.

## Current intentional limitations

- conditional suppression is still not available from the extractor;
- vertical decorative lines have no direct Word-flow equivalent and are retained as topology evidence only;
- cross-section grids are not merged yet (e.g. a header grid in one Crystal section and detail rows in the next);
- value-format filters and Crystal Formula Language translation remain separate stages;
- exact margin/spacing calibration still requires comparison with the original rendered report.

The next likely improvement is a cross-section topology pass, because Crystal often defines a table frame/header in one section and repeating detail rows in the following section.


## v0.4 — document-level layout IR

v0.4 adds `CrossSectionAnalyzer` between section analysis and DOCX writing.

Adjacent table candidates are merged only when at least 70% of their horizontal anchors match within tolerance. This allows Crystal layouts where header/frame and detail rows are split across neighboring sections to become one Word table, without merging unrelated bands.

The builder now also avoids creating empty Word HeaderPart/FooterPart. Only effective `PageHeader` / `PageFooter` content creates those package parts.

Diagnostic run:

```powershell
dotnet run --project .\src\DocxTemplateBuilder.Cli -- `
  build report.yaml -o report.docx `
  --plan report.layout.yaml `
  --ir report.document-ir.yaml
```

`document-ir.yaml` is the new stable boundary between Crystal-specific layout inference and the DOCX writer.

## v0.5 — geometry constraints

Crystal geometry is now retained during DOCX rendering, not used only for inference.

- `section.height` -> exact/minimum Word container height.
- `bounds.top` -> vertical offset inside the section.
- `bounds.left` -> paragraph left position.
- `bounds.width` -> right constraint/alignment area for single objects.
- `bounds.height` -> exact/minimum generated grid row height.
- `canGrow=false` -> exact height; `canGrow=true` -> atLeast.

This targets the vertical collapse of Crystal bands and incorrect alignment against the full Word page.


## v0.6 — non-clipping geometry

Content-bearing Crystal heights are now translated to Word minimum heights (`atLeast`), never exact row heights. This preserves source band/object geometry while allowing Word to expand when font metrics or wrapping require more space.

Key rules:
- `section.height` -> minimum band/container height;
- `object.bounds.height` -> minimum generated grid-row height;
- `CanGrow` is retained as source semantics, but is no longer mapped to Word clipping;
- `bounds.top` remains an internal offset within the band;
- geometry-container cell margins are zeroed to avoid consuming source width/height with Word defaults.

This intentionally prioritizes complete visible content over pixel-identical clipping behavior from Crystal Reports.

## v0.8 — logical borderless tables

The layout pass now detects Crystal logical tables that have no LineObject/BoxObject grid. A ReportHeader/GroupHeader row and a following Detail row are promoted to a table when their column count and X geometry align within tolerance. Empty sections between the header and Detail do not break detection. The layout plan records `LogicalTableHeader` / `LogicalTableDetail`, and document IR merges them into one `Table` block. DOCX rendering preserves Crystal section order so the header row remains before the repeating Detail row.

## v0.9 — form-table inference

The cross-section pass now detects long Crystal form layouts made from consecutive Detail sections with a stable label/value split (for example X≈196 / X≈3444), even when each row contains only horizontal LineObjects. These rows are promoted to one borderless Word table. Full-width title sections inside the run are emitted as merged table rows, while multiple Crystal objects on the value side remain inside the same Word cell instead of becoming accidental extra columns.


## v0.10 — table-local coordinates

- Fixed double application of Crystal page-absolute X coordinates inside Word table cells.
- Form-table cell content is now positioned relative to the cell origin (`localX = object.left - cell.left`).
- Small residual local offsets are treated as cell padding instead of paragraph indentation.
- Multiple inline objects inside a value cell retain their relative geometry through cell-local tab stops.
- This specifically addresses two-column form tables such as `Act_of_insured_accident3_top`, while preserving absolute coordinates outside table context.

## v0.11 table topology
Table detection is layered: (1) explicit physical topology from BoxObject + spanning vertical/horizontal LineObject geometry projected across Crystal sections; (2) stable cross-section column bands for borderless form/approval tables; (3) header/detail logical tables; (4) repeated columns inside a section. Physical topology has priority. Horizontal LineObject rules inside a physical table are rendered as Word cell borders; page-absolute X coordinates are converted to cell-local coordinates before indentation/tab-stop generation.

## v0.12 — SpanningPhysicalTable materialization

The DOCX renderer now materializes a Crystal spanning BoxObject + vertical LineObject topology as one physical Word table across all covered Detail sections. Physical anchors come from the Box/vertical lines, FormTableRow/FormTableMergedRow sections covered by the box are consumed into the same `<w:tbl>`, horizontal LineObjects become row borders, full-width heading rows use `gridSpan`, object background fill is promoted to the merged cell, and child X coordinates are cell-local.

## v0.14 — physical table borders

`BoxObject` in `SpanningPhysicalTable` is now treated as a geometry container only. It no longer creates a synthetic outer Word-table frame. Visible row borders are emitted only from explicit horizontal `LineObject`s, and the internal column divider is emitted from the spanning vertical partition. This prevents an enclosing border that is absent from the rendered Crystal document.


## v0.17 — no synthetic outer frame for SpanningPhysicalTable

A defensive finalization pass now removes table-level outer borders and the outer
cell-edge borders of a spanning physical table.  BoxObject remains geometry-only.
Internal borders produced from explicit Crystal LineObject geometry are preserved.


## v0.17 — explicit table segmentation

- Document IR distinguishes `AlignmentTable`, `LogicalTable`, `FormTable`, and `PhysicalTable`.
- Cross-section merge is allowed only inside the same table type; aligned approval blocks can no longer merge with a physical Box/Line table.
- `SpanningPhysicalTable` sections are protected from later form-table promotion.
- `BoxObject` is again the outer border source for its own `PhysicalTable` only.
- Vertical and horizontal `LineObject`s remain internal physical borders.
- Alignment tables remain borderless.

## v0.18 — physical table regions

Physical tables are now segmented in document coordinates rather than by propagating a
`SpanningPhysicalTable` flag through adjacent Detail sections. `BoxObject` creates a stable
`PhysicalRegionId` with absolute top/bottom bounds; only intersecting Detail sections belong to
that region. The IR carries this identity and the DOCX renderer consumes the IR directly instead
of rediscovering table spans.

Border materialization is also geometry-driven: the Box supplies only its declared outer sides,
vertical `LineObject`s are drawn only for rows whose absolute Y interval they cross, and
horizontal `LineObject`s become row boundaries only at their actual absolute Y position.


## v0.19

Fixed terminal border materialization for `PhysicalTable`. Crystal spanning `BoxObject` height may extend beyond the cumulative extracted section heights, so the bottom side of the box is now attached to the last materialized section belonging to the physical region. Internal horizontal borders are still sourced only from real `LineObject` geometry.

## v0.20 — physical table perimeter finalization

Fixed the remaining missing terminal border case for `SpanningPhysicalTable`.
Word cell borders can override/suppress table-level borders, so the source `BoxObject`
perimeter is now applied as a final pass directly to the first/last row and first/last
cells after all physical-table rows have been materialized. In particular, the bottom
side of `Box1` is explicitly written to every cell of the last materialized row.
