# M5: Tables, Headers & Footers

Milestone 5 adds full WordprocessingML table parsing & layout, repeating table headers across pages, section headers/footers, right/center tab stop alignment, and dynamic `PAGE` / `NUMPAGES` fields.

## Modules Added / Updated

- `src/ooxml/styles.ts` — Added `resolveTableStyle(styleId)` (`w:tblBorders`, `w:tblCellMar`, `w:shd` across `basedOn` chains) and exported border/margin/shading XML parsers.
- `src/ooxml/table.ts` — `parseTableElement` & `parseTableWidth` supporting `w:tblGrid`, `w:tblW` / `w:tcW` (`dxa`, `pct`, `auto`), `w:gridSpan`, `w:vMerge` (`restart`/`continue`), `w:tcBorders`, `w:shd`, `w:tcMar`, `w:vAlign`, `w:trHeight`, `w:cantSplit`, `w:tblHeader`, and nested tables.
- `src/ooxml/document.ts` — Loads section `<w:headerReference>` / `<w:footerReference>` (`default`, `first`, `even`, inheriting from previous sections), resolves each header/footer's own `.rels` (so header/footer images & links work), and parses `PAGE` / `NUMPAGES` fields from both `<w:fldSimple>` and complex `<w:fldChar>`/`<w:instrText>` runs.
- `src/layout/table.ts` — `measureTable` & `layoutFlowBlocks` computing column widths, vertical merge spans, cell vertical alignment, border conflict resolution, and paginated row slices.
- `src/layout/paragraph.ts` — Adds `right` and `center` custom tab stop alignment and `PageFieldContext` evaluation.
- `src/layout/paginator.ts` — Paginates table rows across pages (repeating leading `tblHeader` rows) and places headers/footers per page with resolved `pageNumber` / `totalPages`.
- `src/render/canvas.ts` & `src/viewer/hit-test.ts` — 3-pass table rendering (backgrounds → clipped cell contents → borders) + header/footer painting and recursive hyperlink hit-testing inside cells, headers, and footers.
