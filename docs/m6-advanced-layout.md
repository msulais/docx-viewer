# M6: Advanced Layout & Fidelity

Milestone 6 adds floating/anchored DrawingML images (`wp:anchor`), multi-column sections, `keepNext` and `widowControl` pagination rules, enhanced UAX #14 line breaking, UAX #9 BiDi/RTL reordering, and embedded ODTTF font de-obfuscation (`fontTable.xml`).

## Modules Added / Updated

- `src/ooxml/media.ts` — Added `parseAnchoredDrawing` for `<wp:anchor>` (`behindDoc`, `positionH`/`positionV` offsets and alignment, `wrapSquare`/`wrapTopAndBottom`/`wrapNone`, and `distT`/`B`/`L`/`R` wrap margins).
- `src/ooxml/fonts.ts` — Added `deobfuscateOdttf` (ECMA-376 Part 2 §14.2.1 reversed-GUID XOR on first 32 bytes) and `loadEmbeddedFonts` parsing `word/fontTable.xml` (`embedRegular`, `embedBold`, `embedItalic`, `embedBoldItalic`).
- `src/layout/linebreak.ts` — Enhanced UAX #14 punctuation rules (keeps opening brackets/quotes LB14, closing/end punctuation LB13, and non-breaking spaces/hyphens attached).
- `src/layout/bidi.ts` — Lightweight UAX #9 BiDi helper (`containsRtlText`, `detectStrongDirection`, `reorderLineFragmentsBidi` implementing L2 visual run reordering).
- `src/layout/paragraph.ts` & `src/layout/paginator.ts`:
  - Square-wrap float exclusion boxes narrowing overlapping lines around left/right floats, plus `topAndBottom` float clearance.
  - Multi-column section layout (`<w:cols w:num="..." w:space="..."/>`) and explicit `<w:br w:type="column"/>` breaks.
  - `keepNext` (keeps headings with the following block) and `widowControl` (prevents 1-line orphans and widows on paragraphs of ≥ 4 lines).
- `src/render/font-loader.ts`, `src/render/canvas.ts`, `src/viewer/hit-test.ts`, `src/viewer/controller.ts` — Loads embedded fonts via native `FontFace` prior to layout, paints `backgroundFloats` behind text and `foregroundFloats` above text, and hit-tests links on floating images.
