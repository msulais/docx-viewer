# M2: OOXML Parser & Style Engine

Milestone 2 parses WordprocessingML (`word/document.xml`, `word/styles.xml`, `word/theme/theme1.xml`, `word/settings.xml`) into a normalized, style-resolved Document Intermediate Representation (IR) in `src/model/` and `src/ooxml/`.

## Canonical Units
All measurements in the IR are normalized to typographic **points (`pt`, 1/72 in)**:
- Twips (`dxa`): `val / 20`
- Half-points (`w:sz`): `val / 2`
- Eighth-points (borders): `val / 8`
- EMUs (DrawingML): `val / 12700`
- Strict OOXML universal measures (`pt`, `in`, `cm`, `mm`, `pc`, `pi`) are parsed automatically.

## Modules

### `src/model/`
- `style.ts` — Resolved paragraph and run styles (`ResolvedParagraphStyle`, `ResolvedRunStyle`, borders, spacing, indentation, tab stops, highlight/shading, list references).
- `document.ts` — `DocxDocument`, `DocumentSection`, `SectionProperties`, `ParagraphBlock`, `InlineNode` (`text` | `tab` | `break`), `HyperlinkTarget`, and `DocxTheme`.

### `src/ooxml/`
- `units.ts` — Unit conversion and attribute parsing helpers (`parseTwipsToPt`, `parseHalfPointsToPt`, `ptToCssPx`).
- `xml-helpers.ts` — Transitional/Strict namespace-agnostic helpers, `CT_OnOff` toggle parsing, `ST_HighlightColor` mapping, and `themeTint` / `themeShade` color resolution.
- `theme.ts` — `parseThemeXml` / `loadDocxTheme` for `a:clrScheme` (`srgbClr`, `sysClr/@lastClr`) and `a:fontScheme` (`majorFont`, `minorFont`).
- `styles.ts` — `StyleRegistry` implementing ECMA-376 §17.7.2 inheritance (`docDefaults` → default style → `basedOn` chain with cycle protection → character style → direct formatting).
- `document.ts` — `parseDocx(input)` handling multi-section `<w:sectPr>` splitting, hyperlinks, tabs, line/page/column breaks, `<w:sdt>` content controls, tracked insertions (`<w:ins>`), and `word/settings.xml` default tab stops.

## Quick Example

```ts
import { parseDocx } from 'docx-viewer'

const doc = await parseDocx(await file.arrayBuffer())
console.log(doc.sections.length, doc.theme.minorFont)
```
