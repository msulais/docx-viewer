# M4: Lists, Inline Media & Clickable Hyperlinks

Milestone 4 adds `word/numbering.xml` lists, DrawingML inline pictures (`wp:inline`), clickable hyperlink hit-testing, and Word's implicit hanging-indent tab stop.

## Modules Added / Updated

- `src/ooxml/numbering.ts` — `NumberingRegistry` & stateful `NumberingTracker`:
  - Parses `<w:abstractNum>`, `<w:lvl>`, `<w:num>`, and `<w:lvlOverride>` (`startOverride` and inline level overrides).
  - Supports `decimal`, `decimalZero`, `lowerLetter`, `upperLetter`, `lowerRoman`, `upperRoman`, `bullet`, and `none`.
  - Normalizes legacy Symbol/Wingdings private-use bullet glyphs (e.g. `\uF0B7`) into portable Unicode (`•`, `▪`, `❖`, `✓`).
  - Inherits numbering level indentation (`<w:lvl><w:pPr><w:ind>`) when not directly overridden on a paragraph.
- `src/ooxml/media.ts` — `parseInlineDrawing` extracting `<wp:inline>` extents (EMUs → `pt`), alt text (`wp:docPr`), and `<a:blip r:embed>` targets; `parseDocx` loads referenced binary parts into `DocxDocument.media`.
- `src/layout/paragraph.ts` — Places list markers with `tab`/`space`/`nothing` suffixes, flows and clamps inline images on the baseline without multiplying tall image heights by line-spacing factors, and adds Word's implicit tab stop at `leftPt` for hanging indents (`firstLinePt < 0`).
- `src/render/image-cache.ts` & `src/render/canvas.ts` — `DecodedImageCache` decodes PNG/JPEG/GIF/WebP/SVG assets (`createImageBitmap` + `HTMLImageElement` fallback, graceful placeholders for legacy EMF/WMF) and paints them onto Canvas.
- `src/viewer/hit-test.ts` & `src/viewer/controller.ts` — `hitTestHyperlink` + pointer cursor/tooltip/click handling in `DocxViewer` with optional `onLinkClick` interception.
