# M7: Polish, Interaction & Packaging

Milestone 7 completes the viewer with document-wide search & highlighting, native text selection/copy over Canvas, and library packaging configuration (`package.json` + `jsr.json`).

## Modules Added / Updated

- `src/viewer/search.ts` — `searchLayout(layout, query, options?)` searching across headers, body paragraphs, table cells, and footers (including matches spanning multiple styled fragments on the same line) and returning page-relative highlight boxes.
- `src/viewer/text-layer.ts` — `renderTextLayer(page, layerEl, zoom)` rendering a transparent, positioned DOM text overlay aligned with Canvas text for native browser selection and `Ctrl+C` copying.
- `src/render/canvas.ts` — Paints `options.highlights` (yellow matches, orange active match with border) cleanly on top of page content.
- `src/viewer/controller.ts` — Added `textLayer` option + `setTextLayer()`, `search()`, `nextMatch()`, `prevMatch()`, `clearSearch()`, and selection-aware link click guards (so dragging to select text over a hyperlink does not open the link).
- `jsr.json`, `package.json`, `README.md` — Synchronized package version (`0.1.0`), configured subpath exports (`"."`, `"./editor"`, `"./opc"`, `"./zip"`), and excluded `src/demo/` from library publishing.
