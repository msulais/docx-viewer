# M3: MVP Layout & HiDPI Canvas Renderer

Milestone 3 turns the resolved `DocxDocument` IR into pure page geometry (`LayoutPage[]`) and renders crisp HiDPI pages onto HTML5 `<canvas>` elements with zero third-party dependencies.

## Modules

### `src/model/layout.ts`
Defines the pure-geometry layout contract (`TextMeasurer`, `LayoutPage`, `LayoutParagraphBlock`, `LayoutLine`, `LayoutTextFragment`) in page-relative points (`pt`).

### `src/layout/`
- `measurer.ts` — `CanvasTextMeasurer` (browser/Worker 2D context with bounded metric cache and Office font fallback stacks) and `MockTextMeasurer` (deterministic headless measurer for `bun test`).
- `linebreak.ts` — `tokenizeForLineBreak` handling words, spaces, hyphens, and CJK characters.
- `paragraph.ts` — `layoutParagraphLines` implementing line wrapping, oversized-word splitting, left/center/right/justify alignment, first-line and hanging indents, custom/default tab stops, sub/superscript baseline shifts, and `auto`/`exact`/`atLeast` line spacing.
- `paginator.ts` — `layoutDocument` implementing multi-page splitting, adjacent spacing collapse (`max(after, before)` per ECMA-376 §17.3.1.33), `keepLines`, `pageBreakBefore`, inline `<w:br w:type="page"/>`, and multi-section page sizes/orientations.

### `src/render/`
- `canvas.ts` — `renderPageToCanvas(page, canvas, options?)` scaling CSS size and backing-store pixels by `zoom * devicePixelRatio` while painting in `pt` coordinates (paragraph shading & borders, run highlights/shading, text, underlines, strikethrough, and optional layout debug guides).

### `src/viewer/`
- `controller.ts` — `DocxViewer` high-level class with `load()`, `setZoom()`, `fitToWidth()`, `setDebugOverlay()`, `scrollToPage()`, `dispose()`, and `IntersectionObserver` lazy page rendering.

## Quick Example

```ts
import { DocxViewer } from 'docx-viewer'

const viewer = new DocxViewer({
	container: document.querySelector('#viewer')!,
	zoom: 1,
})

await viewer.load(await file.arrayBuffer())
```
