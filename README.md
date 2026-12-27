# docx-viewer

A **zero-dependency** TypeScript `.docx` viewer rendered directly onto HTML5 Canvas using native Web Platform APIs (`DecompressionStream`, `CanvasRenderingContext2D`, `FontFace`, `IntersectionObserver`).

## Features

- **Zero runtime dependencies** — Native ZIP extraction (`DecompressionStream('deflate-raw')` + CRC-32 + ZIP64), OPC (`[Content_Types].xml`, `.rels`), and a lightweight namespace-aware XML parser supporting both Transitional and Strict OOXML.
- **WordprocessingML Style Engine** — Theme colors/fonts (`theme1.xml`), `themeTint`/`themeShade`, full `styles.xml` inheritance (`docDefaults` → `basedOn` → direct formatting), and `numbering.xml` multi-level lists.
- **Layout & Pagination Engine** — Pure-geometry layout in typographic points (`pt`) with word/CJK/UAX #14 wrapping, UAX #9 BiDi/RTL reordering, alignment/justification, hanging-indent & right/center tab stops, tables (`gridSpan`, `vMerge`, repeating `tblHeader` rows), headers/footers with `PAGE`/`NUMPAGES`, floating images (`wp:anchor`), multi-column sections, `keepNext`, and `widowControl`.
- **HiDPI Canvas Renderer & Interactive Viewer** — Retina-crisp Canvas 2D rendering, `IntersectionObserver` page virtualization, zoom & Fit Width, embedded ODTTF font loading, clickable hyperlinks, live text search highlighting, and a transparent selectable text layer for native copy/paste.
- **Optional Round-Trip Editor Subpath (`docx-viewer/editor`)** — Kept separate from the core viewer entrypoint for injecting paragraphs, split-run safe text replacement, raw part mutation, and repackaging back to `.docx`.

## Quick Start

### Viewing a `.docx` on Canvas

```ts
import { DocxViewer } from 'docx-viewer'

const viewer = new DocxViewer({
	container: document.querySelector('#viewer')!,
	zoom: 1,
	textLayer: true,
})

await viewer.load(await file.arrayBuffer())

// Interactive controls
viewer.fitToWidth()
viewer.search('ECMA-376')
viewer.nextMatch()
```

### Round-Trip Editing & Export (`docx-viewer/editor`)

```ts
import { DocxEditor, downloadDocx } from 'docx-viewer/editor'

const editor = await DocxEditor.from(await file.arrayBuffer())
await editor.replaceText('{{role}}', 'Developer')
await editor.appendParagraph('Approved', { bold: true })

downloadDocx(await editor.toBlob(), 'updated.docx')
```

## Subpath Exports

| Import Path | Description |
| :--- | :--- |
| `docx-viewer` | Core `DocxViewer`, `parseDocx`, `layoutDocument`, `renderPageToCanvas`, `searchLayout` |
| `docx-viewer/editor` | `DocxEditor`, `serializeXml`, `downloadDocx` |
| `docx-viewer/pdf` | `exportDocxToPdf`, `exportLayoutToPdf`, `exportVectorPdf`, `exportRasterPdf`, `downloadPdf` |
| `docx-viewer/opc` | `OpcPackage`, `parseXml`, relationship resolvers |
| `docx-viewer/zip` | `ZipArchive`, `ZipWriter`, `inflateRaw`, `deflateRaw`, `computeCrc32` |

## Development

```bash
bun install
bun test
bun run dev
bun run build
```

See [docs/architecture.md](./docs/architecture.md) for detailed module and milestone documentation.
