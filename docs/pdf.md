# Subpath Export: `docx-viewer/pdf`

Zero-dependency DOCX-to-PDF export lives in `src/pdf/` and is published under the separate `docx-viewer/pdf` subpath so viewer-only bundles stay lean.

Because `layoutDocument` produces pure page geometry in typographic points (`1 pt = 1/72 in`), `docx-viewer/pdf` converts `LayoutPage[]` directly into PDF 1.4 binaries using native `CompressionStream('deflate')` for `/FlateDecode` streams.

## Export Modes

| Mode | Description | Best For |
| :--- | :--- | :--- |
| `'vector'` *(default)* | Pure vector PDF with subsetted TrueType `CIDFontType2` + `/ToUnicode` embedding (and width-matched Standard 14 fallback), native vector paths for tables/borders/underlines, smart JPEG/PNG image optimization, and clickable `/Link` URI annotations. | Primary export mode: infinite-zoom sharp true text, Unicode copy/search, and compact Word-like file sizes. |
| `'raster'` *(optional fallback)* | HiDPI Canvas-backed JPEG pages (`scale: 2` = 192 DPI by default) with clickable `/Link` annotations and an optional invisible PDF text layer (`3 Tr`) for `Ctrl+F` search & copy. | Complex script shaping (Arabic/Indic/emoji), CFF `.otf` fonts, or Firefox/Safari when no `.ttf` binaries are provided. |

## Vector Font Pipeline (4-Tier Resolution + Subsetting)

When `mode: 'vector'` runs, each unique `(fontFamily, bold, italic)` face used in the document is resolved through four automatic tiers:

1. **Caller-supplied TrueType buffers (`options.fonts`)** — Pass `.ttf` `Uint8Array`s keyed by family name (e.g. `'Segoe UI'`) or exact face key (`makeFontKey('Segoe UI', true, false)` → `'segoe ui|700|normal'`). Works in every browser and headless runtime.
2. **Embedded `.docx` fonts (`doc.embeddedFonts`)** — Any TrueType font de-obfuscated from `word/fonts/*.odttf` is embedded automatically as a `CIDFontType2` + `/FontFile2` + `/ToUnicode` Type 0 font.
3. **Chromium Local Font Access API (`useLocalFonts: true`)** — In Chrome/Edge on `localhost` or `https://`, queries `window.queryLocalFonts()` (behind a one-time browser permission prompt) to embed installed OS TrueType fonts such as `Segoe UI Light`, `Segoe UI`, `Calibri`, or `Times New Roman`.
4. **Width-matched Standard 14 fallback** — On browsers without Local Font Access (Firefox/Safari) or if permission is denied, falls back to Helvetica/Times/Courier while scaling horizontal glyph width (`Tz`) to match the Canvas-measured box width so text never overflows or clips.

Every embedded TrueType font is automatically **subsetted** (`TrueTypeFont.subset`) to retain only the `glyf` outlines used by the document (plus `.notdef` and recursive composite components) and strip non-rendering OpenType tables (`GSUB`, `GPOS`, `DSIG`, `name`, `cmap`), reducing multi-megabyte OS fonts to ~10–20 KB per face.

## Smart Image Embedding

- **JPEGs** are embedded directly as `/DCTDecode` with zero re-encoding.
- **Unreferenced media** parts in the `.docx` are skipped automatically.
- **Non-JPEG images (PNG/WebP/SVG)** are downsampled if their native pixel dimensions exceed `maxImageDpi` (default `200` DPI) relative to their rendered layout box, filtered with PNG optimum row prediction (`/Predictor 15`), and automatically re-encoded as `/DCTDecode` (`imageQuality`, default `0.85`) when opaque (or white-matted `/Matte [1 1 1]` for large transparent photographs) whenever JPEG is smaller.

## Example

```ts
import { downloadPdf, exportDocxToPdf, makeFontKey, PdfExportMode } from 'docx-viewer/pdf'

// Pure vector PDF using Chromium local OS fonts when available
const vectorBytes = await exportDocxToPdf(docxBuffer, {
	mode: PdfExportMode.Vector,
	useLocalFonts: true,
	title: 'Quarterly Report',
})
downloadPdf(vectorBytes, 'report-vector.pdf')

// Pure vector PDF with explicit TrueType binaries (works everywhere, including Node/Bun)
const bundledVectorBytes = await exportDocxToPdf(docxBuffer, {
	mode: PdfExportMode.Vector,
	fonts: {
		'Segoe UI': segoeRegularTtfBytes,
		[makeFontKey('Segoe UI', true, false)]: segoeBoldTtfBytes,
	},
})

// HiDPI raster PDF (288 DPI) with clickable links & searchable text
const rasterBytes = await exportDocxToPdf(docxBuffer, {
	mode: PdfExportMode.Raster,
	scale: 3,
	jpegQuality: 0.92,
	searchableText: true,
})
downloadPdf(rasterBytes, 'report-hidpi.pdf')
```
