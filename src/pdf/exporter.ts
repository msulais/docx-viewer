import { CanvasTextMeasurer, layoutDocument } from '../layout/index.ts'
import type { DocxDocument } from '../model/document.ts'
import type { LayoutResult, TextMeasurer } from '../model/layout.ts'
import { OpcPackage } from '../opc/package.ts'
import { parseDocx } from '../ooxml/document.ts'
import { EmbeddedFontManager } from '../render/font-loader.ts'
import { exportRasterPdf } from './raster.ts'
import type { RasterizedPageJpeg } from './raster.ts'
import { exportVectorPdf } from './vector.ts'

/** Standard MIME type for PDF documents. */
export const PDF_MIME_TYPE = 'application/pdf'

/** Supported PDF generation backends in `docx-viewer/pdf`. */
export const PdfExportMode = {
	/** Pure vector PDF with TrueType `CIDFontType2` embedding and width-matched Standard 14 fallback. */
	Vector: 'vector',
	/** HiDPI Canvas-backed JPEG pages with clickable `/Link` annotations and invisible searchable text. */
	Raster: 'raster',
} as const

/** Type of PDF export mode values. */
export type PdfExportModeValue = (typeof PdfExportMode)[keyof typeof PdfExportMode]

/** Unified options for `exportLayoutToPdf` and `exportDocxToPdf`. */
export interface ExportPdfOptions {
	/** Export backend (`'vector'` or `'raster'`). Defaults to `'vector'`. */
	readonly mode?: PdfExportModeValue
	readonly title?: string
	readonly author?: string
	/** Vector mode only: explicit TrueType (`.ttf`) buffers keyed by font family or `family|weight|style`. */
	readonly fonts?: Readonly<Record<string, Uint8Array>>
	/** Vector mode only: queries Chromium `window.queryLocalFonts()` to embed local OS fonts. */
	readonly useLocalFonts?: boolean
	/** Vector mode only: JPEG quality (`0..1`) for re-encoding opaque/large non-JPEG images. Defaults to `0.85`. */
	readonly imageQuality?: number
	/** Vector mode only: maximum DPI for downsampling oversized non-JPEG images. Defaults to `200`. */
	readonly maxImageDpi?: number
	/** Raster mode only: HiDPI scale multiplier over 96 DPI. Defaults to `2`. */
	readonly scale?: number
	/** Raster mode only: JPEG quality in `0..1`. Defaults to `0.92`. */
	readonly jpegQuality?: number
	/** Raster mode only: embeds invisible searchable text (`3 Tr`). Defaults to `true`. */
	readonly searchableText?: boolean
	/** Custom `TextMeasurer` override (defaults to `CanvasTextMeasurer`). */
	readonly measurer?: TextMeasurer
	/** Optional custom page rasterizer hook for headless raster testing. */
	readonly rasterizePage?: (page: LayoutResult['pages'][number]) => Promise<RasterizedPageJpeg>
}

function isDocxDocument(input: unknown): input is DocxDocument {
	return (
		typeof input === 'object' &&
		input !== null &&
		'sections' in input &&
		Array.isArray((input as DocxDocument).sections)
	)
}

/** Converts an already laid-out `LayoutResult` (and optional `DocxDocument` media) to PDF bytes. */
export async function exportLayoutToPdf(
	layout: LayoutResult,
	doc?: DocxDocument,
	options: ExportPdfOptions = {},
): Promise<Uint8Array> {
	const mode = options.mode ?? PdfExportMode.Vector
	if (mode === PdfExportMode.Raster) {
		return exportRasterPdf(layout, {
			scale: options.scale,
			jpegQuality: options.jpegQuality,
			searchableText: options.searchableText,
			title: options.title,
			author: options.author,
			media: doc?.media,
			rasterizePage: options.rasterizePage,
		})
	}

	return exportVectorPdf(layout, {
		title: options.title,
		author: options.author,
		media: doc?.media,
		fonts: options.fonts,
		embeddedFonts: doc?.embeddedFonts,
		useLocalFonts: options.useLocalFonts,
		imageQuality: options.imageQuality,
		maxImageDpi: options.maxImageDpi,
	})
}

/**
 * End-to-end zero-dependency DOCX-to-PDF converter.
 * Accepts a `.docx` binary buffer, `OpcPackage`, or pre-parsed `DocxDocument`.
 */
export async function exportDocxToPdf(
	input: ArrayBuffer | Uint8Array | OpcPackage | DocxDocument,
	options: ExportPdfOptions = {},
): Promise<Uint8Array> {
	const doc = isDocxDocument(input) ? input : await parseDocx(input)
	const fontManager = await EmbeddedFontManager.load(doc.embeddedFonts)
	try {
		const measurer = options.measurer ?? new CanvasTextMeasurer()
		const layout = layoutDocument(doc, measurer)
		return await exportLayoutToPdf(layout, doc, options)
	}
	finally {
		fontManager.dispose()
	}
}

/** Triggers a browser file download for a generated PDF `Uint8Array` or `Blob`. */
export function downloadPdf(data: Uint8Array | Blob, fileName = 'document.pdf'): void {
	const safeName = fileName.toLowerCase().endsWith('.pdf') ? fileName : `${fileName}.pdf`
	const blob = data instanceof Blob ? data : new Blob([data as BlobPart], { type: PDF_MIME_TYPE })
	const url = URL.createObjectURL(blob)

	const anchor = document.createElement('a')
	anchor.href = url
	anchor.download = safeName
	anchor.style.display = 'none'
	document.body.appendChild(anchor)
	anchor.click()
	anchor.remove()

	setTimeout(() => {
		URL.revokeObjectURL(url)
	}, 1000)
}
