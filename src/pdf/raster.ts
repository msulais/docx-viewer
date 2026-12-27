import { getEffectiveFontSizePt } from '../layout/measurer.ts'
import type { MediaAsset } from '../model/document.ts'
import type { LayoutBlock, LayoutPage, LayoutResult } from '../model/layout.ts'
import { renderPageToCanvas } from '../render/canvas.ts'
import { DecodedImageCache } from '../render/image-cache.ts'
import { addLinkAnnotationsToPdf } from './vector.ts'
import { encodePdfWinAnsiString, fmtPdfNum, parseJpegHeader, PdfWriter } from './writer.ts'

/** Encoded JPEG page payload returned by a custom page rasterizer. */
export interface RasterizedPageJpeg {
	readonly bytes: Uint8Array
	readonly pixelWidth: number
	readonly pixelHeight: number
}

/** Options for `exportRasterPdf`. */
export interface RasterPdfOptions {
	/** HiDPI render scale relative to 96 DPI (`2` = 192 DPI, `3` = 288 DPI). Defaults to `2`. */
	readonly scale?: number
	/** JPEG compression quality in `0..1`. Defaults to `0.92`. */
	readonly jpegQuality?: number
	/**
	 * Embeds an invisible PDF text layer (`3 Tr`) alongside the page image so
	 * PDF readers support `Ctrl+F` search and text copy. Defaults to `true`.
	 */
	readonly searchableText?: boolean
	readonly title?: string
	readonly author?: string
	readonly media?: ReadonlyMap<string, MediaAsset>
	readonly decodedImages?: ReadonlyMap<string, CanvasImageSource>
	/** Optional custom page rasterizer (defaults to offscreen HTML5 Canvas + `toBlob`). */
	readonly rasterizePage?: (page: LayoutPage) => Promise<RasterizedPageJpeg>
}

function canvasToJpegBytes(canvas: HTMLCanvasElement, quality: number): Promise<Uint8Array> {
	return new Promise((resolve, reject) => {
		canvas.toBlob(
			blob => {
				if (!blob) {
					reject(new Error('Failed to encode Canvas page as JPEG'))
					return
				}
				void blob.arrayBuffer().then(buf => resolve(new Uint8Array(buf)), reject)
			},
			'image/jpeg',
			quality,
		)
	})
}

function appendInvisibleTextOps(blocks: readonly LayoutBlock[], pageH: number, ops: string[]): void {
	for (const block of blocks) {
		if (block.kind === 'table') {
			for (const cell of block.cells) {
				appendInvisibleTextOps(cell.blocks, pageH, ops)
			}
			continue
		}
		if (block.kind !== 'paragraph') {
			continue
		}
		for (const line of block.lines) {
			for (const frag of line.fragments) {
				if (frag.kind !== 'text' || frag.text.length === 0) {
					continue
				}
				const sizePt = getEffectiveFontSizePt(frag.style)
				const pdfY = pageH - frag.baselineYPt
				ops.push('BT')
				ops.push('3 Tr')
				ops.push(`/F1 ${fmtPdfNum(sizePt)} Tf`)
				ops.push(`1 0 0 1 ${fmtPdfNum(frag.xPt)} ${fmtPdfNum(pdfY)} Tm`)
				ops.push(`${encodePdfWinAnsiString(frag.text)} Tj`)
				ops.push('ET')
			}
		}
	}
}

/**
 * Generates a HiDPI Canvas-backed PDF 1.4 binary with 100% visual parity to Canvas
 * (including Arabic/BiDi, CJK, custom fonts, SVGs, and complex borders),
 * plus clickable `/Link` URI annotations and an optional invisible searchable text layer.
 */
export async function exportRasterPdf(
	layout: LayoutResult,
	options: RasterPdfOptions = {},
): Promise<Uint8Array> {
	const scale = options.scale ?? 2
	const quality = options.jpegQuality ?? 0.92
	const searchableText = options.searchableText ?? true

	let ownedCache: DecodedImageCache | null = null
	let decodedImages = options.decodedImages
	if (!decodedImages && !options.rasterizePage && options.media && options.media.size > 0) {
		ownedCache = await DecodedImageCache.fromMediaMap(options.media)
		decodedImages = ownedCache.images
	}

	const writer = new PdfWriter()
	const catalogId = writer.allocId()
	const pagesId = writer.allocId()

	const fontId = searchableText
		? writer.addObject(
				'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>',
			)
		: undefined

	const offscreenCanvas =
		!options.rasterizePage && typeof document !== 'undefined'
			? document.createElement('canvas')
			: null

	if (!options.rasterizePage && !offscreenCanvas) {
		throw new Error('Raster PDF export requires a browser Canvas or custom rasterizePage hook')
	}

	const pageIds: number[] = []

	try {
		for (const page of layout.pages) {
			let jpeg: RasterizedPageJpeg
			if (options.rasterizePage) {
				jpeg = await options.rasterizePage(page)
			}
			else {
				renderPageToCanvas(page, offscreenCanvas!, {
					zoom: 1,
					devicePixelRatio: scale,
					images: decodedImages,
				})
				const bytes = await canvasToJpegBytes(offscreenCanvas!, quality)
				const parsed = parseJpegHeader(bytes)
				jpeg = {
					bytes,
					pixelWidth: parsed?.width ?? offscreenCanvas!.width,
					pixelHeight: parsed?.height ?? offscreenCanvas!.height,
				}
			}

			const imgId = writer.addStreamObject(
				`/Type /XObject /Subtype /Image /Width ${jpeg.pixelWidth} /Height ${jpeg.pixelHeight} ` +
					'/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode',
				jpeg.bytes,
			)

			const ops: string[] = [
				'q',
				`${fmtPdfNum(page.widthPt)} 0 0 ${fmtPdfNum(page.heightPt)} 0 0 cm`,
				'/Im1 Do',
				'Q',
			]

			if (searchableText) {
				appendInvisibleTextOps(page.headerBlocks, page.heightPt, ops)
				appendInvisibleTextOps(page.blocks, page.heightPt, ops)
				appendInvisibleTextOps(page.footerBlocks, page.heightPt, ops)
			}

			const contentId = await writer.addCompressedStream(ops.join('\n'))
			const annotIds = addLinkAnnotationsToPdf(writer, page)

			const fontRes = fontId !== undefined ? ` /Font << /F1 ${fontId} 0 R >>` : ''
			const annotsEntry =
				annotIds.length > 0
					? ` /Annots [${annotIds.map(id => `${id} 0 R`).join(' ')}]`
					: ''

			const pageId = writer.addObject(
				`<< /Type /Page /Parent ${pagesId} 0 R ` +
					`/MediaBox [0 0 ${fmtPdfNum(page.widthPt)} ${fmtPdfNum(page.heightPt)}] ` +
					`/Resources << /XObject << /Im1 ${imgId} 0 R >>${fontRes} >> ` +
					`/Contents ${contentId} 0 R${annotsEntry} >>`,
			)
			pageIds.push(pageId)
		}
	}
	finally {
		ownedCache?.dispose()
	}

	writer.setObject(
		pagesId,
		`<< /Type /Pages /Count ${pageIds.length} /Kids [${pageIds.map(id => `${id} 0 R`).join(' ')}] >>`,
	)
	writer.setObject(catalogId, `<< /Type /Catalog /Pages ${pagesId} 0 R >>`)

	const infoEntries: string[] = ['/Producer (docx-viewer/pdf)']
	if (options.title) {
		infoEntries.push(`/Title ${encodePdfWinAnsiString(options.title)}`)
	}
	if (options.author) {
		infoEntries.push(`/Author ${encodePdfWinAnsiString(options.author)}`)
	}
	const infoId = writer.addObject(`<< ${infoEntries.join(' ')} >>`)

	return writer.build(catalogId, infoId)
}
