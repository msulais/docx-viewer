import { getEffectiveFontSizePt } from '../layout/measurer.ts'
import type { EmbeddedFontAsset, MediaAsset } from '../model/document.ts'
import type {
	LayoutBlock,
	LayoutFloatingImage,
	LayoutImageFragment,
	LayoutPage,
	LayoutParagraphBlock,
	LayoutResult,
	LayoutTableBlock,
	LayoutTextFragment,
} from '../model/layout.ts'
import { BorderStyle, UnderlineStyle } from '../model/style.ts'
import type { BorderSpec, ResolvedRunStyle } from '../model/style.ts'
import { DecodedImageCache } from '../render/image-cache.ts'
import { makeFontKey, queryMatchingLocalFonts } from './local-fonts.ts'
import type { FontFaceRequest } from './local-fonts.ts'
import { estimateStandard14WidthPt } from './standard-fonts.ts'
import { PdfEmbeddedTrueTypeFont, TrueTypeFont } from './truetype.ts'
import {
	deflateZlib,
	encodePdfAsciiString,
	encodePdfWinAnsiString,
	fmtPdfNum,
	hexToPdfRgb,
	parseJpegHeader,
	PdfWriter,
} from './writer.ts'

const SAFE_URI_RE = /^(https?:|mailto:)/i

interface StandardFontSlot {
	readonly kind: 'standard'
	readonly alias: string
	readonly baseFont: string
	readonly objId: number
}

interface EmbeddedFontSlot {
	readonly kind: 'embedded'
	readonly alias: string
	readonly objId: number
	readonly embedded: PdfEmbeddedTrueTypeFont
}

type PdfFontSlot = StandardFontSlot | EmbeddedFontSlot

interface PdfImageSlot {
	readonly alias: string
	readonly objId: number
}

interface PdfLinkSpec {
	readonly x1: number
	readonly y1: number
	readonly x2: number
	readonly y2: number
	readonly url: string
}

const SERIF_RE = /\b(times|cambria|georgia|garamond|palatino|serif|caladea)\b/i
const MONO_RE = /\b(consolas|courier|mono|menlo|monaco|code)\b/i

function resolveStandard14FontName(style: ResolvedRunStyle): string {
	const bold = style.bold
	const italic = style.italic

	if (MONO_RE.test(style.fontFamily)) {
		if (bold && italic) {
			return 'Courier-BoldOblique'
		}
		if (bold) {
			return 'Courier-Bold'
		}
		if (italic) {
			return 'Courier-Oblique'
		}
		return 'Courier'
	}

	if (SERIF_RE.test(style.fontFamily)) {
		if (bold && italic) {
			return 'Times-BoldItalic'
		}
		if (bold) {
			return 'Times-Bold'
		}
		if (italic) {
			return 'Times-Italic'
		}
		return 'Times-Roman'
	}

	if (bold && italic) {
		return 'Helvetica-BoldOblique'
	}
	if (bold) {
		return 'Helvetica-Bold'
	}
	if (italic) {
		return 'Helvetica-Oblique'
	}
	return 'Helvetica'
}

/** Collects all unique `(family, bold, italic)` font faces used across a `LayoutResult`. */
function collectUsedFontRequests(layout: LayoutResult): FontFaceRequest[] {
	const map = new Map<string, FontFaceRequest>()

	const visitBlocks = (blocks: readonly LayoutBlock[]): void => {
		for (const block of blocks) {
			if (block.kind === 'table') {
				for (const cell of block.cells) {
					visitBlocks(cell.blocks)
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
					const key = makeFontKey(frag.style.fontFamily, frag.style.bold, frag.style.italic)
					if (!map.has(key)) {
						map.set(key, {
							key,
							family: frag.style.fontFamily,
							bold: frag.style.bold,
							italic: frag.style.italic,
						})
					}
				}
			}
		}
	}

	for (const page of layout.pages) {
		visitBlocks(page.headerBlocks)
		visitBlocks(page.blocks)
		visitBlocks(page.footerBlocks)
	}

	return Array.from(map.values())
}

/** Collects all clickable external link rectangles from a page in PDF bottom-left coordinates. */
export function collectPageLinkAnnotations(page: LayoutPage): PdfLinkSpec[] {
	const links: PdfLinkSpec[] = []
	const pageH = page.heightPt

	const pushLink = (xPt: number, yTopPt: number, wPt: number, hPt: number, url: string | null): void => {
		if (!url || !SAFE_URI_RE.test(url)) {
			return
		}
		links.push({
			x1: xPt,
			y1: pageH - (yTopPt + hPt),
			x2: xPt + wPt,
			y2: pageH - yTopPt,
			url,
		})
	}

	const visitBlocks = (blocks: readonly LayoutBlock[]): void => {
		for (const block of blocks) {
			if (block.kind === 'table') {
				for (const cell of block.cells) {
					visitBlocks(cell.blocks)
				}
				continue
			}
			if (block.kind !== 'paragraph') {
				continue
			}
			for (const line of block.lines) {
				for (const frag of line.fragments) {
					if (!frag.hyperlink?.url) {
						continue
					}
					if (frag.kind === 'image') {
						pushLink(frag.xPt, frag.yPt, frag.widthPt, frag.heightPt, frag.hyperlink.url)
					}
					else {
						pushLink(
							frag.xPt,
							frag.baselineYPt - frag.ascentPt,
							frag.widthPt,
							frag.ascentPt + frag.descentPt,
							frag.hyperlink.url,
						)
					}
				}
			}
		}
	}

	const visitFloats = (floats: readonly LayoutFloatingImage[] | undefined): void => {
		if (!floats) {
			return
		}
		for (const flt of floats) {
			if (flt.hyperlink?.url) {
				pushLink(flt.xPt, flt.yPt, flt.widthPt, flt.heightPt, flt.hyperlink.url)
			}
		}
	}

	visitFloats(page.backgroundFloats)
	visitBlocks(page.headerBlocks)
	visitBlocks(page.blocks)
	visitBlocks(page.footerBlocks)
	visitFloats(page.foregroundFloats)

	return links
}

/** Writes PDF `/Annot` link objects for a page and returns their indirect IDs. */
export function addLinkAnnotationsToPdf(writer: PdfWriter, page: LayoutPage): number[] {
	const links = collectPageLinkAnnotations(page)
	const ids: number[] = []
	for (const link of links) {
		const rect = `[${fmtPdfNum(link.x1)} ${fmtPdfNum(link.y1)} ${fmtPdfNum(link.x2)} ${fmtPdfNum(link.y2)}]`
		const id = writer.addObject(
			`<< /Type /Annot /Subtype /Link /Rect ${rect} /Border [0 0 0] ` +
				`/A << /S /URI /URI ${encodePdfAsciiString(link.url)} >> >>`,
		)
		ids.push(id)
	}
	return ids
}

interface MediaDisplaySize {
	maxWidthPt: number
	maxHeightPt: number
}

/** Collects the maximum rendered display box in points for every referenced media ID. */
function collectUsedMediaDisplaySizes(layout: LayoutResult): Map<string, MediaDisplaySize> {
	const sizes = new Map<string, MediaDisplaySize>()

	const record = (mediaId: string, widthPt: number, heightPt: number): void => {
		const existing = sizes.get(mediaId)
		if (existing) {
			if (widthPt > existing.maxWidthPt) {
				existing.maxWidthPt = widthPt
			}
			if (heightPt > existing.maxHeightPt) {
				existing.maxHeightPt = heightPt
			}
		}
		else {
			sizes.set(mediaId, { maxWidthPt: widthPt, maxHeightPt: heightPt })
		}
	}

	const visitBlocks = (blocks: readonly LayoutBlock[]): void => {
		for (const block of blocks) {
			if (block.kind === 'table') {
				for (const cell of block.cells) {
					visitBlocks(cell.blocks)
				}
				continue
			}
			if (block.kind !== 'paragraph') {
				continue
			}
			for (const line of block.lines) {
				for (const frag of line.fragments) {
					if (frag.kind === 'image') {
						record(frag.mediaId, frag.widthPt, frag.heightPt)
					}
				}
			}
		}
	}

	const visitFloats = (floats: readonly LayoutFloatingImage[] | undefined): void => {
		if (!floats) {
			return
		}
		for (const flt of floats) {
			record(flt.mediaId, flt.widthPt, flt.heightPt)
		}
	}

	for (const page of layout.pages) {
		visitFloats(page.backgroundFloats)
		visitBlocks(page.headerBlocks)
		visitBlocks(page.blocks)
		visitBlocks(page.footerBlocks)
		visitFloats(page.foregroundFloats)
	}

	return sizes
}

/**
 * Applies PNG optimum row filtering (None=0, Sub=1, Up=2) per scanline for PDF
 * `/FlateDecode` streams with `/DecodeParms << /Predictor 15 ... >>`.
 */
export function applyPngPredictor(
	pixels: Uint8Array,
	width: number,
	height: number,
	channels: number,
): Uint8Array {
	const rowBytes = width * channels
	const out = new Uint8Array(height * (rowBytes + 1))
	const subRow = new Uint8Array(rowBytes)
	const upRow = new Uint8Array(rowBytes)

	for (let y = 0; y < height; y++) {
		const srcOff = y * rowBytes
		const prevOff = (y - 1) * rowBytes
		const dstOff = y * (rowBytes + 1)

		let scoreNone = 0
		let scoreSub = 0
		let scoreUp = 0

		for (let i = 0; i < rowBytes; i++) {
			const cur = pixels[srcOff + i]!
			const left = i >= channels ? pixels[srcOff + i - channels]! : 0
			const up = y > 0 ? pixels[prevOff + i]! : 0

			const s = (cur - left) & 0xff
			const u = (cur - up) & 0xff
			subRow[i] = s
			upRow[i] = u

			scoreNone += cur < 128 ? cur : 256 - cur
			scoreSub += s < 128 ? s : 256 - s
			scoreUp += u < 128 ? u : 256 - u
		}

		if (scoreNone <= scoreSub && scoreNone <= scoreUp) {
			out[dstOff] = 0
			out.set(pixels.subarray(srcOff, srcOff + rowBytes), dstOff + 1)
		}
		else if (scoreSub <= scoreUp) {
			out[dstOff] = 1
			out.set(subRow, dstOff + 1)
		}
		else {
			out[dstOff] = 2
			out.set(upRow, dstOff + 1)
		}
	}

	return out
}

async function canvasToJpegBytes(
	canvas: HTMLCanvasElement,
	quality: number,
): Promise<Uint8Array | undefined> {
	if (typeof canvas.toBlob !== 'function') {
		return undefined
	}
	const blob = await new Promise<Blob | null>(resolve => {
		canvas.toBlob(resolve, 'image/jpeg', quality)
	})
	if (!blob) {
		return undefined
	}
	return new Uint8Array(await blob.arrayBuffer())
}

function rasterizeCanvasImageToRgbAlpha(
	source: CanvasImageSource,
	displaySize: MediaDisplaySize | undefined,
	maxImageDpi: number,
):
	| {
			canvas: HTMLCanvasElement
			width: number
			height: number
			rgb: Uint8Array
			alpha: Uint8Array | null
	  }
	| undefined {
	if (typeof document === 'undefined') {
		return undefined
	}

	let natWidth = 0
	let natHeight = 0
	if (typeof HTMLImageElement !== 'undefined' && source instanceof HTMLImageElement) {
		natWidth = source.naturalWidth || source.width
		natHeight = source.naturalHeight || source.height
	}
	else if (typeof ImageBitmap !== 'undefined' && source instanceof ImageBitmap) {
		natWidth = source.width
		natHeight = source.height
	}
	if (natWidth <= 0 || natHeight <= 0) {
		return undefined
	}

	let width = natWidth
	let height = natHeight
	if (displaySize && maxImageDpi > 0) {
		const maxPxW = Math.max(1, Math.ceil((displaySize.maxWidthPt / 72) * maxImageDpi))
		const maxPxH = Math.max(1, Math.ceil((displaySize.maxHeightPt / 72) * maxImageDpi))
		const ratio = Math.min(1, maxPxW / natWidth, maxPxH / natHeight)
		if (ratio < 0.95) {
			width = Math.max(1, Math.round(natWidth * ratio))
			height = Math.max(1, Math.round(natHeight * ratio))
		}
	}

	const canvas = document.createElement('canvas')
	canvas.width = width
	canvas.height = height
	const ctx = canvas.getContext('2d')
	if (!ctx) {
		return undefined
	}
	ctx.drawImage(source, 0, 0, width, height)
	const data = ctx.getImageData(0, 0, width, height).data
	const pixelCount = width * height
	const rgb = new Uint8Array(pixelCount * 3)
	const alpha = new Uint8Array(pixelCount)
	let hasTransparency = false

	for (let p = 0; p < pixelCount; p++) {
		const src = p * 4
		rgb[p * 3] = data[src]!
		rgb[p * 3 + 1] = data[src + 1]!
		rgb[p * 3 + 2] = data[src + 2]!
		const a = data[src + 3]!
		alpha[p] = a
		if (a < 255) {
			hasTransparency = true
		}
	}

	return { canvas, width, height, rgb, alpha: hasTransparency ? alpha : null }
}

async function embedMediaAsset(
	writer: PdfWriter,
	asset: MediaAsset,
	decodedImages: ReadonlyMap<string, CanvasImageSource> | undefined,
	displaySize: MediaDisplaySize | undefined,
	imageQuality: number,
	maxImageDpi: number,
): Promise<number | undefined> {
	const jpegInfo = parseJpegHeader(asset.bytes)
	if (jpegInfo) {
		const colorSpace =
			jpegInfo.components === 1
				? '/DeviceGray'
				: jpegInfo.components === 4
					? '/DeviceCMYK'
					: '/DeviceRGB'
		return writer.addStreamObject(
			`/Type /XObject /Subtype /Image /Width ${jpegInfo.width} /Height ${jpegInfo.height} ` +
				`/ColorSpace ${colorSpace} /BitsPerComponent 8 /Filter /DCTDecode`,
			asset.bytes,
		)
	}

	const decoded = decodedImages?.get(asset.id)
	if (!decoded) {
		return undefined
	}

	const pixels = rasterizeCanvasImageToRgbAlpha(decoded, displaySize, maxImageDpi)
	if (!pixels) {
		return undefined
	}

	const predictedRgb = applyPngPredictor(pixels.rgb, pixels.width, pixels.height, 3)
	const deflatedRgb = await deflateZlib(predictedRgb)

	// For opaque non-JPEG images (e.g. photo PNGs), embed as JPEG if smaller than PNG-predicted Flate.
	if (!pixels.alpha) {
		const jpegBytes = await canvasToJpegBytes(pixels.canvas, imageQuality)
		if (jpegBytes && jpegBytes.byteLength < deflatedRgb.byteLength) {
			return writer.addStreamObject(
				`/Type /XObject /Subtype /Image /Width ${pixels.width} /Height ${pixels.height} ` +
					'/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode',
				jpegBytes,
			)
		}
		return writer.addStreamObject(
			`/Type /XObject /Subtype /Image /Width ${pixels.width} /Height ${pixels.height} ` +
				'/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode ' +
				`/DecodeParms << /Predictor 15 /Colors 3 /BitsPerComponent 8 /Columns ${pixels.width} >>`,
			deflatedRgb,
		)
	}

	// Transparent image: compress alpha with PNG predictor; for large photographic RGB (> 80 KB),
	// try white-matted JPEG + /Matte [1 1 1] on the /SMask if it cuts size by > 50%.
	const predictedAlpha = applyPngPredictor(pixels.alpha, pixels.width, pixels.height, 1)
	const deflatedAlpha = await deflateZlib(predictedAlpha)

	let useMattedJpeg = false
	let mattedJpegBytes: Uint8Array | undefined
	if (deflatedRgb.byteLength > 80 * 1024 && typeof document !== 'undefined') {
		const matteCanvas = document.createElement('canvas')
		matteCanvas.width = pixels.width
		matteCanvas.height = pixels.height
		const matteCtx = matteCanvas.getContext('2d')
		if (matteCtx) {
			matteCtx.fillStyle = '#ffffff'
			matteCtx.fillRect(0, 0, pixels.width, pixels.height)
			matteCtx.drawImage(pixels.canvas, 0, 0)
			const candidate = await canvasToJpegBytes(matteCanvas, imageQuality)
			if (candidate && candidate.byteLength < deflatedRgb.byteLength * 0.5) {
				useMattedJpeg = true
				mattedJpegBytes = candidate
			}
		}
	}

	const matteEntry = useMattedJpeg ? ' /Matte [1 1 1]' : ''
	const smaskId = writer.addStreamObject(
		`/Type /XObject /Subtype /Image /Width ${pixels.width} /Height ${pixels.height} ` +
			`/ColorSpace /DeviceGray /BitsPerComponent 8${matteEntry} /Filter /FlateDecode ` +
			`/DecodeParms << /Predictor 15 /Colors 1 /BitsPerComponent 8 /Columns ${pixels.width} >>`,
		deflatedAlpha,
	)

	if (useMattedJpeg && mattedJpegBytes) {
		return writer.addStreamObject(
			`/Type /XObject /Subtype /Image /Width ${pixels.width} /Height ${pixels.height} ` +
				`/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /SMask ${smaskId} 0 R`,
			mattedJpegBytes,
		)
	}

	return writer.addStreamObject(
		`/Type /XObject /Subtype /Image /Width ${pixels.width} /Height ${pixels.height} ` +
			'/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode ' +
			`/DecodeParms << /Predictor 15 /Colors 3 /BitsPerComponent 8 /Columns ${pixels.width} >> ` +
			`/SMask ${smaskId} 0 R`,
		deflatedRgb,
	)
}

function emitFillColor(ops: string[], hex: string): void {
	const [r, g, b] = hexToPdfRgb(hex)
	ops.push(`${fmtPdfNum(r)} ${fmtPdfNum(g)} ${fmtPdfNum(b)} rg`)
}

function emitStrokeColor(ops: string[], hex: string): void {
	const [r, g, b] = hexToPdfRgb(hex)
	ops.push(`${fmtPdfNum(r)} ${fmtPdfNum(g)} ${fmtPdfNum(b)} RG`)
}

function emitBorderLine(
	ops: string[],
	x1: number,
	y1Top: number,
	x2: number,
	y2Top: number,
	pageH: number,
	border: BorderSpec,
): void {
	if (border.style === BorderStyle.None || border.widthPt <= 0) {
		return
	}

	const py1 = pageH - y1Top
	const py2 = pageH - y2Top
	const lineWidth = border.style === BorderStyle.Thick ? border.widthPt * 1.5 : border.widthPt

	ops.push('q')
	emitStrokeColor(ops, border.color)

	if (border.style === BorderStyle.Dotted) {
		ops.push(`[${fmtPdfNum(lineWidth)} ${fmtPdfNum(lineWidth * 1.5)}] 0 d`)
	}
	else if (border.style === BorderStyle.Dashed) {
		ops.push(`[${fmtPdfNum(lineWidth * 4)} ${fmtPdfNum(lineWidth * 2)}] 0 d`)
	}

	if (border.style === BorderStyle.Double) {
		const isHorizontal = Math.abs(py2 - py1) < 0.01
		const offset = border.widthPt * 0.9
		ops.push(`${fmtPdfNum(Math.max(0.4, border.widthPt * 0.6))} w`)
		if (isHorizontal) {
			ops.push(
				`${fmtPdfNum(x1)} ${fmtPdfNum(py1 + offset)} m ${fmtPdfNum(x2)} ${fmtPdfNum(py2 + offset)} l S`,
			)
			ops.push(
				`${fmtPdfNum(x1)} ${fmtPdfNum(py1 - offset)} m ${fmtPdfNum(x2)} ${fmtPdfNum(py2 - offset)} l S`,
			)
		}
		else {
			ops.push(
				`${fmtPdfNum(x1 - offset)} ${fmtPdfNum(py1)} m ${fmtPdfNum(x2 - offset)} ${fmtPdfNum(py2)} l S`,
			)
			ops.push(
				`${fmtPdfNum(x1 + offset)} ${fmtPdfNum(py1)} m ${fmtPdfNum(x2 + offset)} ${fmtPdfNum(py2)} l S`,
			)
		}
	}
	else {
		ops.push(`${fmtPdfNum(lineWidth)} w`)
		ops.push(`${fmtPdfNum(x1)} ${fmtPdfNum(py1)} m ${fmtPdfNum(x2)} ${fmtPdfNum(py2)} l S`)
	}

	ops.push('Q')
}

function emitTextFragment(
	ops: string[],
	frag: LayoutTextFragment,
	pageH: number,
	resolveFontSlot: (style: ResolvedRunStyle) => PdfFontSlot,
): void {
	const bg = frag.style.highlight ?? frag.style.shading
	if (bg) {
		const top = frag.baselineYPt - frag.ascentPt
		const h = frag.ascentPt + frag.descentPt
		ops.push('q')
		emitFillColor(ops, bg)
		ops.push(
			`${fmtPdfNum(frag.xPt)} ${fmtPdfNum(pageH - (top + h))} ` +
				`${fmtPdfNum(frag.widthPt)} ${fmtPdfNum(h)} re f`,
		)
		ops.push('Q')
	}

	const slot = resolveFontSlot(frag.style)
	const sizePt = getEffectiveFontSizePt(frag.style)
	const pdfY = pageH - frag.baselineYPt

	ops.push('BT')
	emitFillColor(ops, frag.style.color)
	ops.push(`/${slot.alias} ${fmtPdfNum(sizePt)} Tf`)
	if (frag.style.letterSpacingPt !== 0) {
		ops.push(`${fmtPdfNum(frag.style.letterSpacingPt)} Tc`)
	}
	ops.push(`1 0 0 1 ${fmtPdfNum(frag.xPt)} ${fmtPdfNum(pdfY)} Tm`)

	if (slot.kind === 'embedded') {
		const { hex, widthPtAt1Pt } = slot.embedded.encodeHexText(frag.text)
		const expectedWidth = widthPtAt1Pt * sizePt
		let scalePct = 100
		if (expectedWidth > 1 && frag.widthPt > 1) {
			const ratio = (frag.widthPt / expectedWidth) * 100
			if (Math.abs(ratio - 100) > 2) {
				scalePct = Math.max(88, Math.min(112, ratio))
			}
		}
		if (scalePct !== 100) {
			ops.push(`${fmtPdfNum(scalePct)} Tz`)
		}
		ops.push(`${hex} Tj`)
		if (scalePct !== 100) {
			ops.push('100 Tz')
		}
	}
	else {
		// Fit Standard-14 width to Canvas-measured widthPt so text never clips or overlaps runs.
		const estWidth = estimateStandard14WidthPt(frag.text, slot.baseFont, sizePt)
		let scalePct = 100
		if (estWidth > 1 && frag.widthPt > 1) {
			const ratio = (frag.widthPt / estWidth) * 100
			if (Math.abs(ratio - 100) > 2) {
				scalePct = Math.max(72, Math.min(118, ratio))
			}
		}
		if (scalePct !== 100) {
			ops.push(`${fmtPdfNum(scalePct)} Tz`)
		}
		ops.push(`${encodePdfWinAnsiString(frag.text)} Tj`)
		if (scalePct !== 100) {
			ops.push('100 Tz')
		}
	}

	if (frag.style.letterSpacingPt !== 0) {
		ops.push('0 Tc')
	}
	ops.push('ET')

	if (frag.style.underline !== UnderlineStyle.None) {
		const u = frag.style.underline
		const lw = Math.max(0.5, sizePt * (u === UnderlineStyle.Thick ? 0.11 : 0.065))
		const uy = pageH - (frag.baselineYPt + Math.max(1, sizePt * 0.14))
		ops.push('q')
		emitStrokeColor(ops, frag.style.underlineColor ?? frag.style.color)
		ops.push(`${fmtPdfNum(lw)} w`)
		if (u === UnderlineStyle.Dotted) {
			ops.push(`[${fmtPdfNum(lw * 1.5)} ${fmtPdfNum(lw * 2)}] 0 d`)
		}
		else if (u === UnderlineStyle.Dash) {
			ops.push(`[${fmtPdfNum(lw * 5)} ${fmtPdfNum(lw * 2.5)}] 0 d`)
		}
		ops.push(`${fmtPdfNum(frag.xPt)} ${fmtPdfNum(uy)} m ${fmtPdfNum(frag.xPt + frag.widthPt)} ${fmtPdfNum(uy)} l S`)
		if (u === UnderlineStyle.Double) {
			const uy2 = uy - Math.max(1.1, lw * 2)
			ops.push(`${fmtPdfNum(frag.xPt)} ${fmtPdfNum(uy2)} m ${fmtPdfNum(frag.xPt + frag.widthPt)} ${fmtPdfNum(uy2)} l S`)
		}
		ops.push('Q')
	}

	if (frag.style.strike || frag.style.doubleStrike) {
		const lw = Math.max(0.5, sizePt * 0.06)
		const sy = pageH - (frag.baselineYPt - sizePt * 0.3)
		ops.push('q')
		emitStrokeColor(ops, frag.style.color)
		ops.push(`${fmtPdfNum(lw)} w`)
		if (frag.style.doubleStrike) {
			const off = Math.max(0.9, lw * 1.4)
			ops.push(`${fmtPdfNum(frag.xPt)} ${fmtPdfNum(sy + off)} m ${fmtPdfNum(frag.xPt + frag.widthPt)} ${fmtPdfNum(sy + off)} l S`)
			ops.push(`${fmtPdfNum(frag.xPt)} ${fmtPdfNum(sy - off)} m ${fmtPdfNum(frag.xPt + frag.widthPt)} ${fmtPdfNum(sy - off)} l S`)
		}
		else {
			ops.push(`${fmtPdfNum(frag.xPt)} ${fmtPdfNum(sy)} m ${fmtPdfNum(frag.xPt + frag.widthPt)} ${fmtPdfNum(sy)} l S`)
		}
		ops.push('Q')
	}
}

function emitImageBox(
	ops: string[],
	xPt: number,
	yTopPt: number,
	widthPt: number,
	heightPt: number,
	mediaId: string,
	pageH: number,
	imageMap: ReadonlyMap<string, PdfImageSlot>,
): void {
	const pdfBottomY = pageH - (yTopPt + heightPt)
	const slot = imageMap.get(mediaId)
	if (slot) {
		ops.push('q')
		ops.push(
			`${fmtPdfNum(widthPt)} 0 0 ${fmtPdfNum(heightPt)} ${fmtPdfNum(xPt)} ${fmtPdfNum(pdfBottomY)} cm`,
		)
		ops.push(`/${slot.alias} Do`)
		ops.push('Q')
		return
	}

	ops.push('q')
	ops.push('0.92 0.94 0.96 rg 0.55 0.62 0.7 RG 0.75 w [3 3] 0 d')
	ops.push(`${fmtPdfNum(xPt)} ${fmtPdfNum(pdfBottomY)} ${fmtPdfNum(widthPt)} ${fmtPdfNum(heightPt)} re B`)
	ops.push('Q')
}

function emitParagraphBlock(
	ops: string[],
	block: LayoutParagraphBlock,
	pageH: number,
	resolveFontSlot: (style: ResolvedRunStyle) => PdfFontSlot,
	imageMap: ReadonlyMap<string, PdfImageSlot>,
): void {
	if (block.style.shading) {
		ops.push('q')
		emitFillColor(ops, block.style.shading)
		ops.push(
			`${fmtPdfNum(block.xPt)} ${fmtPdfNum(pageH - (block.yPt + block.heightPt))} ` +
				`${fmtPdfNum(block.widthPt)} ${fmtPdfNum(block.heightPt)} re f`,
		)
		ops.push('Q')
	}

	const bdr = block.style.borders
	if (bdr) {
		if (bdr.top) {
			emitBorderLine(ops, block.xPt, block.yPt - bdr.top.spacePt, block.xPt + block.widthPt, block.yPt - bdr.top.spacePt, pageH, bdr.top)
		}
		if (bdr.bottom) {
			const by = block.yPt + block.heightPt + bdr.bottom.spacePt
			emitBorderLine(ops, block.xPt, by, block.xPt + block.widthPt, by, pageH, bdr.bottom)
		}
		if (bdr.left) {
			const lx = block.xPt - bdr.left.spacePt
			emitBorderLine(ops, lx, block.yPt, lx, block.yPt + block.heightPt, pageH, bdr.left)
		}
		if (bdr.right) {
			const rx = block.xPt + block.widthPt + bdr.right.spacePt
			emitBorderLine(ops, rx, block.yPt, rx, block.yPt + block.heightPt, pageH, bdr.right)
		}
	}

	for (const line of block.lines) {
		for (const frag of line.fragments) {
			if (frag.kind === 'image') {
				const img: LayoutImageFragment = frag
				emitImageBox(ops, img.xPt, img.yPt, img.widthPt, img.heightPt, img.mediaId, pageH, imageMap)
			}
			else {
				emitTextFragment(ops, frag, pageH, resolveFontSlot)
			}
		}
	}
}

function emitTableBlock(
	ops: string[],
	table: LayoutTableBlock,
	pageH: number,
	resolveFontSlot: (style: ResolvedRunStyle) => PdfFontSlot,
	imageMap: ReadonlyMap<string, PdfImageSlot>,
): void {
	for (const cell of table.cells) {
		if (cell.shading) {
			ops.push('q')
			emitFillColor(ops, cell.shading)
			ops.push(
				`${fmtPdfNum(cell.xPt)} ${fmtPdfNum(pageH - (cell.yPt + cell.heightPt))} ` +
					`${fmtPdfNum(cell.widthPt)} ${fmtPdfNum(cell.heightPt)} re f`,
			)
			ops.push('Q')
		}
	}

	for (const cell of table.cells) {
		ops.push('q')
		ops.push(
			`${fmtPdfNum(cell.xPt)} ${fmtPdfNum(pageH - (cell.yPt + cell.heightPt))} ` +
				`${fmtPdfNum(cell.widthPt)} ${fmtPdfNum(cell.heightPt)} re W n`,
		)
		for (const inner of cell.blocks) {
			emitLayoutBlock(ops, inner, pageH, resolveFontSlot, imageMap)
		}
		ops.push('Q')
	}

	for (const cell of table.cells) {
		const x1 = cell.xPt
		const y1 = cell.yPt
		const x2 = cell.xPt + cell.widthPt
		const y2 = cell.yPt + cell.heightPt
		if (cell.borders.top) {
			emitBorderLine(ops, x1, y1, x2, y1, pageH, cell.borders.top)
		}
		if (cell.borders.bottom) {
			emitBorderLine(ops, x1, y2, x2, y2, pageH, cell.borders.bottom)
		}
		if (cell.borders.left) {
			emitBorderLine(ops, x1, y1, x1, y2, pageH, cell.borders.left)
		}
		if (cell.borders.right) {
			emitBorderLine(ops, x2, y1, x2, y2, pageH, cell.borders.right)
		}
	}
}

function emitLayoutBlock(
	ops: string[],
	block: LayoutBlock,
	pageH: number,
	resolveFontSlot: (style: ResolvedRunStyle) => PdfFontSlot,
	imageMap: ReadonlyMap<string, PdfImageSlot>,
): void {
	if (block.kind === 'paragraph') {
		emitParagraphBlock(ops, block, pageH, resolveFontSlot, imageMap)
	}
	else if (block.kind === 'table') {
		emitTableBlock(ops, block, pageH, resolveFontSlot, imageMap)
	}
}

/** Options for `exportVectorPdf`. */
export interface VectorPdfOptions {
	readonly title?: string
	readonly author?: string
	readonly media?: ReadonlyMap<string, MediaAsset>
	readonly decodedImages?: ReadonlyMap<string, CanvasImageSource>
	/**
	 * Explicit TrueType (`.ttf`) font binaries keyed by font family name (e.g. `"Segoe UI"`)
	 * or exact face key (`"segoe ui|700|normal"`).
	 */
	readonly fonts?: Readonly<Record<string, Uint8Array>>
	/** De-obfuscated embedded fonts from `DocxDocument.embeddedFonts`. */
	readonly embeddedFonts?: readonly EmbeddedFontAsset[]
	/**
	 * When `true` in Chromium browsers (Chrome/Edge), queries `window.queryLocalFonts()`
	 * to embed installed OS TrueType fonts for exact vector fidelity.
	 */
	readonly useLocalFonts?: boolean
	/** JPEG quality (`0..1`) when re-encoding opaque/large non-JPEG images. Defaults to `0.85`. */
	readonly imageQuality?: number
	/** Maximum DPI for downsampling oversized non-JPEG images relative to layout size. Defaults to `200`. */
	readonly maxImageDpi?: number
}

async function resolveTrueTypeBinaries(
	requests: readonly FontFaceRequest[],
	options: VectorPdfOptions,
): Promise<Map<string, Uint8Array>> {
	const resolved = new Map<string, Uint8Array>()

	// Tier 1: Caller-supplied fonts map
	if (options.fonts) {
		const lowerMap = new Map<string, Uint8Array>()
		for (const [k, v] of Object.entries(options.fonts)) {
			lowerMap.set(k.trim().toLowerCase(), v)
		}
		for (const req of requests) {
			const exact = lowerMap.get(req.key) ?? lowerMap.get(req.family.trim().toLowerCase())
			if (exact && TrueTypeFont.isTrueType(exact)) {
				resolved.set(req.key, exact)
			}
		}
	}

	// Tier 2: Embedded fonts extracted from the .docx (word/fonts/*.odttf)
	if (options.embeddedFonts && options.embeddedFonts.length > 0) {
		for (const asset of options.embeddedFonts) {
			if (!TrueTypeFont.isTrueType(asset.bytes)) {
				continue
			}
			const key = makeFontKey(asset.family, asset.weight === '700', asset.style === 'italic')
			if (!resolved.has(key)) {
				resolved.set(key, asset.bytes)
			}
		}
	}

	// Tier 3: Chromium Local Font Access API (window.queryLocalFonts)
	if (options.useLocalFonts) {
		const missing = requests.filter(r => !resolved.has(r.key))
		if (missing.length > 0) {
			const local = await queryMatchingLocalFonts(missing)
			for (const [k, bytes] of local) {
				resolved.set(k, bytes)
			}
		}
	}

	return resolved
}

/**
 * Generates a pure vector PDF 1.4 binary directly from a `LayoutResult`.
 * Embeds real TrueType fonts (`CIDFontType2` + `/ToUnicode`) when available via
 * `options.fonts`, `doc.embeddedFonts`, or Chromium `useLocalFonts`, and falls back
 * cleanly to width-matched Standard 14 fonts.
 */
export async function exportVectorPdf(
	layout: LayoutResult,
	options: VectorPdfOptions = {},
): Promise<Uint8Array> {
	const writer = new PdfWriter()
	const catalogId = writer.allocId()
	const pagesId = writer.allocId()

	const usedRequests = collectUsedFontRequests(layout)
	const ttfBinaries = await resolveTrueTypeBinaries(usedRequests, options)

	const embeddedSlots = new Map<string, EmbeddedFontSlot>()
	const standardSlots = new Map<string, StandardFontSlot>()
	let nextFontIndex = 1

	for (const req of usedRequests) {
		const bytes = ttfBinaries.get(req.key)
		if (!bytes) {
			continue
		}
		const parsed = TrueTypeFont.parse(bytes)
		if (!parsed) {
			continue
		}
		const alias = `F${nextFontIndex++}`
		const objId = writer.allocId()
		const embedded = new PdfEmbeddedTrueTypeFont(
			alias,
			objId,
			req.family,
			req.bold,
			req.italic,
			parsed,
		)
		embeddedSlots.set(req.key, { kind: 'embedded', alias, objId, embedded })
	}

	const resolveFontSlot = (style: ResolvedRunStyle): PdfFontSlot => {
		const key = makeFontKey(style.fontFamily, style.bold, style.italic)
		const embedded = embeddedSlots.get(key)
		if (embedded) {
			return embedded
		}

		const baseFont = resolveStandard14FontName(style)
		const existing = standardSlots.get(baseFont)
		if (existing) {
			return existing
		}
		const alias = `F${nextFontIndex++}`
		const objId = writer.addObject(
			`<< /Type /Font /Subtype /Type1 /BaseFont /${baseFont} /Encoding /WinAnsiEncoding >>`,
		)
		const slot: StandardFontSlot = { kind: 'standard', alias, baseFont, objId }
		standardSlots.set(baseFont, slot)
		return slot
	}

	const usedMediaSizes = collectUsedMediaDisplaySizes(layout)
	const imageQuality = options.imageQuality ?? 0.85
	const maxImageDpi = options.maxImageDpi ?? 200

	let ownedCache: DecodedImageCache | null = null
	let decodedImages = options.decodedImages
	if (!decodedImages && options.media && options.media.size > 0 && typeof document !== 'undefined') {
		ownedCache = await DecodedImageCache.fromMediaMap(options.media)
		decodedImages = ownedCache.images
	}

	const imageSlots = new Map<string, PdfImageSlot>()
	try {
		if (options.media) {
			for (const [id, asset] of options.media) {
				const displaySize = usedMediaSizes.get(id)
				if (!displaySize) {
					continue
				}
				const objId = await embedMediaAsset(
					writer,
					asset,
					decodedImages,
					displaySize,
					imageQuality,
					maxImageDpi,
				)
				if (objId !== undefined) {
					imageSlots.set(id, { alias: `Im${imageSlots.size + 1}`, objId })
				}
			}
		}
	}
	finally {
		ownedCache?.dispose()
	}

	const pageEntries: {
		readonly page: LayoutPage
		readonly contentId: number
		readonly annotIds: number[]
	}[] = []

	for (const page of layout.pages) {
		const ops: string[] = []
		const pageH = page.heightPt

		ops.push(`1 1 1 rg 0 0 ${fmtPdfNum(page.widthPt)} ${fmtPdfNum(pageH)} re f`)

		if (page.backgroundFloats) {
			for (const flt of page.backgroundFloats) {
				emitImageBox(ops, flt.xPt, flt.yPt, flt.widthPt, flt.heightPt, flt.mediaId, pageH, imageSlots)
			}
		}

		for (const block of page.headerBlocks) {
			emitLayoutBlock(ops, block, pageH, resolveFontSlot, imageSlots)
		}
		for (const block of page.blocks) {
			emitLayoutBlock(ops, block, pageH, resolveFontSlot, imageSlots)
		}
		for (const block of page.footerBlocks) {
			emitLayoutBlock(ops, block, pageH, resolveFontSlot, imageSlots)
		}

		if (page.foregroundFloats) {
			for (const flt of page.foregroundFloats) {
				emitImageBox(ops, flt.xPt, flt.yPt, flt.widthPt, flt.heightPt, flt.mediaId, pageH, imageSlots)
			}
		}

		const contentId = await writer.addCompressedStream(ops.join('\n'))
		const annotIds = addLinkAnnotationsToPdf(writer, page)
		pageEntries.push({ page, contentId, annotIds })
	}

	// Finalize all embedded TrueType fonts now that all used GIDs across all pages are recorded.
	for (const slot of embeddedSlots.values()) {
		await slot.embedded.finalize(writer)
	}

	const allFontRefs: string[] = []
	for (const slot of embeddedSlots.values()) {
		allFontRefs.push(`/${slot.alias} ${slot.objId} 0 R`)
	}
	for (const slot of standardSlots.values()) {
		allFontRefs.push(`/${slot.alias} ${slot.objId} 0 R`)
	}
	const fontDictEntries = allFontRefs.join(' ')
	const xobjDictEntries = Array.from(imageSlots.values())
		.map(im => `/${im.alias} ${im.objId} 0 R`)
		.join(' ')

	const resourcesParts: string[] = []
	if (fontDictEntries) {
		resourcesParts.push(`/Font << ${fontDictEntries} >>`)
	}
	if (xobjDictEntries) {
		resourcesParts.push(`/XObject << ${xobjDictEntries} >>`)
	}
	const resourcesStr = resourcesParts.join(' ')

	const pageIds: number[] = []
	for (const entry of pageEntries) {
		const annotsEntry =
			entry.annotIds.length > 0
				? ` /Annots [${entry.annotIds.map(id => `${id} 0 R`).join(' ')}]`
				: ''

		const pageId = writer.addObject(
			`<< /Type /Page /Parent ${pagesId} 0 R ` +
				`/MediaBox [0 0 ${fmtPdfNum(entry.page.widthPt)} ${fmtPdfNum(entry.page.heightPt)}] ` +
				`/Resources << ${resourcesStr} >> ` +
				`/Contents ${entry.contentId} 0 R${annotsEntry} >>`,
		)
		pageIds.push(pageId)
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
