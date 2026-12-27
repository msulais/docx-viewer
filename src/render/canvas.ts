import { buildCanvasFont, getEffectiveFontSizePt } from '../layout/measurer.ts'
import type {
	LayoutBlock,
	LayoutFloatingImage,
	LayoutImageFragment,
	LayoutPage,
	LayoutParagraphBlock,
	LayoutPlaceholderBlock,
	LayoutTableBlock,
	LayoutTextFragment,
} from '../model/layout.ts'
import { BorderStyle, UnderlineStyle } from '../model/style.ts'
import type { BorderSpec } from '../model/style.ts'
import { ptToCssPx } from '../ooxml/units.ts'
import type { SearchHighlightRect } from '../viewer/search.ts'

const PT_TO_PX = 96 / 72

/** Rendering options for `renderPageToCanvas`. */
export interface CanvasRenderOptions {
	/** Zoom multiplier (`1` = 100% at 96 DPI). Defaults to `1`. */
	readonly zoom?: number
	/** Backing-store pixel ratio for HiDPI/Retina sharpness. Defaults to `window.devicePixelRatio || 1`. */
	readonly devicePixelRatio?: number
	/** Page paper fill color. Defaults to `'#FFFFFF'`. */
	readonly backgroundColor?: string
	/** Draws margin guides, paragraph bounds, and text baselines for layout inspection. */
	readonly debugOverlay?: boolean
	/** Optional decoded image sources keyed by `mediaId` for painting inline pictures. */
	readonly images?: ReadonlyMap<string, CanvasImageSource>
	/** Optional search highlight rectangles painted over the page. */
	readonly highlights?: readonly SearchHighlightRect[]
}

function drawBorderStroke(
	ctx: CanvasRenderingContext2D,
	x1: number,
	y1: number,
	x2: number,
	y2: number,
	border: BorderSpec,
): void {
	if (border.style === BorderStyle.None || border.widthPt <= 0) {
		return
	}

	ctx.save()
	ctx.strokeStyle = border.color
	ctx.lineWidth = border.style === BorderStyle.Thick ? border.widthPt * 1.5 : border.widthPt

	if (border.style === BorderStyle.Dotted) {
		ctx.setLineDash([border.widthPt, border.widthPt * 1.5])
	}
	else if (border.style === BorderStyle.Dashed) {
		ctx.setLineDash([border.widthPt * 4, border.widthPt * 2])
	}

	if (border.style === BorderStyle.Double) {
		const isHorizontal = Math.abs(y2 - y1) < 0.01
		const offset = border.widthPt * 0.9
		ctx.lineWidth = Math.max(0.4, border.widthPt * 0.6)
		ctx.beginPath()
		if (isHorizontal) {
			ctx.moveTo(x1, y1 - offset)
			ctx.lineTo(x2, y2 - offset)
			ctx.moveTo(x1, y1 + offset)
			ctx.lineTo(x2, y2 + offset)
		}
		else {
			ctx.moveTo(x1 - offset, y1)
			ctx.lineTo(x2 - offset, y2)
			ctx.moveTo(x1 + offset, y1)
			ctx.lineTo(x2 + offset, y2)
		}
		ctx.stroke()
	}
	else {
		ctx.beginPath()
		ctx.moveTo(x1, y1)
		ctx.lineTo(x2, y2)
		ctx.stroke()
	}

	ctx.restore()
}

function drawUnderline(ctx: CanvasRenderingContext2D, frag: LayoutTextFragment): void {
	const u = frag.style.underline
	if (u === UnderlineStyle.None) {
		return
	}

	const sizePt = getEffectiveFontSizePt(frag.style)
	const lineWidth = Math.max(0.5, sizePt * (u === UnderlineStyle.Thick ? 0.11 : 0.065))
	const y = frag.baselineYPt + Math.max(1, sizePt * 0.14)
	const x1 = frag.xPt
	const x2 = frag.xPt + frag.widthPt

	ctx.save()
	ctx.strokeStyle = frag.style.underlineColor ?? frag.style.color
	ctx.lineWidth = lineWidth

	if (u === UnderlineStyle.Dotted) {
		ctx.setLineDash([lineWidth * 1.5, lineWidth * 2])
	}
	else if (u === UnderlineStyle.Dash) {
		ctx.setLineDash([lineWidth * 5, lineWidth * 2.5])
	}

	if (u === UnderlineStyle.Double) {
		const gap = Math.max(1.1, lineWidth * 2)
		ctx.beginPath()
		ctx.moveTo(x1, y)
		ctx.lineTo(x2, y)
		ctx.moveTo(x1, y + gap)
		ctx.lineTo(x2, y + gap)
		ctx.stroke()
	}
	else if (u === UnderlineStyle.Wave) {
		const amp = Math.max(0.8, lineWidth * 1.1)
		const halfPeriod = Math.max(2, amp * 2)
		ctx.beginPath()
		ctx.moveTo(x1, y)
		let x = x1
		let dir = 1
		while (x < x2) {
			const nextX = Math.min(x2, x + halfPeriod)
			const midX = (x + nextX) / 2
			ctx.quadraticCurveTo(midX, y + amp * dir, nextX, y)
			x = nextX
			dir = -dir
		}
		ctx.stroke()
	}
	else {
		ctx.beginPath()
		ctx.moveTo(x1, y)
		ctx.lineTo(x2, y)
		ctx.stroke()
	}

	ctx.restore()
}

function drawStrikethrough(ctx: CanvasRenderingContext2D, frag: LayoutTextFragment): void {
	if (!frag.style.strike && !frag.style.doubleStrike) {
		return
	}

	const sizePt = getEffectiveFontSizePt(frag.style)
	const lineWidth = Math.max(0.5, sizePt * 0.06)
	const y = frag.baselineYPt - sizePt * 0.3
	const x1 = frag.xPt
	const x2 = frag.xPt + frag.widthPt

	ctx.save()
	ctx.strokeStyle = frag.style.color
	ctx.lineWidth = lineWidth
	ctx.beginPath()
	if (frag.style.doubleStrike) {
		const offset = Math.max(0.9, lineWidth * 1.4)
		ctx.moveTo(x1, y - offset)
		ctx.lineTo(x2, y - offset)
		ctx.moveTo(x1, y + offset)
		ctx.lineTo(x2, y + offset)
	}
	else {
		ctx.moveTo(x1, y)
		ctx.lineTo(x2, y)
	}
	ctx.stroke()
	ctx.restore()
}

function drawTextFragment(ctx: CanvasRenderingContext2D, frag: LayoutTextFragment): void {
	const bg = frag.style.highlight ?? frag.style.shading
	if (bg) {
		ctx.fillStyle = bg
		ctx.fillRect(
			frag.xPt,
			frag.baselineYPt - frag.ascentPt,
			frag.widthPt,
			frag.ascentPt + frag.descentPt,
		)
	}

	ctx.font = buildCanvasFont(frag.style, false)
	ctx.fillStyle = frag.style.color
	ctx.textBaseline = 'alphabetic'
	ctx.textAlign = 'left'

	if (frag.style.letterSpacingPt !== 0 && frag.text.length > 1) {
		let x = frag.xPt
		for (const ch of Array.from(frag.text)) {
			ctx.fillText(ch, x, frag.baselineYPt)
			x += ctx.measureText(ch).width + frag.style.letterSpacingPt
		}
	}
	else {
		ctx.fillText(frag.text, frag.xPt, frag.baselineYPt)
	}

	drawUnderline(ctx, frag)
	drawStrikethrough(ctx, frag)
}

function drawImageFragment(
	ctx: CanvasRenderingContext2D,
	frag: LayoutImageFragment,
	images: ReadonlyMap<string, CanvasImageSource> | undefined,
): void {
	const source = images?.get(frag.mediaId)
	if (source) {
		ctx.drawImage(source, frag.xPt, frag.yPt, frag.widthPt, frag.heightPt)
		return
	}

	ctx.save()
	ctx.fillStyle = 'rgba(148, 163, 184, 0.16)'
	ctx.fillRect(frag.xPt, frag.yPt, frag.widthPt, frag.heightPt)
	ctx.strokeStyle = 'rgba(100, 116, 139, 0.7)'
	ctx.lineWidth = 0.75
	ctx.setLineDash([3, 3])
	ctx.strokeRect(frag.xPt, frag.yPt, frag.widthPt, frag.heightPt)
	ctx.setLineDash([])
	ctx.fillStyle = '#475569'
	ctx.font = 'italic 8px sans-serif'
	ctx.textAlign = 'center'
	ctx.textBaseline = 'middle'
	const label = frag.altText || frag.mediaId
	ctx.fillText(label, frag.xPt + frag.widthPt / 2, frag.yPt + frag.heightPt / 2, frag.widthPt - 8)
	ctx.restore()
}

function drawParagraphBlock(
	ctx: CanvasRenderingContext2D,
	block: LayoutParagraphBlock,
	images: ReadonlyMap<string, CanvasImageSource> | undefined,
	debugOverlay: boolean,
): void {
	if (block.style.shading) {
		ctx.fillStyle = block.style.shading
		ctx.fillRect(block.xPt, block.yPt, block.widthPt, block.heightPt)
	}

	const borders = block.style.borders
	if (borders) {
		if (borders.top) {
			const pad = borders.top.spacePt
			drawBorderStroke(
				ctx,
				block.xPt,
				block.yPt - pad,
				block.xPt + block.widthPt,
				block.yPt - pad,
				borders.top,
			)
		}
		if (borders.bottom) {
			const pad = borders.bottom.spacePt
			drawBorderStroke(
				ctx,
				block.xPt,
				block.yPt + block.heightPt + pad,
				block.xPt + block.widthPt,
				block.yPt + block.heightPt + pad,
				borders.bottom,
			)
		}
		if (borders.left) {
			const pad = borders.left.spacePt
			drawBorderStroke(
				ctx,
				block.xPt - pad,
				block.yPt,
				block.xPt - pad,
				block.yPt + block.heightPt,
				borders.left,
			)
		}
		if (borders.right) {
			const pad = borders.right.spacePt
			drawBorderStroke(
				ctx,
				block.xPt + block.widthPt + pad,
				block.yPt,
				block.xPt + block.widthPt + pad,
				block.yPt + block.heightPt,
				borders.right,
			)
		}
	}

	for (const line of block.lines) {
		for (const frag of line.fragments) {
			if (frag.kind === 'image') {
				drawImageFragment(ctx, frag, images)
			}
			else {
				drawTextFragment(ctx, frag)
			}
		}

		if (debugOverlay) {
			ctx.save()
			ctx.strokeStyle = 'rgba(239, 68, 68, 0.45)'
			ctx.lineWidth = 0.5
			ctx.beginPath()
			const baselineY = line.yPt + line.baselineOffsetPt
			ctx.moveTo(line.xPt, baselineY)
			ctx.lineTo(line.xPt + line.widthPt, baselineY)
			ctx.stroke()
			ctx.restore()
		}
	}

	if (debugOverlay) {
		ctx.save()
		ctx.strokeStyle = 'rgba(22, 163, 74, 0.5)'
		ctx.lineWidth = 0.5
		ctx.strokeRect(block.xPt, block.yPt, block.widthPt, block.heightPt)
		ctx.restore()
	}
}

function drawPlaceholderBlock(
	ctx: CanvasRenderingContext2D,
	block: LayoutPlaceholderBlock,
): void {
	ctx.save()
	ctx.fillStyle = 'rgba(148, 163, 184, 0.14)'
	ctx.fillRect(block.xPt, block.yPt, block.widthPt, block.heightPt)
	ctx.strokeStyle = 'rgba(100, 116, 139, 0.6)'
	ctx.lineWidth = 0.75
	ctx.setLineDash([4, 3])
	ctx.strokeRect(block.xPt, block.yPt, block.widthPt, block.heightPt)
	ctx.setLineDash([])
	ctx.fillStyle = '#475569'
	ctx.font = 'italic 9px sans-serif'
	ctx.textBaseline = 'middle'
	ctx.fillText(block.label, block.xPt + 8, block.yPt + block.heightPt / 2)
	ctx.restore()
}

function drawTableBlock(
	ctx: CanvasRenderingContext2D,
	table: LayoutTableBlock,
	images: ReadonlyMap<string, CanvasImageSource> | undefined,
	debugOverlay: boolean,
): void {
	// Pass 1: Cell backgrounds
	for (const cell of table.cells) {
		if (cell.shading) {
			ctx.fillStyle = cell.shading
			ctx.fillRect(cell.xPt, cell.yPt, cell.widthPt, cell.heightPt)
		}
	}

	// Pass 2: Cell contents (paragraphs and nested tables)
	for (const cell of table.cells) {
		ctx.save()
		ctx.beginPath()
		ctx.rect(cell.xPt, cell.yPt, cell.widthPt, cell.heightPt)
		ctx.clip()
		for (const inner of cell.blocks) {
			drawLayoutBlock(ctx, inner, images, debugOverlay)
		}
		ctx.restore()
	}

	// Pass 3: Cell borders painted above backgrounds for clean corners
	for (const cell of table.cells) {
		const x1 = cell.xPt
		const y1 = cell.yPt
		const x2 = cell.xPt + cell.widthPt
		const y2 = cell.yPt + cell.heightPt
		if (cell.borders.top) {
			drawBorderStroke(ctx, x1, y1, x2, y1, cell.borders.top)
		}
		if (cell.borders.bottom) {
			drawBorderStroke(ctx, x1, y2, x2, y2, cell.borders.bottom)
		}
		if (cell.borders.left) {
			drawBorderStroke(ctx, x1, y1, x1, y2, cell.borders.left)
		}
		if (cell.borders.right) {
			drawBorderStroke(ctx, x2, y1, x2, y2, cell.borders.right)
		}

		if (debugOverlay) {
			ctx.save()
			ctx.strokeStyle = 'rgba(147, 51, 234, 0.4)'
			ctx.lineWidth = 0.5
			ctx.strokeRect(x1, y1, cell.widthPt, cell.heightPt)
			ctx.restore()
		}
	}
}

function drawLayoutBlock(
	ctx: CanvasRenderingContext2D,
	block: LayoutBlock,
	images: ReadonlyMap<string, CanvasImageSource> | undefined,
	debugOverlay: boolean,
): void {
	if (block.kind === 'paragraph') {
		drawParagraphBlock(ctx, block, images, debugOverlay)
	}
	else if (block.kind === 'table') {
		drawTableBlock(ctx, block, images, debugOverlay)
	}
	else {
		drawPlaceholderBlock(ctx, block)
	}
}

function drawFloatingImage(
	ctx: CanvasRenderingContext2D,
	flt: LayoutFloatingImage,
	images: ReadonlyMap<string, CanvasImageSource> | undefined,
): void {
	drawImageFragment(
		ctx,
		{
			kind: 'image',
			xPt: flt.xPt,
			yPt: flt.yPt,
			widthPt: flt.widthPt,
			heightPt: flt.heightPt,
			mediaId: flt.mediaId,
			altText: flt.altText,
			hyperlink: flt.hyperlink,
		},
		images,
	)
}

function drawMarginGuides(ctx: CanvasRenderingContext2D, page: LayoutPage): void {
	const m = page.margins
	ctx.save()
	ctx.strokeStyle = 'rgba(37, 99, 235, 0.45)'
	ctx.lineWidth = 0.6
	ctx.setLineDash([4, 4])
	ctx.strokeRect(
		m.leftPt,
		m.topPt,
		page.widthPt - m.leftPt - m.rightPt,
		page.heightPt - m.topPt - m.bottomPt,
	)
	ctx.restore()
}

/**
 * Renders a laid-out `LayoutPage` onto an HTML5 `<canvas>` with HiDPI scaling.
 * All internal drawing operates directly in typographic points (`pt`).
 */
export function renderPageToCanvas(
	page: LayoutPage,
	canvas: HTMLCanvasElement,
	options: CanvasRenderOptions = {},
): void {
	const zoom = options.zoom ?? 1
	const dpr =
		options.devicePixelRatio ??
		(typeof window !== 'undefined' ? window.devicePixelRatio || 1 : 1)
	const bg = options.backgroundColor ?? '#FFFFFF'
	const debugOverlay = options.debugOverlay ?? false

	const cssWidth = ptToCssPx(page.widthPt, zoom)
	const cssHeight = ptToCssPx(page.heightPt, zoom)

	canvas.style.width = `${cssWidth}px`
	canvas.style.height = `${cssHeight}px`
	canvas.width = Math.max(1, Math.round(cssWidth * dpr))
	canvas.height = Math.max(1, Math.round(cssHeight * dpr))

	const ctx = canvas.getContext('2d')
	if (!ctx) {
		return
	}

	const scale = PT_TO_PX * zoom * dpr
	ctx.setTransform(scale, 0, 0, scale, 0, 0)

	ctx.fillStyle = bg
	ctx.fillRect(0, 0, page.widthPt, page.heightPt)

	if (page.backgroundFloats) {
		for (const flt of page.backgroundFloats) {
			drawFloatingImage(ctx, flt, options.images)
		}
	}

	for (const block of page.headerBlocks) {
		drawLayoutBlock(ctx, block, options.images, debugOverlay)
	}

	for (const block of page.blocks) {
		drawLayoutBlock(ctx, block, options.images, debugOverlay)
	}

	for (const block of page.footerBlocks) {
		drawLayoutBlock(ctx, block, options.images, debugOverlay)
	}

	if (page.foregroundFloats) {
		for (const flt of page.foregroundFloats) {
			drawFloatingImage(ctx, flt, options.images)
		}
	}

	if (options.highlights && options.highlights.length > 0) {
		ctx.save()
		for (const rect of options.highlights) {
			ctx.fillStyle = rect.isActive
				? 'rgba(249, 115, 22, 0.45)'
				: 'rgba(250, 204, 21, 0.42)'
			ctx.fillRect(rect.xPt, rect.yPt, rect.widthPt, rect.heightPt)
			if (rect.isActive) {
				ctx.strokeStyle = 'rgba(234, 88, 12, 0.9)'
				ctx.lineWidth = 0.8
				ctx.strokeRect(rect.xPt, rect.yPt, rect.widthPt, rect.heightPt)
			}
		}
		ctx.restore()
	}

	if (debugOverlay) {
		drawMarginGuides(ctx, page)
	}
}
