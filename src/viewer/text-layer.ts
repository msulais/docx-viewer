import { getEffectiveFontSizePt, resolveFontStack } from '../layout/measurer.ts'
import type { LayoutBlock, LayoutPage, LayoutTextFragment } from '../model/layout.ts'
import { ptToCssPx } from '../ooxml/units.ts'

const TEXT_LAYER_CLASS = 'docx-viewer-text-layer'
const TEXT_LAYER_STYLE_ID = 'docx-viewer-text-layer-style'

function ensureTextLayerStyles(): void {
	if (typeof document === 'undefined' || !document.head) {
		return
	}
	if (document.getElementById(TEXT_LAYER_STYLE_ID)) {
		return
	}
	const style = document.createElement('style')
	style.id = TEXT_LAYER_STYLE_ID
	style.textContent =
		`.${TEXT_LAYER_CLASS} { color: transparent; }\n` +
		`.${TEXT_LAYER_CLASS} ::selection { color: transparent !important; background: rgba(37, 99, 235, 0.28) !important; }\n` +
		`.${TEXT_LAYER_CLASS} ::-moz-selection { color: transparent !important; background: rgba(37, 99, 235, 0.28) !important; }\n`
	document.head.appendChild(style)
}

interface PendingSpanFit {
	readonly span: HTMLSpanElement
	readonly targetWidthPx: number
}

function appendTextSpan(
	frag: LayoutTextFragment,
	zoom: number,
	target: DocumentFragment,
	fits: PendingSpanFit[],
): void {
	if (frag.text.length === 0) {
		return
	}

	const span = document.createElement('span')
	const targetWidthPx = ptToCssPx(frag.widthPt, zoom)
	const boxHeightPx = ptToCssPx(frag.ascentPt + frag.descentPt, zoom)

	span.textContent = frag.text
	span.style.position = 'absolute'
	span.style.left = `${ptToCssPx(frag.xPt, zoom)}px`
	span.style.top = `${ptToCssPx(frag.baselineYPt - frag.ascentPt, zoom)}px`
	span.style.height = `${boxHeightPx}px`
	span.style.lineHeight = `${boxHeightPx}px`
	span.style.fontFamily = resolveFontStack(frag.style.fontFamily)
	span.style.fontSize = `${ptToCssPx(getEffectiveFontSizePt(frag.style), zoom)}px`
	span.style.fontWeight = frag.style.bold ? '700' : '400'
	span.style.fontStyle = frag.style.italic ? 'italic' : 'normal'
	if (frag.style.smallCaps) {
		span.style.fontVariant = 'small-caps'
	}
	if (frag.style.letterSpacingPt !== 0) {
		span.style.letterSpacing = `${ptToCssPx(frag.style.letterSpacingPt, zoom)}px`
	}
	span.style.whiteSpace = 'pre'
	span.style.color = 'transparent'
	span.style.userSelect = 'text'
	span.style.webkitUserSelect = 'text'
	span.style.transformOrigin = '0% 0%'

	target.appendChild(span)
	fits.push({ span, targetWidthPx })
}

function appendBlockTextSpans(
	blocks: readonly LayoutBlock[],
	zoom: number,
	target: DocumentFragment,
	fits: PendingSpanFit[],
): void {
	for (const block of blocks) {
		if (block.kind === 'paragraph') {
			for (const line of block.lines) {
				for (const frag of line.fragments) {
					if (frag.kind === 'text') {
						appendTextSpan(frag, zoom, target, fits)
					}
				}
			}
		}
		else if (block.kind === 'table') {
			for (const cell of block.cells) {
				appendBlockTextSpans(cell.blocks, zoom, target, fits)
			}
		}
	}
}

/**
 * Populates a transparent, selectable DOM text overlay aligned over a rendered page `<canvas>`
 * so users can select and copy text natively without duplicating Canvas glyphs.
 */
export function renderTextLayer(
	page: LayoutPage,
	layerEl: HTMLDivElement,
	zoom: number,
): void {
	ensureTextLayerStyles()
	layerEl.classList.add(TEXT_LAYER_CLASS)

	const fragment = document.createDocumentFragment()
	const fits: PendingSpanFit[] = []
	appendBlockTextSpans(page.headerBlocks, zoom, fragment, fits)
	appendBlockTextSpans(page.blocks, zoom, fragment, fits)
	appendBlockTextSpans(page.footerBlocks, zoom, fragment, fits)
	layerEl.replaceChildren(fragment)

	// Single batched read then write pass to match DOM span widths exactly to Canvas widths.
	const actualWidths = fits.map(item => item.span.getBoundingClientRect().width)
	for (let i = 0; i < fits.length; i++) {
		const { span, targetWidthPx } = fits[i]!
		const actualW = actualWidths[i]!
		if (actualW > 0.5 && targetWidthPx > 0.5) {
			const scaleX = targetWidthPx / actualW
			if (Math.abs(scaleX - 1) > 0.005) {
				span.style.transform = `scaleX(${scaleX})`
			}
		}
	}
}
