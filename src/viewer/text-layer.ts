import { getEffectiveFontSizePt, resolveFontStack } from '../layout/measurer.ts'
import type { LayoutBlock, LayoutPage, LayoutTextFragment } from '../model/layout.ts'
import { ptToCssPx } from '../ooxml/units.ts'

function appendTextSpan(
	frag: LayoutTextFragment,
	zoom: number,
	target: DocumentFragment,
): void {
	if (frag.text.length === 0) {
		return
	}

	const span = document.createElement('span')
	span.textContent = frag.text
	span.style.position = 'absolute'
	span.style.left = `${ptToCssPx(frag.xPt, zoom)}px`
	span.style.top = `${ptToCssPx(frag.baselineYPt - frag.ascentPt, zoom)}px`
	span.style.width = `${ptToCssPx(frag.widthPt, zoom)}px`
	span.style.height = `${ptToCssPx(frag.ascentPt + frag.descentPt, zoom)}px`
	span.style.fontFamily = resolveFontStack(frag.style.fontFamily)
	span.style.fontSize = `${ptToCssPx(getEffectiveFontSizePt(frag.style), zoom)}px`
	span.style.fontWeight = frag.style.bold ? '700' : '400'
	span.style.fontStyle = frag.style.italic ? 'italic' : 'normal'
	span.style.lineHeight = '1'
	span.style.whiteSpace = 'pre'
	span.style.color = 'transparent'
	span.style.userSelect = 'text'
	span.style.webkitUserSelect = 'text'
	span.style.overflow = 'hidden'
	target.appendChild(span)
}

function appendBlockTextSpans(
	blocks: readonly LayoutBlock[],
	zoom: number,
	target: DocumentFragment,
): void {
	for (const block of blocks) {
		if (block.kind === 'paragraph') {
			for (const line of block.lines) {
				for (const frag of line.fragments) {
					if (frag.kind === 'text') {
						appendTextSpan(frag, zoom, target)
					}
				}
			}
		}
		else if (block.kind === 'table') {
			for (const cell of block.cells) {
				appendBlockTextSpans(cell.blocks, zoom, target)
			}
		}
	}
}

/**
 * Populates a transparent, selectable DOM text overlay aligned over a rendered page `<canvas>`
 * so users can select and copy text natively.
 */
export function renderTextLayer(
	page: LayoutPage,
	layerEl: HTMLDivElement,
	zoom: number,
): void {
	const fragment = document.createDocumentFragment()
	appendBlockTextSpans(page.headerBlocks, zoom, fragment)
	appendBlockTextSpans(page.blocks, zoom, fragment)
	appendBlockTextSpans(page.footerBlocks, zoom, fragment)
	layerEl.replaceChildren(fragment)
}
