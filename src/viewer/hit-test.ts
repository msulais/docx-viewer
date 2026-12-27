import type {
	HyperlinkHit,
	LayoutBlock,
	LayoutFloatingImage,
	LayoutPage,
} from '../model/layout.ts'

function hitTestBlocks(
	blocks: readonly LayoutBlock[],
	pageNumber: number,
	xPt: number,
	yPt: number,
): HyperlinkHit | undefined {
	for (const block of blocks) {
		if (yPt < block.yPt || yPt > block.yPt + block.heightPt) {
			continue
		}

		if (block.kind === 'table') {
			for (const cell of block.cells) {
				if (
					xPt >= cell.xPt &&
					xPt <= cell.xPt + cell.widthPt &&
					yPt >= cell.yPt &&
					yPt <= cell.yPt + cell.heightPt
				) {
					const innerHit = hitTestBlocks(cell.blocks, pageNumber, xPt, yPt)
					if (innerHit) {
						return innerHit
					}
				}
			}
			continue
		}

		if (block.kind !== 'paragraph') {
			continue
		}

		for (const line of block.lines) {
			if (yPt < line.yPt || yPt > line.yPt + line.heightPt) {
				continue
			}

			for (const frag of line.fragments) {
				if (!frag.hyperlink) {
					continue
				}

				if (frag.kind === 'image') {
					if (
						xPt >= frag.xPt &&
						xPt <= frag.xPt + frag.widthPt &&
						yPt >= frag.yPt &&
						yPt <= frag.yPt + frag.heightPt
					) {
						return {
							pageNumber,
							hyperlink: frag.hyperlink,
							xPt: frag.xPt,
							yPt: frag.yPt,
							widthPt: frag.widthPt,
							heightPt: frag.heightPt,
						}
					}
				}
				else {
					const top = frag.baselineYPt - frag.ascentPt
					const height = frag.ascentPt + frag.descentPt
					if (
						xPt >= frag.xPt &&
						xPt <= frag.xPt + frag.widthPt &&
						yPt >= top &&
						yPt <= top + height
					) {
						return {
							pageNumber,
							hyperlink: frag.hyperlink,
							xPt: frag.xPt,
							yPt: top,
							widthPt: frag.widthPt,
							heightPt: height,
						}
					}
				}
			}
		}
	}

	return undefined
}

function hitTestFloats(
	floats: readonly LayoutFloatingImage[] | undefined,
	pageNumber: number,
	xPt: number,
	yPt: number,
): HyperlinkHit | undefined {
	if (!floats) {
		return undefined
	}
	for (const flt of floats) {
		if (!flt.hyperlink) {
			continue
		}
		if (
			xPt >= flt.xPt &&
			xPt <= flt.xPt + flt.widthPt &&
			yPt >= flt.yPt &&
			yPt <= flt.yPt + flt.heightPt
		) {
			return {
				pageNumber,
				hyperlink: flt.hyperlink,
				xPt: flt.xPt,
				yPt: flt.yPt,
				widthPt: flt.widthPt,
				heightPt: flt.heightPt,
			}
		}
	}
	return undefined
}

/**
 * Finds the hyperlink fragment containing page-relative point `(xPt, yPt)` across
 * foreground floats, headers, body blocks (including inside tables), footers, and background floats.
 */
export function hitTestHyperlink(
	page: LayoutPage,
	xPt: number,
	yPt: number,
): HyperlinkHit | undefined {
	return (
		hitTestFloats(page.foregroundFloats, page.pageNumber, xPt, yPt) ??
		hitTestBlocks(page.headerBlocks, page.pageNumber, xPt, yPt) ??
		hitTestBlocks(page.blocks, page.pageNumber, xPt, yPt) ??
		hitTestBlocks(page.footerBlocks, page.pageNumber, xPt, yPt) ??
		hitTestFloats(page.backgroundFloats, page.pageNumber, xPt, yPt)
	)
}

/** Converts a browser pointer event coordinate on `canvas` into page-relative points (`pt`). */
export function clientPointToPagePt(
	canvas: HTMLCanvasElement,
	clientX: number,
	clientY: number,
	page: LayoutPage,
): { xPt: number; yPt: number } {
	const rect = canvas.getBoundingClientRect()
	const ratioX = rect.width > 0 ? (clientX - rect.left) / rect.width : 0
	const ratioY = rect.height > 0 ? (clientY - rect.top) / rect.height : 0
	return {
		xPt: ratioX * page.widthPt,
		yPt: ratioY * page.heightPt,
	}
}
