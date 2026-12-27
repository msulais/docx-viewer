import {
	CellVerticalAlign,
	CellVerticalMerge,
	RowHeightRule,
	TableAlign,
} from '../model/document.ts'
import type { DocumentBlock, ParagraphBlock, TableBlock, TableCell } from '../model/document.ts'
import type {
	LayoutBlock,
	LayoutCellBorders,
	LayoutFragment,
	LayoutLine,
	LayoutParagraphBlock,
	LayoutTableBlock,
	LayoutTableCell,
	TextMeasurer,
} from '../model/layout.ts'
import { BorderStyle } from '../model/style.ts'
import type { BorderSpec } from '../model/style.ts'
import { layoutParagraphLines } from './paragraph.ts'
import type { PageFieldContext } from './paragraph.ts'

interface PlacedAnchorCell {
	readonly cell: TableCell
	readonly rowIndex: number
	readonly colIndex: number
	readonly colSpan: number
	rowSpan: number
	readonly widthPt: number
	readonly padTop: number
	readonly padRight: number
	readonly padBottom: number
	readonly padLeft: number
	readonly contentBlocks: readonly LayoutBlock[]
	readonly contentHeightPt: number
}

/** Pre-measured single row slice of a table ready for page splitting in `paginator.ts`. */
export interface MeasuredTableRow {
	readonly rowIndex: number
	readonly heightPt: number
	readonly isHeader: boolean
	readonly cantSplit: boolean
}

/** Fully measured table geometry ready to be emitted as one or more paginated `LayoutTableBlock`s. */
export interface MeasuredTable {
	readonly tableXOffsetPt: number
	readonly totalWidthPt: number
	readonly rows: readonly MeasuredTableRow[]
	readonly buildSlice: (
		rowIndices: readonly number[],
		originXPt: number,
		originYPt: number,
	) => LayoutTableBlock
}

function getColumnCount(table: TableBlock): number {
	let maxCols = table.gridColumnWidthsPt.length
	for (const row of table.rows) {
		let spanSum = 0
		for (const cell of row.cells) {
			spanSum += cell.gridSpan
		}
		if (spanSum > maxCols) {
			maxCols = spanSum
		}
	}
	return Math.max(1, maxCols)
}

function resolveColumnWidths(table: TableBlock, availableWidthPt: number): number[] {
	const colCount = getColumnCount(table)
	const widths = new Array<number>(colCount).fill(0)

	for (let c = 0; c < Math.min(colCount, table.gridColumnWidthsPt.length); c++) {
		widths[c] = table.gridColumnWidthsPt[c]!
	}

	// Fill any zero-width columns from explicit single-column cell widths.
	for (const row of table.rows) {
		let col = 0
		for (const cell of row.cells) {
			if (
				cell.gridSpan === 1 &&
				col < colCount &&
				widths[col] === 0 &&
				cell.width?.type === 'dxa' &&
				cell.width.value > 0
			) {
				widths[col] = cell.width.value
			}
			col += cell.gridSpan
		}
	}

	let targetTotalWidth: number | null = null
	if (table.width?.type === 'dxa' && table.width.value > 0) {
		targetTotalWidth = Math.min(table.width.value, availableWidthPt)
	}
	else if (table.width?.type === 'pct' && table.width.value > 0) {
		targetTotalWidth = availableWidthPt * table.width.value
	}

	const knownSum = widths.reduce((sum, w) => sum + w, 0)
	const zeroCount = widths.filter(w => w <= 0).length

	if (zeroCount > 0) {
		const target = targetTotalWidth ?? availableWidthPt
		const remaining = Math.max(zeroCount * 12, target - knownSum)
		const fillWidth = remaining / zeroCount
		for (let c = 0; c < colCount; c++) {
			if (widths[c]! <= 0) {
				widths[c] = fillWidth
			}
		}
	}

	const sumAfterFill = widths.reduce((sum, w) => sum + w, 0)
	if (sumAfterFill <= 0) {
		const equal = availableWidthPt / colCount
		return new Array<number>(colCount).fill(equal)
	}

	if (targetTotalWidth !== null && Math.abs(sumAfterFill - targetTotalWidth) > 0.5) {
		const scale = targetTotalWidth / sumAfterFill
		return widths.map(w => w * scale)
	}

	if (sumAfterFill > availableWidthPt + 0.5) {
		const scale = availableWidthPt / sumAfterFill
		return widths.map(w => w * scale)
	}

	return widths
}

function shiftBlockCoordinates(block: LayoutBlock, dxPt: number, dyPt: number): LayoutBlock {
	if (block.kind === 'placeholder') {
		return { ...block, xPt: block.xPt + dxPt, yPt: block.yPt + dyPt }
	}

	if (block.kind === 'table') {
		return {
			...block,
			xPt: block.xPt + dxPt,
			yPt: block.yPt + dyPt,
			cells: block.cells.map(cell => ({
				...cell,
				xPt: cell.xPt + dxPt,
				yPt: cell.yPt + dyPt,
				blocks: cell.blocks.map(inner => shiftBlockCoordinates(inner, dxPt, dyPt)),
			})),
		}
	}

	const lines: LayoutLine[] = block.lines.map(line => {
		const fragments: LayoutFragment[] = line.fragments.map(frag =>
			frag.kind === 'image'
				? { ...frag, xPt: frag.xPt + dxPt, yPt: frag.yPt + dyPt }
				: { ...frag, xPt: frag.xPt + dxPt, baselineYPt: frag.baselineYPt + dyPt },
		)
		return {
			...line,
			xPt: line.xPt + dxPt,
			yPt: line.yPt + dyPt,
			fragments,
		}
	})

	return {
		...block,
		xPt: block.xPt + dxPt,
		yPt: block.yPt + dyPt,
		lines,
	}
}

function layoutParagraphBox(
	para: ParagraphBlock,
	measurer: TextMeasurer,
	contentWidthPt: number,
	defaultTabStopPt: number,
	startYPt: number,
	fieldContext?: PageFieldContext,
): LayoutParagraphBlock {
	const wrapped = layoutParagraphLines(
		para,
		measurer,
		contentWidthPt,
		defaultTabStopPt,
		fieldContext,
	)

	let y = startYPt
	const lines: LayoutLine[] = []
	for (const item of wrapped) {
		const fragments: LayoutFragment[] = item.line.fragments.map(frag =>
			frag.kind === 'image'
				? { ...frag, yPt: y + frag.yPt }
				: { ...frag, baselineYPt: y + frag.baselineYPt },
		)
		lines.push({
			...item.line,
			yPt: y,
			fragments,
		})
		y += item.line.heightPt
	}

	return {
		kind: 'paragraph',
		xPt: para.style.indent.leftPt,
		yPt: startYPt,
		widthPt: Math.max(1, contentWidthPt - para.style.indent.leftPt - para.style.indent.rightPt),
		heightPt: y - startYPt,
		style: para.style,
		lines,
	}
}

/** Lays out an unpaginated stack of blocks (used inside table cells, headers, and footers). */
export function layoutFlowBlocks(
	blocks: readonly DocumentBlock[],
	measurer: TextMeasurer,
	availableWidthPt: number,
	defaultTabStopPt: number,
	fieldContext?: PageFieldContext,
	includeOuterParagraphSpacing = false,
): { blocks: LayoutBlock[]; totalHeightPt: number } {
	const laidOut: LayoutBlock[] = []
	let cursorY = 0
	let lastAfterPt = 0

	for (const block of blocks) {
		if (block.kind === 'unsupported') {
			const y = laidOut.length === 0 ? cursorY : cursorY + Math.max(lastAfterPt, 4)
			laidOut.push({
				kind: 'placeholder',
				xPt: 0,
				yPt: y,
				widthPt: availableWidthPt,
				heightPt: 20,
				label: `Unsupported <${block.tagName}>`,
			})
			cursorY = y + 20
			lastAfterPt = 4
			continue
		}

		if (block.kind === 'table') {
			const y = laidOut.length === 0 ? cursorY : cursorY + lastAfterPt
			const measured = measureTable(
				block,
				measurer,
				availableWidthPt,
				defaultTabStopPt,
				fieldContext,
			)
			const allRowIndices = measured.rows.map(r => r.rowIndex)
			const tblBlock = measured.buildSlice(allRowIndices, 0, y)
			laidOut.push(tblBlock)
			cursorY = y + tblBlock.heightPt
			lastAfterPt = 0
			continue
		}

		const topGap =
			laidOut.length === 0
				? (includeOuterParagraphSpacing ? block.style.spacing.beforePt : 0)
				: Math.max(lastAfterPt, block.style.spacing.beforePt)
		const paraBlock = layoutParagraphBox(
			block,
			measurer,
			availableWidthPt,
			defaultTabStopPt,
			cursorY + topGap,
			fieldContext,
		)
		laidOut.push(paraBlock)
		cursorY = paraBlock.yPt + paraBlock.heightPt
		lastAfterPt = block.style.spacing.afterPt
	}

	const totalHeightPt = includeOuterParagraphSpacing ? cursorY + lastAfterPt : cursorY
	return { blocks: laidOut, totalHeightPt }
}

function pickBorder(
	cellBorder: BorderSpec | undefined,
	tableBorder: BorderSpec | undefined,
): BorderSpec | undefined {
	if (cellBorder !== undefined) {
		return cellBorder.style === BorderStyle.None ? undefined : cellBorder
	}
	if (tableBorder !== undefined && tableBorder.style !== BorderStyle.None) {
		return tableBorder
	}
	return undefined
}

function resolveCellBorders(
	cell: TableCell,
	table: TableBlock,
	isTopEdge: boolean,
	isBottomEdge: boolean,
	isLeftEdge: boolean,
	isRightEdge: boolean,
): LayoutCellBorders {
	return {
		top: pickBorder(
			cell.borders?.top,
			isTopEdge ? table.borders.top : table.borders.insideH,
		),
		bottom: pickBorder(
			cell.borders?.bottom,
			isBottomEdge ? table.borders.bottom : table.borders.insideH,
		),
		left: pickBorder(
			cell.borders?.left,
			isLeftEdge ? table.borders.left : table.borders.insideV,
		),
		right: pickBorder(
			cell.borders?.right,
			isRightEdge ? table.borders.right : table.borders.insideV,
		),
	}
}

/**
 * Measures a `TableBlock` (column widths, cell content heights, vertical merges, borders)
 * and returns a `MeasuredTable` capable of emitting paginated row slices.
 */
export function measureTable(
	table: TableBlock,
	measurer: TextMeasurer,
	availableWidthPt: number,
	defaultTabStopPt: number,
	fieldContext?: PageFieldContext,
): MeasuredTable {
	const colWidths = resolveColumnWidths(table, availableWidthPt)
	const colCount = colWidths.length
	const colOffsets: number[] = []
	let totalWidthPt = 0
	for (const w of colWidths) {
		colOffsets.push(totalWidthPt)
		totalWidthPt += w
	}

	let tableXOffsetPt = table.indentPt
	if (table.align === TableAlign.Center) {
		tableXOffsetPt = Math.max(0, (availableWidthPt - totalWidthPt) / 2)
	}
	else if (table.align === TableAlign.Right) {
		tableXOffsetPt = Math.max(0, availableWidthPt - totalWidthPt)
	}

	const anchors: PlacedAnchorCell[] = []
	const activeVerticalAnchor = new Map<number, PlacedAnchorCell>()
	const rowCount = table.rows.length
	const rowHeights = new Array<number>(rowCount).fill(0)

	for (let r = 0; r < rowCount; r++) {
		const row = table.rows[r]!
		let col = 0

		for (const cell of row.cells) {
			const span = Math.max(1, Math.min(cell.gridSpan, colCount - col))
			if (col >= colCount) {
				break
			}

			if (cell.vMerge === CellVerticalMerge.Continue) {
				const above = activeVerticalAnchor.get(col)
				if (above) {
					above.rowSpan++
				}
				col += span
				continue
			}

			let cellWidthPt = 0
			for (let c = col; c < col + span; c++) {
				cellWidthPt += colWidths[c] ?? 0
			}

			const padTop = cell.margins?.topPt ?? table.cellMargins.topPt
			const padRight = cell.margins?.rightPt ?? table.cellMargins.rightPt
			const padBottom = cell.margins?.bottomPt ?? table.cellMargins.bottomPt
			const padLeft = cell.margins?.leftPt ?? table.cellMargins.leftPt

			const innerWidth = Math.max(1, cellWidthPt - padLeft - padRight)
			const flowed = layoutFlowBlocks(
				cell.blocks,
				measurer,
				innerWidth,
				defaultTabStopPt,
				fieldContext,
				true,
			)

			const anchor: PlacedAnchorCell = {
				cell,
				rowIndex: r,
				colIndex: col,
				colSpan: span,
				rowSpan: 1,
				widthPt: cellWidthPt,
				padTop,
				padRight,
				padBottom,
				padLeft,
				contentBlocks: flowed.blocks,
				contentHeightPt: flowed.totalHeightPt,
			}
			anchors.push(anchor)

			for (let c = col; c < col + span; c++) {
				if (cell.vMerge === CellVerticalMerge.Restart) {
					activeVerticalAnchor.set(c, anchor)
				}
				else {
					activeVerticalAnchor.delete(c)
				}
			}

			col += span
		}
	}

	// Pass 1: single-row cells & explicit row heights.
	for (const anchor of anchors) {
		if (anchor.rowSpan === 1) {
			const needed = anchor.contentHeightPt + anchor.padTop + anchor.padBottom
			if (needed > rowHeights[anchor.rowIndex]!) {
				rowHeights[anchor.rowIndex] = needed
			}
		}
	}

	for (let r = 0; r < rowCount; r++) {
		const row = table.rows[r]!
		if (row.heightPt !== undefined && row.heightPt > 0) {
			if (row.heightRule === RowHeightRule.Exact) {
				rowHeights[r] = row.heightPt
			}
			else {
				rowHeights[r] = Math.max(rowHeights[r]!, row.heightPt)
			}
		}
		if (rowHeights[r]! < 4) {
			rowHeights[r] = Math.max(rowHeights[r]!, 12)
		}
	}

	// Pass 2: ensure vertically merged cells fit within their spanned rows.
	for (const anchor of anchors) {
		if (anchor.rowSpan <= 1) {
			continue
		}
		const needed = anchor.contentHeightPt + anchor.padTop + anchor.padBottom
		let spannedSum = 0
		const lastRow = Math.min(rowCount - 1, anchor.rowIndex + anchor.rowSpan - 1)
		for (let r = anchor.rowIndex; r <= lastRow; r++) {
			spannedSum += rowHeights[r]!
		}
		if (needed > spannedSum) {
			rowHeights[lastRow] = rowHeights[lastRow]! + (needed - spannedSum)
		}
	}

	const measuredRows: MeasuredTableRow[] = table.rows.map((row, idx) => ({
		rowIndex: idx,
		heightPt: rowHeights[idx]!,
		isHeader: row.isHeader,
		cantSplit: row.cantSplit,
	}))

	const buildSlice = (
		rowIndices: readonly number[],
		originXPt: number,
		originYPt: number,
	): LayoutTableBlock => {
		const sliceRowY = new Map<number, number>()
		const slicePosByRow = new Map<number, number>()
		let yCursor = 0
		for (let pos = 0; pos < rowIndices.length; pos++) {
			const rIdx = rowIndices[pos]!
			sliceRowY.set(rIdx, yCursor)
			slicePosByRow.set(rIdx, pos)
			yCursor += rowHeights[rIdx]!
		}

		const sliceX = originXPt + tableXOffsetPt
		const laidOutCells: LayoutTableCell[] = []

		for (const anchor of anchors) {
			const startY = sliceRowY.get(anchor.rowIndex)
			if (startY === undefined) {
				continue
			}

			let cellHeight = 0
			let effectiveSpan = 0
			for (let offset = 0; offset < anchor.rowSpan; offset++) {
				const rIdx = anchor.rowIndex + offset
				if (sliceRowY.has(rIdx)) {
					cellHeight += rowHeights[rIdx]!
					effectiveSpan++
				}
			}

			const cellX = sliceX + (colOffsets[anchor.colIndex] ?? 0)
			const cellY = originYPt + startY
			const innerHeight = Math.max(0, cellHeight - anchor.padTop - anchor.padBottom)

			let vAlignShift = 0
			if (anchor.cell.vAlign === CellVerticalAlign.Center) {
				vAlignShift = Math.max(0, (innerHeight - anchor.contentHeightPt) / 2)
			}
			else if (anchor.cell.vAlign === CellVerticalAlign.Bottom) {
				vAlignShift = Math.max(0, innerHeight - anchor.contentHeightPt)
			}

			const contentX = cellX + anchor.padLeft
			const contentY = cellY + anchor.padTop + vAlignShift
			const shiftedBlocks = anchor.contentBlocks.map(b =>
				shiftBlockCoordinates(b, contentX, contentY),
			)

			const startPos = slicePosByRow.get(anchor.rowIndex) ?? 0
			const endPos = startPos + effectiveSpan - 1
			const isTopEdge = startPos === 0
			const isBottomEdge = endPos === rowIndices.length - 1
			const isLeftEdge = anchor.colIndex === 0
			const isRightEdge = anchor.colIndex + anchor.colSpan >= colCount

			const borders = resolveCellBorders(
				anchor.cell,
				table,
				isTopEdge,
				isBottomEdge,
				isLeftEdge,
				isRightEdge,
			)
			const shading =
				anchor.cell.shading !== undefined ? anchor.cell.shading : table.shading

			laidOutCells.push({
				xPt: cellX,
				yPt: cellY,
				widthPt: anchor.widthPt,
				heightPt: cellHeight,
				rowIndex: anchor.rowIndex,
				colIndex: anchor.colIndex,
				rowSpan: effectiveSpan,
				colSpan: anchor.colSpan,
				shading,
				borders,
				blocks: shiftedBlocks,
			})
		}

		return {
			kind: 'table',
			xPt: sliceX,
			yPt: originYPt,
			widthPt: totalWidthPt,
			heightPt: yCursor,
			cells: laidOutCells,
		}
	}

	return {
		tableXOffsetPt,
		totalWidthPt,
		rows: measuredRows,
		buildSlice,
	}
}
