import {
	CellVerticalAlign,
	CellVerticalMerge,
	RowHeightRule,
	TableAlign,
} from '../model/document.ts'
import type {
	CellMargins,
	CellVerticalAlignValue,
	CellVerticalMergeValue,
	DocumentBlock,
	DocxTheme,
	RowHeightRuleValue,
	TableAlignValue,
	TableBlock,
	TableBorders,
	TableCell,
	TableRow,
	TableWidthSpec,
} from '../model/document.ts'
import type { XmlElement } from '../opc/xml.ts'
import {
	parseCellMarginsXml,
	parseShading,
	parseTableBordersXml,
	StyleRegistry,
} from './styles.ts'
import { parseIntAttr, parseTwipsToPt } from './units.ts'
import {
	attrByLocalName,
	childByLocalName,
	childrenByLocalName,
	parseOnOffElement,
} from './xml-helpers.ts'

const DEFAULT_CELL_MARGINS: CellMargins = {
	topPt: 0,
	rightPt: 5.4, // 108 dxa Word default
	bottomPt: 0,
	leftPt: 5.4, // 108 dxa Word default
}

/** Parses a WordprocessingML `<w:tblW>` or `<w:tcW>` element into a `TableWidthSpec`. */
export function parseTableWidth(el: XmlElement | undefined): TableWidthSpec | undefined {
	if (!el) {
		return undefined
	}
	const type = attrByLocalName(el, 'type')?.toLowerCase() ?? 'dxa'
	const rawW = attrByLocalName(el, 'w')

	if (type === 'auto' || type === 'nil') {
		return { type: 'auto', value: 0 }
	}
	if (type === 'pct') {
		if (!rawW) {
			return undefined
		}
		const trimmed = rawW.trim()
		if (trimmed.endsWith('%')) {
			const pct = Number.parseFloat(trimmed.slice(0, -1))
			return Number.isFinite(pct) && pct >= 0 ? { type: 'pct', value: pct / 100 } : undefined
		}
		const fiftieths = Number.parseFloat(trimmed)
		return Number.isFinite(fiftieths) && fiftieths >= 0
			? { type: 'pct', value: fiftieths / 5000 }
			: undefined
	}

	const pt = parseTwipsToPt(rawW)
	return pt !== undefined && pt >= 0 ? { type: 'dxa', value: pt } : undefined
}

function mapTableAlign(raw: string | undefined): TableAlignValue {
	const lower = raw?.toLowerCase()
	if (lower === 'center') {
		return TableAlign.Center
	}
	if (lower === 'right' || lower === 'end') {
		return TableAlign.Right
	}
	return TableAlign.Left
}

function mapCellVAlign(raw: string | undefined): CellVerticalAlignValue {
	const lower = raw?.toLowerCase()
	if (lower === 'center') {
		return CellVerticalAlign.Center
	}
	if (lower === 'bottom') {
		return CellVerticalAlign.Bottom
	}
	return CellVerticalAlign.Top
}

function mapRowHeightRule(raw: string | undefined): RowHeightRuleValue {
	const lower = raw?.toLowerCase()
	if (lower === 'exact') {
		return RowHeightRule.Exact
	}
	if (lower === 'atleast') {
		return RowHeightRule.AtLeast
	}
	return RowHeightRule.Auto
}

function mapVerticalMerge(vMergeEl: XmlElement | undefined): CellVerticalMergeValue {
	if (!vMergeEl) {
		return CellVerticalMerge.None
	}
	const val = attrByLocalName(vMergeEl, 'val')?.toLowerCase()
	return val === 'restart' ? CellVerticalMerge.Restart : CellVerticalMerge.Continue
}

function mergeBorders(base: TableBorders, override: TableBorders): TableBorders {
	return {
		top: override.top ?? base.top,
		right: override.right ?? base.right,
		bottom: override.bottom ?? base.bottom,
		left: override.left ?? base.left,
		insideH: override.insideH ?? base.insideH,
		insideV: override.insideV ?? base.insideV,
	}
}

/** Context passed to `parseTableElement` for resolving styles and nested cell blocks. */
export interface TableParseContext {
	readonly styles: StyleRegistry
	readonly theme: DocxTheme
	readonly parseBlocks: (container: XmlElement) => DocumentBlock[]
}

/** Parses a WordprocessingML `<w:tbl>` element into a normalized `TableBlock`. */
export function parseTableElement(tblEl: XmlElement, ctx: TableParseContext): TableBlock {
	const tblPrEl = childByLocalName(tblEl, 'tblPr')
	const tblStyleEl = tblPrEl ? childByLocalName(tblPrEl, 'tblStyle') : undefined
	const styleId = (tblStyleEl ? attrByLocalName(tblStyleEl, 'val') : undefined) ?? null
	const inherited = ctx.styles.resolveTableStyle(styleId)

	const width = parseTableWidth(tblPrEl ? childByLocalName(tblPrEl, 'tblW') : undefined)
	const jcEl = tblPrEl ? childByLocalName(tblPrEl, 'jc') : undefined
	const align = mapTableAlign(jcEl ? attrByLocalName(jcEl, 'val') : undefined)

	const tblIndEl = tblPrEl ? childByLocalName(tblPrEl, 'tblInd') : undefined
	const indentPt = (tblIndEl ? parseTwipsToPt(attrByLocalName(tblIndEl, 'w')) : undefined) ?? 0

	const directBorders = parseTableBordersXml(
		tblPrEl ? childByLocalName(tblPrEl, 'tblBorders') : undefined,
		ctx.theme,
	)
	const borders = mergeBorders(inherited.borders, directBorders)

	const directMargins = parseCellMarginsXml(
		tblPrEl ? childByLocalName(tblPrEl, 'tblCellMar') : undefined,
	)
	const cellMargins: CellMargins = {
		topPt: directMargins.topPt ?? inherited.cellMargins.topPt ?? DEFAULT_CELL_MARGINS.topPt,
		rightPt:
			directMargins.rightPt ?? inherited.cellMargins.rightPt ?? DEFAULT_CELL_MARGINS.rightPt,
		bottomPt:
			directMargins.bottomPt ??
			inherited.cellMargins.bottomPt ??
			DEFAULT_CELL_MARGINS.bottomPt,
		leftPt: directMargins.leftPt ?? inherited.cellMargins.leftPt ?? DEFAULT_CELL_MARGINS.leftPt,
	}

	const directShading = parseShading(
		tblPrEl ? childByLocalName(tblPrEl, 'shd') : undefined,
		ctx.theme,
	)
	const shading = directShading !== undefined ? directShading : inherited.shading

	const gridColumnWidthsPt: number[] = []
	const tblGridEl = childByLocalName(tblEl, 'tblGrid')
	if (tblGridEl) {
		for (const colEl of childrenByLocalName(tblGridEl, 'gridCol')) {
			const wPt = parseTwipsToPt(attrByLocalName(colEl, 'w'))
			if (wPt !== undefined && wPt > 0) {
				gridColumnWidthsPt.push(wPt)
			}
		}
	}

	const rows: TableRow[] = []
	for (const trEl of childrenByLocalName(tblEl, 'tr')) {
		const trPrEl = childByLocalName(trEl, 'trPr')
		const trHeightEl = trPrEl ? childByLocalName(trPrEl, 'trHeight') : undefined
		const heightPt = trHeightEl ? parseTwipsToPt(attrByLocalName(trHeightEl, 'val')) : undefined
		const heightRule = mapRowHeightRule(
			trHeightEl ? attrByLocalName(trHeightEl, 'hRule') : undefined,
		)
		const cantSplit = parseOnOffElement(
			trPrEl ? childByLocalName(trPrEl, 'cantSplit') : undefined,
		) ?? false
		const isHeader = parseOnOffElement(
			trPrEl ? childByLocalName(trPrEl, 'tblHeader') : undefined,
		) ?? false

		const cells: TableCell[] = []
		for (const tcEl of childrenByLocalName(trEl, 'tc')) {
			const tcPrEl = childByLocalName(tcEl, 'tcPr')
			const spanEl = tcPrEl ? childByLocalName(tcPrEl, 'gridSpan') : undefined
			const gridSpan = Math.max(
				1,
				(spanEl ? parseIntAttr(attrByLocalName(spanEl, 'val')) : undefined) ?? 1,
			)
			const vMerge = mapVerticalMerge(tcPrEl ? childByLocalName(tcPrEl, 'vMerge') : undefined)
			const tcWidth = parseTableWidth(tcPrEl ? childByLocalName(tcPrEl, 'tcW') : undefined)
			const tcBordersEl = tcPrEl ? childByLocalName(tcPrEl, 'tcBorders') : undefined
			const tcBorders = tcBordersEl ? parseTableBordersXml(tcBordersEl, ctx.theme) : undefined
			const tcShading = parseShading(
				tcPrEl ? childByLocalName(tcPrEl, 'shd') : undefined,
				ctx.theme,
			)
			const tcMarEl = tcPrEl ? childByLocalName(tcPrEl, 'tcMar') : undefined
			const tcMargins = tcMarEl ? parseCellMarginsXml(tcMarEl) : undefined
			const vAlignEl = tcPrEl ? childByLocalName(tcPrEl, 'vAlign') : undefined
			const vAlign = mapCellVAlign(vAlignEl ? attrByLocalName(vAlignEl, 'val') : undefined)

			const blocks = ctx.parseBlocks(tcEl)
			cells.push({
				gridSpan,
				vMerge,
				width: tcWidth,
				borders: tcBorders,
				shading: tcShading,
				margins: tcMargins,
				vAlign,
				blocks,
			})
		}

		rows.push({
			cells,
			heightPt,
			heightRule,
			cantSplit,
			isHeader,
		})
	}

	return {
		kind: 'table',
		styleId,
		align,
		indentPt,
		width,
		gridColumnWidthsPt,
		borders,
		cellMargins,
		shading,
		rows,
	}
}
