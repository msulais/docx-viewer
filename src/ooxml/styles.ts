import type { CellMargins, DocxTheme, TableBorders } from '../model/document.ts'
import {
	BorderStyle,
	LineSpacingRule,
	TabStopAlign,
	TabStopLeader,
	TextAlign,
	UnderlineStyle,
	VerticalAlignRun,
} from '../model/style.ts'
import type {
	BorderSpec,
	BorderStyleValue,
	LineSpacingRuleValue,
	ParagraphBorders,
	ParagraphListRef,
	ResolvedParagraphStyle,
	ResolvedRunStyle,
	TabStop,
	TabStopAlignValue,
	TabStopLeaderValue,
	TextAlignValue,
	UnderlineStyleValue,
	VerticalAlignRunValue,
} from '../model/style.ts'
import { OpcRelationshipKind } from '../opc/relationships.ts'
import type { OpcPackage } from '../opc/package.ts'
import type { XmlElement } from '../opc/xml.ts'
import {
	parseEighthPointsToPt,
	parseHalfPointsToPt,
	parseIntAttr,
	parseTwipsToPt,
} from './units.ts'
import {
	attrByAnyLocalName,
	attrByLocalName,
	childByLocalName,
	childrenByLocalName,
	HIGHLIGHT_COLORS,
	parseOnOffElement,
	parseOnOffValue,
	resolveOoxmlColor,
} from './xml-helpers.ts'

interface PartialRunStyle {
	fontFamily?: string
	fontSizePt?: number
	bold?: boolean
	italic?: boolean
	underline?: UnderlineStyleValue
	underlineColor?: string | null
	strike?: boolean
	doubleStrike?: boolean
	allCaps?: boolean
	smallCaps?: boolean
	vanish?: boolean
	color?: string | null
	highlight?: string | null
	shading?: string | null
	verticalAlign?: VerticalAlignRunValue
	letterSpacingPt?: number
}

interface PartialSpacing {
	beforePt?: number
	afterPt?: number
	line?: number
	lineRule?: LineSpacingRuleValue
}

interface PartialIndent {
	leftPt?: number
	rightPt?: number
	firstLinePt?: number
}

interface TabStopPatch {
	readonly positionPt: number
	readonly clear: boolean
	readonly align: TabStopAlignValue
	readonly leader: TabStopLeaderValue
}

interface PartialParagraphStyle {
	align?: TextAlignValue
	spacing?: PartialSpacing
	indent?: PartialIndent
	keepNext?: boolean
	keepLines?: boolean
	pageBreakBefore?: boolean
	widowControl?: boolean
	bidi?: boolean
	shading?: string | null
	borders?: ParagraphBorders
	tabPatches?: readonly TabStopPatch[]
	outlineLevel?: number | null
	listRef?: ParagraphListRef | null
	markRunStyle?: PartialRunStyle
}

/** Resolved table-level defaults inherited from a `<w:style w:type="table">` chain. */
export interface ResolvedTableStyle {
	readonly borders: TableBorders
	readonly cellMargins: Partial<CellMargins>
	readonly shading: string | null
}

interface StyleDefinition {
	readonly id: string
	readonly type: string
	readonly name: string
	readonly basedOn: string | null
	readonly isDefault: boolean
	readonly pPr: PartialParagraphStyle
	readonly rPr: PartialRunStyle
	readonly tblBorders?: TableBorders
	readonly tblCellMargins?: Partial<CellMargins>
	readonly tblShading?: string | null
}

function resolveThemeFont(themeAttr: string | undefined, theme: DocxTheme): string | undefined {
	if (!themeAttr) {
		return undefined
	}
	const lower = themeAttr.toLowerCase()
	if (lower.startsWith('major')) {
		return theme.majorFont
	}
	if (lower.startsWith('minor')) {
		return theme.minorFont
	}
	return undefined
}

function mapUnderline(raw: string | undefined): UnderlineStyleValue | undefined {
	if (raw === undefined) {
		return undefined
	}
	const lower = raw.toLowerCase()
	if (lower === 'none') {
		return UnderlineStyle.None
	}
	if (lower === 'double') {
		return UnderlineStyle.Double
	}
	if (lower === 'thick') {
		return UnderlineStyle.Thick
	}
	if (lower.includes('dotted')) {
		return UnderlineStyle.Dotted
	}
	if (lower.includes('dash') || lower.includes('dot')) {
		return UnderlineStyle.Dash
	}
	if (lower.includes('wav')) {
		return UnderlineStyle.Wave
	}
	return UnderlineStyle.Single
}

function mapBorderStyle(raw: string | undefined): BorderStyleValue {
	if (!raw) {
		return BorderStyle.None
	}
	const lower = raw.toLowerCase()
	if (lower === 'none' || lower === 'nil') {
		return BorderStyle.None
	}
	if (lower === 'double') {
		return BorderStyle.Double
	}
	if (lower === 'dotted') {
		return BorderStyle.Dotted
	}
	if (lower.includes('dash') || lower.includes('dot')) {
		return BorderStyle.Dashed
	}
	if (lower === 'thick') {
		return BorderStyle.Thick
	}
	return BorderStyle.Single
}

function mapTextAlign(raw: string | undefined): TextAlignValue | undefined {
	if (!raw) {
		return undefined
	}
	const lower = raw.toLowerCase()
	if (lower === 'left' || lower === 'start') {
		return TextAlign.Left
	}
	if (lower === 'center') {
		return TextAlign.Center
	}
	if (lower === 'right' || lower === 'end') {
		return TextAlign.Right
	}
	if (lower === 'both' || lower === 'distribute' || lower === 'thaidistribute') {
		return TextAlign.Justify
	}
	return undefined
}

function mapTabAlign(raw: string | undefined): TabStopAlignValue {
	const lower = raw?.toLowerCase()
	if (lower === 'center') {
		return TabStopAlign.Center
	}
	if (lower === 'right' || lower === 'end') {
		return TabStopAlign.Right
	}
	if (lower === 'decimal') {
		return TabStopAlign.Decimal
	}
	return TabStopAlign.Left
}

function mapTabLeader(raw: string | undefined): TabStopLeaderValue {
	const lower = raw?.toLowerCase()
	if (lower === 'dot' || lower === 'middledot') {
		return TabStopLeader.Dot
	}
	if (lower === 'hyphen') {
		return TabStopLeader.Hyphen
	}
	if (lower === 'underscore' || lower === 'heavy') {
		return TabStopLeader.Underscore
	}
	return TabStopLeader.None
}

/** Parses a WordprocessingML border element (`w:top`, `w:left`, `w:insideH`, etc.). */
export function parseBorderSpec(el: XmlElement | undefined, theme: DocxTheme): BorderSpec | undefined {
	if (!el) {
		return undefined
	}
	const style = mapBorderStyle(attrByLocalName(el, 'val'))
	const widthPt = parseEighthPointsToPt(attrByLocalName(el, 'sz')) ?? 0.5
	const spacePt = parseIntAttr(attrByLocalName(el, 'space')) ?? 0
	const resolvedColor = resolveOoxmlColor(
		attrByLocalName(el, 'color'),
		attrByLocalName(el, 'themeColor'),
		attrByLocalName(el, 'themeTint'),
		attrByLocalName(el, 'themeShade'),
		theme,
	)

	return {
		style,
		widthPt: style === BorderStyle.None ? 0 : widthPt,
		color: resolvedColor ?? '#000000',
		spacePt,
	}
}

/** Parses a WordprocessingML shading element (`w:shd`) into a `#RRGGBB` fill or `null`. */
export function parseShading(el: XmlElement | undefined, theme: DocxTheme): string | null | undefined {
	if (!el) {
		return undefined
	}
	const pattern = attrByLocalName(el, 'val')?.toLowerCase()
	if (pattern === 'nil') {
		return null
	}

	const fill = resolveOoxmlColor(
		attrByLocalName(el, 'fill'),
		attrByLocalName(el, 'themeFill'),
		attrByLocalName(el, 'themeFillTint'),
		attrByLocalName(el, 'themeFillShade'),
		theme,
	)
	return fill
}

/** Parses `<w:tblBorders>` or `<w:tcBorders>` into normalized `TableBorders`. */
export function parseTableBordersXml(
	el: XmlElement | undefined,
	theme: DocxTheme,
): TableBorders {
	if (!el) {
		return {}
	}
	return {
		top: parseBorderSpec(childByLocalName(el, 'top'), theme),
		right: parseBorderSpec(
			childByLocalName(el, 'right') ?? childByLocalName(el, 'end'),
			theme,
		),
		bottom: parseBorderSpec(childByLocalName(el, 'bottom'), theme),
		left: parseBorderSpec(
			childByLocalName(el, 'left') ?? childByLocalName(el, 'start'),
			theme,
		),
		insideH: parseBorderSpec(childByLocalName(el, 'insideH'), theme),
		insideV: parseBorderSpec(childByLocalName(el, 'insideV'), theme),
	}
}

/** Parses `<w:tblCellMar>` or `<w:tcMar>` into partial `CellMargins` in `pt`. */
export function parseCellMarginsXml(el: XmlElement | undefined): Partial<CellMargins> {
	if (!el) {
		return {}
	}
	const readSide = (names: readonly string[]): number | undefined => {
		for (const name of names) {
			const side = childByLocalName(el, name)
			if (side) {
				const type = attrByLocalName(side, 'type')?.toLowerCase()
				if (type === 'nil') {
					return 0
				}
				const pt = parseTwipsToPt(attrByLocalName(side, 'w'))
				if (pt !== undefined) {
					return pt
				}
			}
		}
		return undefined
	}

	const topPt = readSide(['top'])
	const rightPt = readSide(['right', 'end'])
	const bottomPt = readSide(['bottom'])
	const leftPt = readSide(['left', 'start'])

	const result: { topPt?: number; rightPt?: number; bottomPt?: number; leftPt?: number } = {}
	if (topPt !== undefined) {
		result.topPt = topPt
	}
	if (rightPt !== undefined) {
		result.rightPt = rightPt
	}
	if (bottomPt !== undefined) {
		result.bottomPt = bottomPt
	}
	if (leftPt !== undefined) {
		result.leftPt = leftPt
	}
	return result
}

function mergeTableBorders(base: TableBorders, patch: TableBorders): TableBorders {
	return {
		top: patch.top ?? base.top,
		right: patch.right ?? base.right,
		bottom: patch.bottom ?? base.bottom,
		left: patch.left ?? base.left,
		insideH: patch.insideH ?? base.insideH,
		insideV: patch.insideV ?? base.insideV,
	}
}

function parsePartialRunStyle(rPr: XmlElement | undefined, theme: DocxTheme): PartialRunStyle {
	if (!rPr) {
		return {}
	}
	const out: PartialRunStyle = {}

	const rFonts = childByLocalName(rPr, 'rFonts')
	if (rFonts) {
		const themed =
			resolveThemeFont(attrByLocalName(rFonts, 'asciiTheme'), theme) ??
			resolveThemeFont(attrByLocalName(rFonts, 'hAnsiTheme'), theme)
		const explicit =
			attrByLocalName(rFonts, 'ascii') ??
			attrByLocalName(rFonts, 'hAnsi') ??
			attrByLocalName(rFonts, 'cs')
		const font = themed ?? explicit
		if (font) {
			out.fontFamily = font
		}
	}

	const sz = childByLocalName(rPr, 'sz')
	if (sz) {
		const sizePt = parseHalfPointsToPt(attrByLocalName(sz, 'val'))
		if (sizePt !== undefined && sizePt > 0) {
			out.fontSizePt = sizePt
		}
	}

	const bold = parseOnOffElement(childByLocalName(rPr, 'b'))
	if (bold !== undefined) {
		out.bold = bold
	}

	const italic = parseOnOffElement(childByLocalName(rPr, 'i'))
	if (italic !== undefined) {
		out.italic = italic
	}

	const uEl = childByLocalName(rPr, 'u')
	if (uEl) {
		const uVal = attrByLocalName(uEl, 'val')
		out.underline = uVal !== undefined ? mapUnderline(uVal) : UnderlineStyle.Single
		const uColor = resolveOoxmlColor(
			attrByLocalName(uEl, 'color'),
			attrByLocalName(uEl, 'themeColor'),
			attrByLocalName(uEl, 'themeTint'),
			attrByLocalName(uEl, 'themeShade'),
			theme,
		)
		if (uColor !== undefined) {
			out.underlineColor = uColor
		}
	}

	const strike = parseOnOffElement(childByLocalName(rPr, 'strike'))
	if (strike !== undefined) {
		out.strike = strike
	}

	const dstrike = parseOnOffElement(childByLocalName(rPr, 'dstrike'))
	if (dstrike !== undefined) {
		out.doubleStrike = dstrike
	}

	const caps = parseOnOffElement(childByLocalName(rPr, 'caps'))
	if (caps !== undefined) {
		out.allCaps = caps
	}

	const smallCaps = parseOnOffElement(childByLocalName(rPr, 'smallCaps'))
	if (smallCaps !== undefined) {
		out.smallCaps = smallCaps
	}

	const vanish = parseOnOffElement(childByLocalName(rPr, 'vanish'))
	if (vanish !== undefined) {
		out.vanish = vanish
	}

	const colorEl = childByLocalName(rPr, 'color')
	if (colorEl) {
		const color = resolveOoxmlColor(
			attrByLocalName(colorEl, 'val'),
			attrByLocalName(colorEl, 'themeColor'),
			attrByLocalName(colorEl, 'themeTint'),
			attrByLocalName(colorEl, 'themeShade'),
			theme,
		)
		if (color !== undefined) {
			out.color = color
		}
	}

	const highlightEl = childByLocalName(rPr, 'highlight')
	if (highlightEl) {
		const key = attrByLocalName(highlightEl, 'val')
		if (key !== undefined && key in HIGHLIGHT_COLORS) {
			out.highlight = HIGHLIGHT_COLORS[key] ?? null
		}
	}

	const shd = parseShading(childByLocalName(rPr, 'shd'), theme)
	if (shd !== undefined) {
		out.shading = shd
	}

	const vertAlignEl = childByLocalName(rPr, 'vertAlign')
	if (vertAlignEl) {
		const val = attrByLocalName(vertAlignEl, 'val')?.toLowerCase()
		if (val === 'superscript') {
			out.verticalAlign = VerticalAlignRun.Superscript
		}
		else if (val === 'subscript') {
			out.verticalAlign = VerticalAlignRun.Subscript
		}
		else if (val === 'baseline') {
			out.verticalAlign = VerticalAlignRun.Baseline
		}
	}

	const spacingEl = childByLocalName(rPr, 'spacing')
	if (spacingEl) {
		const letterPt = parseTwipsToPt(attrByLocalName(spacingEl, 'val'))
		if (letterPt !== undefined) {
			out.letterSpacingPt = letterPt
		}
	}

	return out
}

function parsePartialParagraphStyle(
	pPr: XmlElement | undefined,
	theme: DocxTheme,
): PartialParagraphStyle {
	if (!pPr) {
		return {}
	}
	const out: PartialParagraphStyle = {}

	const jcEl = childByLocalName(pPr, 'jc')
	if (jcEl) {
		const align = mapTextAlign(attrByLocalName(jcEl, 'val'))
		if (align) {
			out.align = align
		}
	}

	const spacingEl = childByLocalName(pPr, 'spacing')
	if (spacingEl) {
		const spacing: PartialSpacing = {}
		const before = parseTwipsToPt(attrByLocalName(spacingEl, 'before'))
		if (before !== undefined) {
			spacing.beforePt = before
		}
		const after = parseTwipsToPt(attrByLocalName(spacingEl, 'after'))
		if (after !== undefined) {
			spacing.afterPt = after
		}

		const rawRule = attrByLocalName(spacingEl, 'lineRule')?.toLowerCase()
		let rule: LineSpacingRuleValue | undefined
		if (rawRule === 'exact') {
			rule = LineSpacingRule.Exact
		}
		else if (rawRule === 'atleast') {
			rule = LineSpacingRule.AtLeast
		}
		else if (rawRule === 'auto') {
			rule = LineSpacingRule.Auto
		}
		if (rule !== undefined) {
			spacing.lineRule = rule
		}

		const rawLine = attrByLocalName(spacingEl, 'line')
		if (rawLine !== undefined) {
			const effectiveRule = rule ?? LineSpacingRule.Auto
			if (effectiveRule === LineSpacingRule.Auto) {
				const num = Number.parseFloat(rawLine)
				if (Number.isFinite(num) && num > 0) {
					spacing.line = num / 240
					spacing.lineRule = LineSpacingRule.Auto
				}
			}
			else {
				const pt = parseTwipsToPt(rawLine)
				if (pt !== undefined && pt > 0) {
					spacing.line = pt
				}
			}
		}

		out.spacing = spacing
	}

	const indEl = childByLocalName(pPr, 'ind')
	if (indEl) {
		const indent: PartialIndent = {}
		const left = parseTwipsToPt(attrByAnyLocalName(indEl, ['left', 'start']))
		if (left !== undefined) {
			indent.leftPt = left
		}
		const right = parseTwipsToPt(attrByAnyLocalName(indEl, ['right', 'end']))
		if (right !== undefined) {
			indent.rightPt = right
		}
		const hanging = parseTwipsToPt(attrByLocalName(indEl, 'hanging'))
		const firstLine = parseTwipsToPt(attrByLocalName(indEl, 'firstLine'))
		if (hanging !== undefined) {
			indent.firstLinePt = -hanging
		}
		else if (firstLine !== undefined) {
			indent.firstLinePt = firstLine
		}
		out.indent = indent
	}

	const keepNext = parseOnOffElement(childByLocalName(pPr, 'keepNext'))
	if (keepNext !== undefined) {
		out.keepNext = keepNext
	}

	const keepLines = parseOnOffElement(childByLocalName(pPr, 'keepLines'))
	if (keepLines !== undefined) {
		out.keepLines = keepLines
	}

	const pageBreakBefore = parseOnOffElement(childByLocalName(pPr, 'pageBreakBefore'))
	if (pageBreakBefore !== undefined) {
		out.pageBreakBefore = pageBreakBefore
	}

	const widowControl = parseOnOffElement(childByLocalName(pPr, 'widowControl'))
	if (widowControl !== undefined) {
		out.widowControl = widowControl
	}

	const bidi = parseOnOffElement(childByLocalName(pPr, 'bidi'))
	if (bidi !== undefined) {
		out.bidi = bidi
	}

	const shd = parseShading(childByLocalName(pPr, 'shd'), theme)
	if (shd !== undefined) {
		out.shading = shd
	}

	const pBdr = childByLocalName(pPr, 'pBdr')
	if (pBdr) {
		const top = parseBorderSpec(childByLocalName(pBdr, 'top'), theme)
		const right = parseBorderSpec(
			childByLocalName(pBdr, 'right') ?? childByLocalName(pBdr, 'end'),
			theme,
		)
		const bottom = parseBorderSpec(childByLocalName(pBdr, 'bottom'), theme)
		const left = parseBorderSpec(
			childByLocalName(pBdr, 'left') ?? childByLocalName(pBdr, 'start'),
			theme,
		)
		const between = parseBorderSpec(childByLocalName(pBdr, 'between'), theme)
		if (top || right || bottom || left || between) {
			out.borders = { top, right, bottom, left, between }
		}
	}

	const tabsEl = childByLocalName(pPr, 'tabs')
	if (tabsEl) {
		const patches: TabStopPatch[] = []
		for (const tabEl of childrenByLocalName(tabsEl, 'tab')) {
			const posPt = parseTwipsToPt(attrByLocalName(tabEl, 'pos'))
			if (posPt === undefined) {
				continue
			}
			const val = attrByLocalName(tabEl, 'val')?.toLowerCase()
			patches.push({
				positionPt: posPt,
				clear: val === 'clear',
				align: mapTabAlign(val),
				leader: mapTabLeader(attrByLocalName(tabEl, 'leader')),
			})
		}
		if (patches.length > 0) {
			out.tabPatches = patches
		}
	}

	const outlineLvlEl = childByLocalName(pPr, 'outlineLvl')
	if (outlineLvlEl) {
		const lvl = parseIntAttr(attrByLocalName(outlineLvlEl, 'val'))
		if (lvl !== undefined) {
			out.outlineLevel = lvl >= 9 ? null : lvl
		}
	}

	const numPrEl = childByLocalName(pPr, 'numPr')
	if (numPrEl) {
		const numIdEl = childByLocalName(numPrEl, 'numId')
		const ilvlEl = childByLocalName(numPrEl, 'ilvl')
		const numId = numIdEl ? parseIntAttr(attrByLocalName(numIdEl, 'val')) : undefined
		const ilvl = (ilvlEl ? parseIntAttr(attrByLocalName(ilvlEl, 'val')) : undefined) ?? 0
		if (numId !== undefined) {
			out.listRef = numId === 0 ? null : { numId, ilvl }
		}
	}

	const pMarkRPr = childByLocalName(pPr, 'rPr')
	if (pMarkRPr) {
		out.markRunStyle = parsePartialRunStyle(pMarkRPr, theme)
	}

	return out
}

function mergeRunPartials(layers: readonly PartialRunStyle[]): PartialRunStyle {
	const merged: PartialRunStyle = {}
	for (const layer of layers) {
		if (layer.fontFamily !== undefined) {
			merged.fontFamily = layer.fontFamily
		}
		if (layer.fontSizePt !== undefined) {
			merged.fontSizePt = layer.fontSizePt
		}
		if (layer.bold !== undefined) {
			merged.bold = layer.bold
		}
		if (layer.italic !== undefined) {
			merged.italic = layer.italic
		}
		if (layer.underline !== undefined) {
			merged.underline = layer.underline
		}
		if (layer.underlineColor !== undefined) {
			merged.underlineColor = layer.underlineColor
		}
		if (layer.strike !== undefined) {
			merged.strike = layer.strike
		}
		if (layer.doubleStrike !== undefined) {
			merged.doubleStrike = layer.doubleStrike
		}
		if (layer.allCaps !== undefined) {
			merged.allCaps = layer.allCaps
		}
		if (layer.smallCaps !== undefined) {
			merged.smallCaps = layer.smallCaps
		}
		if (layer.vanish !== undefined) {
			merged.vanish = layer.vanish
		}
		if (layer.color !== undefined) {
			merged.color = layer.color
		}
		if (layer.highlight !== undefined) {
			merged.highlight = layer.highlight
		}
		if (layer.shading !== undefined) {
			merged.shading = layer.shading
		}
		if (layer.verticalAlign !== undefined) {
			merged.verticalAlign = layer.verticalAlign
		}
		if (layer.letterSpacingPt !== undefined) {
			merged.letterSpacingPt = layer.letterSpacingPt
		}
	}
	return merged
}

function finalizeRunStyle(merged: PartialRunStyle, theme: DocxTheme): ResolvedRunStyle {
	return {
		fontFamily: merged.fontFamily ?? theme.minorFont,
		fontSizePt: merged.fontSizePt ?? 11,
		bold: merged.bold ?? false,
		italic: merged.italic ?? false,
		underline: merged.underline ?? UnderlineStyle.None,
		underlineColor: merged.underlineColor ?? null,
		strike: merged.strike ?? false,
		doubleStrike: merged.doubleStrike ?? false,
		allCaps: merged.allCaps ?? false,
		smallCaps: merged.smallCaps ?? false,
		vanish: merged.vanish ?? false,
		color: merged.color ?? '#000000',
		highlight: merged.highlight ?? null,
		shading: merged.shading ?? null,
		verticalAlign: merged.verticalAlign ?? VerticalAlignRun.Baseline,
		letterSpacingPt: merged.letterSpacingPt ?? 0,
	}
}

function mergeParagraphPartials(layers: readonly PartialParagraphStyle[]): {
	align: TextAlignValue
	spacing: { beforePt: number; afterPt: number; line: number; lineRule: LineSpacingRuleValue }
	indent: { leftPt: number; rightPt: number; firstLinePt: number }
	keepNext: boolean
	keepLines: boolean
	pageBreakBefore: boolean
	widowControl: boolean
	bidi: boolean
	shading: string | null
	borders: ParagraphBorders | null
	tabs: TabStop[]
	outlineLevel: number | null
	listRef: ParagraphListRef | null
} {
	let align: TextAlignValue = TextAlign.Left
	const spacing = {
		beforePt: 0,
		afterPt: 0,
		line: 1.0,
		lineRule: LineSpacingRule.Auto as LineSpacingRuleValue,
	}
	const indent = { leftPt: 0, rightPt: 0, firstLinePt: 0 }
	let keepNext = false
	let keepLines = false
	let pageBreakBefore = false
	let widowControl = true
	let bidi = false
	let shading: string | null = null
	let borders: ParagraphBorders | null = null
	const tabMap = new Map<number, TabStop>()
	let outlineLevel: number | null = null
	let listRef: ParagraphListRef | null = null

	for (const layer of layers) {
		if (layer.align !== undefined) {
			align = layer.align
		}
		if (layer.spacing) {
			if (layer.spacing.beforePt !== undefined) {
				spacing.beforePt = layer.spacing.beforePt
			}
			if (layer.spacing.afterPt !== undefined) {
				spacing.afterPt = layer.spacing.afterPt
			}
			if (layer.spacing.lineRule !== undefined) {
				spacing.lineRule = layer.spacing.lineRule
			}
			if (layer.spacing.line !== undefined) {
				spacing.line = layer.spacing.line
			}
		}
		if (layer.indent) {
			if (layer.indent.leftPt !== undefined) {
				indent.leftPt = layer.indent.leftPt
			}
			if (layer.indent.rightPt !== undefined) {
				indent.rightPt = layer.indent.rightPt
			}
			if (layer.indent.firstLinePt !== undefined) {
				indent.firstLinePt = layer.indent.firstLinePt
			}
		}
		if (layer.keepNext !== undefined) {
			keepNext = layer.keepNext
		}
		if (layer.keepLines !== undefined) {
			keepLines = layer.keepLines
		}
		if (layer.pageBreakBefore !== undefined) {
			pageBreakBefore = layer.pageBreakBefore
		}
		if (layer.widowControl !== undefined) {
			widowControl = layer.widowControl
		}
		if (layer.bidi !== undefined) {
			bidi = layer.bidi
		}
		if (layer.shading !== undefined) {
			shading = layer.shading
		}
		if (layer.borders) {
			const next: ParagraphBorders = {
				top: layer.borders.top ?? borders?.top,
				right: layer.borders.right ?? borders?.right,
				bottom: layer.borders.bottom ?? borders?.bottom,
				left: layer.borders.left ?? borders?.left,
				between: layer.borders.between ?? borders?.between,
			}
			borders = next
		}
		if (layer.tabPatches) {
			for (const patch of layer.tabPatches) {
				if (patch.clear) {
					tabMap.delete(patch.positionPt)
				}
				else {
					tabMap.set(patch.positionPt, {
						positionPt: patch.positionPt,
						align: patch.align,
						leader: patch.leader,
					})
				}
			}
		}
		if (layer.outlineLevel !== undefined) {
			outlineLevel = layer.outlineLevel
		}
		if (layer.listRef !== undefined) {
			listRef = layer.listRef
		}
	}

	const tabs = Array.from(tabMap.values()).sort((a, b) => a.positionPt - b.positionPt)

	return {
		align,
		spacing,
		indent,
		keepNext,
		keepLines,
		pageBreakBefore,
		widowControl,
		bidi,
		shading,
		borders,
		tabs,
		outlineLevel,
		listRef,
	}
}

/**
 * WordprocessingML style registry implementing ECMA-376 Part 1 §17.7.2 style inheritance:
 * `docDefaults` → default style → `basedOn` chain → direct formatting.
 */
export class StyleRegistry {
	readonly #theme: DocxTheme
	readonly #docDefaultPPr: PartialParagraphStyle
	readonly #docDefaultRPr: PartialRunStyle
	readonly #styles: Map<string, StyleDefinition>
	readonly #defaultParagraphStyleId: string | null
	readonly #defaultCharacterStyleId: string | null

	private constructor(
		theme: DocxTheme,
		docDefaultPPr: PartialParagraphStyle,
		docDefaultRPr: PartialRunStyle,
		styles: Map<string, StyleDefinition>,
		defaultParagraphStyleId: string | null,
		defaultCharacterStyleId: string | null,
	) {
		this.#theme = theme
		this.#docDefaultPPr = docDefaultPPr
		this.#docDefaultRPr = docDefaultRPr
		this.#styles = styles
		this.#defaultParagraphStyleId = defaultParagraphStyleId
		this.#defaultCharacterStyleId = defaultCharacterStyleId
	}

	/** Creates an empty registry using only theme defaults (when `styles.xml` is absent). */
	public static empty(theme: DocxTheme): StyleRegistry {
		return new StyleRegistry(theme, {}, {}, new Map(), null, null)
	}

	/** Parses a `word/styles.xml` root element into a `StyleRegistry`. */
	public static fromXml(root: XmlElement, theme: DocxTheme): StyleRegistry {
		let docDefaultPPr: PartialParagraphStyle = {}
		let docDefaultRPr: PartialRunStyle = {}

		const docDefaults = childByLocalName(root, 'docDefaults')
		if (docDefaults) {
			const pPrDefault = childByLocalName(docDefaults, 'pPrDefault')
			const pPrEl = pPrDefault ? childByLocalName(pPrDefault, 'pPr') : undefined
			docDefaultPPr = parsePartialParagraphStyle(pPrEl, theme)

			const rPrDefault = childByLocalName(docDefaults, 'rPrDefault')
			const rPrEl = rPrDefault ? childByLocalName(rPrDefault, 'rPr') : undefined
			docDefaultRPr = parsePartialRunStyle(rPrEl, theme)
		}

		const styles = new Map<string, StyleDefinition>()
		let defaultParagraphStyleId: string | null = null
		let defaultCharacterStyleId: string | null = null

		for (const styleEl of childrenByLocalName(root, 'style')) {
			const id = attrByLocalName(styleEl, 'styleId')
			if (!id) {
				continue
			}

			const type = attrByLocalName(styleEl, 'type') ?? 'paragraph'
			const isDefault = parseOnOffValue(attrByLocalName(styleEl, 'default'), false)
			const nameEl = childByLocalName(styleEl, 'name')
			const name = (nameEl ? attrByLocalName(nameEl, 'val') : undefined) ?? id
			const basedOnEl = childByLocalName(styleEl, 'basedOn')
			const basedOn = (basedOnEl ? attrByLocalName(basedOnEl, 'val') : undefined) ?? null

			const pPr = parsePartialParagraphStyle(childByLocalName(styleEl, 'pPr'), theme)
			const rPr = parsePartialRunStyle(childByLocalName(styleEl, 'rPr'), theme)
			const tblPrEl = childByLocalName(styleEl, 'tblPr')
			const tblBorders = tblPrEl
				? parseTableBordersXml(childByLocalName(tblPrEl, 'tblBorders'), theme)
				: undefined
			const tblCellMargins = tblPrEl
				? parseCellMarginsXml(childByLocalName(tblPrEl, 'tblCellMar'))
				: undefined
			const tblShading = tblPrEl
				? parseShading(childByLocalName(tblPrEl, 'shd'), theme)
				: undefined

			styles.set(id, {
				id,
				type,
				name,
				basedOn,
				isDefault,
				pPr,
				rPr,
				tblBorders,
				tblCellMargins,
				tblShading,
			})

			if (isDefault && type === 'paragraph') {
				defaultParagraphStyleId = id
			}
			else if (isDefault && type === 'character') {
				defaultCharacterStyleId = id
			}
		}

		return new StyleRegistry(
			theme,
			docDefaultPPr,
			docDefaultRPr,
			styles,
			defaultParagraphStyleId,
			defaultCharacterStyleId,
		)
	}

	/** Loads `word/styles.xml` via `mainDocPath` relationships, or returns an empty registry. */
	public static async load(
		pkg: OpcPackage,
		mainDocPath: string,
		theme: DocxTheme,
	): Promise<StyleRegistry> {
		const rels = await pkg.getRelationshipsByKind(mainDocPath, OpcRelationshipKind.Styles)
		const target = rels.find(r => r.resolvedTarget !== null)?.resolvedTarget
		if (!target || !pkg.hasPart(target)) {
			return StyleRegistry.empty(theme)
		}
		const xml = await pkg.readPartXml(target)
		return StyleRegistry.fromXml(xml, theme)
	}

	/** Total number of style definitions loaded from `styles.xml`. */
	public get size(): number {
		return this.#styles.size
	}

	/** Resolves the inheritance chain (root-most ancestor first) for `styleId`. */
	private getStyleChain(styleId: string | null): StyleDefinition[] {
		if (!styleId) {
			return []
		}

		const chain: StyleDefinition[] = []
		const visited = new Set<string>()
		let currentId: string | null = styleId

		while (currentId && !visited.has(currentId)) {
			visited.add(currentId)
			const def = this.#styles.get(currentId)
			if (!def) {
				break
			}
			chain.push(def)
			currentId = def.basedOn
		}

		chain.reverse()
		return chain
	}

	/** Extracts the effective paragraph `styleId` from a `<w:pPr>` element (or default style). */
	public getEffectiveParagraphStyleId(pPrEl: XmlElement | undefined): string | null {
		const pStyleEl = pPrEl ? childByLocalName(pPrEl, 'pStyle') : undefined
		const explicitId = pStyleEl ? attrByLocalName(pStyleEl, 'val') : undefined
		return explicitId ?? this.#defaultParagraphStyleId
	}

	/** Resolves complete paragraph formatting for a `<w:pPr>` element. */
	public resolveParagraphStyle(pPrEl: XmlElement | undefined): ResolvedParagraphStyle {
		const styleId = this.getEffectiveParagraphStyleId(pPrEl)
		const chain = this.getStyleChain(styleId)
		const directPPr = parsePartialParagraphStyle(pPrEl, this.#theme)

		const pLayers: PartialParagraphStyle[] = [
			this.#docDefaultPPr,
			...chain.map(s => s.pPr),
			directPPr,
		]
		const mergedP = mergeParagraphPartials(pLayers)

		const runLayers: PartialRunStyle[] = [
			this.#docDefaultRPr,
			...chain.map(s => s.rPr),
		]
		if (directPPr.markRunStyle) {
			runLayers.push(directPPr.markRunStyle)
		}
		const defaultRunStyle = finalizeRunStyle(mergeRunPartials(runLayers), this.#theme)

		return {
			styleId,
			...mergedP,
			defaultRunStyle,
		}
	}

	/**
	 * Resolves complete character formatting for a `<w:rPr>` element inside a paragraph
	 * with `paragraphStyleId`.
	 */
	public resolveRunStyle(
		paragraphStyleId: string | null,
		rPrEl: XmlElement | undefined,
	): ResolvedRunStyle {
		const pChain = this.getStyleChain(paragraphStyleId)

		const rStyleEl = rPrEl ? childByLocalName(rPrEl, 'rStyle') : undefined
		const explicitCharId = rStyleEl ? attrByLocalName(rStyleEl, 'val') : undefined
		const charStyleId = explicitCharId ?? this.#defaultCharacterStyleId
		const cChain = this.getStyleChain(charStyleId)

		const directRPr = parsePartialRunStyle(rPrEl, this.#theme)

		const layers: PartialRunStyle[] = [
			this.#docDefaultRPr,
			...pChain.map(s => s.rPr),
			...cChain.map(s => s.rPr),
			directRPr,
		]

		return finalizeRunStyle(mergeRunPartials(layers), this.#theme)
	}

	/** Resolves inherited table borders, cell margins, and shading for a `w:tblStyle` ID. */
	public resolveTableStyle(styleId: string | null): ResolvedTableStyle {
		const chain = this.getStyleChain(styleId)
		let borders: TableBorders = {}
		let cellMargins: Partial<CellMargins> = {}
		let shading: string | null = null

		for (const def of chain) {
			if (def.tblBorders) {
				borders = mergeTableBorders(borders, def.tblBorders)
			}
			if (def.tblCellMargins) {
				cellMargins = { ...cellMargins, ...def.tblCellMargins }
			}
			if (def.tblShading !== undefined) {
				shading = def.tblShading
			}
		}

		return { borders, cellMargins, shading }
	}
}
