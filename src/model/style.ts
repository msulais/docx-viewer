/** Normalized paragraph horizontal alignment. */
export const TextAlign = {
	Left: 'left',
	Center: 'center',
	Right: 'right',
	Justify: 'justify',
} as const

/** Type of paragraph horizontal alignment values. */
export type TextAlignValue = (typeof TextAlign)[keyof typeof TextAlign]

/** WordprocessingML line-spacing calculation modes (`ST_LineSpacingRule`). */
export const LineSpacingRule = {
	Auto: 'auto',
	Exact: 'exact',
	AtLeast: 'atLeast',
} as const

/** Type of line spacing rule values. */
export type LineSpacingRuleValue = (typeof LineSpacingRule)[keyof typeof LineSpacingRule]

/** Vertical baseline shift for a run (`ST_VerticalAlignRun`). */
export const VerticalAlignRun = {
	Baseline: 'baseline',
	Superscript: 'superscript',
	Subscript: 'subscript',
} as const

/** Type of run vertical alignment values. */
export type VerticalAlignRunValue = (typeof VerticalAlignRun)[keyof typeof VerticalAlignRun]

/** Simplified underline decoration styles mapped from `ST_Underline`. */
export const UnderlineStyle = {
	None: 'none',
	Single: 'single',
	Double: 'double',
	Thick: 'thick',
	Dotted: 'dotted',
	Dash: 'dash',
	Wave: 'wave',
} as const

/** Type of underline style values. */
export type UnderlineStyleValue = (typeof UnderlineStyle)[keyof typeof UnderlineStyle]

/** Simplified border styles mapped from WordprocessingML `ST_Border`. */
export const BorderStyle = {
	None: 'none',
	Single: 'single',
	Double: 'double',
	Dotted: 'dotted',
	Dashed: 'dashed',
	Thick: 'thick',
} as const

/** Type of border style values. */
export type BorderStyleValue = (typeof BorderStyle)[keyof typeof BorderStyle]

/** Tab stop alignment modes (`ST_TabJc`). */
export const TabStopAlign = {
	Left: 'left',
	Center: 'center',
	Right: 'right',
	Decimal: 'decimal',
} as const

/** Type of tab stop alignment values. */
export type TabStopAlignValue = (typeof TabStopAlign)[keyof typeof TabStopAlign]

/** Tab stop leader characters (`ST_TabTlc`). */
export const TabStopLeader = {
	None: 'none',
	Dot: 'dot',
	Hyphen: 'hyphen',
	Underscore: 'underscore',
} as const

/** Type of tab stop leader values. */
export type TabStopLeaderValue = (typeof TabStopLeader)[keyof typeof TabStopLeader]

/** Resolved border stroke specification in typographic points. */
export interface BorderSpec {
	readonly style: BorderStyleValue
	readonly widthPt: number
	readonly color: string
	readonly spacePt: number
}

/** Paragraph-level border set (`w:pBdr`). */
export interface ParagraphBorders {
	readonly top?: BorderSpec
	readonly right?: BorderSpec
	readonly bottom?: BorderSpec
	readonly left?: BorderSpec
	readonly between?: BorderSpec
}

/** Custom tab stop definition on a paragraph (`w:tabs/w:tab`). */
export interface TabStop {
	readonly positionPt: number
	readonly align: TabStopAlignValue
	readonly leader: TabStopLeaderValue
}

/**
 * Resolved paragraph vertical spacing.
 * When `lineRule === 'auto'`, `line` is a line-height multiplier (e.g. `1.15`).
 * When `lineRule === 'exact'` or `'atLeast'`, `line` is measured in points (`pt`).
 */
export interface ParagraphSpacing {
	readonly beforePt: number
	readonly afterPt: number
	readonly line: number
	readonly lineRule: LineSpacingRuleValue
}

/**
 * Resolved paragraph horizontal indentation in points (`pt`).
 * A positive `firstLinePt` indents the first line; a negative value indicates a hanging indent.
 */
export interface ParagraphIndent {
	readonly leftPt: number
	readonly rightPt: number
	readonly firstLinePt: number
}

/** Reference to a numbering list definition (`w:numPr`), consumed by M4 list rendering. */
export interface ParagraphListRef {
	readonly numId: number
	readonly ilvl: number
}

/** Fully resolved character formatting for a text run. All lengths are in `pt`. */
export interface ResolvedRunStyle {
	readonly fontFamily: string
	readonly fontSizePt: number
	readonly bold: boolean
	readonly italic: boolean
	readonly underline: UnderlineStyleValue
	readonly underlineColor: string | null
	readonly strike: boolean
	readonly doubleStrike: boolean
	readonly allCaps: boolean
	readonly smallCaps: boolean
	readonly vanish: boolean
	readonly color: string
	readonly highlight: string | null
	readonly shading: string | null
	readonly verticalAlign: VerticalAlignRunValue
	readonly letterSpacingPt: number
}

/** Fully resolved paragraph formatting. All lengths are in `pt`. */
export interface ResolvedParagraphStyle {
	readonly styleId: string | null
	readonly align: TextAlignValue
	readonly spacing: ParagraphSpacing
	readonly indent: ParagraphIndent
	readonly keepNext: boolean
	readonly keepLines: boolean
	readonly pageBreakBefore: boolean
	readonly widowControl: boolean
	readonly bidi: boolean
	readonly shading: string | null
	readonly borders: ParagraphBorders | null
	readonly tabs: readonly TabStop[]
	readonly outlineLevel: number | null
	readonly listRef: ParagraphListRef | null
	readonly defaultRunStyle: ResolvedRunStyle
}
