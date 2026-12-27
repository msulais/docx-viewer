import type {
	BorderSpec,
	ResolvedParagraphStyle,
	ResolvedRunStyle,
	TextAlignValue,
} from './style.ts'

/** Page orientation (`ST_PageOrientation`). */
export const PageOrientation = {
	Portrait: 'portrait',
	Landscape: 'landscape',
} as const

/** Type of page orientation values. */
export type PageOrientationValue = (typeof PageOrientation)[keyof typeof PageOrientation]

/** Section break start behavior (`ST_SectionMark`). */
export const SectionBreakType = {
	NextPage: 'nextPage',
	Continuous: 'continuous',
	EvenPage: 'evenPage',
	OddPage: 'oddPage',
} as const

/** Type of section break values. */
export type SectionBreakTypeValue = (typeof SectionBreakType)[keyof typeof SectionBreakType]

/** Inline break element types (`w:br/@w:type`). */
export const BreakType = {
	Line: 'line',
	Page: 'page',
	Column: 'column',
} as const

/** Type of inline break values. */
export type BreakTypeValue = (typeof BreakType)[keyof typeof BreakType]

/** Separator inserted after a numbering list marker (`ST_LevelSuffix`). */
export const ListLevelSuffix = {
	Tab: 'tab',
	Space: 'space',
	Nothing: 'nothing',
} as const

/** Type of list marker suffix values. */
export type ListLevelSuffixValue = (typeof ListLevelSuffix)[keyof typeof ListLevelSuffix]

/** Dynamic field kinds evaluated per paginated page. */
export const FieldKind = {
	Page: 'PAGE',
	NumPages: 'NUMPAGES',
} as const

/** Type of dynamic field kind identifiers. */
export type FieldKindValue = (typeof FieldKind)[keyof typeof FieldKind]

/** Table horizontal alignment (`ST_JcTable`). */
export const TableAlign = {
	Left: 'left',
	Center: 'center',
	Right: 'right',
} as const

/** Type of table horizontal alignment values. */
export type TableAlignValue = (typeof TableAlign)[keyof typeof TableAlign]

/** Vertical content alignment inside a table cell (`ST_VerticalJc`). */
export const CellVerticalAlign = {
	Top: 'top',
	Center: 'center',
	Bottom: 'bottom',
} as const

/** Type of table cell vertical alignment values. */
export type CellVerticalAlignValue = (typeof CellVerticalAlign)[keyof typeof CellVerticalAlign]

/** Table row height rules (`ST_HeightRule`). */
export const RowHeightRule = {
	Auto: 'auto',
	AtLeast: 'atLeast',
	Exact: 'exact',
} as const

/** Type of table row height rule values. */
export type RowHeightRuleValue = (typeof RowHeightRule)[keyof typeof RowHeightRule]

/** Vertical cell merge states (`ST_Merge`). */
export const CellVerticalMerge = {
	None: 'none',
	Restart: 'restart',
	Continue: 'continue',
} as const

/** Type of vertical cell merge values. */
export type CellVerticalMergeValue = (typeof CellVerticalMerge)[keyof typeof CellVerticalMerge]

/** Text-wrapping modes for anchored DrawingML drawings (`wp:anchor`). */
export const AnchorWrapMode = {
	None: 'none',
	Square: 'square',
	TopAndBottom: 'topAndBottom',
} as const

/** Type of anchored drawing wrap modes. */
export type AnchorWrapModeValue = (typeof AnchorWrapMode)[keyof typeof AnchorWrapMode]

/** Horizontal anchor reference frames (`ST_RelFromH`). */
export const AnchorHorizontalOrigin = {
	Column: 'column',
	Margin: 'margin',
	Page: 'page',
} as const

/** Type of horizontal anchor origin values. */
export type AnchorHorizontalOriginValue =
	(typeof AnchorHorizontalOrigin)[keyof typeof AnchorHorizontalOrigin]

/** Vertical anchor reference frames (`ST_RelFromV`). */
export const AnchorVerticalOrigin = {
	Paragraph: 'paragraph',
	Margin: 'margin',
	Page: 'page',
} as const

/** Type of vertical anchor origin values. */
export type AnchorVerticalOriginValue =
	(typeof AnchorVerticalOrigin)[keyof typeof AnchorVerticalOrigin]

/** Floating/anchored DrawingML picture (`<w:drawing><wp:anchor>...`) attached to a paragraph. */
export interface AnchoredImageNode {
	readonly mediaId: string
	readonly widthPt: number
	readonly heightPt: number
	readonly altText: string
	readonly behindDoc: boolean
	readonly wrapMode: AnchorWrapModeValue
	readonly horizontalOrigin: AnchorHorizontalOriginValue
	readonly horizontalOffsetPt: number
	readonly horizontalAlign?: 'left' | 'center' | 'right'
	readonly verticalOrigin: AnchorVerticalOriginValue
	readonly verticalOffsetPt: number
	readonly verticalAlign?: 'top' | 'center' | 'bottom'
	readonly distTopPt: number
	readonly distBottomPt: number
	readonly distLeftPt: number
	readonly distRightPt: number
	readonly hyperlink?: HyperlinkTarget
}

/** De-obfuscated embedded TrueType/OpenType font extracted from `word/fontTable.xml`. */
export interface EmbeddedFontAsset {
	readonly family: string
	readonly weight: '400' | '700'
	readonly style: 'normal' | 'italic'
	readonly partPath: string
	readonly bytes: Uint8Array
}

/** Resolved page margins in points (`pt`). */
export interface PageMargins {
	readonly topPt: number
	readonly rightPt: number
	readonly bottomPt: number
	readonly leftPt: number
	readonly headerPt: number
	readonly footerPt: number
	readonly gutterPt: number
}

/** Resolved page geometry and section layout properties in points (`pt`). */
export interface SectionProperties {
	readonly widthPt: number
	readonly heightPt: number
	readonly orientation: PageOrientationValue
	readonly margins: PageMargins
	readonly breakType: SectionBreakTypeValue
	readonly columns: number
	readonly columnSpacePt: number
	readonly differentFirstPage: boolean
}

/** Resolved hyperlink destination attached to inline nodes inside `<w:hyperlink>`. */
export interface HyperlinkTarget {
	readonly url: string | null
	readonly anchor: string | null
	readonly tooltip: string | null
}

/** Resolved bullet or numbered list marker computed from `word/numbering.xml`. */
export interface ResolvedListMarker {
	readonly text: string
	readonly suffix: ListLevelSuffixValue
	readonly style: ResolvedRunStyle
	readonly align: TextAlignValue
}

/** Embedded binary media asset extracted from `word/media/*`. */
export interface MediaAsset {
	readonly id: string
	readonly partPath: string
	readonly contentType: string
	readonly bytes: Uint8Array
}

/** Plain text run with fully resolved character formatting. */
export interface TextRunNode {
	readonly kind: 'text'
	readonly text: string
	readonly style: ResolvedRunStyle
	readonly hyperlink?: HyperlinkTarget
}

/** Inline tab advance (`<w:tab/>`). */
export interface TabNode {
	readonly kind: 'tab'
	readonly style: ResolvedRunStyle
	readonly hyperlink?: HyperlinkTarget
}

/** Inline line, page, or column break (`<w:br/>` or `<w:cr/>`). */
export interface BreakNode {
	readonly kind: 'break'
	readonly breakType: BreakTypeValue
	readonly style: ResolvedRunStyle
}

/** Inline DrawingML picture (`<w:drawing><wp:inline>...`). Dimensions are in points (`pt`). */
export interface InlineImageNode {
	readonly kind: 'image'
	readonly mediaId: string
	readonly widthPt: number
	readonly heightPt: number
	readonly altText: string
	readonly style: ResolvedRunStyle
	readonly hyperlink?: HyperlinkTarget
}

/** Dynamic page-number field (`PAGE` / `NUMPAGES`) resolved during pagination. */
export interface FieldNode {
	readonly kind: 'field'
	readonly fieldKind: FieldKindValue
	readonly fallbackText: string
	readonly style: ResolvedRunStyle
	readonly hyperlink?: HyperlinkTarget
}

/** Discriminated union of inline content nodes inside a paragraph. */
export type InlineNode = TextRunNode | TabNode | BreakNode | InlineImageNode | FieldNode

/** A formatted paragraph block containing resolved style, optional list marker, anchors, and inlines. */
export interface ParagraphBlock {
	readonly kind: 'paragraph'
	readonly style: ResolvedParagraphStyle
	readonly listMarker?: ResolvedListMarker
	readonly anchors?: readonly AnchoredImageNode[]
	readonly inlines: readonly InlineNode[]
}

/** Cell padding in typographic points (`pt`). */
export interface CellMargins {
	readonly topPt: number
	readonly rightPt: number
	readonly bottomPt: number
	readonly leftPt: number
}

/** Table or cell border set (`w:tblBorders` / `w:tcBorders`). */
export interface TableBorders {
	readonly top?: BorderSpec
	readonly right?: BorderSpec
	readonly bottom?: BorderSpec
	readonly left?: BorderSpec
	readonly insideH?: BorderSpec
	readonly insideV?: BorderSpec
}

/** Normalized table or cell width specification (`dxa` in `pt`, `pct` in `0..1`, or `auto`). */
export interface TableWidthSpec {
	readonly type: 'dxa' | 'pct' | 'auto'
	readonly value: number
}

/** A single cell inside a `TableRow`. */
export interface TableCell {
	readonly gridSpan: number
	readonly vMerge: CellVerticalMergeValue
	readonly width?: TableWidthSpec
	readonly borders?: TableBorders
	readonly shading?: string | null
	readonly margins?: Partial<CellMargins>
	readonly vAlign: CellVerticalAlignValue
	readonly blocks: readonly DocumentBlock[]
}

/** A single row inside a `TableBlock`. */
export interface TableRow {
	readonly cells: readonly TableCell[]
	readonly heightPt?: number
	readonly heightRule: RowHeightRuleValue
	readonly cantSplit: boolean
	readonly isHeader: boolean
}

/** A WordprocessingML table (`<w:tbl>`) with grid columns, resolved borders, and rows. */
export interface TableBlock {
	readonly kind: 'table'
	readonly styleId: string | null
	readonly align: TableAlignValue
	readonly indentPt: number
	readonly width?: TableWidthSpec
	readonly gridColumnWidthsPt: readonly number[]
	readonly borders: TableBorders
	readonly cellMargins: CellMargins
	readonly shading: string | null
	readonly rows: readonly TableRow[]
}

/** Placeholder block for elements parsed in later milestones. */
export interface UnsupportedBlock {
	readonly kind: 'unsupported'
	readonly tagName: string
}

/** Discriminated union of block-level elements inside a section or table cell. */
export type DocumentBlock = ParagraphBlock | TableBlock | UnsupportedBlock

/** Parsed block content for a single header or footer part (`header*.xml` / `footer*.xml`). */
export interface HeaderFooterContent {
	readonly blocks: readonly DocumentBlock[]
}

/** Resolved header and footer variants attached to a `DocumentSection`. */
export interface SectionHeadersFooters {
	readonly defaultHeader?: HeaderFooterContent
	readonly firstHeader?: HeaderFooterContent
	readonly evenHeader?: HeaderFooterContent
	readonly defaultFooter?: HeaderFooterContent
	readonly firstFooter?: HeaderFooterContent
	readonly evenFooter?: HeaderFooterContent
}

/** A contiguous section of blocks sharing page size, margins, headers/footers, and columns. */
export interface DocumentSection {
	readonly properties: SectionProperties
	readonly headersFooters?: SectionHeadersFooters
	readonly blocks: readonly DocumentBlock[]
}

/** Parsed theme colors and major/minor Latin fonts from `word/theme/theme1.xml`. */
export interface DocxTheme {
	readonly name: string
	readonly colors: Readonly<Record<string, string>>
	readonly majorFont: string
	readonly minorFont: string
}

/** Root intermediate representation (IR) produced by parsing a `.docx` package. */
export interface DocxDocument {
	readonly sections: readonly DocumentSection[]
	readonly theme: DocxTheme
	readonly stylesCount: number
	readonly defaultTabStopPt: number
	/** Embedded media assets keyed by normalized OPC part path (`mediaId`). */
	readonly media: ReadonlyMap<string, MediaAsset>
	/** Embedded font binaries extracted and de-obfuscated from `word/fontTable.xml`. */
	readonly embeddedFonts?: readonly EmbeddedFontAsset[]
}
