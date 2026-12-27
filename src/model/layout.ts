import type { HyperlinkTarget, PageMargins } from './document.ts'
import type {
	BorderSpec,
	ResolvedParagraphStyle,
	ResolvedRunStyle,
	TextAlignValue,
} from './style.ts'

/** Font measurement metrics returned by a `TextMeasurer` in typographic points (`pt`). */
export interface TextMetricsResult {
	readonly widthPt: number
	readonly ascentPt: number
	readonly descentPt: number
}

/**
 * Abstract text measurement interface decoupling layout from DOM/Canvas APIs.
 * Allows headless deterministic testing in `bun test` via `MockTextMeasurer`.
 */
export interface TextMeasurer {
	measure(text: string, style: ResolvedRunStyle): TextMetricsResult
}

/** A positioned text fragment on a laid-out line (coordinates in `pt`, page-relative). */
export interface LayoutTextFragment {
	readonly kind: 'text'
	readonly xPt: number
	readonly baselineYPt: number
	readonly widthPt: number
	readonly ascentPt: number
	readonly descentPt: number
	readonly text: string
	readonly style: ResolvedRunStyle
	readonly hyperlink?: HyperlinkTarget
}

/** A positioned inline image fragment on a laid-out line (coordinates in `pt`, page-relative). */
export interface LayoutImageFragment {
	readonly kind: 'image'
	readonly xPt: number
	readonly yPt: number
	readonly widthPt: number
	readonly heightPt: number
	readonly mediaId: string
	readonly altText: string
	readonly hyperlink?: HyperlinkTarget
}

/** Discriminated union of laid-out inline fragments. */
export type LayoutFragment = LayoutTextFragment | LayoutImageFragment

/** A single wrapped line inside a laid-out paragraph. */
export interface LayoutLine {
	readonly xPt: number
	readonly yPt: number
	readonly widthPt: number
	readonly heightPt: number
	readonly baselineOffsetPt: number
	readonly align: TextAlignValue
	readonly isLastLine: boolean
	readonly fragments: readonly LayoutFragment[]
}

/** A laid-out paragraph (or paragraph slice after a page split) in page coordinates (`pt`). */
export interface LayoutParagraphBlock {
	readonly kind: 'paragraph'
	readonly xPt: number
	readonly yPt: number
	readonly widthPt: number
	readonly heightPt: number
	readonly style: ResolvedParagraphStyle
	readonly lines: readonly LayoutLine[]
}

/** Resolved outer border strokes for a laid-out table cell. */
export interface LayoutCellBorders {
	readonly top?: BorderSpec
	readonly right?: BorderSpec
	readonly bottom?: BorderSpec
	readonly left?: BorderSpec
}

/** A laid-out table cell in page coordinates (`pt`). */
export interface LayoutTableCell {
	readonly xPt: number
	readonly yPt: number
	readonly widthPt: number
	readonly heightPt: number
	readonly rowIndex: number
	readonly colIndex: number
	readonly rowSpan: number
	readonly colSpan: number
	readonly shading: string | null
	readonly borders: LayoutCellBorders
	readonly blocks: readonly LayoutBlock[]
}

/** A laid-out table (or paginated row slice) in page coordinates (`pt`). */
export interface LayoutTableBlock {
	readonly kind: 'table'
	readonly xPt: number
	readonly yPt: number
	readonly widthPt: number
	readonly heightPt: number
	readonly cells: readonly LayoutTableCell[]
}

/** A compact visual placeholder for blocks handled in later milestones. */
export interface LayoutPlaceholderBlock {
	readonly kind: 'placeholder'
	readonly xPt: number
	readonly yPt: number
	readonly widthPt: number
	readonly heightPt: number
	readonly label: string
}

/** Discriminated union of laid-out page blocks. */
export type LayoutBlock = LayoutParagraphBlock | LayoutTableBlock | LayoutPlaceholderBlock

/** A positioned floating/anchored image rendered behind or above page text. */
export interface LayoutFloatingImage {
	readonly xPt: number
	readonly yPt: number
	readonly widthPt: number
	readonly heightPt: number
	readonly mediaId: string
	readonly altText: string
	readonly behindDoc: boolean
	readonly hyperlink?: HyperlinkTarget
}

/** A single paginated page with pure geometric coordinates in points (`pt`). */
export interface LayoutPage {
	readonly pageNumber: number
	readonly sectionIndex: number
	readonly widthPt: number
	readonly heightPt: number
	readonly margins: PageMargins
	readonly headerBlocks: readonly LayoutBlock[]
	readonly footerBlocks: readonly LayoutBlock[]
	readonly backgroundFloats?: readonly LayoutFloatingImage[]
	readonly foregroundFloats?: readonly LayoutFloatingImage[]
	readonly blocks: readonly LayoutBlock[]
}

/** Complete paginated layout produced by `layoutDocument`. */
export interface LayoutResult {
	readonly pages: readonly LayoutPage[]
	readonly totalPages: number
}

/** Hit-test result for an interactive hyperlink fragment on a `LayoutPage`. */
export interface HyperlinkHit {
	readonly pageNumber: number
	readonly hyperlink: HyperlinkTarget
	readonly xPt: number
	readonly yPt: number
	readonly widthPt: number
	readonly heightPt: number
}
