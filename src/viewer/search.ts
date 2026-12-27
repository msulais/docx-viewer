import type {
	LayoutBlock,
	LayoutLine,
	LayoutResult,
	LayoutTextFragment,
} from '../model/layout.ts'

/** A page-relative highlight rectangle in points (`pt`). */
export interface SearchRect {
	readonly xPt: number
	readonly yPt: number
	readonly widthPt: number
	readonly heightPt: number
}

/** Highlight box passed to `renderPageToCanvas` for painting search matches. */
export interface SearchHighlightRect extends SearchRect {
	readonly isActive: boolean
}

/** A single text search match across one or more fragments on a `LayoutPage`. */
export interface SearchMatch {
	readonly index: number
	readonly pageNumber: number
	readonly text: string
	readonly rects: readonly SearchRect[]
}

/** Options for `searchLayout`. */
export interface SearchOptions {
	readonly caseSensitive?: boolean
}

interface TextSpanRef {
	readonly frag: LayoutTextFragment
	readonly start: number
	readonly end: number
}

function searchLine(
	line: LayoutLine,
	pageNumber: number,
	needle: string,
	caseSensitive: boolean,
	matches: SearchMatch[],
): void {
	const refs: TextSpanRef[] = []
	let lineText = ''

	for (const frag of line.fragments) {
		if (frag.kind !== 'text' || frag.text.length === 0) {
			continue
		}
		const start = lineText.length
		lineText += frag.text
		refs.push({ frag, start, end: lineText.length })
	}

	if (lineText.length < needle.length) {
		return
	}

	const haystack = caseSensitive ? lineText : lineText.toLowerCase()
	let from = 0

	while (from <= haystack.length - needle.length) {
		const hitStart = haystack.indexOf(needle, from)
		if (hitStart === -1) {
			break
		}
		const hitEnd = hitStart + needle.length
		const rects: SearchRect[] = []

		for (const ref of refs) {
			if (ref.end <= hitStart || ref.start >= hitEnd) {
				continue
			}
			const fragLen = ref.frag.text.length
			if (fragLen === 0) {
				continue
			}
			const localStart = Math.max(0, hitStart - ref.start)
			const localEnd = Math.min(fragLen, hitEnd - ref.start)
			const xStart = ref.frag.xPt + (localStart / fragLen) * ref.frag.widthPt
			const xEnd = ref.frag.xPt + (localEnd / fragLen) * ref.frag.widthPt

			rects.push({
				xPt: xStart,
				yPt: ref.frag.baselineYPt - ref.frag.ascentPt,
				widthPt: Math.max(1, xEnd - xStart),
				heightPt: ref.frag.ascentPt + ref.frag.descentPt,
			})
		}

		if (rects.length > 0) {
			matches.push({
				index: matches.length,
				pageNumber,
				text: lineText.slice(hitStart, hitEnd),
				rects,
			})
		}

		from = hitEnd
	}
}

function searchBlocks(
	blocks: readonly LayoutBlock[],
	pageNumber: number,
	needle: string,
	caseSensitive: boolean,
	matches: SearchMatch[],
): void {
	for (const block of blocks) {
		if (block.kind === 'paragraph') {
			for (const line of block.lines) {
				searchLine(line, pageNumber, needle, caseSensitive, matches)
			}
		}
		else if (block.kind === 'table') {
			for (const cell of block.cells) {
				searchBlocks(cell.blocks, pageNumber, needle, caseSensitive, matches)
			}
		}
	}
}

/**
 * Searches all headers, body paragraphs, tables, and footers in a `LayoutResult`
 * and returns page-relative bounding rectangles for every match.
 */
export function searchLayout(
	layout: LayoutResult,
	query: string,
	options: SearchOptions = {},
): SearchMatch[] {
	const trimmed = query
	if (trimmed.length === 0) {
		return []
	}

	const caseSensitive = options.caseSensitive ?? false
	const needle = caseSensitive ? trimmed : trimmed.toLowerCase()
	const matches: SearchMatch[] = []

	for (const page of layout.pages) {
		searchBlocks(page.headerBlocks, page.pageNumber, needle, caseSensitive, matches)
		searchBlocks(page.blocks, page.pageNumber, needle, caseSensitive, matches)
		searchBlocks(page.footerBlocks, page.pageNumber, needle, caseSensitive, matches)
	}

	return matches
}
