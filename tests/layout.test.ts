import { describe, expect, test } from 'bun:test'
import {
	layoutDocument,
	layoutParagraphLines,
	MockTextMeasurer,
	tokenizeForLineBreak,
} from '../src/layout/index.ts'
import {
	BreakType,
	LineSpacingRule,
	PageOrientation,
	SectionBreakType,
	TextAlign,
	UnderlineStyle,
	VerticalAlignRun,
} from '../src/model/index.ts'
import type {
	DocxDocument,
	ParagraphBlock,
	ResolvedParagraphStyle,
	ResolvedRunStyle,
} from '../src/model/index.ts'
import { DEFAULT_DOCX_THEME, DEFAULT_SECTION_PROPERTIES } from '../src/ooxml/index.ts'

const BASE_RUN_STYLE: ResolvedRunStyle = {
	fontFamily: 'Calibri',
	fontSizePt: 12,
	bold: false,
	italic: false,
	underline: UnderlineStyle.None,
	underlineColor: null,
	strike: false,
	doubleStrike: false,
	allCaps: false,
	smallCaps: false,
	vanish: false,
	color: '#000000',
	highlight: null,
	shading: null,
	verticalAlign: VerticalAlignRun.Baseline,
	letterSpacingPt: 0,
}

function makeParagraphStyle(
	overrides: Partial<ResolvedParagraphStyle> = {},
): ResolvedParagraphStyle {
	return {
		styleId: 'Normal',
		align: TextAlign.Left,
		spacing: { beforePt: 0, afterPt: 0, line: 1, lineRule: LineSpacingRule.Auto },
		indent: { leftPt: 0, rightPt: 0, firstLinePt: 0 },
		keepNext: false,
		keepLines: false,
		pageBreakBefore: false,
		widowControl: true,
		bidi: false,
		shading: null,
		borders: null,
		tabs: [],
		outlineLevel: null,
		listRef: null,
		defaultRunStyle: BASE_RUN_STYLE,
		...overrides,
	}
}

function makeParagraph(
	text: string,
	styleOverrides: Partial<ResolvedParagraphStyle> = {},
): ParagraphBlock {
	return {
		kind: 'paragraph',
		style: makeParagraphStyle(styleOverrides),
		inlines: text.length > 0 ? [{ kind: 'text', text, style: BASE_RUN_STYLE }] : [],
	}
}

describe('tokenizeForLineBreak', () => {
	test('splits words, spaces, hyphens, and CJK characters', () => {
		const tokens = tokenizeForLineBreak('hello-world 你好')
		expect(tokens.map(t => t.text)).toEqual(['hello-', 'world', ' ', '你', '好'])
	})
})

describe('layoutParagraphLines', () => {
	const measurer = new MockTextMeasurer(0.5) // 12pt -> 6pt per char

	test('wraps long text and splits oversized unbreakable tokens', () => {
		const para = makeParagraph('alpha beta gamma delta epsilon')
		const lines = layoutParagraphLines(para, measurer, 70, 36)
		expect(lines.length).toBeGreaterThan(2)
		for (const wrapped of lines) {
			const last = wrapped.line.fragments[wrapped.line.fragments.length - 1]
			if (last) {
				expect(last.xPt + last.widthPt).toBeLessThanOrEqual(70.5)
			}
		}

		const longWord = makeParagraph('Supercalifragilisticexpialidocious')
		const splitLines = layoutParagraphLines(longWord, measurer, 60, 36)
		expect(splitLines.length).toBeGreaterThan(2)
	})

	test('aligns center, right, and justifies non-last lines only', () => {
		const center = layoutParagraphLines(
			makeParagraph('Hello', { align: TextAlign.Center }),
			measurer,
			100,
			36,
		)
		// 'Hello' is 5 * 6 = 30pt -> centered in 100pt starts at 35pt
		expect(center[0]!.line.fragments[0]!.xPt).toBeCloseTo(35, 3)

		const right = layoutParagraphLines(
			makeParagraph('Hello', { align: TextAlign.Right }),
			measurer,
			100,
			36,
		)
		expect(right[0]!.line.fragments[0]!.xPt).toBeCloseTo(70, 3)

		const justified = layoutParagraphLines(
			makeParagraph('one two three four five six', { align: TextAlign.Justify }),
			measurer,
			90,
			36,
		)
		expect(justified.length).toBeGreaterThan(1)
		const firstLineFrags = justified[0]!.line.fragments
		const firstLineEnd =
			firstLineFrags[firstLineFrags.length - 1]!.xPt +
			firstLineFrags[firstLineFrags.length - 1]!.widthPt
		expect(firstLineEnd).toBeCloseTo(90, 2)

		// Last line should stay left-aligned
		const lastLine = justified[justified.length - 1]!.line
		expect(lastLine.isLastLine).toBe(true)
		expect(lastLine.fragments[0]!.xPt).toBe(0)
	})

	test('applies first-line indent, hanging indent, tabs, and exact line height', () => {
		const indented = layoutParagraphLines(
			makeParagraph('First line wraps onto the second line right here', {
				indent: { leftPt: 20, rightPt: 0, firstLinePt: -10 },
				spacing: { beforePt: 0, afterPt: 0, line: 24, lineRule: LineSpacingRule.Exact },
			}),
			measurer,
			120,
			36,
		)
		expect(indented.length).toBeGreaterThan(1)
		expect(indented[0]!.line.xPt).toBe(10)
		expect(indented[1]!.line.xPt).toBe(20)
		expect(indented[0]!.line.heightPt).toBe(24)

		const tabbed: ParagraphBlock = {
			kind: 'paragraph',
			style: makeParagraphStyle({
				tabs: [{ positionPt: 100, align: 'left', leader: 'none' }],
			}),
			inlines: [
				{ kind: 'text', text: 'A', style: BASE_RUN_STYLE },
				{ kind: 'tab', style: BASE_RUN_STYLE },
				{ kind: 'text', text: 'B', style: BASE_RUN_STYLE },
			],
		}
		const tabLines = layoutParagraphLines(tabbed, measurer, 300, 36)
		expect(tabLines[0]!.line.fragments[1]!.xPt).toBe(100)
	})

	test('preserves vertical height on empty paragraphs', () => {
		const empty = layoutParagraphLines(makeParagraph(''), measurer, 300, 36)
		expect(empty.length).toBe(1)
		expect(empty[0]!.line.heightPt).toBeGreaterThan(10)
	})
})

describe('layoutDocument pagination', () => {
	const measurer = new MockTextMeasurer(0.5)

	test('paginates overflowing paragraphs, collapses spacing, and honors page breaks', () => {
		const blocks: ParagraphBlock[] = []
		for (let i = 0; i < 12; i++) {
			blocks.push(
				makeParagraph(`Paragraph ${i + 1}`, {
					spacing: {
						beforePt: 10,
						afterPt: 16,
						line: 20,
						lineRule: LineSpacingRule.Exact,
					},
				}),
			)
		}

		// Tiny page height: 200pt with 40pt top/bottom margins -> 120pt usable height
		const doc: DocxDocument = {
			theme: DEFAULT_DOCX_THEME,
			stylesCount: 1,
			defaultTabStopPt: 36,
			media: new Map(),
			sections: [
				{
					properties: {
						...DEFAULT_SECTION_PROPERTIES,
						widthPt: 400,
						heightPt: 200,
						margins: {
							topPt: 40,
							rightPt: 40,
							bottomPt: 40,
							leftPt: 40,
							headerPt: 20,
							footerPt: 20,
							gutterPt: 0,
						},
					},
					blocks,
				},
			],
		}

		const result = layoutDocument(doc, measurer)
		expect(result.totalPages).toBeGreaterThan(2)

		// First paragraph on page 1 starts directly at top margin (beforePt collapsed at top of page)
		const p1 = result.pages[0]!.blocks[0]!
		expect(p1.yPt).toBe(40)

		// Second paragraph gap should be max(after=16, before=10) = 16pt -> 40 + 20 + 16 = 76pt
		const p2 = result.pages[0]!.blocks[1]!
		expect(p2.yPt).toBe(76)
	})

	test('handles inline page breaks and multi-section page orientations', () => {
		const doc: DocxDocument = {
			theme: DEFAULT_DOCX_THEME,
			stylesCount: 1,
			defaultTabStopPt: 36,
			media: new Map(),
			sections: [
				{
					properties: DEFAULT_SECTION_PROPERTIES,
					blocks: [
						{
							kind: 'paragraph',
							style: makeParagraphStyle(),
							inlines: [
								{ kind: 'text', text: 'Page 1', style: BASE_RUN_STYLE },
								{ kind: 'break', breakType: BreakType.Page, style: BASE_RUN_STYLE },
								{ kind: 'text', text: 'Page 2', style: BASE_RUN_STYLE },
							],
						},
					],
				},
				{
					properties: {
						...DEFAULT_SECTION_PROPERTIES,
						widthPt: 792,
						heightPt: 612,
						orientation: PageOrientation.Landscape,
						breakType: SectionBreakType.NextPage,
					},
					blocks: [makeParagraph('Landscape Page 3')],
				},
			],
		}

		const result = layoutDocument(doc, measurer)
		expect(result.totalPages).toBe(3)
		expect(result.pages[0]!.widthPt).toBe(612)
		expect(result.pages[1]!.widthPt).toBe(612)
		expect(result.pages[2]!.widthPt).toBe(792)
		expect(result.pages[2]!.heightPt).toBe(612)
	})
})
