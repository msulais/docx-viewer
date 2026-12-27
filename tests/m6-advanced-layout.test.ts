import { describe, expect, test } from 'bun:test'
import {
	containsRtlText,
	layoutDocument,
	MockTextMeasurer,
	reorderLineFragmentsBidi,
	tokenizeForLineBreak,
} from '../src/layout/index.ts'
import {
	BreakType,
	LineSpacingRule,
	TextAlign,
	UnderlineStyle,
	VerticalAlignRun,
} from '../src/model/index.ts'
import type {
	DocxDocument,
	LayoutTextFragment,
	ParagraphBlock,
	ResolvedParagraphStyle,
	ResolvedRunStyle,
} from '../src/model/index.ts'
import {
	DEFAULT_DOCX_THEME,
	DEFAULT_SECTION_PROPERTIES,
	deobfuscateOdttf,
	parseDocx,
} from '../src/ooxml/index.ts'
import { ZipCompressionMethod, ZipWriter } from '../src/zip/index.ts'

const RUN_STYLE: ResolvedRunStyle = {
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

function makeStyle(overrides: Partial<ResolvedParagraphStyle> = {}): ResolvedParagraphStyle {
	return {
		styleId: 'Normal',
		align: TextAlign.Left,
		spacing: { beforePt: 0, afterPt: 0, line: 20, lineRule: LineSpacingRule.Exact },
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
		defaultRunStyle: RUN_STYLE,
		...overrides,
	}
}

describe('UAX #14 punctuation & UAX #9 BiDi reordering', () => {
	test('keeps CJK opening/closing punctuation and non-breaking spaces attached', () => {
		const tokens = tokenizeForLineBreak('「你好」世界。foo\u00a0bar')
		expect(tokens.map(t => t.text)).toEqual(['「你', '好」', '世', '界。', 'foo\u00a0bar'])
	})

	test('detects RTL text and visually reorders fragments in RTL paragraphs', () => {
		expect(containsRtlText('مرحبا')).toBe(true)
		expect(containsRtlText('Hello')).toBe(false)

		const frags: LayoutTextFragment[] = [
			{
				kind: 'text',
				xPt: 0,
				baselineYPt: 10,
				widthPt: 30,
				ascentPt: 9,
				descentPt: 2,
				text: 'مرحبا',
				style: RUN_STYLE,
			},
			{
				kind: 'text',
				xPt: 35,
				baselineYPt: 10,
				widthPt: 25,
				ascentPt: 9,
				descentPt: 2,
				text: '2026',
				style: RUN_STYLE,
			},
			{
				kind: 'text',
				xPt: 65,
				baselineYPt: 10,
				widthPt: 35,
				ascentPt: 9,
				descentPt: 2,
				text: 'بالعالم',
				style: RUN_STYLE,
			},
		]

		const visual = reorderLineFragmentsBidi(frags, true)
		expect(visual.map(f => (f.kind === 'text' ? f.text : ''))).toEqual([
			'بالعالم',
			'2026',
			'مرحبا',
		])
		expect(visual[0]!.xPt).toBe(0)
	})
})

describe('ODTTF font de-obfuscation (ECMA-376 Part 2 §14.2.1)', () => {
	test('XORs first 32 bytes with reversed GUID key and leaves remaining bytes untouched', () => {
		const guid = '{01020304-0506-0708-090A-0B0C0D0E0F10}'
		const original = new Uint8Array(48)
		for (let i = 0; i < original.length; i++) {
			original[i] = i
		}

		const obfuscated = deobfuscateOdttf(original, guid)
		// Byte 0 XORed with last GUID byte 0x10; byte 15 XORed with first GUID byte 0x01
		expect(obfuscated[0]).toBe(0 ^ 0x10)
		expect(obfuscated[15]).toBe(15 ^ 0x01)
		expect(obfuscated[16]).toBe(16 ^ 0x10)
		// Byte 32+ untouched
		expect(obfuscated[32]).toBe(32)
		// Applying twice recovers original bytes identically
		expect(deobfuscateOdttf(obfuscated, guid)).toEqual(original)
	})
})

describe('Multi-column flow, keepNext, and widowControl', () => {
	const measurer = new MockTextMeasurer(0.5)

	test('flows blocks into column 2 on the same page before starting page 2', () => {
		const blocks: ParagraphBlock[] = [
			{
				kind: 'paragraph',
				style: makeStyle(),
				inlines: [
					{ kind: 'text', text: 'Col 1', style: RUN_STYLE },
					{ kind: 'break', breakType: BreakType.Column, style: RUN_STYLE },
					{ kind: 'text', text: 'Col 2', style: RUN_STYLE },
				],
			},
		]

		const doc: DocxDocument = {
			theme: DEFAULT_DOCX_THEME,
			stylesCount: 1,
			defaultTabStopPt: 36,
			media: new Map(),
			sections: [
				{
					properties: {
						...DEFAULT_SECTION_PROPERTIES,
						widthPt: 500,
						heightPt: 400,
						margins: {
							topPt: 40,
							rightPt: 40,
							bottomPt: 40,
							leftPt: 40,
							headerPt: 20,
							footerPt: 20,
							gutterPt: 0,
						},
						columns: 2,
						columnSpacePt: 20,
					},
					blocks,
				},
			],
		}

		const result = layoutDocument(doc, measurer)
		expect(result.totalPages).toBe(1)
		const page = result.pages[0]!
		expect(page.blocks.length).toBe(2)
		// Column 1 starts at left margin 40pt; Column 2 starts at 40 + 200 + 20 = 260pt
		expect(page.blocks[0]!.xPt).toBe(40)
		expect(page.blocks[1]!.xPt).toBe(260)
	})

	test('keepNext moves heading together with following paragraph onto next page', () => {
		// Usable height = 90pt (4 lines of 20pt fit)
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
						heightPt: 170,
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
					blocks: [
						{ kind: 'paragraph', style: makeStyle(), inlines: [{ kind: 'text', text: 'P1', style: RUN_STYLE }] },
						{ kind: 'paragraph', style: makeStyle(), inlines: [{ kind: 'text', text: 'P2', style: RUN_STYLE }] },
						{ kind: 'paragraph', style: makeStyle(), inlines: [{ kind: 'text', text: 'P3', style: RUN_STYLE }] },
						{
							kind: 'paragraph',
							style: makeStyle({ keepNext: true }),
							inlines: [{ kind: 'text', text: 'Heading', style: RUN_STYLE }],
						},
						{
							kind: 'paragraph',
							style: makeStyle(),
							inlines: [{ kind: 'text', text: 'Body after heading', style: RUN_STYLE }],
						},
					],
				},
			],
		}

		const result = layoutDocument(doc, measurer)
		expect(result.totalPages).toBe(2)
		// Heading should have moved to page 2 alongside 'Body after heading'
		expect(result.pages[0]!.blocks.length).toBe(3)
		expect(result.pages[1]!.blocks.length).toBe(2)
	})

	test('widowControl pulls penultimate line to prevent a 1-line widow on page 2', () => {
		// Usable height = 65pt -> 3 lines of 20pt fit, leaving 1 widow of a 4-line paragraph.
		// widowControl should split 2 + 2 instead of 3 + 1.
		const doc: DocxDocument = {
			theme: DEFAULT_DOCX_THEME,
			stylesCount: 1,
			defaultTabStopPt: 36,
			media: new Map(),
			sections: [
				{
					properties: {
						...DEFAULT_SECTION_PROPERTIES,
						widthPt: 200,
						heightPt: 145,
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
					blocks: [
						{
							kind: 'paragraph',
							style: makeStyle({ widowControl: true }),
							inlines: [
								{
									kind: 'text',
									text: 'alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi',
									style: RUN_STYLE,
								},
							],
						},
					],
				},
			],
		}

		const result = layoutDocument(doc, measurer)
		expect(result.totalPages).toBe(2)
		const p1 = result.pages[0]!.blocks[0]!
		const p2 = result.pages[1]!.blocks[0]!
		if (p1.kind === 'paragraph' && p2.kind === 'paragraph') {
			expect(p2.lines.length).toBeGreaterThanOrEqual(2)
		}
	})
})

describe('Anchored floating images (wp:anchor) & fontTable.xml loading', () => {
	test('parses wp:anchor float, wraps square text around it, and loads ODTTF fontTable', async () => {
		const fakeFontOriginal = new Uint8Array(64).fill(0x41)
		const guid = '{11223344-5566-7788-99AA-BBCCDDEEFF00}'
		const obfuscatedFont = deobfuscateOdttf(fakeFontOriginal, guid)

		const writer = new ZipWriter()
		writer.set(
			'[Content_Types].xml',
			`<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
	<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
	<Default Extension="xml" ContentType="application/xml"/>
	<Default Extension="svg" ContentType="image/svg+xml"/>
	<Default Extension="odttf" ContentType="application/vnd.openxmlformats-officedocument.obfuscatedFont"/>
</Types>`,
		)
		writer.set(
			'_rels/.rels',
			`<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
	<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`,
		)
		writer.set(
			'word/_rels/document.xml.rels',
			`<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
	<Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/float.svg"/>
	<Relationship Id="rIdFonts" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>
</Relationships>`,
		)
		writer.set(
			'word/_rels/fontTable.xml.rels',
			`<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
	<Relationship Id="rIdF1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/font1.odttf"/>
</Relationships>`,
		)
		writer.set(
			'word/fontTable.xml',
			`<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
	<w:font w:name="CustomDocFont">
		<w:embedRegular r:id="rIdF1" w:fontKey="${guid}"/>
	</w:font>
</w:fonts>`,
		)
		writer.set('word/fonts/font1.odttf', obfuscatedFont, ZipCompressionMethod.Stored)
		writer.set('word/media/float.svg', '<svg xmlns="http://www.w3.org/2000/svg"/>', ZipCompressionMethod.Stored)
		writer.set(
			'word/document.xml',
			`<w:document
	xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
	xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
	xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
	xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
	xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
	<w:body>
		<w:p>
			<w:r>
				<w:drawing>
					<wp:anchor behindDoc="0" distT="0" distB="0" distL="0" distR="127000">
						<wp:positionH relativeFrom="column"><wp:align>left</wp:align></wp:positionH>
						<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
						<wp:extent cx="1270000" cy="635000"/>
						<wp:wrapSquare wrapText="bothSides"/>
						<wp:docPr id="1" name="Float Graphic"/>
						<a:graphic>
							<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
								<pic:pic><pic:blipFill><a:blip r:embed="rIdImg"/></pic:blipFill></pic:pic>
							</a:graphicData>
						</a:graphic>
					</wp:anchor>
				</w:drawing>
			</w:r>
			<w:r><w:t>This paragraph wraps neatly to the right of the left-floated DrawingML anchor image across multiple lines.</w:t></w:r>
		</w:p>
		<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
	</w:body>
</w:document>`,
		)

		const doc = await parseDocx(await writer.build())
		expect(doc.embeddedFonts?.length).toBe(1)
		expect(doc.embeddedFonts?.[0]?.family).toBe('CustomDocFont')
		expect(doc.embeddedFonts?.[0]?.bytes).toEqual(fakeFontOriginal)

		const layout = layoutDocument(doc, new MockTextMeasurer(0.5))
		const page = layout.pages[0]!
		expect(page.foregroundFloats?.length).toBe(1)
		const flt = page.foregroundFloats![0]!
		expect(flt.xPt).toBe(72)
		expect(flt.widthPt).toBe(100)
		expect(flt.heightPt).toBe(50)

		// First line of paragraph must start to the right of float (72 + 100 + 10pt distR = 182pt)
		const para = page.blocks[0]!
		expect(para.kind).toBe('paragraph')
		if (para.kind === 'paragraph') {
			expect(para.lines[0]!.xPt).toBeCloseTo(182, 1)
		}
	})
})
