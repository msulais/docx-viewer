import { describe, expect, test } from 'bun:test'
import {
	layoutDocument,
	layoutParagraphLines,
	MockTextMeasurer,
} from '../src/layout/index.ts'
import { LineSpacingRule, TextAlign, UnderlineStyle, VerticalAlignRun } from '../src/model/index.ts'
import type { ParagraphBlock, ResolvedRunStyle } from '../src/model/index.ts'
import { parseXml } from '../src/opc/xml.ts'
import {
	DEFAULT_DOCX_THEME,
	formatLetter,
	formatRoman,
	NumberingRegistry,
	parseDocx,
} from '../src/ooxml/index.ts'
import { hitTestHyperlink } from '../src/viewer/index.ts'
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

describe('Numbering formatters and multi-level tracker', () => {
	test('formats Roman numerals and alphabetic list labels', () => {
		expect(formatRoman(4, true)).toBe('IV')
		expect(formatRoman(14, false)).toBe('xiv')
		expect(formatLetter(1, false)).toBe('a')
		expect(formatLetter(27, true)).toBe('AA')
	})

	test('tracks multi-level counters, resets deeper levels, normalizes Symbol bullets, and applies startOverride', () => {
		const numberingXml = parseXml(`
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
	<w:abstractNum w:abstractNumId="1">
		<w:lvl w:ilvl="0">
			<w:start w:val="1"/>
			<w:numFmt w:val="decimal"/>
			<w:lvlText w:val="%1."/>
			<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
		</w:lvl>
		<w:lvl w:ilvl="1">
			<w:start w:val="1"/>
			<w:numFmt w:val="decimal"/>
			<w:lvlText w:val="%1.%2."/>
			<w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr>
		</w:lvl>
	</w:abstractNum>
	<w:abstractNum w:abstractNumId="2">
		<w:lvl w:ilvl="0">
			<w:numFmt w:val="bullet"/>
			<w:lvlText w:val="&#xF0B7;"/>
			<w:rPr><w:rFonts w:ascii="Symbol"/></w:rPr>
			<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
		</w:lvl>
	</w:abstractNum>
	<w:num w:numId="10">
		<w:abstractNumId w:val="1"/>
	</w:num>
	<w:num w:numId="11">
		<w:abstractNumId w:val="1"/>
		<w:lvlOverride w:ilvl="0"><w:startOverride w:val="5"/></w:lvlOverride>
	</w:num>
	<w:num w:numId="20">
		<w:abstractNumId w:val="2"/>
	</w:num>
</w:numbering>`)

		const registry = NumberingRegistry.fromXml(numberingXml, DEFAULT_DOCX_THEME)
		const tracker = registry.createTracker()

		expect(tracker.next(10, 0, RUN_STYLE)?.marker.text).toBe('1.')
		expect(tracker.next(10, 1, RUN_STYLE)?.marker.text).toBe('1.1.')
		expect(tracker.next(10, 1, RUN_STYLE)?.marker.text).toBe('1.2.')
		expect(tracker.next(10, 0, RUN_STYLE)?.marker.text).toBe('2.')
		// Deeper level must reset to 1 after parent incremented
		expect(tracker.next(10, 1, RUN_STYLE)?.marker.text).toBe('2.1.')

		expect(tracker.next(11, 0, RUN_STYLE)?.marker.text).toBe('5.')
		// Subsequent item referencing base numId=10 shares abstractNumId=1 and continues from 5 -> 6
		expect(tracker.next(10, 0, RUN_STYLE)?.marker.text).toBe('6.')

		const bullet = tracker.next(20, 0, RUN_STYLE)!
		expect(bullet.marker.text).toBe('•')
		expect(bullet.marker.style.fontFamily).toBe('Calibri')
		expect(bullet.indent.leftPt).toBe(36)
		expect(bullet.indent.firstLinePt).toBe(-18)
	})
})

describe('Hanging-indent implicit tab stop', () => {
	test('snaps tab to leftPt when paragraph has a hanging indent', () => {
		const measurer = new MockTextMeasurer(0.5)
		const para: ParagraphBlock = {
			kind: 'paragraph',
			style: {
				styleId: 'Normal',
				align: TextAlign.Left,
				spacing: { beforePt: 0, afterPt: 0, line: 1, lineRule: LineSpacingRule.Auto },
				indent: { leftPt: 110, rightPt: 0, firstLinePt: -110 },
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
			},
			inlines: [
				{ kind: 'text', text: 'Label:', style: RUN_STYLE },
				{ kind: 'tab', style: RUN_STYLE },
				{ kind: 'text', text: 'Value text', style: RUN_STYLE },
			],
		}

		const lines = layoutParagraphLines(para, measurer, 400, 36)
		expect(lines[0]!.line.fragments[1]!.xPt).toBe(110)
	})
})

describe('Inline DrawingML images, lists, and hyperlink hit-testing', () => {
	test('extracts inline image media, lays out image & list markers, and hit-tests links', async () => {
		const svgBytes = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg" width="40" height="20"/>')
		const writer = new ZipWriter()
		writer.set(
			'[Content_Types].xml',
			`<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
	<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
	<Default Extension="xml" ContentType="application/xml"/>
	<Default Extension="svg" ContentType="image/svg+xml"/>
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
	<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
	<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.svg"/>
	<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/docs" TargetMode="External"/>
</Relationships>`,
		)
		writer.set(
			'word/numbering.xml',
			`<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
	<w:abstractNum w:abstractNumId="1">
		<w:lvl w:ilvl="0">
			<w:start w:val="1"/>
			<w:numFmt w:val="decimal"/>
			<w:lvlText w:val="%1."/>
			<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
		</w:lvl>
	</w:abstractNum>
	<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
</w:numbering>`,
		)
		writer.set('word/media/logo.svg', svgBytes, ZipCompressionMethod.Stored)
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
			<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
			<w:hyperlink r:id="rId3" w:tooltip="Docs">
				<w:r><w:t>First item</w:t></w:r>
			</w:hyperlink>
		</w:p>
		<w:p>
			<w:r>
				<w:drawing>
					<wp:inline>
						<wp:extent cx="1270000" cy="635000"/>
						<wp:docPr id="1" name="Logo" descr="Company Logo"/>
						<a:graphic>
							<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
								<pic:pic>
									<pic:blipFill><a:blip r:embed="rId2"/></pic:blipFill>
								</pic:pic>
							</a:graphicData>
						</a:graphic>
					</wp:inline>
				</w:drawing>
			</w:r>
		</w:p>
		<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
	</w:body>
</w:document>`,
		)

		const doc = await parseDocx(await writer.build())
		expect(doc.media.has('word/media/logo.svg')).toBe(true)
		expect(doc.media.get('word/media/logo.svg')?.contentType).toBe('image/svg+xml')

		const layout = layoutDocument(doc, new MockTextMeasurer(0.5))
		const page = layout.pages[0]!
		expect(page.blocks.length).toBe(2)

		// Paragraph 1 has list marker '1.' at margin + 18pt, linked text 'First item' at margin + 36pt
		const p1 = page.blocks[0]!
		expect(p1.kind).toBe('paragraph')
		if (p1.kind === 'paragraph') {
			const frags = p1.lines[0]!.fragments
			expect(frags.length).toBe(2)
			expect(frags[0]!.kind === 'text' && frags[0]!.text).toBe('1.')
			expect(frags[1]!.kind === 'text' && frags[1]!.text).toBe('First item')
			expect(frags[1]!.xPt).toBe(72 + 36)

			// Hit-test inside the hyperlink text
			const linkFrag = frags[1]!
			if (linkFrag.kind === 'text') {
				const hit = hitTestHyperlink(page, linkFrag.xPt + 5, linkFrag.baselineYPt - 2)
				expect(hit?.hyperlink.url).toBe('https://example.com/docs')
				expect(hit?.hyperlink.tooltip).toBe('Docs')
			}
			// Hit-test outside link (on the list marker)
			expect(hitTestHyperlink(page, frags[0]!.xPt + 1, p1.yPt + 5)).toBeUndefined()
		}

		// Paragraph 2 has inline image 100pt x 50pt (1,270,000 EMU / 12,700 = 100pt)
		const p2 = page.blocks[1]!
		expect(p2.kind).toBe('paragraph')
		if (p2.kind === 'paragraph') {
			const imgFrag = p2.lines[0]!.fragments[0]!
			expect(imgFrag.kind).toBe('image')
			if (imgFrag.kind === 'image') {
				expect(imgFrag.widthPt).toBe(100)
				expect(imgFrag.heightPt).toBe(50)
				expect(imgFrag.altText).toBe('Company Logo')
			}
		}
	})
})
