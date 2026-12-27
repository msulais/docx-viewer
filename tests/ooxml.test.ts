import { describe, expect, test } from 'bun:test'
import {
	BreakType,
	LineSpacingRule,
	PageOrientation,
	TextAlign,
	UnderlineStyle,
} from '../src/model/index.ts'
import { parseXml } from '../src/opc/xml.ts'
import {
	applyThemeTintShade,
	DEFAULT_DOCX_THEME,
	eighthPointsToPt,
	emuToPt,
	halfPointsToPt,
	parseDocx,
	parseHalfPointsToPt,
	parseThemeXml,
	parseTwipsToPt,
	ptToCssPx,
	StyleRegistry,
	twipsToPt,
} from '../src/ooxml/index.ts'
import { ZipWriter } from '../src/zip/index.ts'

describe('OOXML unit conversions', () => {
	test('converts twips, half-points, eighth-points, EMUs, and CSS px accurately', () => {
		expect(twipsToPt(1440)).toBe(72)
		expect(halfPointsToPt(24)).toBe(12)
		expect(eighthPointsToPt(12)).toBe(1.5)
		expect(emuToPt(914400)).toBe(72)
		expect(ptToCssPx(72)).toBe(96)
		expect(ptToCssPx(72, 1.5)).toBe(144)
	})

	test('supports both integer twips/half-points and Strict universal measure strings', () => {
		expect(parseTwipsToPt('1440')).toBe(72)
		expect(parseTwipsToPt('1in')).toBe(72)
		expect(parseTwipsToPt('2.54cm')).toBeCloseTo(72, 5)
		expect(parseTwipsToPt('25.4mm')).toBeCloseTo(72, 5)
		expect(parseTwipsToPt('6pc')).toBe(72)
		expect(parseHalfPointsToPt('22')).toBe(11)
		expect(parseHalfPointsToPt('14pt')).toBe(14)
	})
})

describe('Theme parsing and tint/shade', () => {
	test('parses a:theme colors and major/minor fonts', () => {
		const themeXml = parseXml(`
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Custom Theme">
	<a:themeElements>
		<a:clrScheme name="Custom">
			<a:dk1><a:sysClr val="windowText" lastClr="111111"/></a:dk1>
			<a:accent1><a:srgbClr val="2563EB"/></a:accent1>
		</a:clrScheme>
		<a:fontScheme name="CustomFonts">
			<a:majorFont><a:latin typeface="Aptos Display"/></a:majorFont>
			<a:minorFont><a:latin typeface="Aptos"/></a:minorFont>
		</a:fontScheme>
	</a:themeElements>
</a:theme>`)

		const theme = parseThemeXml(themeXml)
		expect(theme.name).toBe('Custom Theme')
		expect(theme.colors['dk1']).toBe('#111111')
		expect(theme.colors['accent1']).toBe('#2563EB')
		expect(theme.majorFont).toBe('Aptos Display')
		expect(theme.minorFont).toBe('Aptos')

		// 50% shade (0x80 ~= 0.502) darkens white toward mid-gray
		expect(applyThemeTintShade('#FFFFFF', undefined, '80')).toBe('#808080')
		// 50% tint (0x80) lightens black toward mid-gray
		expect(applyThemeTintShade('#000000', '80', undefined)).toBe('#7F7F7F')
	})
})

describe('StyleRegistry cascade', () => {
	const stylesXml = parseXml(`
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
	<w:docDefaults>
		<w:rPrDefault>
			<w:rPr>
				<w:rFonts w:asciiTheme="minorHAnsi"/>
				<w:sz w:val="22"/>
				<w:color w:val="222222"/>
			</w:rPr>
		</w:rPrDefault>
		<w:pPrDefault>
			<w:pPr>
				<w:spacing w:after="160" w:line="276" w:lineRule="auto"/>
			</w:pPr>
		</w:pPrDefault>
	</w:docDefaults>
	<w:style w:type="paragraph" w:default="1" w:styleId="Normal">
		<w:name w:val="Normal"/>
		<w:pPr>
			<w:tabs>
				<w:tab w:val="left" w:pos="720"/>
				<w:tab w:val="right" w:pos="2880" w:leader="dot"/>
			</w:tabs>
		</w:pPr>
	</w:style>
	<w:style w:type="paragraph" w:styleId="Heading1">
		<w:name w:val="heading 1"/>
		<w:basedOn w:val="Normal"/>
		<w:pPr>
			<w:keepNext/>
			<w:spacing w:before="240" w:after="0"/>
			<w:outlineLvl w:val="0"/>
			<w:tabs>
				<w:tab w:val="clear" w:pos="720"/>
			</w:tabs>
		</w:pPr>
		<w:rPr>
			<w:rFonts w:asciiTheme="majorHAnsi"/>
			<w:b/>
			<w:sz w:val="32"/>
			<w:color w:themeColor="accent1"/>
		</w:rPr>
	</w:style>
	<w:style w:type="character" w:styleId="StrongItalic">
		<w:name w:val="StrongItalic"/>
		<w:rPr><w:i/><w:u w:val="single"/></w:rPr>
	</w:style>
	<w:style w:type="paragraph" w:styleId="CycleA">
		<w:basedOn w:val="CycleB"/>
	</w:style>
	<w:style w:type="paragraph" w:styleId="CycleB">
		<w:basedOn w:val="CycleA"/>
	</w:style>
</w:styles>`)

	const registry = StyleRegistry.fromXml(stylesXml, DEFAULT_DOCX_THEME)

	test('resolves docDefaults, basedOn chain, tab clearing, and direct overrides', () => {
		const pPr = parseXml(`
<w:pPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
	<w:pStyle w:val="Heading1"/>
	<w:jc w:val="center"/>
	<w:ind w:start="360" w:hanging="180"/>
</w:pPr>`)

		const pStyle = registry.resolveParagraphStyle(pPr)
		expect(pStyle.styleId).toBe('Heading1')
		expect(pStyle.align).toBe(TextAlign.Center)
		expect(pStyle.keepNext).toBe(true)
		expect(pStyle.outlineLevel).toBe(0)
		expect(pStyle.spacing.beforePt).toBe(12)
		expect(pStyle.spacing.afterPt).toBe(0)
		expect(pStyle.spacing.lineRule).toBe(LineSpacingRule.Auto)
		expect(pStyle.spacing.line).toBeCloseTo(1.15, 5)
		expect(pStyle.indent.leftPt).toBe(18)
		expect(pStyle.indent.firstLinePt).toBe(-9)
		// 720 twips (36pt) cleared; 2880 twips (144pt) inherited
		expect(pStyle.tabs.length).toBe(1)
		expect(pStyle.tabs[0]!.positionPt).toBe(144)

		// Paragraph default run style inherits Heading1
		expect(pStyle.defaultRunStyle.fontFamily).toBe('Calibri Light')
		expect(pStyle.defaultRunStyle.fontSizePt).toBe(16)
		expect(pStyle.defaultRunStyle.bold).toBe(true)
		expect(pStyle.defaultRunStyle.color).toBe('#4472C4')

		// Direct run turns OFF inherited bold and applies character style
		const rPr = parseXml(`
<w:rPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
	<w:rStyle w:val="StrongItalic"/>
	<w:b w:val="0"/>
	<w:highlight w:val="yellow"/>
</w:rPr>`)
		const rStyle = registry.resolveRunStyle('Heading1', rPr)
		expect(rStyle.bold).toBe(false)
		expect(rStyle.italic).toBe(true)
		expect(rStyle.underline).toBe(UnderlineStyle.Single)
		expect(rStyle.fontSizePt).toBe(16)
		expect(rStyle.highlight).toBe('#FFFF00')
	})

	test('guards against cyclic basedOn chains', () => {
		const pPr = parseXml(
			'<w:pPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
				'<w:pStyle w:val="CycleA"/>' +
				'</w:pPr>',
		)
		const resolved = registry.resolveParagraphStyle(pPr)
		expect(resolved.styleId).toBe('CycleA')
	})
})

describe('parseDocx end-to-end', () => {
	test('parses multi-section document, hyperlinks, breaks, sdt, tracked changes, and settings', async () => {
		const writer = new ZipWriter()
		writer.set(
			'[Content_Types].xml',
			`<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
	<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
	<Default Extension="xml" ContentType="application/xml"/>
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
	<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
	<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.org" TargetMode="External"/>
</Relationships>`,
		)
		writer.set(
			'word/settings.xml',
			`<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
	<w:defaultTabStop w:val="960"/>
</w:settings>`,
		)
		writer.set(
			'word/document.xml',
			`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
	<w:body>
		<w:sdt>
			<w:sdtContent>
				<w:p>
					<w:pPr>
						<w:sectPr>
							<w:pgSz w:w="12240" w:h="15840"/>
							<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
						</w:sectPr>
					</w:pPr>
					<w:r><w:t>Cover</w:t><w:tab/><w:t>Title</w:t></w:r>
				</w:p>
			</w:sdtContent>
		</w:sdt>
		<w:p>
			<w:hyperlink r:id="rId2" w:tooltip="Open site">
				<w:r><w:t>Visit</w:t></w:r>
			</w:hyperlink>
			<w:ins><w:r><w:t> added</w:t></w:r></w:ins>
			<w:del><w:r><w:delText> removed</w:delText></w:r></w:del>
			<w:r><w:br w:type="page"/></w:r>
		</w:p>
		<w:sectPr>
			<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>
			<w:cols w:num="2" w:space="720"/>
		</w:sectPr>
	</w:body>
</w:document>`,
		)

		const doc = await parseDocx(await writer.build())
		expect(doc.defaultTabStopPt).toBe(48)
		expect(doc.sections.length).toBe(2)

		// Section 1: Portrait cover from w:sdt + paragraph-level sectPr
		const s1 = doc.sections[0]!
		expect(s1.properties.orientation).toBe(PageOrientation.Portrait)
		expect(s1.properties.widthPt).toBe(612)
		expect(s1.blocks.length).toBe(1)
		const p1 = s1.blocks[0]!
		expect(p1.kind).toBe('paragraph')
		if (p1.kind === 'paragraph') {
			expect(p1.inlines.map(n => n.kind)).toEqual(['text', 'tab', 'text'])
		}

		// Section 2: Landscape 2-column with hyperlink, tracked insertion, and page break
		const s2 = doc.sections[1]!
		expect(s2.properties.orientation).toBe(PageOrientation.Landscape)
		expect(s2.properties.widthPt).toBe(792)
		expect(s2.properties.columns).toBe(2)
		const p2 = s2.blocks[0]!
		expect(p2.kind).toBe('paragraph')
		if (p2.kind === 'paragraph') {
			expect(p2.inlines.length).toBe(3)
			const linkInline = p2.inlines[0]!
			expect(linkInline.kind).toBe('text')
			if (linkInline.kind === 'text') {
				expect(linkInline.text).toBe('Visit')
				expect(linkInline.hyperlink?.url).toBe('https://example.org')
				expect(linkInline.hyperlink?.tooltip).toBe('Open site')
			}
			const insInline = p2.inlines[1]!
			expect(insInline.kind === 'text' && insInline.text).toBe(' added')
			const brInline = p2.inlines[2]!
			expect(brInline.kind === 'break' && brInline.breakType).toBe(BreakType.Page)
		}
	})
})
