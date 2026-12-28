import { describe, expect, test } from 'bun:test'
import { DocxEditor, extractPlaceholders, serializeXml, StoryScope } from '../src/editor/index.ts'
import { BreakType, layoutDocument, MockTextMeasurer, parseDocx } from '../src/index.ts'
import {
	findChildElement,
	getAttribute,
	getChildElements,
	getTextContent,
	OpcPackage,
	parseXml,
} from '../src/opc/index.ts'
import { exportDocxToPdf, PdfExportMode } from '../src/pdf/index.ts'
import { ZipArchive, ZipCompressionMethod, ZipWriter } from '../src/zip/index.ts'

const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
	<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
	<Default Extension="xml" ContentType="application/xml"/>
	<Default Extension="png" ContentType="image/png"/>
	<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`

const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
	<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`

const SAMPLE_DOC = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
	<w:body>
		<w:p>
			<w:r><w:t xml:space="preserve">Hello {{</w:t></w:r>
			<w:r><w:rPr><w:b/></w:rPr><w:t>user</w:t></w:r>
			<w:r><w:t>}}, welcome to {{app}}!</w:t></w:r>
		</w:p>
		<w:tbl>
			<w:tr>
				<w:tc>
					<w:p><w:r><w:t>Owner: {{user}}</w:t></w:r></w:p>
				</w:tc>
			</w:tr>
		</w:tbl>
		<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
	</w:body>
</w:document>`

const FULL_TEMPLATE_CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
	<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
	<Default Extension="xml" ContentType="application/xml"/>
	<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
	<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
	<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
	<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>
	<Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/>
</Types>`

const FULL_TEMPLATE_DOC_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
	<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
	<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
	<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>
	<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes" Target="endnotes.xml"/>
</Relationships>`

const FULL_TEMPLATE_DOC = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document
	xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
	xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
	xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
	xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
	xmlns:v="urn:schemas-microsoft-com:vml">
	<w:body>
		<w:p>
			<w:r><w:t xml:space="preserve">Dear {{ </w:t></w:r>
			<w:r><w:rPr><w:b/></w:rPr><w:t>recipient</w:t></w:r>
			<w:r><w:t xml:space="preserve"> }},</w:t></w:r>
		</w:p>
		<w:p>
			<w:r><w:rPr><w:b/><w:color w:val="1D4ED8"/></w:rPr><w:t>{{address}}</w:t></w:r>
		</w:p>
		<w:tbl>
			<w:tr>
				<w:tc>
					<w:p>
						<w:r><w:t>Account: {{</w:t></w:r>
						<w:r><w:t>account_id</w:t></w:r>
						<w:r><w:t>}}</w:t></w:r>
					</w:p>
				</w:tc>
			</w:tr>
		</w:tbl>
		<w:p>
			<w:r>
				<mc:AlternateContent>
					<mc:Choice Requires="wps">
						<w:drawing>
							<wps:txbx>
								<w:txbxContent>
									<w:p>
										<w:r><w:t>Callout: {{</w:t></w:r>
										<w:r><w:t>badge</w:t></w:r>
										<w:r><w:t>}}</w:t></w:r>
									</w:p>
								</w:txbxContent>
							</wps:txbx>
						</w:drawing>
					</mc:Choice>
					<mc:Fallback>
						<w:pict>
							<v:shape>
								<v:textbox>
									<w:txbxContent>
										<w:p><w:r><w:t>Callout: {{badge}}</w:t></w:r></w:p>
									</w:txbxContent>
								</v:textbox>
							</v:shape>
						</w:pict>
					</mc:Fallback>
				</mc:AlternateContent>
			</w:r>
		</w:p>
		<w:sectPr>
			<w:headerReference w:type="default" r:id="rId1"/>
			<w:footerReference w:type="default" r:id="rId2"/>
			<w:pgSz w:w="12240" w:h="15840"/>
		</w:sectPr>
	</w:body>
</w:document>`

const FULL_TEMPLATE_HEADER = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
	<w:p>
		<w:r><w:t>{{</w:t></w:r>
		<w:r><w:rPr><w:b/></w:rPr><w:t>company</w:t></w:r>
		<w:r><w:t xml:space="preserve">}} — For {{recipient}}</w:t></w:r>
	</w:p>
</w:hdr>`

const FULL_TEMPLATE_FOOTER = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
	<w:p>
		<w:r><w:t>Confidential · {{company}} · {{footer_note}}</w:t></w:r>
	</w:p>
</w:ftr>`

const FULL_TEMPLATE_FOOTNOTES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
	<w:footnote w:id="1">
		<w:p><w:r><w:t>Footnote ref: {{fn_ref}}</w:t></w:r></w:p>
	</w:footnote>
</w:footnotes>`

const FULL_TEMPLATE_ENDNOTES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
	<w:endnote w:id="1">
		<w:p><w:r><w:t>Endnote ref: {{en_ref}}</w:t></w:r></w:p>
	</w:endnote>
</w:endnotes>`

async function createBaseDocx(): Promise<Uint8Array> {
	const pngBytes = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 1, 2, 3, 4])
	const writer = new ZipWriter()
	writer.set('[Content_Types].xml', CONTENT_TYPES)
	writer.set('_rels/.rels', ROOT_RELS)
	writer.set('word/document.xml', SAMPLE_DOC)
	writer.set('word/media/icon.png', pngBytes, ZipCompressionMethod.Stored)
	return writer.build()
}

async function createMailMergeTemplateDocx(): Promise<Uint8Array> {
	const writer = new ZipWriter()
	writer.set('[Content_Types].xml', FULL_TEMPLATE_CONTENT_TYPES)
	writer.set('_rels/.rels', ROOT_RELS)
	writer.set('word/_rels/document.xml.rels', FULL_TEMPLATE_DOC_RELS)
	writer.set('word/document.xml', FULL_TEMPLATE_DOC)
	writer.set('word/header1.xml', FULL_TEMPLATE_HEADER)
	writer.set('word/footer1.xml', FULL_TEMPLATE_FOOTER)
	writer.set('word/footnotes.xml', FULL_TEMPLATE_FOOTNOTES)
	writer.set('word/endnotes.xml', FULL_TEMPLATE_ENDNOTES)
	return writer.build()
}

describe('ZipWriter', () => {
	test('writes stored and deflated entries readable by ZipArchive', async () => {
		const raw = new Uint8Array([10, 20, 30, 40])
		const writer = new ZipWriter()
		writer.set('a.txt', 'hello zip')
		writer.set('bin.dat', raw, ZipCompressionMethod.Stored)
		writer.set('temp.txt', 'delete me')
		writer.delete('temp.txt')

		const archive = ZipArchive.from(await writer.build({ comment: 'test-writer' }))
		expect(archive.list().length).toBe(2)
		expect(await archive.readText('a.txt')).toBe('hello zip')
		expect(await archive.readBytes('bin.dat')).toEqual(raw)
		expect(archive.get('bin.dat')?.compressionMethod).toBe(ZipCompressionMethod.Stored)
	})
})

describe('serializeXml', () => {
	test('round-trips namespaces, attributes, self-closing tags, and escaped text', () => {
		const input =
			'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
			'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
			'<w:body><w:p><w:r><w:rPr><w:b/></w:rPr>' +
			'<w:t xml:space="preserve"> A &amp; B &lt; C </w:t></w:r></w:p></w:body></w:document>'

		const parsed = parseXml(input)
		const serialized = serializeXml(parsed)
		const reparsed = parseXml(serialized)

		expect(reparsed.namespaces.length).toBe(2)
		const body = findChildElement(reparsed, 'body')!
		const p = findChildElement(body, 'p')!
		const r = findChildElement(p, 'r')!
		const t = findChildElement(r, 't')!
		expect(getAttribute(t, 'space')).toBe('preserve')
		expect(getTextContent(t)).toBe(' A & B < C ')
	})
})

describe('DocxEditor', () => {
	test('appends formatted paragraph before trailing sectPr and round-trips cleanly', async () => {
		const editor = await DocxEditor.from(await createBaseDocx())
		await editor.appendParagraph(' Injected note ', {
			bold: true,
			italic: true,
			fontSizePt: 14,
			color: '#2563eb',
		})

		const outBytes = await editor.toBytes()
		const reparsedPkg = await OpcPackage.from(outBytes)
		const docXml = await reparsedPkg.readPartXml('word/document.xml')
		const body = findChildElement(docXml, 'body')!
		const children = getChildElements(body)

		// Last child must remain <w:sectPr>
		expect(children[children.length - 1]!.localName).toBe('sectPr')
		const injected = children[children.length - 2]!
		expect(injected.localName).toBe('p')
		expect(getTextContent(injected)).toBe(' Injected note ')

		const run = findChildElement(injected, 'r')!
		const rPr = findChildElement(run, 'rPr')!
		expect(findChildElement(rPr, 'b')).toBeDefined()
		expect(findChildElement(rPr, 'i')).toBeDefined()
		expect(getAttribute(findChildElement(rPr, 'sz')!, 'val')).toBe('28')
		expect(getAttribute(findChildElement(rPr, 'color')!, 'val')).toBe('2563EB')

		const t = findChildElement(run, 't')!
		expect(getAttribute(t, 'space')).toBe('preserve')

		// Untouched stored media stays intact and stored
		expect(reparsedPkg.archive.get('word/media/icon.png')?.compressionMethod).toBe(
			ZipCompressionMethod.Stored,
		)
		expect(await reparsedPkg.readPartBytes('word/media/icon.png')).toEqual(
			new Uint8Array([0x89, 0x50, 0x4e, 0x47, 1, 2, 3, 4]),
		)
	})

	test('replaces tokens split across multiple runs and inside tables', async () => {
		const editor = await DocxEditor.from(await createBaseDocx())
		const res1 = await editor.replaceText('{{user}}', 'Alice')
		const res2 = await editor.replaceText('{{app}}', 'DocxViewer')

		expect(res1.replacements).toBe(2)
		expect(res1.byPart).toEqual({ 'word/document.xml': 2 })
		expect(res2.replacements).toBe(1)
		expect(res2.byPart).toEqual({ 'word/document.xml': 1 })

		const outBytes = await editor.toBytes()
		const reparsedPkg = await OpcPackage.from(outBytes)
		const docXml = await reparsedPkg.readPartXml('word/document.xml')
		const body = findChildElement(docXml, 'body')!
		const firstParagraph = findChildElement(body, 'p')!
		const paragraphText = getChildElements(firstParagraph, 'r')
			.map(r => findChildElement(r, 't'))
			.filter(t => t !== undefined)
			.map(t => getTextContent(t))
			.join('')
		expect(paragraphText).toBe('Hello Alice, welcome to DocxViewer!')

		const tbl = findChildElement(body, 'tbl')!
		expect(getTextContent(tbl)).toContain('Owner: Alice')
	})

	test('supports direct part modification and deletion', async () => {
		const editor = await DocxEditor.from(await createBaseDocx())
		editor.setPartText('custom/meta.txt', 'hello custom')
		editor.deletePart('word/media/icon.png')

		expect(editor.hasPart('custom/meta.txt')).toBe(true)
		expect(editor.hasPart('word/media/icon.png')).toBe(false)
		expect(editor.modifiedParts.has('custom/meta.txt')).toBe(true)

		const reparsedPkg = await OpcPackage.from(await editor.toBytes())
		expect(await reparsedPkg.readPartText('custom/meta.txt')).toBe('hello custom')
		expect(reparsedPkg.hasPart('word/media/icon.png')).toBe(false)
	})

	test('extracts split-run placeholders across body, tables, textboxes, headers, footers, footnotes, and endnotes', async () => {
		const templateBytes = await createMailMergeTemplateDocx()
		const found = await extractPlaceholders(templateBytes)

		expect(found.map(p => p.key)).toEqual([
			'recipient',
			'address',
			'account_id',
			'badge',
			'company',
			'footer_note',
			'fn_ref',
			'en_ref',
		])

		const recipient = found.find(p => p.key === 'recipient')!
		expect(recipient.raw).toBe('{{ recipient }}')
		expect(recipient.rawTokens).toEqual(['{{ recipient }}', '{{recipient}}'])
		expect(recipient.count).toBe(2)
		expect(recipient.parts).toEqual(['word/document.xml', 'word/header1.xml'])
		expect(recipient.scopes).toEqual([StoryScope.Document, StoryScope.Header])

		// AlternateContent Choice + Fallback textbox should only be counted once in extraction
		const badge = found.find(p => p.key === 'badge')!
		expect(badge.count).toBe(1)
		expect(badge.raw).toBe('{{badge}}')

		const company = found.find(p => p.key === 'company')!
		expect(company.count).toBe(2)
		expect(company.parts).toEqual(['word/header1.xml', 'word/footer1.xml'])
		expect(company.scopes).toEqual([StoryScope.Header, StoryScope.Footer])

		expect(found.find(p => p.key === 'fn_ref')?.scopes).toEqual([StoryScope.Footnotes])
		expect(found.find(p => p.key === 'en_ref')?.scopes).toEqual([StoryScope.Endnotes])

		// Story scope filters
		const editor = await DocxEditor.from(templateBytes)
		const bodyOnly = await editor.findPlaceholders({
			includeHeaders: false,
			includeFooters: false,
			includeFootnotes: false,
			includeEndnotes: false,
		})
		expect(bodyOnly.map(p => p.key)).toEqual(['recipient', 'address', 'account_id', 'badge'])
	})

	test('supports custom delimiters, regex patterns, and trimKey=false in findPlaceholders', async () => {
		const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
	<w:body>
		<w:p>
			<w:r><w:t>Hello [[ </w:t></w:r>
			<w:r><w:t>first_name</w:t></w:r>
			<w:r><w:t> ]] and [[last_name]] ($USD_RATE)</w:t></w:r>
		</w:p>
	</w:body>
</w:document>`
		const writer = new ZipWriter()
		writer.set('[Content_Types].xml', CONTENT_TYPES)
		writer.set('_rels/.rels', ROOT_RELS)
		writer.set('word/document.xml', docXml)

		const editor = await DocxEditor.from(await writer.build())

		const bracketed = await editor.findPlaceholders({ delimiters: ['[[', ']]'] })
		expect(bracketed.map(p => ({ key: p.key, raw: p.raw }))).toEqual([
			{ key: 'first_name', raw: '[[ first_name ]]' },
			{ key: 'last_name', raw: '[[last_name]]' },
		])

		const untrimmed = await editor.findPlaceholders({
			delimiters: ['[[', ']]'],
			trimKey: false,
		})
		expect(untrimmed[0]!.key).toBe(' first_name ')

		const customPattern = await editor.findPlaceholders({ pattern: /\$([A-Z_]+)/ })
		expect(customPattern.map(p => ({ key: p.key, raw: p.raw }))).toEqual([
			{ key: 'USD_RATE', raw: '$USD_RATE' },
		])
	})

	test('replaces text across headers, footers, footnotes, endnotes, and textboxes with scope options', async () => {
		const templateBytes = await createMailMergeTemplateDocx()

		// Default: replaces across all story parts
		const editor = await DocxEditor.from(templateBytes)
		const companyRes = await editor.replaceText('{{company}}', 'Acme Corp')
		expect(companyRes.replacements).toBe(2)
		expect(companyRes.byPart).toEqual({
			'word/header1.xml': 1,
			'word/footer1.xml': 1,
		})

		// Textbox in AlternateContent updates both Choice and Fallback branches
		const badgeRes = await editor.replaceText('{{badge}}', 'VIP')
		expect(badgeRes.replacements).toBe(2)

		const fnRes = await editor.replaceText('{{fn_ref}}', 'See appendix A')
		const enRes = await editor.replaceText('{{en_ref}}', 'End citation 1')
		expect(fnRes.byPart).toEqual({ 'word/footnotes.xml': 1 })
		expect(enRes.byPart).toEqual({ 'word/endnotes.xml': 1 })

		const outPkg = await OpcPackage.from(await editor.toBytes())
		expect(await outPkg.readPartText('word/header1.xml')).toContain('Acme Corp')
		expect(await outPkg.readPartText('word/footer1.xml')).toContain('Acme Corp')
		expect(await outPkg.readPartText('word/footnotes.xml')).toContain('See appendix A')
		expect(await outPkg.readPartText('word/endnotes.xml')).toContain('End citation 1')
		expect(await outPkg.readPartText('word/document.xml')).not.toContain('{{badge}}')

		// Scope opt-out leaves headers and footers untouched
		const bodyOnlyEditor = await DocxEditor.from(templateBytes)
		const optOutRes = await bodyOnlyEditor.replaceText('{{company}}', 'Skipped', {
			includeHeaders: false,
			includeFooters: false,
		})
		expect(optOutRes.replacements).toBe(0)
		expect(optOutRes.byPart).toEqual({})
	})

	test('replaceAll performs single-pass batch replacement without chained side effects', async () => {
		const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
	<w:body>
		<w:p>
			<w:r><w:t>{{a}} -> </w:t></w:r>
			<w:r><w:rPr><w:b/></w:rPr><w:t>{{b}}</w:t></w:r>
			<w:r><w:t> | {{user_id}} &amp; {{user}}</w:t></w:r>
		</w:p>
	</w:body>
</w:document>`
		const writer = new ZipWriter()
		writer.set('[Content_Types].xml', CONTENT_TYPES)
		writer.set('_rels/.rels', ROOT_RELS)
		writer.set('word/document.xml', docXml)

		const editor = await DocxEditor.from(await writer.build())
		// {{a}} maps to literal "{{b}}", which MUST NOT be re-replaced by {{b}} -> "FINAL"
		const res = await editor.replaceAll(
			new Map([
				['{{a}}', '{{b}}'],
				['{{b}}', 'FINAL'],
				['{{user}}', 'Alice'],
				['{{user_id}}', 'USR-42'],
			]),
		)

		expect(res.replacements).toBe(4)
		expect(res.byPart).toEqual({ 'word/document.xml': 4 })

		const outPkg = await OpcPackage.from(await editor.toBytes())
		const parsedXml = await outPkg.readPartXml('word/document.xml')
		const body = findChildElement(parsedXml, 'body')!
		const p = findChildElement(body, 'p')!
		const paragraphText = getChildElements(p, 'r')
			.flatMap(r => getChildElements(r, 't'))
			.map(t => getTextContent(t))
			.join('')
		expect(paragraphText).toBe('{{b}} -> FINAL | USR-42 & Alice')

		// Preserves <w:rPr><w:b/></w:rPr> on the second run
		const secondRun = getChildElements(p, 'r')[1]!
		expect(findChildElement(findChildElement(secondRun, 'rPr')!, 'b')).toBeDefined()
	})

	test('converts multiline replacements to <w:br/> and round-trips through parseDocx, layoutDocument, and exportDocxToPdf', async () => {
		const templateBytes = await createMailMergeTemplateDocx()
		const editor = await DocxEditor.from(templateBytes)

		const res = await editor.replaceAll({
			'{{ recipient }}': 'Jane Doe',
			'{{recipient}}': 'Jane Doe',
			'{{address}}': '123 Main Street\r\nSuite 400\nSpringfield, IL 62701',
			'{{account_id}}': 'ACC-9001',
			'{{badge}}': 'Gold Member',
			'{{company}}': 'Northwind Traders',
			'{{footer_note}}': 'Invoice #42',
		})

		expect(res.replacements).toBeGreaterThanOrEqual(7)

		const outputBytes = await editor.toBytes()
		const outPkg = await OpcPackage.from(outputBytes)
		const docXml = await outPkg.readPartXml('word/document.xml')
		const body = findChildElement(docXml, 'body')!
		const addressParagraph = getChildElements(body, 'p')[1]!
		const addressRun = findChildElement(addressParagraph, 'r')!

		// Formatting (<w:rPr>) preserved alongside interleaved <w:t> and <w:br/>
		const rPr = findChildElement(addressRun, 'rPr')!
		expect(findChildElement(rPr, 'b')).toBeDefined()
		expect(getAttribute(findChildElement(rPr, 'color')!, 'val')).toBe('1D4ED8')

		const runChildren = getChildElements(addressRun)
		expect(runChildren.map(el => el.localName)).toEqual(['rPr', 't', 'br', 't', 'br', 't'])
		expect(getTextContent(runChildren[1]!)).toBe('123 Main Street')
		expect(getTextContent(runChildren[3]!)).toBe('Suite 400')
		expect(getTextContent(runChildren[5]!)).toBe('Springfield, IL 62701')

		// Round-trip through parseDocx -> layoutDocument -> exportDocxToPdf
		const parsedDoc = await parseDocx(outputBytes)
		const section = parsedDoc.sections[0]!
		const addrBlock = section.blocks[1]!
		expect(addrBlock.kind).toBe('paragraph')
		if (addrBlock.kind === 'paragraph') {
			const breakNodes = addrBlock.inlines.filter(n => n.kind === 'break')
			expect(breakNodes.length).toBe(2)
			expect(breakNodes.every(n => n.kind === 'break' && n.breakType === BreakType.Line)).toBe(
				true,
			)
		}

		// Header and footer parsed with replaced tokens
		expect(section.headersFooters?.defaultHeader).toBeDefined()
		expect(section.headersFooters?.defaultFooter).toBeDefined()

		const layout = layoutDocument(parsedDoc, new MockTextMeasurer())
		expect(layout.totalPages).toBe(1)
		const page = layout.pages[0]!
		const collectLineTexts = (blocks: typeof page.blocks): string[] =>
			blocks.flatMap(b =>
				b.kind === 'paragraph'
					? b.lines.map(l =>
							l.fragments
								.filter(f => f.kind === 'text')
								.map(f => f.text)
								.join(''),
						)
					: [],
			)

		const bodyLines = collectLineTexts(page.blocks)
		expect(bodyLines).toContain('123 Main Street')
		expect(bodyLines).toContain('Suite 400')
		expect(bodyLines).toContain('Springfield, IL 62701')

		const headerText = collectLineTexts(page.headerBlocks).join(' ')
		const footerText = collectLineTexts(page.footerBlocks).join(' ')
		expect(headerText).toContain('Northwind Traders')
		expect(headerText).toContain('Jane Doe')
		expect(footerText).toContain('Invoice #42')

		const pdfBytes = await exportDocxToPdf(outputBytes, {
			mode: PdfExportMode.Vector,
			measurer: new MockTextMeasurer(),
		})
		const pdfHeader = new TextDecoder('latin1').decode(pdfBytes.subarray(0, 8))
		expect(pdfHeader.startsWith('%PDF-1.')).toBe(true)
		expect(pdfBytes.byteLength).toBeGreaterThan(200)

		// preserveLineBreaks: false keeps raw newline inside <w:t>
		const rawEditor = await DocxEditor.from(templateBytes)
		await rawEditor.replaceText('{{address}}', 'Line A\nLine B', {
			preserveLineBreaks: false,
		})
		const rawDocXml = await rawEditor.readPartXml('word/document.xml')
		const rawAddrRun = findChildElement(
			getChildElements(findChildElement(rawDocXml, 'body')!, 'p')[1]!,
			'r',
		)!
		expect(getChildElements(rawAddrRun, 'br').length).toBe(0)
		expect(getTextContent(findChildElement(rawAddrRun, 't')!)).toBe('Line A\nLine B')
	})

	test('supports clone() and reset() for multi-record mail merge without re-parsing ZIP', async () => {
		const template = await DocxEditor.from(await createMailMergeTemplateDocx())
		await template.replaceText('{{company}}', 'Shared Corp')

		const records = [
			{ '{{ recipient }}': 'Alice', '{{recipient}}': 'Alice', '{{account_id}}': 'A-1' },
			{ '{{ recipient }}': 'Bob', '{{recipient}}': 'Bob', '{{account_id}}': 'B-2' },
		]

		// Parallel isolated clones inherit Shared Corp edit without affecting template or siblings
		const outputs = await Promise.all(
			records.map(async record => {
				const clone = template.clone()
				expect(clone.basePackage).toBe(template.basePackage)
				await clone.replaceAll(record)
				return clone.toBytes()
			}),
		)

		// Original template still has {{recipient}} untouched
		const remainingInTemplate = await template.findPlaceholders()
		expect(remainingInTemplate.some(p => p.key === 'recipient')).toBe(true)
		expect(remainingInTemplate.some(p => p.key === 'company')).toBe(false)

		const docAlice = await (await OpcPackage.from(outputs[0]!)).readPartText('word/document.xml')
		const hdrAlice = await (await OpcPackage.from(outputs[0]!)).readPartText('word/header1.xml')
		const docBob = await (await OpcPackage.from(outputs[1]!)).readPartText('word/document.xml')
		const hdrBob = await (await OpcPackage.from(outputs[1]!)).readPartText('word/header1.xml')

		expect(docAlice).toContain('Alice')
		expect(docAlice).toContain('A-1')
		expect(hdrAlice).toContain('Shared Corp')
		expect(hdrAlice).toContain('Alice')
		expect(docBob).toContain('Bob')
		expect(docBob).toContain('B-2')
		expect(hdrBob).toContain('Shared Corp')
		expect(hdrBob).toContain('Bob')

		// reset() discards all staged edits and deletions back to original basePackage
		template.deletePart('word/endnotes.xml')
		expect(template.hasPart('word/endnotes.xml')).toBe(false)
		template.reset()
		expect(template.modifiedParts.size).toBe(0)
		expect(template.hasPart('word/endnotes.xml')).toBe(true)
		const afterReset = await template.findPlaceholders()
		expect(afterReset.some(p => p.key === 'company')).toBe(true)
	})
})
