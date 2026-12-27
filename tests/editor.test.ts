import { describe, expect, test } from 'bun:test'
import { DocxEditor, serializeXml } from '../src/editor/index.ts'
import {
	findChildElement,
	getAttribute,
	getChildElements,
	getTextContent,
	OpcPackage,
	parseXml,
} from '../src/opc/index.ts'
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

async function createBaseDocx(): Promise<Uint8Array> {
	const pngBytes = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 1, 2, 3, 4])
	const writer = new ZipWriter()
	writer.set('[Content_Types].xml', CONTENT_TYPES)
	writer.set('_rels/.rels', ROOT_RELS)
	writer.set('word/document.xml', SAMPLE_DOC)
	writer.set('word/media/icon.png', pngBytes, ZipCompressionMethod.Stored)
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
		expect(res2.replacements).toBe(1)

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
})
