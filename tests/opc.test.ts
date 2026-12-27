import { describe, expect, test } from 'bun:test'
import {
	getRelationshipsPartPath,
	OpcError,
	OpcPackage,
	OpcRelationshipKind,
	OpcTargetMode,
	resolveOpcTarget,
} from '../src/opc/index.ts'
import { buildTestZip } from './helpers/zip-builder.ts'

const CONTENT_TYPES_XML = `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
	<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
	<Default Extension="xml" ContentType="application/xml"/>
	<Default Extension="png" ContentType="image/png"/>
	<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
	<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`

const ROOT_RELS_TRANSITIONAL = `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
	<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`

const ROOT_RELS_STRICT = `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
	<Relationship Id="rId1" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument" Target="/word/document.xml"/>
</Relationships>`

const DOCUMENT_RELS = `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
	<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
	<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo%201.png"/>
	<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com" TargetMode="External"/>
</Relationships>`

const MINIMAL_DOC_XML = `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
	<w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:body>
</w:document>`

describe('OPC path & target helpers', () => {
	test('computes .rels paths per ECMA-376 Part 2', () => {
		expect(getRelationshipsPartPath('')).toBe('_rels/.rels')
		expect(getRelationshipsPartPath('/')).toBe('_rels/.rels')
		expect(getRelationshipsPartPath('word/document.xml')).toBe('word/_rels/document.xml.rels')
		expect(getRelationshipsPartPath('document.xml')).toBe('_rels/document.xml.rels')
	})

	test('resolves relative, absolute, parent, and percent-encoded targets', () => {
		expect(resolveOpcTarget('word/document.xml', 'styles.xml')).toBe('word/styles.xml')
		expect(resolveOpcTarget('word/document.xml', '/word/styles.xml')).toBe('word/styles.xml')
		expect(resolveOpcTarget('word/sub/a.xml', '../media/img%201.png#frag')).toBe(
			'word/media/img 1.png',
		)
	})
})

describe('OpcPackage', () => {
	test('opens a Transitional DOCX package and resolves content types and relationships', async () => {
		const archive = await buildTestZip([
			{ name: '[Content_Types].xml', data: CONTENT_TYPES_XML },
			{ name: '_rels/.rels', data: ROOT_RELS_TRANSITIONAL },
			{ name: 'word/_rels/document.xml.rels', data: DOCUMENT_RELS },
			{ name: 'word/document.xml', data: MINIMAL_DOC_XML },
			{ name: 'word/styles.xml', data: '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>' },
			{ name: 'word/media/logo 1.png', data: new Uint8Array([1, 2, 3, 4]), method: 0 },
		])

		const pkg = await OpcPackage.from(archive)
		expect(pkg.hasPart('WORD/DOCUMENT.XML')).toBe(true)
		expect(pkg.getContentType('word/document.xml')).toBe(
			'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
		)
		expect(pkg.getContentType('word/media/logo 1.png')).toBe('image/png')

		const mainPath = await pkg.getMainDocumentPartPath()
		expect(mainPath).toBe('word/document.xml')

		const stylesRel = await pkg.getRelationshipById(mainPath, 'rId1')
		expect(stylesRel?.resolvedTarget).toBe('word/styles.xml')

		const imgRel = await pkg.getRelationshipById(mainPath, 'rId2')
		expect(imgRel?.resolvedTarget).toBe('word/media/logo 1.png')
		expect(pkg.hasPart(imgRel!.resolvedTarget!)).toBe(true)

		const extRel = await pkg.getRelationshipById(mainPath, 'rId3')
		expect(extRel?.targetMode).toBe(OpcTargetMode.External)
		expect(extRel?.resolvedTarget).toBeNull()
		expect(extRel?.target).toBe('https://example.com')

		const docXml = await pkg.readPartXml(mainPath)
		expect(docXml.localName).toBe('document')

		// Part without a .rels file returns an empty list
		expect(await pkg.getRelationships('word/styles.xml')).toEqual([])
	})

	test('supports Strict OOXML officeDocument relationship URIs', async () => {
		const archive = await buildTestZip([
			{ name: '[Content_Types].xml', data: CONTENT_TYPES_XML },
			{ name: '_rels/.rels', data: ROOT_RELS_STRICT },
			{ name: 'word/document.xml', data: MINIMAL_DOC_XML },
		])

		const pkg = await OpcPackage.from(archive)
		const rels = await pkg.getRelationshipsByKind('', OpcRelationshipKind.OfficeDocument)
		expect(rels.length).toBe(1)
		expect(await pkg.getMainDocumentPartPath()).toBe('word/document.xml')
	})

	test('throws OpcError when [Content_Types].xml is missing', async () => {
		const archive = await buildTestZip([{ name: 'word/document.xml', data: MINIMAL_DOC_XML }])
		await expect(OpcPackage.from(archive)).rejects.toThrow(OpcError)
	})
})
