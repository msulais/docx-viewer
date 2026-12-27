import { describe, expect, test } from 'bun:test'
import {
	decodeXmlEntities,
	findChildElement,
	getAttribute,
	getChildElements,
	getTextContent,
	parseXml,
	XmlError,
} from '../src/opc/xml.ts'

describe('parseXml', () => {
	test('parses elements, namespaces, attributes, and preserves whitespace', () => {
		const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<!-- sample comment -->
<w:document
	xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
	xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
	<w:body>
		<w:p>
			<w:r>
				<w:rPr><w:b/><w:sz w:val="24"/></w:rPr>
				<w:t xml:space="preserve"> Hello &amp; welcome &#x2605; </w:t>
			</w:r>
			<w:hyperlink r:id="rId1"><w:r><w:t><![CDATA[A < B]]></w:t></w:r></w:hyperlink>
		</w:p>
	</w:body>
</w:document>`

		const root = parseXml(xml)
		expect(root.localName).toBe('document')
		expect(root.prefix).toBe('w')
		expect(root.namespaceUri).toBe(
			'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
		)

		const body = findChildElement(root, 'body')!
		const p = findChildElement(body, 'p')!
		const run = findChildElement(p, 'r')!
		const rPr = findChildElement(run, 'rPr')!
		const sz = findChildElement(rPr, 'sz')!
		expect(getAttribute(sz, 'val')).toBe('24')

		const textEl = findChildElement(run, 't')!
		expect(getAttribute(textEl, 'space')).toBe('preserve')
		expect(getTextContent(textEl)).toBe(' Hello & welcome ★ ')

		const link = findChildElement(p, 'hyperlink')!
		expect(
			getAttribute(
				link,
				'id',
				'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
			),
		).toBe('rId1')
		expect(getTextContent(link)).toBe('A < B')
	})

	test('keeps unprefixed attributes outside default namespace', () => {
		const root = parseXml(
			'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
				'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
				'</Types>',
		)
		const defaults = getChildElements(root, 'Default')
		expect(defaults.length).toBe(1)
		expect(defaults[0]!.namespaceUri).toBe(
			'http://schemas.openxmlformats.org/package/2006/content-types',
		)
		expect(defaults[0]!.attributes[0]!.namespaceUri).toBeNull()
	})

	test('decodes named, decimal, and hex entities', () => {
		expect(decodeXmlEntities('&lt;&gt;&amp;&quot;&apos;&#65;&#x42;')).toBe('<>&"\'AB')
	})

	test('throws XmlError on malformed XML', () => {
		expect(() => parseXml('')).toThrow(XmlError)
		expect(() => parseXml('<a><b></a>')).toThrow(XmlError)
		expect(() => parseXml('<a>unclosed')).toThrow(XmlError)
	})
})
