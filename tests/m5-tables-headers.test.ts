import { describe, expect, test } from 'bun:test'
import { layoutDocument, MockTextMeasurer } from '../src/layout/index.ts'
import { BorderStyle } from '../src/model/index.ts'
import type { LayoutBlock } from '../src/model/index.ts'
import { parseDocx } from '../src/ooxml/index.ts'
import { hitTestHyperlink } from '../src/viewer/index.ts'
import { ZipWriter } from '../src/zip/index.ts'

function extractBlockTexts(blocks: readonly LayoutBlock[]): string[] {
	const texts: string[] = []
	for (const block of blocks) {
		if (block.kind === 'paragraph') {
			const lineText = block.lines
				.map(l => l.fragments.map(f => (f.kind === 'text' ? f.text : '[IMG]')).join(''))
				.join('\n')
			texts.push(lineText)
		}
		else if (block.kind === 'table') {
			for (const cell of block.cells) {
				texts.push(...extractBlockTexts(cell.blocks))
			}
		}
	}
	return texts
}

describe('Tables: gridSpan, vMerge, borders, shading, and cell links', () => {
	test('parses and lays out merged cells, borders, and hit-tests links inside cells', async () => {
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
	<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
	<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.org/table" TargetMode="External"/>
</Relationships>`,
		)
		writer.set(
			'word/styles.xml',
			`<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
	<w:style w:type="table" w:styleId="TableGrid">
		<w:tblPr>
			<w:tblBorders>
				<w:top w:val="single" w:sz="4" w:color="CBD5E1"/>
				<w:bottom w:val="single" w:sz="4" w:color="CBD5E1"/>
				<w:left w:val="single" w:sz="4" w:color="CBD5E1"/>
				<w:right w:val="single" w:sz="4" w:color="CBD5E1"/>
				<w:insideH w:val="single" w:sz="4" w:color="CBD5E1"/>
				<w:insideV w:val="single" w:sz="4" w:color="CBD5E1"/>
			</w:tblBorders>
		</w:tblPr>
	</w:style>
</w:styles>`,
		)
		writer.set(
			'word/document.xml',
			`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
	<w:body>
		<w:tbl>
			<w:tblPr>
				<w:tblStyle w:val="TableGrid"/>
				<w:tblW w:w="6000" w:type="dxa"/>
			</w:tblPr>
			<w:tblGrid>
				<w:gridCol w:w="2000"/>
				<w:gridCol w:w="4000"/>
			</w:tblGrid>
			<w:tr>
				<w:tc>
					<w:tcPr>
						<w:gridSpan w:val="2"/>
						<w:shd w:val="clear" w:fill="DBEAFE"/>
						<w:tcBorders><w:bottom w:val="double" w:sz="12" w:color="1D4ED8"/></w:tcBorders>
					</w:tcPr>
					<w:p><w:r><w:t>Spanning Banner</w:t></w:r></w:p>
				</w:tc>
			</w:tr>
			<w:tr>
				<w:tc>
					<w:tcPr><w:vMerge w:val="restart"/><w:vAlign w:val="center"/></w:tcPr>
					<w:p><w:r><w:t>Merged</w:t></w:r></w:p>
				</w:tc>
				<w:tc>
					<w:p>
						<w:hyperlink r:id="rId2"><w:r><w:t>Row 1 Link</w:t></w:r></w:hyperlink>
					</w:p>
				</w:tc>
			</w:tr>
			<w:tr>
				<w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>
				<w:tc><w:p><w:r><w:t>Row 2</w:t></w:r></w:p></w:tc>
			</w:tr>
		</w:tbl>
		<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
	</w:body>
</w:document>`,
		)

		const doc = await parseDocx(await writer.build())
		const layout = layoutDocument(doc, new MockTextMeasurer(0.5))
		const page = layout.pages[0]!
		const tbl = page.blocks[0]!
		expect(tbl.kind).toBe('table')

		if (tbl.kind === 'table') {
			expect(tbl.widthPt).toBeCloseTo(300, 1)
			// 4 anchor cells (row 0 col 0 span 2, row 1 col 0 vMerge 2, row 1 col 1, row 2 col 1)
			expect(tbl.cells.length).toBe(4)

			const banner = tbl.cells[0]!
			expect(banner.colSpan).toBe(2)
			expect(banner.widthPt).toBeCloseTo(300, 1)
			expect(banner.shading).toBe('#DBEAFE')
			expect(banner.borders.bottom?.style).toBe(BorderStyle.Double)
			expect(banner.borders.top?.color).toBe('#CBD5E1')

			const mergedCell = tbl.cells[1]!
			expect(mergedCell.rowSpan).toBe(2)
			const r1c1 = tbl.cells[2]!
			const r2c1 = tbl.cells[3]!
			expect(mergedCell.heightPt).toBeCloseTo(r1c1.heightPt + r2c1.heightPt, 3)

			// Hit-test the hyperlink inside cell (1, 1)
			const linkPara = r1c1.blocks[0]!
			expect(linkPara.kind).toBe('paragraph')
			if (linkPara.kind === 'paragraph') {
				const frag = linkPara.lines[0]!.fragments[0]!
				if (frag.kind === 'text') {
					const hit = hitTestHyperlink(page, frag.xPt + 4, frag.baselineYPt - 2)
					expect(hit?.hyperlink.url).toBe('https://example.org/table')
				}
			}
		}
	})
})

describe('Table pagination (tblHeader) and Headers/Footers with PAGE/NUMPAGES', () => {
	test('repeats tblHeader rows across pages and evaluates PAGE / NUMPAGES fields', async () => {
		const dataRows = Array.from({ length: 10 }, (_, i) => `
			<w:tr>
				<w:trPr><w:trHeight w:val="400" w:hRule="exact"/></w:trPr>
				<w:tc><w:p><w:r><w:t>Item ${i + 1}</w:t></w:r></w:p></w:tc>
			</w:tr>`).join('')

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
	<Relationship Id="rIdHdr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
	<Relationship Id="rIdFtr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
</Relationships>`,
		)
		writer.set(
			'word/header1.xml',
			`<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
	<w:p><w:r><w:t>Quarterly Report</w:t></w:r></w:p>
</w:hdr>`,
		)
		writer.set(
			'word/footer1.xml',
			`<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
	<w:p>
		<w:pPr><w:tabs><w:tab w:val="right" w:pos="6400"/></w:tabs></w:pPr>
		<w:r><w:t>Confidential</w:t><w:tab/><w:t xml:space="preserve">Page </w:t></w:r>
		<w:fldSimple w:instr=" PAGE "><w:r><w:t>?</w:t></w:r></w:fldSimple>
		<w:r><w:t xml:space="preserve"> of </w:t></w:r>
		<w:r><w:fldChar w:fldCharType="begin"/></w:r>
		<w:r><w:instrText> NUMPAGES </w:instrText></w:r>
		<w:r><w:fldChar w:fldCharType="separate"/></w:r>
		<w:r><w:t>?</w:t></w:r>
		<w:r><w:fldChar w:fldCharType="end"/></w:r>
	</w:p>
</w:ftr>`,
		)
		writer.set(
			'word/document.xml',
			`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
	<w:body>
		<w:tbl>
			<w:tblGrid><w:gridCol w:w="6400"/></w:tblGrid>
			<w:tr>
				<w:trPr><w:tblHeader/><w:trHeight w:val="400" w:hRule="exact"/></w:trPr>
				<w:tc><w:p><w:r><w:t>Header Row</w:t></w:r></w:p></w:tc>
			</w:tr>
			${dataRows}
		</w:tbl>
		<w:sectPr>
			<w:headerReference w:type="default" r:id="rIdHdr"/>
			<w:footerReference w:type="default" r:id="rIdFtr"/>
			<w:pgSz w:w="8000" w:h="4400"/>
			<w:pgMar w:top="800" w:right="800" w:bottom="800" w:left="800" w:header="300" w:footer="300"/>
		</w:sectPr>
	</w:body>
</w:document>`,
		)

		const doc = await parseDocx(await writer.build())
		const layout = layoutDocument(doc, new MockTextMeasurer(0.5))
		expect(layout.totalPages).toBeGreaterThanOrEqual(2)

		// Continuation page 2 must repeat 'Header Row' as the first table cell
		const page2 = layout.pages[1]!
		const p2Texts = extractBlockTexts(page2.blocks)
		expect(p2Texts[0]).toBe('Header Row')

		// Header & dynamic footer PAGE / NUMPAGES fields resolved per page
		expect(extractBlockTexts(layout.pages[0]!.headerBlocks)).toEqual(['Quarterly Report'])
		expect(extractBlockTexts(layout.pages[0]!.footerBlocks)[0]).toBe(
			`ConfidentialPage 1 of ${layout.totalPages}`,
		)
		expect(extractBlockTexts(page2.footerBlocks)[0]).toBe(
			`ConfidentialPage 2 of ${layout.totalPages}`,
		)

		// Verify right-aligned tab stop pushed 'Page 1 of N' flush right to margin + 320pt
		const footerPara = layout.pages[0]!.footerBlocks[0]!
		if (footerPara.kind === 'paragraph') {
			const frags = footerPara.lines[0]!.fragments
			const last = frags[frags.length - 1]!
			expect(last.xPt + last.widthPt).toBeCloseTo(40 + 320, 1)
		}
	})
})
