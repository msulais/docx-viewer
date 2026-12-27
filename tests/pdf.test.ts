import { describe, expect, test } from 'bun:test'
import { createSampleDocxBytes } from '../src/demo/sample-docx.ts'
import { MockTextMeasurer } from '../src/layout/index.ts'
import {
	applyPngPredictor,
	deflateZlib,
	encodePdfWinAnsiString,
	estimateStandard14WidthPt,
	exportDocxToPdf,
	makeFontKey,
	parseJpegHeader,
	PdfExportMode,
	TrueTypeFont,
} from '../src/pdf/index.ts'

const latin1Decoder = new TextDecoder('latin1')

// Minimal syntactically valid JPEG SOI + SOF0 (width=16, height=8, 3 components) + EOI
const MINIMAL_JPEG = new Uint8Array([
	0xff, 0xd8, // SOI
	0xff, 0xc0, 0x00, 0x11, // SOF0, length=17
	0x08, // precision=8
	0x00, 0x08, // height=8
	0x00, 0x10, // width=16
	0x03, // components=3 (RGB)
	0x01, 0x11, 0x00,
	0x02, 0x11, 0x01,
	0x03, 0x11, 0x01,
	0xff, 0xd9, // EOI
])

/**
 * Builds a minimal, spec-valid TrueType SFNT binary (`head`, `hhea`, `maxp`, `hmtx`,
 * `OS/2`, `post`, `cmap` format 4, plus optional `loca`/`glyf` and dummy `GSUB` bloat)
 * mapping ASCII `0x20..0x7E` to GIDs `1..95` (and GID 96 as a composite referencing GID 34).
 */
function buildSyntheticTrueTypeFont(
	unitsPerEm = 1000,
	advanceWidth = 520,
	withGlyfAndBloat = false,
): Uint8Array {
	const numGlyphs = withGlyfAndBloat ? 160 : 96 // GID 0 (.notdef) + 95 ASCII (+ composite & unused)
	const tables: { tag: string; data: Uint8Array }[] = []

	// head (54 bytes)
	const head = new Uint8Array(54)
	const headView = new DataView(head.buffer)
	headView.setUint16(18, unitsPerEm, false)
	headView.setInt16(36, -50, false) // xMin
	headView.setInt16(38, -200, false) // yMin
	headView.setInt16(40, 900, false) // xMax
	headView.setInt16(42, 850, false) // yMax
	headView.setInt16(50, 1, false) // indexToLocFormat = 1 (32-bit loca)
	tables.push({ tag: 'head', data: head })

	// hhea (36 bytes)
	const hhea = new Uint8Array(36)
	const hheaView = new DataView(hhea.buffer)
	hheaView.setInt16(4, 800, false) // ascent
	hheaView.setInt16(6, -200, false) // descent
	hheaView.setUint16(34, numGlyphs, false) // numberOfHMetrics
	tables.push({ tag: 'hhea', data: hhea })

	// maxp (6 bytes)
	const maxp = new Uint8Array(6)
	const maxpView = new DataView(maxp.buffer)
	maxpView.setUint32(0, 0x00010000, false)
	maxpView.setUint16(4, numGlyphs, false)
	tables.push({ tag: 'maxp', data: maxp })

	// hmtx (numGlyphs * 4 bytes)
	const hmtx = new Uint8Array(numGlyphs * 4)
	const hmtxView = new DataView(hmtx.buffer)
	for (let gid = 0; gid < numGlyphs; gid++) {
		const adv = gid === 0 ? 500 : gid === 1 ? 280 : advanceWidth
		hmtxView.setUint16(gid * 4, adv, false)
	}
	tables.push({ tag: 'hmtx', data: hmtx })

	// OS/2 v2 (96 bytes) with sCapHeight = 700
	const os2 = new Uint8Array(96)
	const os2View = new DataView(os2.buffer)
	os2View.setUint16(0, 2, false)
	os2View.setInt16(88, 700, false)
	tables.push({ tag: 'OS/2', data: os2 })

	// post (32 bytes) with italicAngle = 0
	const post = new Uint8Array(32)
	tables.push({ tag: 'post', data: post })

	if (withGlyfAndBloat) {
		// Give each glyph a 64-byte simple outline, except GID 96 which is a composite referencing GID 34
		const glyphStride = 64
		const glyf = new Uint8Array(numGlyphs * glyphStride)
		const glyfView = new DataView(glyf.buffer)
		const loca = new Uint8Array((numGlyphs + 1) * 4)
		const locaView = new DataView(loca.buffer)

		for (let gid = 0; gid < numGlyphs; gid++) {
			const off = gid * glyphStride
			locaView.setUint32(gid * 4, off, false)
			if (gid === 96) {
				// Composite glyph: numberOfContours = -1, single component pointing to GID 34 ('A')
				glyfView.setInt16(off, -1, false)
				glyfView.setUint16(off + 10, 0x0000, false) // flags (no MORE_COMPONENTS, byte args)
				glyfView.setUint16(off + 12, 34, false) // component GID = 34
			}
			else {
				glyfView.setInt16(off, 1, false) // simple glyph (1 contour)
				glyf.fill((gid + 17) & 0xff, off + 10, off + glyphStride)
			}
		}
		locaView.setUint32(numGlyphs * 4, glyf.byteLength, false)

		tables.push({ tag: 'glyf', data: glyf })
		tables.push({ tag: 'loca', data: loca })
		// Large non-rendering OpenType tables that subsetting should strip completely
		tables.push({ tag: 'GSUB', data: new Uint8Array(4096).fill(0xab) })
		tables.push({ tag: 'DSIG', data: new Uint8Array(2048).fill(0xcd) })
	}

	// cmap (header 4 + 1 subtable record 8 + format 4 subtable 32 = 44 bytes)
	// Two segments: [0x0020..0x007E] delta = -31 (0x20 -> GID 1), [0xFFFF..0xFFFF] delta = 1
	const cmap = new Uint8Array(44)
	const cmapView = new DataView(cmap.buffer)
	cmapView.setUint16(0, 0, false) // version
	cmapView.setUint16(2, 1, false) // numTables
	cmapView.setUint16(4, 3, false) // platformID = Windows
	cmapView.setUint16(6, 1, false) // encodingID = Unicode BMP
	cmapView.setUint32(8, 12, false) // offset to subtable
	const sub = 12
	cmapView.setUint16(sub, 4, false) // format 4
	cmapView.setUint16(sub + 2, 32, false) // length
	cmapView.setUint16(sub + 6, 4, false) // segCountX2 (2 segments * 2)
	// endCode[2]
	cmapView.setUint16(sub + 14, 0x007e, false)
	cmapView.setUint16(sub + 16, 0xffff, false)
	// reservedPad = 0 at sub + 18
	// startCode[2]
	cmapView.setUint16(sub + 20, 0x0020, false)
	cmapView.setUint16(sub + 22, 0xffff, false)
	// idDelta[2]
	cmapView.setInt16(sub + 24, -31, false)
	cmapView.setInt16(sub + 26, 1, false)
	// idRangeOffset[2] = 0, 0
	tables.push({ tag: 'cmap', data: cmap })

	// Assemble SFNT header + table directory + padded table bodies
	const headerSize = 12 + tables.length * 16
	let totalSize = headerSize
	const offsets: number[] = []
	for (const tbl of tables) {
		offsets.push(totalSize)
		totalSize += (tbl.data.byteLength + 3) & ~3
	}

	const sfnt = new Uint8Array(totalSize)
	const view = new DataView(sfnt.buffer)
	view.setUint32(0, 0x00010000, false)
	view.setUint16(4, tables.length, false)

	for (let i = 0; i < tables.length; i++) {
		const tbl = tables[i]!
		const rec = 12 + i * 16
		sfnt[rec] = tbl.tag.charCodeAt(0)
		sfnt[rec + 1] = tbl.tag.charCodeAt(1)
		sfnt[rec + 2] = tbl.tag.charCodeAt(2)
		sfnt[rec + 3] = tbl.tag.charCodeAt(3)
		view.setUint32(rec + 8, offsets[i]!, false)
		view.setUint32(rec + 12, tbl.data.byteLength, false)
		sfnt.set(tbl.data, offsets[i]!)
	}

	return sfnt
}

function assertValidPdfStructure(bytes: Uint8Array, expectedPages: number): string {
	const text = latin1Decoder.decode(bytes)
	expect(text.startsWith('%PDF-1.4\n')).toBe(true)
	expect(text.endsWith('%%EOF\n')).toBe(true)

	// Verify startxref points directly at the 'xref' table byte offset
	const startXrefMatch = /startxref\n(\d+)\n%%EOF\n$/.exec(text)
	expect(startXrefMatch).not.toBeNull()
	const xrefOffset = Number.parseInt(startXrefMatch![1]!, 10)
	expect(text.slice(xrefOffset, xrefOffset + 4)).toBe('xref')

	expect(text).toContain(`/Type /Pages /Count ${expectedPages}`)
	return text
}

describe('PDF helpers & TrueType parser', () => {
	test('encodes WinAnsi punctuation and escapes PDF literal parentheses', () => {
		expect(encodePdfWinAnsiString('(a\\b) • “hi” – ok')).toBe(
			'(\\050a\\\\b\\051 \\225 \\223hi\\224 \\226 ok)'.replace('\\050', '\\(').replace('\\051', '\\)'),
		)
	})

	test('parses JPEG SOF0 header dimensions and channel count', () => {
		expect(parseJpegHeader(MINIMAL_JPEG)).toEqual({
			width: 16,
			height: 8,
			components: 3,
		})
		expect(parseJpegHeader(new Uint8Array([0x89, 0x50, 0x4e, 0x47]))).toBeUndefined()
	})

	test('builds canonical font keys and estimates Standard 14 string widths', () => {
		expect(makeFontKey('  Segoe UI Light ', false, false)).toBe('segoe ui light|400|normal')
		expect(makeFontKey('Segoe UI', true, true)).toBe('segoe ui|700|italic')

		const wHelv = estimateStandard14WidthPt('Welcome', 'Helvetica', 20)
		const wCourier = estimateStandard14WidthPt('Welcome', 'Courier', 20)
		expect(wHelv).toBeGreaterThan(70)
		expect(wHelv).toBeLessThan(100)
		expect(wCourier).toBeCloseTo(7 * 0.6 * 20, 4)
	})

	test('parses synthetic TrueType SFNT tables, cmap format 4 GIDs, and advance widths', () => {
		const ttfBytes = buildSyntheticTrueTypeFont(1000, 520)
		expect(TrueTypeFont.isTrueType(ttfBytes)).toBe(true)

		const font = TrueTypeFont.parse(ttfBytes)
		expect(font).toBeDefined()
		expect(font!.ascent).toBe(800)
		expect(font!.descent).toBe(-200)
		expect(font!.capHeight).toBe(700)
		expect(font!.bbox).toEqual([-50, -200, 900, 850])

		// ' ' (0x20) -> GID 1 (280 units), 'A' (0x41) -> GID 34 (520 units)
		expect(font!.getGlyphId(0x20)).toBe(1)
		expect(font!.getGlyphId(0x41)).toBe(34)
		expect(font!.getAdvanceWidthPdf(1)).toBe(280)
		expect(font!.getAdvanceWidthPdf(34)).toBe(520)
		expect(font!.measureWidthPt('A A', 10)).toBeCloseTo((520 + 280 + 520) / 100, 4)
	})

	test('subsets TrueType fonts by stripping unused glyphs/tables and keeping composite components', () => {
		const fullBytes = buildSyntheticTrueTypeFont(1000, 520, true)
		const font = TrueTypeFont.parse(fullBytes)!

		// Request only composite GID 96 (which depends on component GID 34) and GID 1
		const subsetBytes = font.subset([1, 96])
		expect(TrueTypeFont.isTrueType(subsetBytes)).toBe(true)
		expect(subsetBytes.byteLength).toBeLessThan(fullBytes.byteLength * 0.25)

		// Verify table directory is sorted alphabetically and excludes GSUB/DSIG
		const view = new DataView(subsetBytes.buffer, subsetBytes.byteOffset, subsetBytes.byteLength)
		const numTables = view.getUint16(4, false)
		const tags: string[] = []
		const tableMap = new Map<string, { offset: number; length: number }>()
		for (let i = 0; i < numTables; i++) {
			const rec = 12 + i * 16
			const tag = String.fromCharCode(
				subsetBytes[rec]!,
				subsetBytes[rec + 1]!,
				subsetBytes[rec + 2]!,
				subsetBytes[rec + 3]!,
			)
			tags.push(tag)
			tableMap.set(tag, {
				offset: view.getUint32(rec + 8, false),
				length: view.getUint32(rec + 12, false),
			})
		}
		expect(tags).toEqual([...tags].sort())
		expect(tags).not.toContain('GSUB')
		expect(tags).not.toContain('DSIG')

		// Component GID 34 must have a non-empty glyf slice; unused GID 35 must be empty
		const loca = tableMap.get('loca')!
		const gid34Start = view.getUint32(loca.offset + 34 * 4, false)
		const gid34End = view.getUint32(loca.offset + 35 * 4, false)
		const gid35End = view.getUint32(loca.offset + 36 * 4, false)
		expect(gid34End - gid34Start).toBe(64)
		expect(gid35End - gid34End).toBe(0)
	})

	test('applies PNG optimum row predictor to improve FlateDecode compression', async () => {
		const width = 64
		const height = 32
		const rgb = new Uint8Array(width * height * 3)
		for (let y = 0; y < height; y++) {
			for (let x = 0; x < width; x++) {
				const idx = (y * width + x) * 3
				rgb[idx] = (x * 4) & 0xff
				rgb[idx + 1] = (y * 8) & 0xff
				rgb[idx + 2] = ((x + y) * 3) & 0xff
			}
		}

		const predicted = applyPngPredictor(rgb, width, height, 3)
		expect(predicted.byteLength).toBe(height * (width * 3 + 1))

		const rawDeflated = await deflateZlib(rgb)
		const predDeflated = await deflateZlib(predicted)
		expect(predDeflated.byteLength).toBeLessThan(rawDeflated.byteLength)
	})
})

describe('exportDocxToPdf (vector, embedded TrueType, and raster modes)', () => {
	test('exports pure vector PDF with valid xref, page count, Standard 14 fallback, and URI link annots', async () => {
		const sampleBytes = await createSampleDocxBytes()
		const pdfBytes = await exportDocxToPdf(sampleBytes, {
			mode: PdfExportMode.Vector,
			title: 'Sample Vector PDF',
			measurer: new MockTextMeasurer(0.5),
		})

		const pdfText = assertValidPdfStructure(pdfBytes, 2)
		expect(pdfText).toContain('/BaseFont /Helvetica')
		expect(pdfText).toContain('/Encoding /WinAnsiEncoding')
		expect(pdfText).toContain('/Subtype /Link')
		expect(pdfText).toContain('ecma-international.org')
		expect(pdfText).toContain('/Title (Sample Vector PDF)')
	})

	test('embeds caller-supplied TrueType fonts as subsetted Type0 CIDFontType2 with FontFile2 and ToUnicode', async () => {
		const sampleBytes = await createSampleDocxBytes()
		const syntheticTtf = buildSyntheticTrueTypeFont(1000, 520, true)

		const pdfBytes = await exportDocxToPdf(sampleBytes, {
			mode: PdfExportMode.Vector,
			title: 'Sample TrueType Vector PDF',
			measurer: new MockTextMeasurer(0.5),
			fonts: {
				Calibri: syntheticTtf,
				'Calibri Light': syntheticTtf,
			},
		})

		const pdfText = assertValidPdfStructure(pdfBytes, 2)
		expect(pdfText).toContain('/Subtype /Type0')
		expect(pdfText).toContain('/Encoding /Identity-H')
		expect(pdfText).toContain('/Subtype /CIDFontType2')
		expect(pdfText).toContain('/CIDToGIDMap /Identity')
		expect(pdfText).toContain('/FontFile2 ')
		expect(pdfText).toContain('/ToUnicode ')
		expect(pdfText).toMatch(/\/BaseFont \/DOCX[A-Z]{2}\+Calibri/)

		// Subsetted /FontFile2 /Length1 must be significantly smaller than the full TTF
		const length1Match = /\/Length1 (\d+)/.exec(pdfText)
		expect(length1Match).not.toBeNull()
		expect(Number.parseInt(length1Match![1]!, 10)).toBeLessThan(syntheticTtf.byteLength * 0.5)
	})

	test('exports HiDPI raster PDF with DCTDecode page images, link annots, and searchable text layer', async () => {
		const sampleBytes = await createSampleDocxBytes()
		const pdfBytes = await exportDocxToPdf(sampleBytes, {
			mode: PdfExportMode.Raster,
			searchableText: true,
			title: 'Sample Raster PDF',
			measurer: new MockTextMeasurer(0.5),
			rasterizePage: async () => ({
				bytes: MINIMAL_JPEG,
				pixelWidth: 16,
				pixelHeight: 8,
			}),
		})

		const pdfText = assertValidPdfStructure(pdfBytes, 2)
		expect(pdfText).toContain('/Filter /DCTDecode')
		expect(pdfText).toContain('/Subtype /Image /Width 16 /Height 8')
		expect(pdfText).toContain('/Subtype /Link')
		expect(pdfText).toContain('/BaseFont /Helvetica')
	})
})
