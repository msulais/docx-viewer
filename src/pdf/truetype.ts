import { fmtPdfNum, PdfWriter } from './writer.ts'

const SFNT_TRUETYPE = 0x00010000
const SFNT_APPLE_TRUE = 0x74727565 // 'true'

interface TableRecord {
	readonly offset: number
	readonly length: number
}

interface CmapFormat4Segment {
	readonly startCode: number
	readonly endCode: number
	readonly idDelta: number
	readonly idRangeOffset: number
	readonly idRangeOffsetPos: number
}

interface CmapFormat12Group {
	readonly startCharCode: number
	readonly endCharCode: number
	readonly startGlyphId: number
}

/** Parsed TrueType (SFNT) metrics and Unicode-to-GID mapping for PDF `CIDFontType2` embedding. */
export class TrueTypeFont {
	readonly #bytes: Uint8Array
	readonly #view: DataView
	readonly #unitsPerEm: number
	readonly #bbox: readonly [number, number, number, number]
	readonly #ascent: number
	readonly #descent: number
	readonly #capHeight: number
	readonly #italicAngle: number
	readonly #numGlyphs: number
	readonly #numberOfHMetrics: number
	readonly #hmtxOffset: number
	readonly #tables: ReadonlyMap<string, TableRecord>
	readonly #format4Segments: readonly CmapFormat4Segment[] | null
	readonly #format12Groups: readonly CmapFormat12Group[] | null
	readonly #gidCache: Map<number, number> = new Map()

	private constructor(
		bytes: Uint8Array,
		view: DataView,
		unitsPerEm: number,
		bbox: readonly [number, number, number, number],
		ascent: number,
		descent: number,
		capHeight: number,
		italicAngle: number,
		numGlyphs: number,
		numberOfHMetrics: number,
		hmtxOffset: number,
		tables: ReadonlyMap<string, TableRecord>,
		format4Segments: readonly CmapFormat4Segment[] | null,
		format12Groups: readonly CmapFormat12Group[] | null,
	) {
		this.#bytes = bytes
		this.#view = view
		this.#unitsPerEm = unitsPerEm
		this.#bbox = bbox
		this.#ascent = ascent
		this.#descent = descent
		this.#capHeight = capHeight
		this.#italicAngle = italicAngle
		this.#numGlyphs = numGlyphs
		this.#numberOfHMetrics = numberOfHMetrics
		this.#hmtxOffset = hmtxOffset
		this.#tables = tables
		this.#format4Segments = format4Segments
		this.#format12Groups = format12Groups
	}

	/** Checks whether `bytes` starts with a standalone TrueType SFNT signature (`0x00010000` or `'true'`). */
	public static isTrueType(bytes: Uint8Array): boolean {
		if (bytes.byteLength < 12) {
			return false
		}
		const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
		const sig = view.getUint32(0, false)
		return sig === SFNT_TRUETYPE || sig === SFNT_APPLE_TRUE
	}

	/** Parses a TrueType (`.ttf`) binary buffer, or returns `undefined` if unsupported/malformed. */
	public static parse(bytes: Uint8Array): TrueTypeFont | undefined {
		if (!TrueTypeFont.isTrueType(bytes)) {
			return undefined
		}

		const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
		const numTables = view.getUint16(4, false)
		if (12 + numTables * 16 > bytes.byteLength) {
			return undefined
		}

		const tables = new Map<string, TableRecord>()
		for (let i = 0; i < numTables; i++) {
			const recOffset = 12 + i * 16
			const tag = String.fromCharCode(
				bytes[recOffset]!,
				bytes[recOffset + 1]!,
				bytes[recOffset + 2]!,
				bytes[recOffset + 3]!,
			)
			const offset = view.getUint32(recOffset + 8, false)
			const length = view.getUint32(recOffset + 12, false)
			if (offset + length <= bytes.byteLength) {
				tables.set(tag, { offset, length })
			}
		}

		const head = tables.get('head')
		const hhea = tables.get('hhea')
		const maxp = tables.get('maxp')
		const hmtx = tables.get('hmtx')
		const cmap = tables.get('cmap')
		if (!head || !hhea || !maxp || !hmtx || !cmap) {
			return undefined
		}
		if (head.length < 54 || hhea.length < 36 || maxp.length < 6) {
			return undefined
		}

		const unitsPerEm = view.getUint16(head.offset + 18, false)
		if (unitsPerEm === 0) {
			return undefined
		}
		const scale = 1000 / unitsPerEm
		const xMin = Math.round(view.getInt16(head.offset + 36, false) * scale)
		const yMin = Math.round(view.getInt16(head.offset + 38, false) * scale)
		const xMax = Math.round(view.getInt16(head.offset + 40, false) * scale)
		const yMax = Math.round(view.getInt16(head.offset + 42, false) * scale)

		const ascent = Math.round(view.getInt16(hhea.offset + 4, false) * scale)
		const descent = Math.round(view.getInt16(hhea.offset + 6, false) * scale)
		const numberOfHMetrics = view.getUint16(hhea.offset + 34, false)
		const numGlyphs = view.getUint16(maxp.offset + 4, false)
		if (numberOfHMetrics === 0 || numGlyphs === 0) {
			return undefined
		}

		let capHeight = Math.round(ascent * 0.72)
		const os2 = tables.get('OS/2')
		if (os2 && os2.length >= 90) {
			const os2Version = view.getUint16(os2.offset, false)
			if (os2Version >= 2) {
				const rawCap = view.getInt16(os2.offset + 88, false)
				if (rawCap > 0) {
					capHeight = Math.round(rawCap * scale)
				}
			}
		}

		let italicAngle = 0
		const post = tables.get('post')
		if (post && post.length >= 8) {
			italicAngle = view.getInt32(post.offset + 4, false) / 65536
		}

		const { format4, format12 } = parseBestCmap(view, cmap.offset, bytes.byteLength)
		if (!format4 && !format12) {
			return undefined
		}

		return new TrueTypeFont(
			bytes,
			view,
			unitsPerEm,
			[xMin, yMin, xMax, yMax],
			ascent,
			descent,
			capHeight,
			italicAngle,
			numGlyphs,
			numberOfHMetrics,
			hmtx.offset,
			tables,
			format4,
			format12,
		)
	}

	/** Raw TrueType binary bytes. */
	public get bytes(): Uint8Array {
		return this.#bytes
	}

	/** Font bounding box scaled to PDF 1000-unit em space. */
	public get bbox(): readonly [number, number, number, number] {
		return this.#bbox
	}

	/** Font ascent in PDF 1000-unit em space. */
	public get ascent(): number {
		return this.#ascent
	}

	/** Font descent in PDF 1000-unit em space. */
	public get descent(): number {
		return this.#descent
	}

	/** Font cap height in PDF 1000-unit em space. */
	public get capHeight(): number {
		return this.#capHeight
	}

	/** Font italic angle in degrees. */
	public get italicAngle(): number {
		return this.#italicAngle
	}

	/** Looks up the TrueType Glyph ID (GID) for a Unicode code point (`0` = `.notdef`). */
	public getGlyphId(codePoint: number): number {
		const cached = this.#gidCache.get(codePoint)
		if (cached !== undefined) {
			return cached
		}

		let gid = 0
		if (this.#format12Groups) {
			gid = lookupFormat12(this.#format12Groups, codePoint)
		}
		else if (this.#format4Segments && codePoint <= 0xffff) {
			gid = lookupFormat4(this.#view, this.#format4Segments, codePoint)
		}

		if (gid >= this.#numGlyphs) {
			gid = 0
		}
		this.#gidCache.set(codePoint, gid)
		return gid
	}

	/** Returns the horizontal advance width of `gid` in PDF 1000-unit em space. */
	public getAdvanceWidthPdf(gid: number): number {
		const clamped = Math.max(0, Math.min(gid, this.#numberOfHMetrics - 1))
		const offset = this.#hmtxOffset + clamped * 4
		if (offset + 2 > this.#bytes.byteLength) {
			return 500
		}
		const rawAdvance = this.#view.getUint16(offset, false)
		return Math.round((rawAdvance * 1000) / this.#unitsPerEm)
	}

	/** Computes total advance width of `text` at `fontSizePt` in typographic points (`pt`). */
	public measureWidthPt(text: string, fontSizePt: number): number {
		let sum1000 = 0
		for (const ch of Array.from(text)) {
			const cp = ch.codePointAt(0)!
			const gid = this.getGlyphId(cp)
			sum1000 += this.getAdvanceWidthPdf(gid)
		}
		return (sum1000 * fontSizePt) / 1000
	}

	/**
	 * Builds a compact, GID-preserving subsetted TrueType SFNT binary containing only the
	 * `glyf` outlines needed for `usedGids` (plus `.notdef` and recursive composite components)
	 * and stripping non-rendering tables (`GSUB`, `GPOS`, `DSIG`, `name`, `cmap`, etc.).
	 * Returns the original bytes unchanged if the font lacks `glyf`/`loca` tables.
	 */
	public subset(usedGids: Iterable<number>): Uint8Array {
		const head = this.#tables.get('head')
		const hhea = this.#tables.get('hhea')
		const maxp = this.#tables.get('maxp')
		const hmtx = this.#tables.get('hmtx')
		const loca = this.#tables.get('loca')
		const glyf = this.#tables.get('glyf')
		if (!head || !hhea || !maxp || !hmtx || !loca || !glyf) {
			return this.#bytes
		}

		const indexToLocFormat = this.#view.getInt16(head.offset + 50, false)
		if (indexToLocFormat !== 0 && indexToLocFormat !== 1) {
			return this.#bytes
		}
		const requiredLocaBytes =
			indexToLocFormat === 0 ? (this.#numGlyphs + 1) * 2 : (this.#numGlyphs + 1) * 4
		if (loca.length < requiredLocaBytes) {
			return this.#bytes
		}

		const getGlyphOffset = (gid: number): number => {
			if (indexToLocFormat === 0) {
				return this.#view.getUint16(loca.offset + gid * 2, false) * 2
			}
			return this.#view.getUint32(loca.offset + gid * 4, false)
		}

		// Expand kept GIDs with .notdef (0) and any composite glyph components recursively.
		const keptGids = new Set<number>([0])
		const queue: number[] = [0]
		for (const gid of usedGids) {
			if (gid >= 0 && gid < this.#numGlyphs && !keptGids.has(gid)) {
				keptGids.add(gid)
				queue.push(gid)
			}
		}

		while (queue.length > 0) {
			const gid = queue.pop()!
			const start = getGlyphOffset(gid)
			const end = getGlyphOffset(gid + 1)
			if (end <= start || end > glyf.length || end - start < 10) {
				continue
			}
			const glyphAbs = glyf.offset + start
			const numContours = this.#view.getInt16(glyphAbs, false)
			if (numContours >= 0) {
				continue
			}

			let pos = glyphAbs + 10
			const limit = glyf.offset + end
			while (pos + 4 <= limit) {
				const flags = this.#view.getUint16(pos, false)
				const compGid = this.#view.getUint16(pos + 2, false)
				if (compGid < this.#numGlyphs && !keptGids.has(compGid)) {
					keptGids.add(compGid)
					queue.push(compGid)
				}
				pos += 4
				pos += (flags & 0x0001) !== 0 ? 4 : 2
				if ((flags & 0x0008) !== 0) {
					pos += 2
				}
				else if ((flags & 0x0040) !== 0) {
					pos += 4
				}
				else if ((flags & 0x0080) !== 0) {
					pos += 8
				}
				if ((flags & 0x0020) === 0) {
					break
				}
			}
		}

		let maxKeptGid = 0
		for (const gid of keptGids) {
			if (gid > maxKeptGid) {
				maxKeptGid = gid
			}
		}
		const subsetNumGlyphs = maxKeptGid + 1

		// Build compact glyf + 32-bit loca (indexToLocFormat = 1)
		let totalGlyfLen = 0
		for (const gid of keptGids) {
			const start = getGlyphOffset(gid)
			const end = getGlyphOffset(gid + 1)
			if (end > start && end <= glyf.length) {
				totalGlyfLen += (end - start + 3) & ~3
			}
		}

		const newGlyf = new Uint8Array(Math.max(4, totalGlyfLen))
		const newLoca = new Uint8Array((subsetNumGlyphs + 1) * 4)
		const newLocaView = new DataView(newLoca.buffer)
		let glyfCursor = 0

		for (let gid = 0; gid < subsetNumGlyphs; gid++) {
			newLocaView.setUint32(gid * 4, glyfCursor, false)
			if (!keptGids.has(gid)) {
				continue
			}
			const start = getGlyphOffset(gid)
			const end = getGlyphOffset(gid + 1)
			if (end > start && end <= glyf.length) {
				const len = end - start
				newGlyf.set(this.#bytes.subarray(glyf.offset + start, glyf.offset + end), glyfCursor)
				glyfCursor += (len + 3) & ~3
			}
		}
		newLocaView.setUint32(subsetNumGlyphs * 4, glyfCursor, false)

		// Build hmtx (full 4-byte entries for subsetNumGlyphs; unused entries stay 0)
		const newHmtx = new Uint8Array(subsetNumGlyphs * 4)
		const newHmtxView = new DataView(newHmtx.buffer)
		for (const gid of keptGids) {
			const advIdx = Math.min(gid, this.#numberOfHMetrics - 1)
			const advOff = hmtx.offset + advIdx * 4
			if (advOff + 2 <= hmtx.offset + hmtx.length) {
				newHmtxView.setUint16(gid * 4, this.#view.getUint16(advOff, false), false)
			}
			const lsbOff =
				gid < this.#numberOfHMetrics
					? hmtx.offset + gid * 4 + 2
					: hmtx.offset + this.#numberOfHMetrics * 4 + (gid - this.#numberOfHMetrics) * 2
			if (lsbOff + 2 <= hmtx.offset + hmtx.length) {
				newHmtxView.setInt16(gid * 4 + 2, this.#view.getInt16(lsbOff, false), false)
			}
		}

		// Clone & update head, hhea, maxp, and emit compact format 3.0 post table
		const newHead = this.#bytes.slice(head.offset, head.offset + head.length)
		const newHeadView = new DataView(newHead.buffer)
		newHeadView.setUint32(8, 0, false) // checkSumAdjustment filled after SFNT assembly
		newHeadView.setInt16(50, 1, false) // indexToLocFormat = 1 (32-bit loca)

		const newHhea = this.#bytes.slice(hhea.offset, hhea.offset + hhea.length)
		new DataView(newHhea.buffer).setUint16(34, subsetNumGlyphs, false)

		const newMaxp = this.#bytes.slice(maxp.offset, maxp.offset + maxp.length)
		new DataView(newMaxp.buffer).setUint16(4, subsetNumGlyphs, false)

		const newPost = new Uint8Array(32)
		const origPost = this.#tables.get('post')
		if (origPost && origPost.length >= 32) {
			newPost.set(this.#bytes.subarray(origPost.offset, origPost.offset + 32))
		}
		new DataView(newPost.buffer).setUint32(0, 0x00030000, false) // Format 3.0 (no glyph names)

		const outTables: { readonly tag: string; readonly data: Uint8Array }[] = [
			{ tag: 'glyf', data: newGlyf },
			{ tag: 'head', data: newHead },
			{ tag: 'hhea', data: newHhea },
			{ tag: 'hmtx', data: newHmtx },
			{ tag: 'loca', data: newLoca },
			{ tag: 'maxp', data: newMaxp },
			{ tag: 'post', data: newPost },
		]

		for (const optTag of ['OS/2', 'cvt ', 'fpgm', 'prep']) {
			const rec = this.#tables.get(optTag)
			if (rec && rec.length > 0) {
				outTables.push({
					tag: optTag,
					data: this.#bytes.slice(rec.offset, rec.offset + rec.length),
				})
			}
		}

		return assembleSfnt(outTables)
	}
}

function parseBestCmap(
	view: DataView,
	cmapOffset: number,
	byteLength: number,
): {
	format4: CmapFormat4Segment[] | null
	format12: CmapFormat12Group[] | null
} {
	if (cmapOffset + 4 > byteLength) {
		return { format4: null, format12: null }
	}
	const numSubtables = view.getUint16(cmapOffset + 2, false)
	let format4Offset: number | null = null
	let format12Offset: number | null = null

	for (let i = 0; i < numSubtables; i++) {
		const recPos = cmapOffset + 4 + i * 8
		if (recPos + 8 > byteLength) {
			break
		}
		const platformId = view.getUint16(recPos, false)
		const encodingId = view.getUint16(recPos + 2, false)
		const relOffset = view.getUint32(recPos + 4, false)
		const absOffset = cmapOffset + relOffset
		if (absOffset + 2 > byteLength) {
			continue
		}
		const format = view.getUint16(absOffset, false)

		if (
			format === 12 &&
			((platformId === 3 && encodingId === 10) || (platformId === 0 && encodingId === 4))
		) {
			format12Offset = absOffset
		}
		else if (
			format === 4 &&
			((platformId === 3 && encodingId === 1) || platformId === 0)
		) {
			if (format4Offset === null || platformId === 3) {
				format4Offset = absOffset
			}
		}
	}

	const format12 =
		format12Offset !== null ? parseCmapFormat12(view, format12Offset, byteLength) : null
	const format4 =
		format4Offset !== null ? parseCmapFormat4(view, format4Offset, byteLength) : null
	return { format4, format12 }
}

function parseCmapFormat4(
	view: DataView,
	offset: number,
	byteLength: number,
): CmapFormat4Segment[] | null {
	if (offset + 14 > byteLength) {
		return null
	}
	const segCountX2 = view.getUint16(offset + 6, false)
	const segCount = segCountX2 / 2
	const endCodeStart = offset + 14
	const startCodeStart = endCodeStart + segCountX2 + 2
	const idDeltaStart = startCodeStart + segCountX2
	const idRangeOffsetStart = idDeltaStart + segCountX2
	if (idRangeOffsetStart + segCountX2 > byteLength) {
		return null
	}

	const segments: CmapFormat4Segment[] = []
	for (let i = 0; i < segCount; i++) {
		const off2 = i * 2
		segments.push({
			endCode: view.getUint16(endCodeStart + off2, false),
			startCode: view.getUint16(startCodeStart + off2, false),
			idDelta: view.getInt16(idDeltaStart + off2, false),
			idRangeOffset: view.getUint16(idRangeOffsetStart + off2, false),
			idRangeOffsetPos: idRangeOffsetStart + off2,
		})
	}
	return segments
}

function parseCmapFormat12(
	view: DataView,
	offset: number,
	byteLength: number,
): CmapFormat12Group[] | null {
	if (offset + 16 > byteLength) {
		return null
	}
	const numGroups = view.getUint32(offset + 12, false)
	if (offset + 16 + numGroups * 12 > byteLength) {
		return null
	}

	const groups: CmapFormat12Group[] = []
	for (let i = 0; i < numGroups; i++) {
		const gPos = offset + 16 + i * 12
		groups.push({
			startCharCode: view.getUint32(gPos, false),
			endCharCode: view.getUint32(gPos + 4, false),
			startGlyphId: view.getUint32(gPos + 8, false),
		})
	}
	return groups
}

function lookupFormat4(
	view: DataView,
	segments: readonly CmapFormat4Segment[],
	code: number,
): number {
	let lo = 0
	let hi = segments.length - 1
	while (lo <= hi) {
		const mid = (lo + hi) >>> 1
		const seg = segments[mid]!
		if (code > seg.endCode) {
			lo = mid + 1
		}
		else if (code < seg.startCode) {
			hi = mid - 1
		}
		else {
			if (seg.idRangeOffset === 0) {
				return (code + seg.idDelta) & 0xffff
			}
			const glyphAddr = seg.idRangeOffsetPos + seg.idRangeOffset + (code - seg.startCode) * 2
			if (glyphAddr + 2 > view.byteLength) {
				return 0
			}
			const rawGid = view.getUint16(glyphAddr, false)
			return rawGid === 0 ? 0 : (rawGid + seg.idDelta) & 0xffff
		}
	}
	return 0
}

function lookupFormat12(groups: readonly CmapFormat12Group[], codePoint: number): number {
	let lo = 0
	let hi = groups.length - 1
	while (lo <= hi) {
		const mid = (lo + hi) >>> 1
		const grp = groups[mid]!
		if (codePoint > grp.endCharCode) {
			lo = mid + 1
		}
		else if (codePoint < grp.startCharCode) {
			hi = mid - 1
		}
		else {
			return grp.startGlyphId + (codePoint - grp.startCharCode)
		}
	}
	return 0
}

function toUtf16BeHex(codePoint: number): string {
	if (codePoint <= 0xffff) {
		return codePoint.toString(16).toUpperCase().padStart(4, '0')
	}
	const adjusted = codePoint - 0x10000
	const high = 0xd800 + (adjusted >> 10)
	const low = 0xdc00 + (adjusted & 0x3ff)
	return (
		high.toString(16).toUpperCase().padStart(4, '0') +
		low.toString(16).toUpperCase().padStart(4, '0')
	)
}

function buildToUnicodeCmap(gidToCodePoint: ReadonlyMap<number, number>): string {
	const entries = Array.from(gidToCodePoint.entries()).sort((a, b) => a[0] - b[0])
	const lines: string[] = [
		'/CIDInit /ProcSet findresource begin',
		'12 dict begin',
		'begincmap',
		'/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def',
		'/CMapName /Adobe-Identity-UCS def',
		'/CMapType 2 def',
		'1 begincodespacerange',
		'<0000> <FFFF>',
		'endcodespacerange',
	]

	// PDF spec §5.9.2 limits each beginbfchar block to at most 100 entries.
	for (let i = 0; i < entries.length; i += 100) {
		const chunk = entries.slice(i, i + 100)
		lines.push(`${chunk.length} beginbfchar`)
		for (const [gid, cp] of chunk) {
			const gidHex = gid.toString(16).toUpperCase().padStart(4, '0')
			lines.push(`<${gidHex}> <${toUtf16BeHex(cp)}>`)
		}
		lines.push('endbfchar')
	}

	lines.push('endcmap', 'CMapName currentdict /CMap defineresource pop', 'end', 'end')
	return lines.join('\n')
}

function buildCidWidthArray(font: TrueTypeFont, usedGids: readonly number[]): string {
	if (usedGids.length === 0) {
		return '[]'
	}
	const sorted = [...usedGids].sort((a, b) => a - b)
	const parts: string[] = []
	let i = 0
	while (i < sorted.length) {
		const startGid = sorted[i]!
		const run: number[] = [font.getAdvanceWidthPdf(startGid)]
		while (i + 1 < sorted.length && sorted[i + 1] === sorted[i]! + 1) {
			i++
			run.push(font.getAdvanceWidthPdf(sorted[i]!))
		}
		parts.push(`${startGid} [${run.join(' ')}]`)
		i++
	}
	return `[${parts.join(' ')}]`
}

function computeSfntChecksum(bytes: Uint8Array): number {
	let sum = 0
	const fullWords = bytes.byteLength & ~3
	for (let i = 0; i < fullWords; i += 4) {
		const word =
			((bytes[i]! << 24) | (bytes[i + 1]! << 16) | (bytes[i + 2]! << 8) | bytes[i + 3]!) >>> 0
		sum = (sum + word) >>> 0
	}
	const rem = bytes.byteLength - fullWords
	if (rem > 0) {
		let tail = 0
		for (let i = 0; i < rem; i++) {
			tail |= bytes[fullWords + i]! << (24 - i * 8)
		}
		sum = (sum + (tail >>> 0)) >>> 0
	}
	return sum
}

function assembleSfnt(tables: { readonly tag: string; readonly data: Uint8Array }[]): Uint8Array {
	const sorted = [...tables].sort((a, b) => (a.tag < b.tag ? -1 : a.tag > b.tag ? 1 : 0))
	const numTables = sorted.length
	const entrySelector = Math.floor(Math.log2(numTables))
	const searchRange = (1 << entrySelector) * 16
	const rangeShift = numTables * 16 - searchRange

	const headerSize = 12 + numTables * 16
	let totalSize = headerSize
	const offsets: number[] = []
	for (const tbl of sorted) {
		offsets.push(totalSize)
		totalSize += (tbl.data.byteLength + 3) & ~3
	}

	const sfnt = new Uint8Array(totalSize)
	const view = new DataView(sfnt.buffer)
	view.setUint32(0, SFNT_TRUETYPE, false)
	view.setUint16(4, numTables, false)
	view.setUint16(6, searchRange, false)
	view.setUint16(8, entrySelector, false)
	view.setUint16(10, rangeShift, false)

	let headOffset = -1
	for (let i = 0; i < numTables; i++) {
		const tbl = sorted[i]!
		const rec = 12 + i * 16
		sfnt[rec] = tbl.tag.charCodeAt(0)
		sfnt[rec + 1] = tbl.tag.charCodeAt(1)
		sfnt[rec + 2] = tbl.tag.charCodeAt(2)
		sfnt[rec + 3] = tbl.tag.charCodeAt(3)
		view.setUint32(rec + 4, computeSfntChecksum(tbl.data), false)
		view.setUint32(rec + 8, offsets[i]!, false)
		view.setUint32(rec + 12, tbl.data.byteLength, false)
		sfnt.set(tbl.data, offsets[i]!)
		if (tbl.tag === 'head') {
			headOffset = offsets[i]!
		}
	}

	if (headOffset >= 0) {
		const totalChecksum = computeSfntChecksum(sfnt)
		view.setUint32(headOffset + 8, (0xb1b0afba - totalChecksum) >>> 0, false)
	}

	return sfnt
}

function makeSubsetTag(alias: string): string {
	const num = Number.parseInt(alias.replace(/\D+/g, ''), 10) || 1
	const a = String.fromCharCode(65 + (Math.floor((num - 1) / 26) % 26))
	const b = String.fromCharCode(65 + ((num - 1) % 26))
	return `DOCX${a}${b}`
}

function sanitizePostScriptName(name: string): string {
	const cleaned = name.replace(/[^A-Za-z0-9_-]/g, '')
	return cleaned.length > 0 ? cleaned : 'EmbeddedFont'
}

/**
 * Tracks glyph usage for an embedded `TrueTypeFont` during page emission and writes
 * the complete PDF Type 0 + `CIDFontType2` + `/FontFile2` + `/ToUnicode` object graph.
 */
export class PdfEmbeddedTrueTypeFont {
	public readonly alias: string
	public readonly objId: number
	public readonly font: TrueTypeFont
	readonly #psName: string
	readonly #bold: boolean
	readonly #gidToCodePoint: Map<number, number> = new Map()

	constructor(
		alias: string,
		objId: number,
		familyName: string,
		bold: boolean,
		italic: boolean,
		font: TrueTypeFont,
	) {
		this.alias = alias
		this.objId = objId
		this.font = font
		this.#bold = bold
		const suffix = `${bold ? 'Bold' : ''}${italic ? 'Italic' : ''}`
		this.#psName = sanitizePostScriptName(suffix ? `${familyName}-${suffix}` : familyName)
	}

	/** Encodes `text` as a PDF 2-byte Identity-H hex string `<XXXX...>` and records used GIDs. */
	public encodeHexText(text: string): { hex: string; widthPtAt1Pt: number } {
		let hex = '<'
		let sum1000 = 0
		for (const ch of Array.from(text)) {
			const cp = ch.codePointAt(0)!
			const gid = this.font.getGlyphId(cp)
			if (!this.#gidToCodePoint.has(gid)) {
				this.#gidToCodePoint.set(gid, cp)
			}
			hex += gid.toString(16).toUpperCase().padStart(4, '0')
			sum1000 += this.font.getAdvanceWidthPdf(gid)
		}
		hex += '>'
		return { hex, widthPtAt1Pt: sum1000 / 1000 }
	}

	/** Writes subsetted `/FontFile2`, `/FontDescriptor`, `/CIDFontType2`, `/ToUnicode`, and Type 0 objects. */
	public async finalize(writer: PdfWriter): Promise<void> {
		const subsetBytes = this.font.subset(this.#gidToCodePoint.keys())
		const isSubsetted = subsetBytes !== this.font.bytes
		const baseFontName = isSubsetted ? `${makeSubsetTag(this.alias)}+${this.#psName}` : this.#psName

		const fontFile2Id = await writer.addCompressedStream(
			subsetBytes,
			`/Length1 ${subsetBytes.byteLength}`,
		)

		const [xMin, yMin, xMax, yMax] = this.font.bbox
		const stemV = this.#bold ? 120 : 80
		const flags = 4 | (this.font.italicAngle !== 0 ? 64 : 0)

		const descriptorId = writer.addObject(
			`<< /Type /FontDescriptor /FontName /${baseFontName} /Flags ${flags} ` +
				`/FontBBox [${xMin} ${yMin} ${xMax} ${yMax}] ` +
				`/ItalicAngle ${fmtPdfNum(this.font.italicAngle)} ` +
				`/Ascent ${this.font.ascent} /Descent ${this.font.descent} ` +
				`/CapHeight ${this.font.capHeight} /StemV ${stemV} ` +
				`/FontFile2 ${fontFile2Id} 0 R >>`,
		)

		const widths = buildCidWidthArray(this.font, Array.from(this.#gidToCodePoint.keys()))
		const cidFontId = writer.addObject(
			`<< /Type /Font /Subtype /CIDFontType2 /BaseFont /${baseFontName} ` +
				'/CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> ' +
				`/FontDescriptor ${descriptorId} 0 R /DW 1000 /W ${widths} /CIDToGIDMap /Identity >>`,
		)

		const toUnicodeId = await writer.addCompressedStream(
			buildToUnicodeCmap(this.#gidToCodePoint),
		)

		writer.setObject(
			this.objId,
			`<< /Type /Font /Subtype /Type0 /BaseFont /${baseFontName} ` +
				`/Encoding /Identity-H /DescendantFonts [${cidFontId} 0 R] ` +
				`/ToUnicode ${toUnicodeId} 0 R >>`,
		)
	}
}
