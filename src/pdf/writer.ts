const asciiEncoder = new TextEncoder()

/** Compresses bytes with zlib (`deflate`, RFC 1950) for PDF `/FlateDecode` streams. */
export async function deflateZlib(input: Uint8Array): Promise<Uint8Array> {
	if (input.byteLength === 0) {
		return new Uint8Array(0)
	}
	const stream = new Blob([input as BlobPart])
		.stream()
		.pipeThrough(new CompressionStream('deflate'))
	const buffer = await new Response(stream).arrayBuffer()
	return new Uint8Array(buffer)
}

const WIN_ANSI_MAP: Readonly<Record<number, number>> = {
	0x20ac: 0x80, // €
	0x201a: 0x82, // ‚
	0x0192: 0x83, // ƒ
	0x201e: 0x84, // „
	0x2026: 0x85, // …
	0x2020: 0x86, // †
	0x2021: 0x87, // ‡
	0x02c6: 0x88, // ˆ
	0x2030: 0x89, // ‰
	0x0160: 0x8a, // Š
	0x2039: 0x8b, // ‹
	0x0152: 0x8c, // Œ
	0x017d: 0x8e, // Ž
	0x2018: 0x91, // ‘
	0x2019: 0x92, // ’
	0x201c: 0x93, // “
	0x201d: 0x94, // ”
	0x2022: 0x95, // •
	0x2013: 0x96, // –
	0x2014: 0x97, // —
	0x02dc: 0x98, // ˜
	0x2122: 0x99, // ™
	0x0161: 0x9a, // š
	0x203a: 0x9b, // ›
	0x0153: 0x9c, // œ
	0x017e: 0x9e, // ž
	0x0178: 0x9f, // Ÿ
	0x00a0: 0x20, // NBSP -> space
	0x202f: 0x20, // Narrow NBSP -> space
	0x2011: 0x2d, // Non-breaking hyphen -> -
}

/** Encodes a JavaScript string as a PDF literal string `(...)` using WinAnsiEncoding. */
export function encodePdfWinAnsiString(text: string): string {
	let out = '('
	for (let i = 0; i < text.length; i++) {
		const code = text.charCodeAt(i)
		let byte: number
		if (code >= 0x20 && code <= 0x7e) {
			byte = code
		}
		else if (code >= 0xa0 && code <= 0xff) {
			byte = WIN_ANSI_MAP[code] ?? code
		}
		else {
			byte = WIN_ANSI_MAP[code] ?? 0x3f // '?' fallback for non-WinAnsi chars
		}

		if (byte === 0x28 || byte === 0x29 || byte === 0x5c) {
			out += `\\${String.fromCharCode(byte)}`
		}
		else if (byte >= 0x20 && byte <= 0x7e) {
			out += String.fromCharCode(byte)
		}
		else {
			out += `\\${byte.toString(8).padStart(3, '0')}`
		}
	}
	return `${out})`
}

/** Encodes an ASCII URI or metadata string as a PDF literal string `(...)`. */
export function encodePdfAsciiString(text: string): string {
	let out = '('
	for (let i = 0; i < text.length; i++) {
		const code = text.charCodeAt(i)
		if (code === 0x28 || code === 0x29 || code === 0x5c) {
			out += `\\${text[i]}`
		}
		else if (code >= 0x20 && code <= 0x7e) {
			out += text[i]
		}
		else {
			out += encodeURIComponent(text[i]!)
		}
	}
	return `${out})`
}

/** Formats a floating-point coordinate cleanly for compact PDF content streams. */
export function fmtPdfNum(n: number): string {
	if (!Number.isFinite(n)) {
		return '0'
	}
	const rounded = Math.round(n * 1000) / 1000
	return Object.is(rounded, -0) ? '0' : String(rounded)
}

/** Parses a `#RRGGBB` CSS hex color into normalized `[r, g, b]` floats in `0..1`. */
export function hexToPdfRgb(hex: string): readonly [number, number, number] {
	const clean = hex.replace(/^#/, '')
	if (!/^[0-9a-fA-F]{6}$/.test(clean)) {
		return [0, 0, 0]
	}
	return [
		Number.parseInt(clean.slice(0, 2), 16) / 255,
		Number.parseInt(clean.slice(2, 4), 16) / 255,
		Number.parseInt(clean.slice(4, 6), 16) / 255,
	]
}

/** Dimensions and channel info parsed from a raw JPEG byte header (SOF0/SOF2). */
export interface JpegHeaderInfo {
	readonly width: number
	readonly height: number
	readonly components: number
}

/** Extracts pixel dimensions and color component count from a JPEG buffer. */
export function parseJpegHeader(bytes: Uint8Array): JpegHeaderInfo | undefined {
	if (bytes.byteLength < 4 || bytes[0] !== 0xff || bytes[1] !== 0xd8) {
		return undefined
	}

	let offset = 2
	while (offset + 4 <= bytes.byteLength) {
		if (bytes[offset] !== 0xff) {
			offset++
			continue
		}
		while (offset < bytes.byteLength && bytes[offset] === 0xff) {
			offset++
		}
		if (offset >= bytes.byteLength) {
			break
		}
		const marker = bytes[offset]!
		offset++

		if (marker === 0xd9 || marker === 0xda) {
			break
		}
		if (marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
			continue
		}
		if (offset + 2 > bytes.byteLength) {
			break
		}
		const segLen = (bytes[offset]! << 8) | bytes[offset + 1]!
		if (segLen < 2 || offset + segLen > bytes.byteLength) {
			break
		}

		// SOF0 (0xC0), SOF1 (0xC1), SOF2 (0xC2)
		if (marker === 0xc0 || marker === 0xc1 || marker === 0xc2) {
			if (segLen >= 8) {
				const height = (bytes[offset + 3]! << 8) | bytes[offset + 4]!
				const width = (bytes[offset + 5]! << 8) | bytes[offset + 6]!
				const components = bytes[offset + 7]!
				if (width > 0 && height > 0) {
					return { width, height, components }
				}
			}
			break
		}

		offset += segLen
	}

	return undefined
}

interface PdfObjectRecord {
	readonly id: number
	body: Uint8Array
}

/**
 * Low-level zero-dependency PDF 1.4 binary builder managing indirect object allocation,
 * `/FlateDecode` streams, `xref` byte offsets, and `trailer` finalization.
 */
export class PdfWriter {
	readonly #objects: PdfObjectRecord[] = []

	/** Reserves an indirect object ID to be populated later via `setObject` / `setStreamObject`. */
	public allocId(): number {
		const id = this.#objects.length + 1
		this.#objects.push({ id, body: new Uint8Array(0) })
		return id
	}

	/** Sets the dictionary or value body of a previously allocated object ID. */
	public setObject(id: number, content: string): void {
		this.#objects[id - 1]!.body = asciiEncoder.encode(content)
	}

	/** Allocates and writes a plain dictionary/value object, returning its indirect ID. */
	public addObject(content: string): number {
		const id = this.allocId()
		this.setObject(id, content)
		return id
	}

	/** Writes a binary stream object (`<< dict /Length N >>\nstream\n...\nendstream`). */
	public setStreamObject(id: number, dictEntries: string, streamBytes: Uint8Array): void {
		const head = asciiEncoder.encode(
			`<< ${dictEntries} /Length ${streamBytes.byteLength} >>\nstream\n`,
		)
		const tail = asciiEncoder.encode('\nendstream')
		const combined = new Uint8Array(head.byteLength + streamBytes.byteLength + tail.byteLength)
		combined.set(head, 0)
		combined.set(streamBytes, head.byteLength)
		combined.set(tail, head.byteLength + streamBytes.byteLength)
		this.#objects[id - 1]!.body = combined
	}

	/** Allocates and writes a binary stream object, returning its indirect ID. */
	public addStreamObject(dictEntries: string, streamBytes: Uint8Array): number {
		const id = this.allocId()
		this.setStreamObject(id, dictEntries, streamBytes)
		return id
	}

	/** Allocates and writes a zlib-compressed `/FlateDecode` stream object. */
	public async addCompressedStream(
		rawBytes: Uint8Array | string,
		extraDictEntries = '',
	): Promise<number> {
		const raw = typeof rawBytes === 'string' ? asciiEncoder.encode(rawBytes) : rawBytes
		const compressed = await deflateZlib(raw)
		const dict = extraDictEntries
			? `${extraDictEntries} /Filter /FlateDecode`
			: '/Filter /FlateDecode'
		return this.addStreamObject(dict, compressed)
	}

	/** Serializes all allocated objects, `xref` table, and `trailer` into a valid PDF 1.4 binary. */
	public build(catalogId: number, infoId?: number): Uint8Array {
		const header = new Uint8Array([
			0x25, 0x50, 0x44, 0x46, 0x2d, 0x31, 0x2e, 0x34, 0x0a, // %PDF-1.4\n
			0x25, 0xe2, 0xe3, 0xcf, 0xd3, 0x0a, // binary comment marker
		])

		const chunks: Uint8Array[] = [header]
		const offsets: number[] = [0]
		let cursor = header.byteLength

		for (const rec of this.#objects) {
			offsets.push(cursor)
			const prefix = asciiEncoder.encode(`${rec.id} 0 obj\n`)
			const suffix = asciiEncoder.encode('\nendobj\n')
			chunks.push(prefix, rec.body, suffix)
			cursor += prefix.byteLength + rec.body.byteLength + suffix.byteLength
		}

		const xrefOffset = cursor
		let xref = `xref\n0 ${this.#objects.length + 1}\n`
		xref += '0000000000 65535 f \r\n'
		for (let i = 1; i <= this.#objects.length; i++) {
			xref += `${offsets[i]!.toString().padStart(10, '0')} 00000 n \r\n`
		}

		const infoRef = infoId !== undefined ? ` /Info ${infoId} 0 R` : ''
		xref +=
			`trailer\n<< /Size ${this.#objects.length + 1} /Root ${catalogId} 0 R${infoRef} >>\n` +
			`startxref\n${xrefOffset}\n%%EOF\n`

		const xrefBytes = asciiEncoder.encode(xref)
		chunks.push(xrefBytes)
		cursor += xrefBytes.byteLength

		const output = new Uint8Array(cursor)
		let pos = 0
		for (const chunk of chunks) {
			output.set(chunk, pos)
			pos += chunk.byteLength
		}
		return output
	}
}
