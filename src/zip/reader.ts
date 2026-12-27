import { inflateRaw } from './inflate.ts'

const EOCD_SIGNATURE = 0x06054b50
const ZIP64_EOCD_LOCATOR_SIGNATURE = 0x07064b50
const ZIP64_EOCD_SIGNATURE = 0x06064b50
const CENTRAL_DIR_SIGNATURE = 0x02014b50
const LOCAL_FILE_SIGNATURE = 0x04034b50
const ZIP64_EXTRA_HEADER_ID = 0x0001

const MAX_EOCD_COMMENT_LENGTH = 0xffff
const EOCD_MIN_SIZE = 22
const MAX_UINT16 = 0xffff
const MAX_UINT32 = 0xffffffff

/** Supported ZIP compression method codes from PKWARE APPNOTE.TXT. */
export const ZipCompressionMethod = {
	Stored: 0,
	Deflate: 8,
} as const

/** Type of supported ZIP compression method values. */
export type ZipCompressionMethodValue =
	(typeof ZipCompressionMethod)[keyof typeof ZipCompressionMethod]

/** Metadata for a single entry in a ZIP archive's Central Directory. */
export interface ZipEntry {
	readonly name: string
	readonly compressionMethod: number
	readonly compressedSize: number
	readonly uncompressedSize: number
	readonly crc32: number
	readonly localHeaderOffset: number
	readonly generalPurposeFlags: number
	readonly isDirectory: boolean
}

/** Error thrown when reading or validating a malformed or unsupported ZIP archive. */
export class ZipError extends Error {
	constructor(message: string) {
		super(message)
		this.name = 'ZipError'
	}
}

const crcTable = buildCrc32Table()
const utf8Decoder = new TextDecoder('utf-8')

function buildCrc32Table(): Uint32Array {
	const table = new Uint32Array(256)
	for (let i = 0; i < 256; i++) {
		let c = i
		for (let j = 0; j < 8; j++) {
			if ((c & 1) !== 0) {
				c = 0xedb88320 ^ (c >>> 1)
			}
			else {
				c = c >>> 1
			}
		}
		table[i] = c >>> 0
	}
	return table
}

/** Computes standard IEEE 802.3 CRC-32 for a byte buffer. */
export function computeCrc32(bytes: Uint8Array): number {
	let crc = 0xffffffff
	for (let i = 0; i < bytes.byteLength; i++) {
		crc = crcTable[(crc ^ bytes[i]!) & 0xff]! ^ (crc >>> 8)
	}
	return (crc ^ 0xffffffff) >>> 0
}

function normalizeEntryName(rawName: string): string {
	return rawName.replaceAll('\\', '/').replace(/^\/+/, '')
}

function readUint64AsNumber(view: DataView, offset: number): number {
	const value = view.getBigUint64(offset, true)
	if (value > BigInt(Number.MAX_SAFE_INTEGER)) {
		throw new ZipError('ZIP64 field exceeds Number.MAX_SAFE_INTEGER')
	}
	return Number(value)
}

function findEocdOffset(bytes: Uint8Array, view: DataView): number {
	const len = bytes.byteLength
	if (len < EOCD_MIN_SIZE) {
		throw new ZipError('Buffer is too small to be a valid ZIP archive')
	}

	const minOffset = Math.max(0, len - EOCD_MIN_SIZE - MAX_EOCD_COMMENT_LENGTH)
	for (let offset = len - EOCD_MIN_SIZE; offset >= minOffset; offset--) {
		if (view.getUint32(offset, true) === EOCD_SIGNATURE) {
			const commentLength = view.getUint16(offset + 20, true)
			if (offset + EOCD_MIN_SIZE + commentLength === len) {
				return offset
			}
		}
	}

	throw new ZipError('End of Central Directory record not found')
}

interface CentralDirectoryInfo {
	entryCount: number
	centralDirSize: number
	centralDirOffset: number
}

function parseCentralDirectoryInfo(
	bytes: Uint8Array,
	view: DataView,
	eocdOffset: number,
): CentralDirectoryInfo {
	let entryCount = view.getUint16(eocdOffset + 10, true)
	let centralDirSize = view.getUint32(eocdOffset + 12, true)
	let centralDirOffset = view.getUint32(eocdOffset + 16, true)

	const needsZip64 =
		entryCount === MAX_UINT16 ||
		centralDirSize === MAX_UINT32 ||
		centralDirOffset === MAX_UINT32

	if (needsZip64 && eocdOffset >= 20) {
		const locatorOffset = eocdOffset - 20
		if (view.getUint32(locatorOffset, true) === ZIP64_EOCD_LOCATOR_SIGNATURE) {
			const zip64EocdOffset = readUint64AsNumber(view, locatorOffset + 8)
			if (zip64EocdOffset + 56 > bytes.byteLength) {
				throw new ZipError('ZIP64 End of Central Directory record is truncated')
			}
			if (view.getUint32(zip64EocdOffset, true) !== ZIP64_EOCD_SIGNATURE) {
				throw new ZipError('Invalid ZIP64 End of Central Directory signature')
			}
			entryCount = readUint64AsNumber(view, zip64EocdOffset + 32)
			centralDirSize = readUint64AsNumber(view, zip64EocdOffset + 40)
			centralDirOffset = readUint64AsNumber(view, zip64EocdOffset + 48)
		}
	}

	if (centralDirOffset + centralDirSize > bytes.byteLength) {
		throw new ZipError('Central Directory bounds exceed archive size')
	}

	return { entryCount, centralDirSize, centralDirOffset }
}

function applyZip64ExtraField(
	view: DataView,
	extraStart: number,
	extraLength: number,
	uncompressedSize: number,
	compressedSize: number,
	localHeaderOffset: number,
): { uncompressedSize: number; compressedSize: number; localHeaderOffset: number } {
	let offset = extraStart
	const extraEnd = extraStart + extraLength

	while (offset + 4 <= extraEnd) {
		const headerId = view.getUint16(offset, true)
		const dataSize = view.getUint16(offset + 2, true)
		offset += 4

		if (offset + dataSize > extraEnd) {
			break
		}

		if (headerId === ZIP64_EXTRA_HEADER_ID) {
			let fieldOffset = offset
			if (uncompressedSize === MAX_UINT32 && fieldOffset + 8 <= offset + dataSize) {
				uncompressedSize = readUint64AsNumber(view, fieldOffset)
				fieldOffset += 8
			}
			if (compressedSize === MAX_UINT32 && fieldOffset + 8 <= offset + dataSize) {
				compressedSize = readUint64AsNumber(view, fieldOffset)
				fieldOffset += 8
			}
			if (localHeaderOffset === MAX_UINT32 && fieldOffset + 8 <= offset + dataSize) {
				localHeaderOffset = readUint64AsNumber(view, fieldOffset)
			}
			break
		}

		offset += dataSize
	}

	return { uncompressedSize, compressedSize, localHeaderOffset }
}

/**
 * Zero-dependency ZIP archive reader backed by an in-memory `Uint8Array`.
 * Uses Central Directory metadata and the browser/runtime native `DecompressionStream`.
 */
export class ZipArchive {
	readonly #bytes: Uint8Array
	readonly #view: DataView
	readonly #entries: Map<string, ZipEntry>

	private constructor(bytes: Uint8Array, view: DataView, entries: Map<string, ZipEntry>) {
		this.#bytes = bytes
		this.#view = view
		this.#entries = entries
	}

	/** Parses a ZIP archive from an `ArrayBuffer` or `Uint8Array`. */
	public static from(input: ArrayBuffer | Uint8Array): ZipArchive {
		const bytes = input instanceof Uint8Array ? input : new Uint8Array(input)
		const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
		const eocdOffset = findEocdOffset(bytes, view)
		const cdInfo = parseCentralDirectoryInfo(bytes, view, eocdOffset)

		const entries = new Map<string, ZipEntry>()
		let offset = cdInfo.centralDirOffset
		const cdEnd = cdInfo.centralDirOffset + cdInfo.centralDirSize

		for (let i = 0; i < cdInfo.entryCount; i++) {
			if (offset + 46 > cdEnd) {
				throw new ZipError('Central Directory entry is truncated')
			}
			if (view.getUint32(offset, true) !== CENTRAL_DIR_SIGNATURE) {
				throw new ZipError('Invalid Central Directory entry signature')
			}

			const generalPurposeFlags = view.getUint16(offset + 8, true)
			const compressionMethod = view.getUint16(offset + 10, true)
			const crc32 = view.getUint32(offset + 16, true)
			let compressedSize = view.getUint32(offset + 20, true)
			let uncompressedSize = view.getUint32(offset + 24, true)
			const nameLength = view.getUint16(offset + 28, true)
			const extraLength = view.getUint16(offset + 30, true)
			const commentLength = view.getUint16(offset + 32, true)
			let localHeaderOffset = view.getUint32(offset + 42, true)

			const nameStart = offset + 46
			const extraStart = nameStart + nameLength
			const nextOffset = extraStart + extraLength + commentLength

			if (nextOffset > cdEnd) {
				throw new ZipError('Central Directory variable fields exceed bounds')
			}

			const nameBytes = bytes.subarray(nameStart, extraStart)
			const rawName = utf8Decoder.decode(nameBytes)
			const name = normalizeEntryName(rawName)

			if (
				uncompressedSize === MAX_UINT32 ||
				compressedSize === MAX_UINT32 ||
				localHeaderOffset === MAX_UINT32
			) {
				const resolved = applyZip64ExtraField(
					view,
					extraStart,
					extraLength,
					uncompressedSize,
					compressedSize,
					localHeaderOffset,
				)
				uncompressedSize = resolved.uncompressedSize
				compressedSize = resolved.compressedSize
				localHeaderOffset = resolved.localHeaderOffset
			}

			entries.set(name, {
				name,
				compressionMethod,
				compressedSize,
				uncompressedSize,
				crc32,
				localHeaderOffset,
				generalPurposeFlags,
				isDirectory: rawName.endsWith('/') || rawName.endsWith('\\'),
			})

			offset = nextOffset
		}

		return new ZipArchive(bytes, view, entries)
	}

	/** All entries indexed by normalized entry path (forward slashes, no leading slash). */
	public get entries(): ReadonlyMap<string, ZipEntry> {
		return this.#entries
	}

	/** Returns all archive entries in Central Directory order. */
	public list(): ZipEntry[] {
		return Array.from(this.#entries.values())
	}

	/** Checks whether an entry with the given normalized path exists in the archive. */
	public has(name: string): boolean {
		return this.#entries.has(normalizeEntryName(name))
	}

	/** Returns metadata for an entry, or `undefined` if not present. */
	public get(name: string): ZipEntry | undefined {
		return this.#entries.get(normalizeEntryName(name))
	}

	/** Extracts and validates the raw bytes of an archive entry. */
	public async readBytes(name: string): Promise<Uint8Array> {
		const normalized = normalizeEntryName(name)
		const entry = this.#entries.get(normalized)
		if (!entry) {
			throw new ZipError(`ZIP entry not found: ${normalized}`)
		}

		if (entry.isDirectory) {
			return new Uint8Array(0)
		}

		// Bit 0 indicates traditional ZIP encryption, which is unsupported.
		if ((entry.generalPurposeFlags & 0x01) !== 0) {
			throw new ZipError(`Encrypted ZIP entry is not supported: ${entry.name}`)
		}

		const localOffset = entry.localHeaderOffset
		if (localOffset + 30 > this.#bytes.byteLength) {
			throw new ZipError(`Local file header is truncated for: ${entry.name}`)
		}
		if (this.#view.getUint32(localOffset, true) !== LOCAL_FILE_SIGNATURE) {
			throw new ZipError(`Invalid local file header signature for: ${entry.name}`)
		}

		const localNameLength = this.#view.getUint16(localOffset + 26, true)
		const localExtraLength = this.#view.getUint16(localOffset + 28, true)
		const dataStart = localOffset + 30 + localNameLength + localExtraLength
		const dataEnd = dataStart + entry.compressedSize

		if (dataEnd > this.#bytes.byteLength) {
			throw new ZipError(`Compressed data exceeds archive bounds for: ${entry.name}`)
		}

		const compressed = this.#bytes.subarray(dataStart, dataEnd)
		let output: Uint8Array

		if (entry.compressionMethod === ZipCompressionMethod.Stored) {
			output = compressed.slice()
		}
		else if (entry.compressionMethod === ZipCompressionMethod.Deflate) {
			output = await inflateRaw(compressed)
		}
		else {
			throw new ZipError(
				`Unsupported ZIP compression method ${entry.compressionMethod} for: ${entry.name}`,
			)
		}

		if (output.byteLength !== entry.uncompressedSize) {
			throw new ZipError(
				`Size mismatch for ${entry.name}: expected ${entry.uncompressedSize}, got ${output.byteLength}`,
			)
		}

		const actualCrc = computeCrc32(output)
		if (actualCrc !== entry.crc32) {
			throw new ZipError(
				`CRC-32 mismatch for ${entry.name}: expected ${entry.crc32.toString(16)}, got ${actualCrc.toString(16)}`,
			)
		}

		return output
	}

	/** Extracts an archive entry and decodes it as UTF-8 text (stripping any leading BOM). */
	public async readText(name: string): Promise<string> {
		const bytes = await this.readBytes(name)
		const text = utf8Decoder.decode(bytes)
		if (text.startsWith('\ufeff')) {
			return text.slice(1)
		}
		return text
	}
}
