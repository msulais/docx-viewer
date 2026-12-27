import { deflateRaw } from './inflate.ts'
import { computeCrc32, ZipCompressionMethod } from './reader.ts'
import type { ZipCompressionMethodValue } from './reader.ts'

const LOCAL_FILE_SIGNATURE = 0x04034b50
const CENTRAL_DIR_SIGNATURE = 0x02014b50
const EOCD_SIGNATURE = 0x06054b50
const UTF8_FLAG = 0x0800

const textEncoder = new TextEncoder()

/** Input entry accepted by `ZipWriter`. */
export interface ZipWriteEntry {
	readonly name: string
	readonly data: Uint8Array | string
	readonly compressionMethod?: ZipCompressionMethodValue
}

/** Optional metadata when finalizing a ZIP archive. */
export interface ZipWriteOptions {
	readonly comment?: string
}

function normalizeWriteName(name: string): string {
	return name.replaceAll('\\', '/').replace(/^\/+/, '')
}

/**
 * Zero-dependency ZIP archive writer using native `CompressionStream('deflate-raw')`.
 * Produces standard UTF-8 ZIP archives compatible with Microsoft Word and OPC tools.
 */
export class ZipWriter {
	readonly #entries: Map<string, ZipWriteEntry> = new Map()

	/** Adds or replaces an entry in the archive. */
	public set(
		name: string,
		data: Uint8Array | string,
		compressionMethod: ZipCompressionMethodValue = ZipCompressionMethod.Deflate,
	): this {
		const normalized = normalizeWriteName(name)
		this.#entries.set(normalized, { name: normalized, data, compressionMethod })
		return this
	}

	/** Removes an entry from the archive if present. */
	public delete(name: string): boolean {
		return this.#entries.delete(normalizeWriteName(name))
	}

	/** Serializes all added entries into a valid binary ZIP archive. */
	public async build(options: ZipWriteOptions = {}): Promise<Uint8Array> {
		const localChunks: Uint8Array[] = []
		const centralChunks: Uint8Array[] = []
		let localOffset = 0

		for (const entry of this.#entries.values()) {
			const nameBytes = textEncoder.encode(entry.name)
			const rawBytes =
				typeof entry.data === 'string' ? textEncoder.encode(entry.data) : entry.data
			const method = entry.compressionMethod ?? ZipCompressionMethod.Deflate
			const crc = computeCrc32(rawBytes)
			const compressed =
				method === ZipCompressionMethod.Deflate ? await deflateRaw(rawBytes) : rawBytes

			const localHeader = new Uint8Array(30 + nameBytes.byteLength)
			const localView = new DataView(localHeader.buffer)
			localView.setUint32(0, LOCAL_FILE_SIGNATURE, true)
			localView.setUint16(4, 20, true)
			localView.setUint16(6, UTF8_FLAG, true)
			localView.setUint16(8, method, true)
			localView.setUint32(14, crc, true)
			localView.setUint32(18, compressed.byteLength, true)
			localView.setUint32(22, rawBytes.byteLength, true)
			localView.setUint16(26, nameBytes.byteLength, true)
			localHeader.set(nameBytes, 30)
			localChunks.push(localHeader, compressed)

			const centralHeader = new Uint8Array(46 + nameBytes.byteLength)
			const centralView = new DataView(centralHeader.buffer)
			centralView.setUint32(0, CENTRAL_DIR_SIGNATURE, true)
			centralView.setUint16(4, 20, true)
			centralView.setUint16(6, 20, true)
			centralView.setUint16(8, UTF8_FLAG, true)
			centralView.setUint16(10, method, true)
			centralView.setUint32(16, crc, true)
			centralView.setUint32(20, compressed.byteLength, true)
			centralView.setUint32(24, rawBytes.byteLength, true)
			centralView.setUint16(28, nameBytes.byteLength, true)
			centralView.setUint32(42, localOffset, true)
			centralHeader.set(nameBytes, 46)
			centralChunks.push(centralHeader)

			localOffset += localHeader.byteLength + compressed.byteLength
		}

		const centralDirOffset = localOffset
		let centralDirSize = 0
		for (const chunk of centralChunks) {
			centralDirSize += chunk.byteLength
		}

		const commentBytes = options.comment ? textEncoder.encode(options.comment) : new Uint8Array(0)
		const eocd = new Uint8Array(22 + commentBytes.byteLength)
		const eocdView = new DataView(eocd.buffer)
		eocdView.setUint32(0, EOCD_SIGNATURE, true)
		eocdView.setUint16(8, this.#entries.size, true)
		eocdView.setUint16(10, this.#entries.size, true)
		eocdView.setUint32(12, centralDirSize, true)
		eocdView.setUint32(16, centralDirOffset, true)
		eocdView.setUint16(20, commentBytes.byteLength, true)
		eocd.set(commentBytes, 22)

		const totalSize = centralDirOffset + centralDirSize + eocd.byteLength
		const archive = new Uint8Array(totalSize)
		let offset = 0
		for (const chunk of localChunks) {
			archive.set(chunk, offset)
			offset += chunk.byteLength
		}
		for (const chunk of centralChunks) {
			archive.set(chunk, offset)
			offset += chunk.byteLength
		}
		archive.set(eocd, offset)

		return archive
	}
}
