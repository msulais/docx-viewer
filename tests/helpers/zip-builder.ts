import { computeCrc32, deflateRaw, ZipCompressionMethod } from '../../src/zip/index.ts'

const textEncoder = new TextEncoder()

/** Input specification for an entry in `buildTestZip`. */
export interface TestZipEntryInput {
	readonly name: string
	readonly data: string | Uint8Array
	readonly method?: 0 | 8
	/** When true, sets GP flag bit 3 and writes zeros in the Local File Header. */
	readonly useDataDescriptor?: boolean
}

/** Options for `buildTestZip`. */
export interface BuildTestZipOptions {
	readonly comment?: string
}

/** Builds a valid binary ZIP archive in memory for testing ZIP and OPC readers. */
export async function buildTestZip(
	entries: readonly TestZipEntryInput[],
	options: BuildTestZipOptions = {},
): Promise<Uint8Array> {
	const localChunks: Uint8Array[] = []
	const centralChunks: Uint8Array[] = []
	let localOffset = 0

	for (const item of entries) {
		const nameBytes = textEncoder.encode(item.name)
		const rawBytes = typeof item.data === 'string' ? textEncoder.encode(item.data) : item.data
		const method = item.method ?? ZipCompressionMethod.Deflate
		const crc = computeCrc32(rawBytes)
		const compressed =
			method === ZipCompressionMethod.Deflate ? await deflateRaw(rawBytes) : rawBytes

		// Bit 11 (0x0800) indicates UTF-8 filename encoding; bit 3 (0x0008) is data descriptor.
		const flags = 0x0800 | (item.useDataDescriptor ? 0x0008 : 0)

		const localHeader = new Uint8Array(30 + nameBytes.byteLength)
		const localView = new DataView(localHeader.buffer)
		localView.setUint32(0, 0x04034b50, true)
		localView.setUint16(4, 20, true)
		localView.setUint16(6, flags, true)
		localView.setUint16(8, method, true)
		localView.setUint32(14, item.useDataDescriptor ? 0 : crc, true)
		localView.setUint32(18, item.useDataDescriptor ? 0 : compressed.byteLength, true)
		localView.setUint32(22, item.useDataDescriptor ? 0 : rawBytes.byteLength, true)
		localView.setUint16(26, nameBytes.byteLength, true)
		localView.setUint16(28, 0, true)
		localHeader.set(nameBytes, 30)

		localChunks.push(localHeader, compressed)

		let descriptorSize = 0
		if (item.useDataDescriptor) {
			const descriptor = new Uint8Array(16)
			const descView = new DataView(descriptor.buffer)
			descView.setUint32(0, 0x08074b50, true)
			descView.setUint32(4, crc, true)
			descView.setUint32(8, compressed.byteLength, true)
			descView.setUint32(12, rawBytes.byteLength, true)
			localChunks.push(descriptor)
			descriptorSize = descriptor.byteLength
		}

		const centralHeader = new Uint8Array(46 + nameBytes.byteLength)
		const centralView = new DataView(centralHeader.buffer)
		centralView.setUint32(0, 0x02014b50, true)
		centralView.setUint16(4, 20, true)
		centralView.setUint16(6, 20, true)
		centralView.setUint16(8, flags, true)
		centralView.setUint16(10, method, true)
		centralView.setUint32(16, crc, true)
		centralView.setUint32(20, compressed.byteLength, true)
		centralView.setUint32(24, rawBytes.byteLength, true)
		centralView.setUint16(28, nameBytes.byteLength, true)
		centralView.setUint16(30, 0, true)
		centralView.setUint16(32, 0, true)
		centralView.setUint32(42, localOffset, true)
		centralHeader.set(nameBytes, 46)
		centralChunks.push(centralHeader)

		localOffset += localHeader.byteLength + compressed.byteLength + descriptorSize
	}

	const centralDirOffset = localOffset
	let centralDirSize = 0
	for (const chunk of centralChunks) {
		centralDirSize += chunk.byteLength
	}

	const commentBytes = options.comment ? textEncoder.encode(options.comment) : new Uint8Array(0)
	const eocd = new Uint8Array(22 + commentBytes.byteLength)
	const eocdView = new DataView(eocd.buffer)
	eocdView.setUint32(0, 0x06054b50, true)
	eocdView.setUint16(8, entries.length, true)
	eocdView.setUint16(10, entries.length, true)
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
