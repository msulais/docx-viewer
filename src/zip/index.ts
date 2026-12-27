/**
 * Zero-dependency ZIP archive reader and writer built on native Web Streams
 * (`DecompressionStream` / `CompressionStream` `'deflate-raw'`) with CRC-32 verification.
 *
 * @example
 * ```ts
 * import { ZipArchive, ZipWriter } from '@biru/docx-viewer/zip'
 *
 * const archive = ZipArchive.from(zipBytes)
 * const text = await archive.readText('word/document.xml')
 * ```
 *
 * @module
 */

export { deflateRaw, inflateRaw } from './inflate.ts'
export {
	computeCrc32,
	ZipArchive,
	ZipCompressionMethod,
	ZipError,
} from './reader.ts'
export type { ZipCompressionMethodValue, ZipEntry } from './reader.ts'
export { ZipWriter } from './writer.ts'
export type { ZipWriteEntry, ZipWriteOptions } from './writer.ts'
