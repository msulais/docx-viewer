import { ZipArchive } from '../zip/reader.ts'
import type { ZipEntry } from '../zip/reader.ts'
import {
	getRelationshipsPartPath,
	matchesRelationshipKind,
	normalizePartPath,
	OpcRelationshipKind,
	parseRelationships,
} from './relationships.ts'
import type { OpcRelationship, OpcRelationshipKindValue } from './relationships.ts'
import { getAttribute, getChildElements, parseXml } from './xml.ts'
import type { XmlElement } from './xml.ts'

const CONTENT_TYPES_PATH = '[Content_Types].xml'

/** Parsed `[Content_Types].xml` rules mapping extensions and part paths to MIME types. */
export interface OpcContentTypes {
	/** Default content types keyed by lowercase file extension (without leading dot). */
	readonly defaults: ReadonlyMap<string, string>
	/** Per-part override content types keyed by lowercase normalized part path. */
	readonly overrides: ReadonlyMap<string, string>
}

/** Summary metadata for a single part inside an OPC package. */
export interface OpcPartInfo {
	readonly path: string
	readonly contentType: string | undefined
	readonly compressionMethod: number
	readonly compressedSize: number
	readonly uncompressedSize: number
}

/** Error thrown when an OPC package is missing required structure or parts. */
export class OpcError extends Error {
	constructor(message: string) {
		super(message)
		this.name = 'OpcError'
	}
}

/** Parses `[Content_Types].xml` according to ECMA-376 Part 2 §10.1.2.2. */
export function parseContentTypes(xml: string): OpcContentTypes {
	const root = parseXml(xml)
	const defaults = new Map<string, string>()
	const overrides = new Map<string, string>()

	for (const child of getChildElements(root)) {
		if (child.localName === 'Default') {
			const ext = getAttribute(child, 'Extension')
			const contentType = getAttribute(child, 'ContentType')
			if (ext && contentType) {
				defaults.set(ext.toLowerCase(), contentType)
			}
		}
		else if (child.localName === 'Override') {
			const partName = getAttribute(child, 'PartName')
			const contentType = getAttribute(child, 'ContentType')
			if (partName && contentType) {
				overrides.set(normalizePartPath(partName).toLowerCase(), contentType)
			}
		}
	}

	return { defaults, overrides }
}

/**
 * Open Packaging Conventions (ECMA-376 Part 2) container reader over a `ZipArchive`.
 * Provides case-insensitive part lookup, content-type resolution, and `.rels` traversal.
 */
export class OpcPackage {
	readonly #archive: ZipArchive
	readonly #caseIndex: Map<string, string>
	readonly #contentTypes: OpcContentTypes
	readonly #relsCache: Map<string, readonly OpcRelationship[]>

	private constructor(
		archive: ZipArchive,
		caseIndex: Map<string, string>,
		contentTypes: OpcContentTypes,
	) {
		this.#archive = archive
		this.#caseIndex = caseIndex
		this.#contentTypes = contentTypes
		this.#relsCache = new Map()
	}

	/** Opens an OPC package directly from a `.docx` `ArrayBuffer` or `Uint8Array`. */
	public static async from(input: ArrayBuffer | Uint8Array): Promise<OpcPackage> {
		const archive = ZipArchive.from(input)
		return OpcPackage.fromZip(archive)
	}

	/** Wraps an already-parsed `ZipArchive` as an OPC package. */
	public static async fromZip(archive: ZipArchive): Promise<OpcPackage> {
		const caseIndex = new Map<string, string>()
		for (const entry of archive.list()) {
			if (!entry.isDirectory) {
				caseIndex.set(entry.name.toLowerCase(), entry.name)
			}
		}

		const contentTypesEntry = caseIndex.get(CONTENT_TYPES_PATH.toLowerCase())
		if (!contentTypesEntry) {
			throw new OpcError('Missing required [Content_Types].xml in OPC package')
		}

		const contentTypesXml = await archive.readText(contentTypesEntry)
		const contentTypes = parseContentTypes(contentTypesXml)
		return new OpcPackage(archive, caseIndex, contentTypes)
	}

	/** Underlying `ZipArchive` instance. */
	public get archive(): ZipArchive {
		return this.#archive
	}

	/** Parsed `[Content_Types].xml` mappings. */
	public get contentTypes(): OpcContentTypes {
		return this.#contentTypes
	}

	private resolveEntryName(partPath: string): string | undefined {
		const normalized = normalizePartPath(partPath)
		return this.#caseIndex.get(normalized.toLowerCase())
	}

	/** Resolves the MIME content type for a part path (Override takes precedence over Default). */
	public getContentType(partPath: string): string | undefined {
		const normalized = normalizePartPath(partPath).toLowerCase()
		const override = this.#contentTypes.overrides.get(normalized)
		if (override !== undefined) {
			return override
		}

		const lastDot = normalized.lastIndexOf('.')
		const lastSlash = normalized.lastIndexOf('/')
		if (lastDot > lastSlash && lastDot < normalized.length - 1) {
			const ext = normalized.slice(lastDot + 1)
			return this.#contentTypes.defaults.get(ext)
		}

		return undefined
	}

	/** Lists all non-directory parts in the package with their resolved content types. */
	public listParts(): OpcPartInfo[] {
		const parts: OpcPartInfo[] = []
		for (const entry of this.#archive.list()) {
			if (entry.isDirectory) {
				continue
			}
			parts.push(this.toPartInfo(entry))
		}
		return parts
	}

	private toPartInfo(entry: ZipEntry): OpcPartInfo {
		return {
			path: entry.name,
			contentType: this.getContentType(entry.name),
			compressionMethod: entry.compressionMethod,
			compressedSize: entry.compressedSize,
			uncompressedSize: entry.uncompressedSize,
		}
	}

	/** Checks whether a part exists in the package (ASCII case-insensitive per OPC spec). */
	public hasPart(partPath: string): boolean {
		return this.resolveEntryName(partPath) !== undefined
	}

	/** Extracts raw bytes for a package part. */
	public async readPartBytes(partPath: string): Promise<Uint8Array> {
		const entryName = this.resolveEntryName(partPath)
		if (!entryName) {
			throw new OpcError(`OPC part not found: ${partPath}`)
		}
		return this.#archive.readBytes(entryName)
	}

	/** Extracts UTF-8 text for a package part. */
	public async readPartText(partPath: string): Promise<string> {
		const entryName = this.resolveEntryName(partPath)
		if (!entryName) {
			throw new OpcError(`OPC part not found: ${partPath}`)
		}
		return this.#archive.readText(entryName)
	}

	/** Extracts and parses an XML part into an `XmlElement` tree. */
	public async readPartXml(partPath: string): Promise<XmlElement> {
		const xml = await this.readPartText(partPath)
		return parseXml(xml)
	}

	/**
	 * Loads and caches all relationships associated with `sourcePartPath`.
	 * Pass `""` (default) for package-level relationships (`_rels/.rels`).
	 */
	public async getRelationships(sourcePartPath = ''): Promise<readonly OpcRelationship[]> {
		const normalizedSource = normalizePartPath(sourcePartPath)
		const cacheKey = normalizedSource.toLowerCase()
		const cached = this.#relsCache.get(cacheKey)
		if (cached !== undefined) {
			return cached
		}

		const relsPath = getRelationshipsPartPath(normalizedSource)
		if (!this.hasPart(relsPath)) {
			this.#relsCache.set(cacheKey, [])
			return []
		}

		const relsXml = await this.readPartText(relsPath)
		const parsed = parseRelationships(relsXml, normalizedSource)
		this.#relsCache.set(cacheKey, parsed)
		return parsed
	}

	/** Looks up a single relationship by its `Id` attribute on `sourcePartPath`. */
	public async getRelationshipById(
		sourcePartPath: string,
		id: string,
	): Promise<OpcRelationship | undefined> {
		const rels = await this.getRelationships(sourcePartPath)
		return rels.find(rel => rel.id === id)
	}

	/** Finds all relationships on `sourcePartPath` matching a canonical `OpcRelationshipKind`. */
	public async getRelationshipsByKind(
		sourcePartPath: string,
		kind: OpcRelationshipKindValue,
	): Promise<OpcRelationship[]> {
		const rels = await this.getRelationships(sourcePartPath)
		return rels.filter(rel => matchesRelationshipKind(rel.type, kind))
	}

	/**
	 * Resolves the main WordprocessingML document part path (typically `word/document.xml`)
	 * via the package-level `officeDocument` relationship.
	 */
	public async getMainDocumentPartPath(): Promise<string> {
		const matches = await this.getRelationshipsByKind('', OpcRelationshipKind.OfficeDocument)
		const internal = matches.find(rel => rel.resolvedTarget !== null)
		if (!internal || !internal.resolvedTarget) {
			throw new OpcError('Main officeDocument relationship not found in _rels/.rels')
		}
		if (!this.hasPart(internal.resolvedTarget)) {
			throw new OpcError(`Main document part does not exist: ${internal.resolvedTarget}`)
		}
		return internal.resolvedTarget
	}
}
