import { getAttribute, getChildElements, parseXml } from './xml.ts'

const TRANSITIONAL_REL_BASE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
const STRICT_REL_BASE = 'http://purl.oclc.org/ooxml/officeDocument/relationships/'

/** OPC relationship target modes defined in ECMA-376 Part 2 (opc-relationships.xsd). */
export const OpcTargetMode = {
	Internal: 'Internal',
	External: 'External',
} as const

/** Type of OPC relationship target mode values. */
export type OpcTargetModeValue = (typeof OpcTargetMode)[keyof typeof OpcTargetMode]

/**
 * Canonical short names for common WordprocessingML & OPC relationship types.
 * Use `matchesRelationshipType` to match both Transitional and Strict OOXML URIs.
 */
export const OpcRelationshipKind = {
	OfficeDocument: 'officeDocument',
	Styles: 'styles',
	Numbering: 'numbering',
	Settings: 'settings',
	Theme: 'theme',
	FontTable: 'fontTable',
	Header: 'header',
	Footer: 'footer',
	Footnotes: 'footnotes',
	Endnotes: 'endnotes',
	Comments: 'comments',
	Image: 'image',
	Hyperlink: 'hyperlink',
	CoreProperties: 'core-properties',
	ExtendedProperties: 'extended-properties',
} as const

/** Type of canonical OPC relationship kind identifiers. */
export type OpcRelationshipKindValue =
	(typeof OpcRelationshipKind)[keyof typeof OpcRelationshipKind]

/** A single parsed `<Relationship>` entry from an OPC `.rels` part. */
export interface OpcRelationship {
	readonly id: string
	readonly type: string
	readonly target: string
	readonly targetMode: OpcTargetModeValue
	/** Normalized package part path for internal targets, or `null` for external targets. */
	readonly resolvedTarget: string | null
}

/** Normalizes an OPC part path to forward slashes without a leading slash. */
export function normalizePartPath(partPath: string): string {
	const cleaned = partPath.replaceAll('\\', '/').replace(/^\/+/, '')
	if (cleaned.length === 0) {
		return ''
	}

	const segments: string[] = []
	for (const segment of cleaned.split('/')) {
		if (segment === '' || segment === '.') {
			continue
		}
		if (segment === '..') {
			segments.pop()
		}
		else {
			segments.push(segment)
		}
	}
	return segments.join('/')
}

/**
 * Computes the `.rels` part path for a given source part per ECMA-376 Part 2 §9.3.
 * Pass `""` or `"/"` for package-level relationships (`_rels/.rels`).
 */
export function getRelationshipsPartPath(sourcePartPath: string): string {
	const normalized = normalizePartPath(sourcePartPath)
	if (normalized.length === 0) {
		return '_rels/.rels'
	}

	const lastSlash = normalized.lastIndexOf('/')
	if (lastSlash === -1) {
		return `_rels/${normalized}.rels`
	}

	const dir = normalized.slice(0, lastSlash)
	const fileName = normalized.slice(lastSlash + 1)
	return `${dir}/_rels/${fileName}.rels`
}

/**
 * Resolves an internal OPC relationship `Target` URI relative to `sourcePartPath`
 * into a normalized package part path.
 */
export function resolveOpcTarget(sourcePartPath: string, target: string): string {
	const hashIndex = target.indexOf('#')
	const withoutFragment = hashIndex === -1 ? target : target.slice(0, hashIndex)

	let decoded: string
	try {
		decoded = decodeURIComponent(withoutFragment)
	}
	catch {
		decoded = withoutFragment
	}

	if (decoded.startsWith('/')) {
		return normalizePartPath(decoded)
	}

	const normalizedSource = normalizePartPath(sourcePartPath)
	const lastSlash = normalizedSource.lastIndexOf('/')
	const baseDir = lastSlash === -1 ? '' : normalizedSource.slice(0, lastSlash + 1)
	return normalizePartPath(`${baseDir}${decoded}`)
}

/**
 * Checks whether a relationship `Type` URI matches a canonical `OpcRelationshipKind`
 * across Transitional, Strict, and package metadata relationship namespaces.
 */
export function matchesRelationshipKind(
	relationshipType: string,
	kind: OpcRelationshipKindValue,
): boolean {
	if (
		relationshipType === `${TRANSITIONAL_REL_BASE}${kind}` ||
		relationshipType === `${STRICT_REL_BASE}${kind}`
	) {
		return true
	}

	if (kind === OpcRelationshipKind.CoreProperties) {
		return (
			relationshipType ===
				'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties' ||
			relationshipType ===
				'http://purl.oclc.org/ooxml/officeDocument/relationships/metadata/core-properties'
		)
	}

	return relationshipType.endsWith(`/${kind}`)
}

/** Parses an OPC `.rels` XML string into resolved `OpcRelationship` records. */
export function parseRelationships(xml: string, sourcePartPath: string): OpcRelationship[] {
	const root = parseXml(xml)
	const relationships: OpcRelationship[] = []

	for (const element of getChildElements(root, 'Relationship')) {
		const id = getAttribute(element, 'Id')
		const type = getAttribute(element, 'Type')
		const target = getAttribute(element, 'Target')
		if (!id || !type || target === undefined) {
			continue
		}

		const rawMode = getAttribute(element, 'TargetMode')
		const targetMode: OpcTargetModeValue =
			rawMode === OpcTargetMode.External ? OpcTargetMode.External : OpcTargetMode.Internal

		const resolvedTarget =
			targetMode === OpcTargetMode.Internal
				? resolveOpcTarget(sourcePartPath, target)
				: null

		relationships.push({
			id,
			type,
			target,
			targetMode,
			resolvedTarget,
		})
	}

	return relationships
}
