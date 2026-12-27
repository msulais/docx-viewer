/**
 * Open Packaging Conventions (ECMA-376 Part 2) reader and namespace-aware XML parser
 * for inspecting `.docx` and other OOXML packages, `[Content_Types].xml`, and `.rels`
 * relationship graphs.
 *
 * @example
 * ```ts
 * import { OpcPackage } from '@biru/docx-viewer/opc'
 *
 * const pkg = await OpcPackage.from(docxBuffer)
 * const mainPath = await pkg.getMainDocumentPartPath()
 * const xml = await pkg.readXml(mainPath)
 * ```
 *
 * @module
 */

export { OpcError, OpcPackage, parseContentTypes } from './package.ts'
export type { OpcContentTypes, OpcPartInfo } from './package.ts'
export {
	getRelationshipsPartPath,
	matchesRelationshipKind,
	normalizePartPath,
	OpcRelationshipKind,
	OpcTargetMode,
	parseRelationships,
	resolveOpcTarget,
} from './relationships.ts'
export type {
	OpcRelationship,
	OpcRelationshipKindValue,
	OpcTargetModeValue,
} from './relationships.ts'
export {
	decodeXmlEntities,
	findChildElement,
	getAttribute,
	getChildElements,
	getTextContent,
	parseXml,
	XmlError,
} from './xml.ts'
export type {
	XmlAttribute,
	XmlElement,
	XmlNamespaceDeclaration,
	XmlNode,
	XmlTextNode,
} from './xml.ts'
