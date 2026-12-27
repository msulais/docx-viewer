import type { EmbeddedFontAsset } from '../model/document.ts'
import type { OpcPackage } from '../opc/package.ts'
import { OpcRelationshipKind } from '../opc/relationships.ts'
import type { OpcRelationship } from '../opc/relationships.ts'
import { attrByLocalName, childByLocalName, childrenByLocalName } from './xml-helpers.ts'

const EMBED_SLOTS: readonly {
	readonly tag: string
	readonly weight: '400' | '700'
	readonly style: 'normal' | 'italic'
}[] = [
	{ tag: 'embedRegular', weight: '400', style: 'normal' },
	{ tag: 'embedBold', weight: '700', style: 'normal' },
	{ tag: 'embedItalic', weight: '400', style: 'italic' },
	{ tag: 'embedBoldItalic', weight: '700', style: 'italic' },
]

/**
 * De-obfuscates an ECMA-376 Part 2 §14.2.1 ODTTF embedded font binary using its
 * `w:fontKey` GUID (`{XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX}`).
 * XORs the first 32 bytes of the font with the 16 GUID bytes in reversed order (repeated twice).
 */
export function deobfuscateOdttf(bytes: Uint8Array, fontKeyGuid: string): Uint8Array {
	const hex = fontKeyGuid.replace(/[^0-9a-fA-F]/g, '')
	if (hex.length !== 32 || bytes.byteLength < 32) {
		return bytes.slice()
	}

	const key = new Uint8Array(16)
	for (let i = 0; i < 16; i++) {
		// Reversed byte order per ECMA-376 Part 2 §14.2.1
		const pairIndex = (15 - i) * 2
		key[i] = Number.parseInt(hex.slice(pairIndex, pairIndex + 2), 16)
	}

	const output = bytes.slice()
	for (let i = 0; i < 32; i++) {
		output[i] = output[i]! ^ key[i % 16]!
	}
	return output
}

/**
 * Loads embedded fonts referenced in `word/fontTable.xml` (`w:embedRegular`, `w:embedBold`, etc.),
 * automatically de-obfuscating ODTTF parts via `w:fontKey`.
 */
export async function loadEmbeddedFonts(
	pkg: OpcPackage,
	mainDocPath: string,
): Promise<EmbeddedFontAsset[]> {
	const rels = await pkg.getRelationshipsByKind(mainDocPath, OpcRelationshipKind.FontTable)
	const fontTablePath = rels.find(r => r.resolvedTarget !== null)?.resolvedTarget
	if (!fontTablePath || !pkg.hasPart(fontTablePath)) {
		return []
	}

	try {
		const [fontTableXml, fontRels] = await Promise.all([
			pkg.readPartXml(fontTablePath),
			pkg.getRelationships(fontTablePath),
		])
		const relsById = new Map<string, OpcRelationship>()
		for (const rel of fontRels) {
			relsById.set(rel.id, rel)
		}

		const tasks: Promise<EmbeddedFontAsset | null>[] = []

		for (const fontEl of childrenByLocalName(fontTableXml, 'font')) {
			const family = attrByLocalName(fontEl, 'name')
			if (!family) {
				continue
			}

			for (const slot of EMBED_SLOTS) {
				const embedEl = childByLocalName(fontEl, slot.tag)
				if (!embedEl) {
					continue
				}
				const relId = attrByLocalName(embedEl, 'id')
				const rel = relId ? relsById.get(relId) : undefined
				if (!rel || !rel.resolvedTarget || !pkg.hasPart(rel.resolvedTarget)) {
					continue
				}

				const targetPath = rel.resolvedTarget
				const fontKey = attrByLocalName(embedEl, 'fontKey')
				const isObfuscated =
					fontKey !== undefined ||
					targetPath.toLowerCase().endsWith('.odttf') ||
					(pkg.getContentType(targetPath)?.toLowerCase().includes('obfuscated') ?? false)

				tasks.push(
					pkg
						.readPartBytes(targetPath)
						.then(raw => ({
							family,
							weight: slot.weight,
							style: slot.style,
							partPath: targetPath,
							bytes: isObfuscated && fontKey ? deobfuscateOdttf(raw, fontKey) : raw,
						}))
						.catch(() => null),
				)
			}
		}

		const resolved = await Promise.all(tasks)
		return resolved.filter((item): item is EmbeddedFontAsset => item !== null)
	}
	catch {
		return []
	}
}
