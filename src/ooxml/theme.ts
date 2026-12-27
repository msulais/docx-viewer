import type { DocxTheme } from '../model/document.ts'
import { OpcRelationshipKind } from '../opc/relationships.ts'
import type { OpcPackage } from '../opc/package.ts'
import type { XmlElement } from '../opc/xml.ts'
import { attrByLocalName, childByLocalName, childrenByLocalName } from './xml-helpers.ts'

/** Standard Microsoft Office fallback theme used when a `.docx` has no `theme1.xml`. */
export const DEFAULT_DOCX_THEME: DocxTheme = {
	name: 'Office Default',
	majorFont: 'Calibri Light',
	minorFont: 'Calibri',
	colors: {
		dk1: '#000000',
		lt1: '#FFFFFF',
		dk2: '#44546A',
		lt2: '#E7E6E6',
		accent1: '#4472C4',
		accent2: '#ED7D31',
		accent3: '#A5A5A5',
		accent4: '#FFC000',
		accent5: '#5B9BD5',
		accent6: '#70AD47',
		hlink: '#0563C1',
		folHlink: '#954F72',
	},
}

function parseColorSlot(slotElement: XmlElement): string | undefined {
	const srgb = childByLocalName(slotElement, 'srgbClr')
	if (srgb) {
		const val = attrByLocalName(srgb, 'val')
		if (val && /^[0-9a-fA-F]{6}$/.test(val)) {
			return `#${val.toUpperCase()}`
		}
	}

	const sys = childByLocalName(slotElement, 'sysClr')
	if (sys) {
		const lastClr = attrByLocalName(sys, 'lastClr')
		if (lastClr && /^[0-9a-fA-F]{6}$/.test(lastClr)) {
			return `#${lastClr.toUpperCase()}`
		}
	}

	return undefined
}

/** Parses a DrawingML `a:theme` (`word/theme/theme1.xml`) XML root into a `DocxTheme`. */
export function parseThemeXml(root: XmlElement): DocxTheme {
	const name = attrByLocalName(root, 'name') ?? DEFAULT_DOCX_THEME.name
	const themeElements = childByLocalName(root, 'themeElements')
	if (!themeElements) {
		return { ...DEFAULT_DOCX_THEME, name }
	}

	const colors: Record<string, string> = { ...DEFAULT_DOCX_THEME.colors }
	const clrScheme = childByLocalName(themeElements, 'clrScheme')
	if (clrScheme) {
		for (const slot of childrenByLocalName(clrScheme)) {
			const resolved = parseColorSlot(slot)
			if (resolved) {
				colors[slot.localName] = resolved
			}
		}
	}

	let majorFont = DEFAULT_DOCX_THEME.majorFont
	let minorFont = DEFAULT_DOCX_THEME.minorFont
	const fontScheme = childByLocalName(themeElements, 'fontScheme')
	if (fontScheme) {
		const majorEl = childByLocalName(fontScheme, 'majorFont')
		const majorLatin = majorEl ? childByLocalName(majorEl, 'latin') : undefined
		const majorTypeface = majorLatin ? attrByLocalName(majorLatin, 'typeface') : undefined
		if (majorTypeface && majorTypeface.length > 0) {
			majorFont = majorTypeface
		}

		const minorEl = childByLocalName(fontScheme, 'minorFont')
		const minorLatin = minorEl ? childByLocalName(minorEl, 'latin') : undefined
		const minorTypeface = minorLatin ? attrByLocalName(minorLatin, 'typeface') : undefined
		if (minorTypeface && minorTypeface.length > 0) {
			minorFont = minorTypeface
		}
	}

	return { name, colors, majorFont, minorFont }
}

/** Loads the document theme via the `theme` relationship of `mainDocPath`, or returns defaults. */
export async function loadDocxTheme(pkg: OpcPackage, mainDocPath: string): Promise<DocxTheme> {
	const rels = await pkg.getRelationshipsByKind(mainDocPath, OpcRelationshipKind.Theme)
	const target = rels.find(r => r.resolvedTarget !== null)?.resolvedTarget
	if (!target || !pkg.hasPart(target)) {
		return DEFAULT_DOCX_THEME
	}

	try {
		const xml = await pkg.readPartXml(target)
		return parseThemeXml(xml)
	}
	catch {
		return DEFAULT_DOCX_THEME
	}
}
