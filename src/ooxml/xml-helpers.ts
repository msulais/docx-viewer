import type { DocxTheme } from '../model/document.ts'
import type { XmlElement } from '../opc/xml.ts'

/** Canonical OOXML namespace URI sets covering both Transitional and Strict specs. */
export const OoxmlNamespaces = {
	WordprocessingML: [
		'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
		'http://purl.oclc.org/ooxml/wordprocessingml/main',
	],
	Relationships: [
		'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
		'http://purl.oclc.org/ooxml/officeDocument/relationships',
	],
	DrawingML: [
		'http://schemas.openxmlformats.org/drawingml/2006/main',
		'http://purl.oclc.org/ooxml/drawingml/main',
	],
} as const

/** WordprocessingML `ST_HighlightColor` named values mapped to CSS hex colors. */
export const HIGHLIGHT_COLORS: Readonly<Record<string, string | null>> = {
	black: '#000000',
	blue: '#0000FF',
	cyan: '#00FFFF',
	green: '#00FF00',
	magenta: '#FF00FF',
	red: '#FF0000',
	yellow: '#FFFF00',
	white: '#FFFFFF',
	darkBlue: '#00008B',
	darkCyan: '#008B8B',
	darkGreen: '#006400',
	darkMagenta: '#8B008B',
	darkRed: '#8B0000',
	darkYellow: '#808000',
	darkGray: '#A9A9A9',
	lightGray: '#D3D3D3',
	none: null,
}

const THEME_COLOR_ALIASES: Readonly<Record<string, string>> = {
	dark1: 'dk1',
	light1: 'lt1',
	dark2: 'dk2',
	light2: 'lt2',
	text1: 'dk1',
	background1: 'lt1',
	text2: 'dk2',
	background2: 'lt2',
	hyperlink: 'hlink',
	followedHyperlink: 'folHlink',
}

const HEX_6_RE = /^[0-9a-fA-F]{6}$/

/** Finds the first direct child element matching `localName`. */
export function childByLocalName(
	parent: XmlElement,
	localName: string,
): XmlElement | undefined {
	for (const child of parent.children) {
		if (child.kind === 'element' && child.localName === localName) {
			return child
		}
	}
	return undefined
}

/** Returns all direct child elements, optionally filtered by `localName`. */
export function childrenByLocalName(parent: XmlElement, localName?: string): XmlElement[] {
	const result: XmlElement[] = []
	for (const child of parent.children) {
		if (child.kind === 'element') {
			if (localName === undefined || child.localName === localName) {
				result.push(child)
			}
		}
	}
	return result
}

/** Reads the first attribute matching `localName` regardless of Transitional/Strict prefix. */
export function attrByLocalName(element: XmlElement, localName: string): string | undefined {
	for (const attr of element.attributes) {
		if (attr.localName === localName) {
			return attr.value
		}
	}
	return undefined
}

/** Reads the first present attribute among a list of `localNames` (e.g. Transitional/Strict aliases). */
export function attrByAnyLocalName(
	element: XmlElement,
	localNames: readonly string[],
): string | undefined {
	for (const name of localNames) {
		const val = attrByLocalName(element, name)
		if (val !== undefined) {
			return val
		}
	}
	return undefined
}

/**
 * Parses an OOXML `CT_OnOff` toggle element (e.g. `<w:b/>`, `<w:b w:val="0"/>`).
 * Per ECMA-376 §17.17.4, a missing `w:val` attribute evaluates to `true`.
 */
export function parseOnOffElement(element: XmlElement | undefined): boolean | undefined {
	if (!element) {
		return undefined
	}
	return parseOnOffValue(attrByLocalName(element, 'val'), true)
}

/** Parses an OOXML `ST_OnOff` attribute string (`"1"`, `"true"`, `"on"`, `"0"`, `"false"`, `"off"`). */
export function parseOnOffValue(raw: string | undefined, defaultIfMissing = false): boolean {
	if (raw === undefined) {
		return defaultIfMissing
	}
	const lower = raw.trim().toLowerCase()
	if (lower === '0' || lower === 'false' || lower === 'off' || lower === 'none') {
		return false
	}
	if (lower === '1' || lower === 'true' || lower === 'on') {
		return true
	}
	return defaultIfMissing
}

function clampByte(n: number): number {
	return Math.max(0, Math.min(255, Math.round(n)))
}

function toHexByte(n: number): string {
	return clampByte(n).toString(16).padStart(2, '0').toUpperCase()
}

/**
 * Applies WordprocessingML `themeTint` (blend toward white) or `themeShade` (blend toward black)
 * hex factors (`00`–`FF`) to a `#RRGGBB` base color per ECMA-376 §17.3.2.6.
 */
export function applyThemeTintShade(
	baseHex: string,
	themeTint?: string,
	themeShade?: string,
): string {
	const clean = baseHex.replace(/^#/, '')
	if (!HEX_6_RE.test(clean)) {
		return baseHex
	}

	let r = Number.parseInt(clean.slice(0, 2), 16)
	let g = Number.parseInt(clean.slice(2, 4), 16)
	let b = Number.parseInt(clean.slice(4, 6), 16)

	if (themeTint) {
		const factor = Number.parseInt(themeTint, 16) / 255
		if (Number.isFinite(factor)) {
			r = r * factor + 255 * (1 - factor)
			g = g * factor + 255 * (1 - factor)
			b = b * factor + 255 * (1 - factor)
		}
	}

	if (themeShade) {
		const factor = Number.parseInt(themeShade, 16) / 255
		if (Number.isFinite(factor)) {
			r = r * factor
			g = g * factor
			b = b * factor
		}
	}

	return `#${toHexByte(r)}${toHexByte(g)}${toHexByte(b)}`
}

/** Resolves a WordprocessingML color element (`w:color`, `w:shd`, border) to `#RRGGBB` or `null`. */
export function resolveOoxmlColor(
	val: string | undefined,
	themeColor: string | undefined,
	themeTint: string | undefined,
	themeShade: string | undefined,
	theme: DocxTheme,
): string | null | undefined {
	if (themeColor) {
		const key = THEME_COLOR_ALIASES[themeColor] ?? themeColor
		const base = theme.colors[key]
		if (base) {
			return applyThemeTintShade(base, themeTint, themeShade)
		}
	}

	if (val === undefined) {
		return undefined
	}

	const trimmed = val.trim()
	const lower = trimmed.toLowerCase()
	if (lower === 'auto' || lower === 'none' || lower === 'clear' || trimmed.length === 0) {
		return null
	}

	const withoutHash = trimmed.replace(/^#/, '')
	if (HEX_6_RE.test(withoutHash)) {
		return `#${withoutHash.toUpperCase()}`
	}

	return undefined
}
