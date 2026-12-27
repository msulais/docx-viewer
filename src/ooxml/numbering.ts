import { ListLevelSuffix } from '../model/document.ts'
import type {
	DocxTheme,
	ListLevelSuffixValue,
	ResolvedListMarker,
} from '../model/document.ts'
import { TextAlign } from '../model/style.ts'
import type { ResolvedRunStyle, TextAlignValue } from '../model/style.ts'
import type { OpcPackage } from '../opc/package.ts'
import { OpcRelationshipKind } from '../opc/relationships.ts'
import type { XmlElement } from '../opc/xml.ts'
import { parseHalfPointsToPt, parseIntAttr, parseTwipsToPt } from './units.ts'
import {
	attrByAnyLocalName,
	attrByLocalName,
	childByLocalName,
	childrenByLocalName,
	parseOnOffElement,
	resolveOoxmlColor,
} from './xml-helpers.ts'

/** Optional paragraph indentation inherited from a numbering level's `<w:pPr><w:ind>`. */
export interface NumberingLevelIndent {
	readonly leftPt?: number
	readonly rightPt?: number
	readonly firstLinePt?: number
}

interface NumberingLevelRunPatch {
	readonly fontFamily?: string
	readonly fontSizePt?: number
	readonly bold?: boolean
	readonly italic?: boolean
	readonly color?: string | null
}

interface NumberingLevelDef {
	readonly ilvl: number
	readonly start: number
	readonly numFmt: string
	readonly lvlText: string
	readonly suffix: ListLevelSuffixValue
	readonly align: TextAlignValue
	readonly lvlRestart: number | null
	readonly isLgl: boolean
	readonly indent: NumberingLevelIndent
	readonly runPatch: NumberingLevelRunPatch
}

interface AbstractNumDef {
	readonly abstractNumId: number
	readonly levels: ReadonlyMap<number, NumberingLevelDef>
}

interface NumInstanceDef {
	readonly numId: number
	readonly abstractNumId: number
	readonly startOverrides: ReadonlyMap<number, number>
	readonly levelOverrides: ReadonlyMap<number, NumberingLevelDef>
}

/** Result returned when advancing a numbering counter for a list paragraph. */
export interface ResolvedNumberingEntry {
	readonly marker: ResolvedListMarker
	readonly indent: NumberingLevelIndent
}

// Common private-use Symbol / Wingdings / Courier bullet glyphs mapped to standard Unicode.
const SYMBOL_BULLET_MAP: Readonly<Record<string, string>> = {
	'\uf0b7': '•',
	'\uf0a7': '▪',
	'\uf0d8': '❖',
	'\uf0fc': '✓',
	'\uf076': '❖',
	'\uf0a8': '▪',
	'\uf06e': '▪',
	'\uf071': '❑',
	'\uf0e0': '➤',
	o: '◦',
}

const SYMBOL_FONTS = new Set(['symbol', 'wingdings', 'wingdings 2', 'wingdings 3', 'webdings'])

/** Formats an integer (`1+`) as uppercase or lowercase Roman numerals. */
export function formatRoman(num: number, upper: boolean): string {
	if (num <= 0) {
		return String(num)
	}
	const pairs: readonly [number, string][] = [
		[1000, 'M'],
		[900, 'CM'],
		[500, 'D'],
		[400, 'CD'],
		[100, 'C'],
		[90, 'XC'],
		[50, 'L'],
		[40, 'XL'],
		[10, 'X'],
		[9, 'IX'],
		[5, 'V'],
		[4, 'IV'],
		[1, 'I'],
	]
	let remaining = num
	let out = ''
	for (const [value, symbol] of pairs) {
		while (remaining >= value) {
			out += symbol
			remaining -= value
		}
	}
	return upper ? out : out.toLowerCase()
}

/** Formats an integer (`1+`) as Word-style alphabetic list labels (`a..z`, `aa`, `bb`, ...). */
export function formatLetter(num: number, upper: boolean): string {
	if (num <= 0) {
		return String(num)
	}
	const zeroBased = num - 1
	const letter = String.fromCharCode((upper ? 65 : 97) + (zeroBased % 26))
	const repeat = Math.floor(zeroBased / 26) + 1
	return letter.repeat(repeat)
}

/** Formats a single list level counter value according to WordprocessingML `ST_NumberFormat`. */
export function formatListNumber(value: number, numFmt: string): string {
	const fmt = numFmt.toLowerCase()
	if (fmt === 'none') {
		return ''
	}
	if (fmt === 'decimalzero') {
		return value < 10 ? `0${value}` : String(value)
	}
	if (fmt === 'lowerletter') {
		return formatLetter(value, false)
	}
	if (fmt === 'upperletter') {
		return formatLetter(value, true)
	}
	if (fmt === 'lowerroman') {
		return formatRoman(value, false)
	}
	if (fmt === 'upperroman') {
		return formatRoman(value, true)
	}
	return String(value)
}

function normalizeBulletGlyph(raw: string, fontFamily: string | undefined): string {
	const mapped = SYMBOL_BULLET_MAP[raw]
	if (mapped) {
		return mapped
	}
	if (fontFamily && SYMBOL_FONTS.has(fontFamily.toLowerCase())) {
		return '•'
	}
	if (raw.length === 0) {
		return '•'
	}
	return raw
}

function mapSuffix(raw: string | undefined): ListLevelSuffixValue {
	const lower = raw?.toLowerCase()
	if (lower === 'space') {
		return ListLevelSuffix.Space
	}
	if (lower === 'nothing') {
		return ListLevelSuffix.Nothing
	}
	return ListLevelSuffix.Tab
}

function mapLevelAlign(raw: string | undefined): TextAlignValue {
	const lower = raw?.toLowerCase()
	if (lower === 'center') {
		return TextAlign.Center
	}
	if (lower === 'right' || lower === 'end') {
		return TextAlign.Right
	}
	return TextAlign.Left
}

function parseLevelDef(lvlEl: XmlElement, theme: DocxTheme): NumberingLevelDef {
	const ilvl = parseIntAttr(attrByLocalName(lvlEl, 'ilvl')) ?? 0
	const startEl = childByLocalName(lvlEl, 'start')
	const start = (startEl ? parseIntAttr(attrByLocalName(startEl, 'val')) : undefined) ?? 1

	const numFmtEl = childByLocalName(lvlEl, 'numFmt')
	const numFmt = (numFmtEl ? attrByLocalName(numFmtEl, 'val') : undefined) ?? 'decimal'

	const lvlTextEl = childByLocalName(lvlEl, 'lvlText')
	const isNullText = lvlTextEl ? parseOnOffElement(lvlTextEl) === false : false
	const lvlText = isNullText ? '' : ((lvlTextEl ? attrByLocalName(lvlTextEl, 'val') : undefined) ?? '')

	const suffEl = childByLocalName(lvlEl, 'suff')
	const suffix = mapSuffix(suffEl ? attrByLocalName(suffEl, 'val') : undefined)

	const jcEl = childByLocalName(lvlEl, 'lvlJc')
	const align = mapLevelAlign(jcEl ? attrByLocalName(jcEl, 'val') : undefined)

	const restartEl = childByLocalName(lvlEl, 'lvlRestart')
	const lvlRestart = restartEl ? (parseIntAttr(attrByLocalName(restartEl, 'val')) ?? null) : null
	const isLgl = parseOnOffElement(childByLocalName(lvlEl, 'isLgl')) ?? false

	let indent: NumberingLevelIndent = {}
	const pPrEl = childByLocalName(lvlEl, 'pPr')
	const indEl = pPrEl ? childByLocalName(pPrEl, 'ind') : undefined
	if (indEl) {
		const leftPt = parseTwipsToPt(attrByAnyLocalName(indEl, ['left', 'start']))
		const rightPt = parseTwipsToPt(attrByAnyLocalName(indEl, ['right', 'end']))
		const hangingPt = parseTwipsToPt(attrByLocalName(indEl, 'hanging'))
		const firstLinePt =
			hangingPt !== undefined ? -hangingPt : parseTwipsToPt(attrByLocalName(indEl, 'firstLine'))
		indent = { leftPt, rightPt, firstLinePt }
	}

	let runPatch: NumberingLevelRunPatch = {}
	const rPrEl = childByLocalName(lvlEl, 'rPr')
	if (rPrEl) {
		const rFontsEl = childByLocalName(rPrEl, 'rFonts')
		const fontFamily = rFontsEl
			? (attrByLocalName(rFontsEl, 'ascii') ?? attrByLocalName(rFontsEl, 'hAnsi'))
			: undefined
		const szEl = childByLocalName(rPrEl, 'sz')
		const fontSizePt = szEl ? parseHalfPointsToPt(attrByLocalName(szEl, 'val')) : undefined
		const bold = parseOnOffElement(childByLocalName(rPrEl, 'b'))
		const italic = parseOnOffElement(childByLocalName(rPrEl, 'i'))
		const colorEl = childByLocalName(rPrEl, 'color')
		const color = colorEl
			? resolveOoxmlColor(
					attrByLocalName(colorEl, 'val'),
					attrByLocalName(colorEl, 'themeColor'),
					attrByLocalName(colorEl, 'themeTint'),
					attrByLocalName(colorEl, 'themeShade'),
					theme,
				)
			: undefined
		runPatch = { fontFamily, fontSizePt, bold, italic, color }
	}

	return {
		ilvl,
		start,
		numFmt,
		lvlText,
		suffix,
		align,
		lvlRestart,
		isLgl,
		indent,
		runPatch,
	}
}

/**
 * WordprocessingML numbering registry parsed from `word/numbering.xml`.
 * Use `createTracker()` during document parsing to compute stateful list markers.
 */
export class NumberingRegistry {
	readonly #abstractNums: ReadonlyMap<number, AbstractNumDef>
	readonly #nums: ReadonlyMap<number, NumInstanceDef>

	private constructor(
		abstractNums: ReadonlyMap<number, AbstractNumDef>,
		nums: ReadonlyMap<number, NumInstanceDef>,
	) {
		this.#abstractNums = abstractNums
		this.#nums = nums
	}

	/** Creates an empty numbering registry (when `numbering.xml` is absent). */
	public static empty(): NumberingRegistry {
		return new NumberingRegistry(new Map(), new Map())
	}

	/** Parses a `word/numbering.xml` root element into a `NumberingRegistry`. */
	public static fromXml(root: XmlElement, theme: DocxTheme): NumberingRegistry {
		const abstractNums = new Map<number, AbstractNumDef>()
		for (const absEl of childrenByLocalName(root, 'abstractNum')) {
			const absId = parseIntAttr(attrByLocalName(absEl, 'abstractNumId'))
			if (absId === undefined) {
				continue
			}
			const levels = new Map<number, NumberingLevelDef>()
			for (const lvlEl of childrenByLocalName(absEl, 'lvl')) {
				const def = parseLevelDef(lvlEl, theme)
				levels.set(def.ilvl, def)
			}
			abstractNums.set(absId, { abstractNumId: absId, levels })
		}

		const nums = new Map<number, NumInstanceDef>()
		for (const numEl of childrenByLocalName(root, 'num')) {
			const numId = parseIntAttr(attrByLocalName(numEl, 'numId'))
			const absRef = childByLocalName(numEl, 'abstractNumId')
			const abstractNumId = absRef ? parseIntAttr(attrByLocalName(absRef, 'val')) : undefined
			if (numId === undefined || abstractNumId === undefined) {
				continue
			}

			const startOverrides = new Map<number, number>()
			const levelOverrides = new Map<number, NumberingLevelDef>()
			for (const ovEl of childrenByLocalName(numEl, 'lvlOverride')) {
				const ilvl = parseIntAttr(attrByLocalName(ovEl, 'ilvl'))
				if (ilvl === undefined) {
					continue
				}
				const startOv = childByLocalName(ovEl, 'startOverride')
				const startVal = startOv ? parseIntAttr(attrByLocalName(startOv, 'val')) : undefined
				if (startVal !== undefined) {
					startOverrides.set(ilvl, startVal)
				}
				const inlineLvl = childByLocalName(ovEl, 'lvl')
				if (inlineLvl) {
					levelOverrides.set(ilvl, parseLevelDef(inlineLvl, theme))
				}
			}

			nums.set(numId, { numId, abstractNumId, startOverrides, levelOverrides })
		}

		return new NumberingRegistry(abstractNums, nums)
	}

	/** Loads `word/numbering.xml` via `mainDocPath` relationships, or returns an empty registry. */
	public static async load(
		pkg: OpcPackage,
		mainDocPath: string,
		theme: DocxTheme,
	): Promise<NumberingRegistry> {
		const rels = await pkg.getRelationshipsByKind(mainDocPath, OpcRelationshipKind.Numbering)
		const target = rels.find(r => r.resolvedTarget !== null)?.resolvedTarget
		if (!target || !pkg.hasPart(target)) {
			return NumberingRegistry.empty()
		}
		const xml = await pkg.readPartXml(target)
		return NumberingRegistry.fromXml(xml, theme)
	}

	/** Resolves the effective level definition, `abstractNumId`, and optional `startOverride` for `(numId, ilvl)`. */
	public resolveLevel(
		numId: number,
		ilvl: number,
	): {
		abstractNumId: number
		def: NumberingLevelDef
		start: number
		startOverride?: number
	} | undefined {
		const num = this.#nums.get(numId)
		if (!num) {
			return undefined
		}

		const abs = this.#abstractNums.get(num.abstractNumId)
		const def = num.levelOverrides.get(ilvl) ?? abs?.levels.get(ilvl)
		if (!def) {
			return undefined
		}

		const startOverride = num.startOverrides.get(ilvl)
		const start = startOverride ?? def.start
		return { abstractNumId: num.abstractNumId, def, start, startOverride }
	}

	/** Creates a fresh stateful counter tracker for walking a document body. */
	public createTracker(): NumberingTracker {
		return new NumberingTracker(this)
	}
}

/**
 * Stateful multi-level list counter used while parsing a document's paragraphs in order.
 * Per [MS-OI29500], counters are tracked per `abstractNumId`, and a `<w:startOverride>`
 * on a `numId` resets the shared counter once on first encounter ("Restart at 1").
 */
export class NumberingTracker {
	readonly #registry: NumberingRegistry
	// Maps abstractNumId -> Map<ilvl, currentCount>
	readonly #counters: Map<number, Map<number, number>> = new Map()
	// Tracks `${numId}:${ilvl}` pairs whose one-time startOverride has been applied
	readonly #appliedStartOverrides: Set<string> = new Set()

	constructor(registry: NumberingRegistry) {
		this.#registry = registry
	}

	/** Advances the list counter for `(numId, ilvl)` and returns the formatted marker & indent. */
	public next(
		numId: number,
		ilvl: number,
		baseRunStyle: ResolvedRunStyle,
	): ResolvedNumberingEntry | undefined {
		const resolved = this.#registry.resolveLevel(numId, ilvl)
		if (!resolved) {
			return undefined
		}

		const { abstractNumId, def, start, startOverride } = resolved
		let levelMap = this.#counters.get(abstractNumId)
		if (!levelMap) {
			levelMap = new Map<number, number>()
			this.#counters.set(abstractNumId, levelMap)
		}

		const overrideKey = `${numId}:${ilvl}`
		const shouldApplyOverride =
			startOverride !== undefined && !this.#appliedStartOverrides.has(overrideKey)

		let nextCount: number
		if (shouldApplyOverride) {
			this.#appliedStartOverrides.add(overrideKey)
			nextCount = startOverride
		}
		else {
			const prev = levelMap.get(ilvl)
			nextCount = prev === undefined ? start : prev + 1
		}
		levelMap.set(ilvl, nextCount)

		// Reset all deeper levels unless their lvlRestart explicitly disables resetting (`0`).
		for (let deeper = ilvl + 1; deeper <= 8; deeper++) {
			const deeperResolved = this.#registry.resolveLevel(numId, deeper)
			const restartAt = deeperResolved?.def.lvlRestart
			if (restartAt === 0) {
				continue
			}
			if (restartAt === null || restartAt === undefined || ilvl < restartAt) {
				levelMap.delete(deeper)
			}
		}

		let markerText: string
		const isBullet = def.numFmt.toLowerCase() === 'bullet'
		if (isBullet) {
			markerText = normalizeBulletGlyph(def.lvlText, def.runPatch.fontFamily)
		}
		else {
			markerText = def.lvlText.replace(/%([1-9])/g, (_match, digit: string) => {
				const refIlvl = Number.parseInt(digit, 10) - 1
				const refResolved = this.#registry.resolveLevel(numId, refIlvl)
				const refCount = levelMap!.get(refIlvl) ?? refResolved?.start ?? 1
				const refFmt = def.isLgl && refIlvl < ilvl
					? 'decimal'
					: (refResolved?.def.numFmt ?? def.numFmt)
				return formatListNumber(refCount, refFmt)
			})
		}

		const useSymbolFallbackFont =
			isBullet &&
			def.runPatch.fontFamily !== undefined &&
			SYMBOL_FONTS.has(def.runPatch.fontFamily.toLowerCase())

		const style: ResolvedRunStyle = {
			...baseRunStyle,
			fontFamily: useSymbolFallbackFont
				? baseRunStyle.fontFamily
				: (def.runPatch.fontFamily ?? baseRunStyle.fontFamily),
			fontSizePt: def.runPatch.fontSizePt ?? baseRunStyle.fontSizePt,
			bold: def.runPatch.bold ?? baseRunStyle.bold,
			italic: def.runPatch.italic ?? baseRunStyle.italic,
			color: def.runPatch.color ?? baseRunStyle.color,
		}

		return {
			marker: {
				text: markerText,
				suffix: def.suffix,
				style,
				align: def.align,
			},
			indent: def.indent,
		}
	}
}
