const UNIVERSAL_MEASURE_RE = /^(-?\d+(?:\.\d+)?)(mm|cm|in|pt|pc|pi)$/i

/** Converts OOXML twips (1/20 pt = 1/1440 in) to typographic points (`pt`). */
export function twipsToPt(twips: number): number {
	return twips / 20
}

/** Converts OOXML half-points (`w:sz`) to typographic points (`pt`). */
export function halfPointsToPt(halfPoints: number): number {
	return halfPoints / 2
}

/** Converts OOXML eighths of a point (border widths) to typographic points (`pt`). */
export function eighthPointsToPt(eighthPoints: number): number {
	return eighthPoints / 8
}

/** Converts DrawingML English Metric Units (914,400 per inch) to typographic points (`pt`). */
export function emuToPt(emu: number): number {
	return emu / 12700
}

/** Converts typographic points (`pt`) to CSS pixels at 96 DPI and the given `zoom` scale. */
export function ptToCssPx(pt: number, zoom = 1): number {
	return pt * (96 / 72) * zoom
}

/**
 * Parses an OOXML `ST_UniversalMeasure` string (e.g. `"12pt"`, `"1in"`, `"2.54cm"`)
 * into typographic points (`pt`), or returns `undefined` if it has no recognized unit suffix.
 */
export function parseUniversalMeasureToPt(raw: string): number | undefined {
	const match = UNIVERSAL_MEASURE_RE.exec(raw.trim())
	if (!match) {
		return undefined
	}

	const amount = Number.parseFloat(match[1]!)
	if (!Number.isFinite(amount)) {
		return undefined
	}

	const unit = match[2]!.toLowerCase()
	if (unit === 'pt') {
		return amount
	}
	if (unit === 'in') {
		return amount * 72
	}
	if (unit === 'cm') {
		return (amount / 2.54) * 72
	}
	if (unit === 'mm') {
		return (amount / 25.4) * 72
	}
	if (unit === 'pc' || unit === 'pi') {
		return amount * 12
	}
	return undefined
}

/** Parses an OOXML twips attribute (or Strict universal measure) into points (`pt`). */
export function parseTwipsToPt(raw: string | undefined): number | undefined {
	if (raw === undefined) {
		return undefined
	}
	const trimmed = raw.trim()
	if (trimmed.length === 0) {
		return undefined
	}

	const universal = parseUniversalMeasureToPt(trimmed)
	if (universal !== undefined) {
		return universal
	}

	const num = Number.parseFloat(trimmed)
	return Number.isFinite(num) ? twipsToPt(num) : undefined
}

/** Parses an OOXML half-points attribute (`w:sz`, or Strict universal measure) into points (`pt`). */
export function parseHalfPointsToPt(raw: string | undefined): number | undefined {
	if (raw === undefined) {
		return undefined
	}
	const trimmed = raw.trim()
	if (trimmed.length === 0) {
		return undefined
	}

	const universal = parseUniversalMeasureToPt(trimmed)
	if (universal !== undefined) {
		return universal
	}

	const num = Number.parseFloat(trimmed)
	return Number.isFinite(num) ? halfPointsToPt(num) : undefined
}

/** Parses an OOXML eighth-of-a-point border width attribute (`w:sz`) into points (`pt`). */
export function parseEighthPointsToPt(raw: string | undefined): number | undefined {
	if (raw === undefined) {
		return undefined
	}
	const num = Number.parseFloat(raw.trim())
	return Number.isFinite(num) ? eighthPointsToPt(num) : undefined
}

/** Safely parses a base-10 integer attribute value. */
export function parseIntAttr(raw: string | undefined): number | undefined {
	if (raw === undefined) {
		return undefined
	}
	const num = Number.parseInt(raw.trim(), 10)
	return Number.isFinite(num) ? num : undefined
}
