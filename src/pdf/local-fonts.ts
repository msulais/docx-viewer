import { TrueTypeFont } from './truetype.ts'

/** Minimal Web Local Font Access API (`window.queryLocalFonts`) shape in Chromium browsers. */
interface LocalFontData {
	readonly family: string
	readonly fullName: string
	readonly postscriptName: string
	readonly style: string
	blob(): Promise<Blob>
}

interface WindowWithLocalFonts {
	queryLocalFonts?: () => Promise<LocalFontData[]>
}

/** Font face request used to resolve local OS TrueType binaries. */
export interface FontFaceRequest {
	readonly key: string
	readonly family: string
	readonly bold: boolean
	readonly italic: boolean
}

/** Canonical lookup key for `(family, bold, italic)`. */
export function makeFontKey(family: string, bold: boolean, italic: boolean): string {
	return `${family.trim().toLowerCase()}|${bold ? '700' : '400'}|${italic ? 'italic' : 'normal'}`
}

function scoreLocalFontMatch(
	candidate: LocalFontData,
	req: FontFaceRequest,
): number {
	const reqFamily = req.family.trim().toLowerCase()
	const candFull = candidate.fullName.trim().toLowerCase()
	const candFamily = candidate.family.trim().toLowerCase()
	const candStyle = candidate.style.trim().toLowerCase()

	const isExactBold = /\bbold\b/.test(candStyle) || /\bbold\b/.test(candFull)
	const isNearBold = /\b(semibold|demibold|extrabold|ultrabold|heavy|black)\b/.test(candStyle)
	const isBold = isExactBold || isNearBold
	const isItalic = /\b(italic|oblique)\b/.test(candStyle) || /\b(italic|oblique)\b/.test(candFull)
	const isLight = /\b(light|semilight|thin)\b/.test(candStyle) || /\blight\b/.test(candFull)

	// Exact fullName match (e.g. "Segoe UI Light", "Calibri Light", "Segoe UI Semibold")
	if (candFull === reqFamily && !req.bold && !req.italic) {
		return 100
	}

	// Match "Segoe UI Light" -> family "Segoe UI" + style containing "light"
	if (reqFamily.endsWith(' light')) {
		const baseFam = reqFamily.slice(0, -6).trim()
		if (candFamily === baseFam && isLight && isBold === req.bold && isItalic === req.italic) {
			return /\blight\b/.test(candStyle) ? 95 : 88
		}
	}

	if (candFamily === reqFamily) {
		if (req.bold && isExactBold && isItalic === req.italic && !isNearBold) {
			return 95
		}
		if (!req.bold && !isBold && !isLight && isItalic === req.italic) {
			return 92
		}
		if (isBold === req.bold && isItalic === req.italic && !isLight) {
			return 84
		}
		if (isBold === req.bold && isItalic === req.italic) {
			return 78
		}
		// Fallback to Regular when requested weight/style isn't installed
		if (!isBold && !isItalic && !isLight) {
			return 40
		}
	}

	return 0
}

/**
 * Queries the Chromium Local Font Access API (`window.queryLocalFonts()`) for TrueType
 * font binaries matching `requests`. Returns an empty map if unsupported or denied.
 */
export async function queryMatchingLocalFonts(
	requests: readonly FontFaceRequest[],
): Promise<Map<string, Uint8Array>> {
	const result = new Map<string, Uint8Array>()
	if (requests.length === 0 || typeof window === 'undefined') {
		return result
	}

	const queryFn = (window as unknown as WindowWithLocalFonts).queryLocalFonts
	if (typeof queryFn !== 'function') {
		return result
	}

	let localFonts: LocalFontData[]
	try {
		localFonts = await queryFn()
	}
	catch {
		return result
	}

	await Promise.all(
		requests.map(async req => {
			let best: LocalFontData | null = null
			let bestScore = 0
			for (const cand of localFonts) {
				const score = scoreLocalFontMatch(cand, req)
				if (score > bestScore) {
					bestScore = score
					best = cand
				}
			}

			if (!best || bestScore < 40) {
				return
			}

			try {
				const blob = await best.blob()
				const bytes = new Uint8Array(await blob.arrayBuffer())
				if (TrueTypeFont.isTrueType(bytes)) {
					result.set(req.key, bytes)
				}
			}
			catch {
				// Ignore unreadable OS font blob
			}
		}),
	)

	return result
}
