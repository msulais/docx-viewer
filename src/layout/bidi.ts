import type { LayoutFragment } from '../model/layout.ts'

/** Checks whether a Unicode code point is a strong Right-to-Left (Hebrew/Arabic/Syriac/Thaana) letter. */
export function isRtlCodePoint(code: number): boolean {
	return (
		(code >= 0x0590 && code <= 0x05ff) || // Hebrew
		(code >= 0x0600 && code <= 0x06ff) || // Arabic
		(code >= 0x0700 && code <= 0x074f) || // Syriac
		(code >= 0x0750 && code <= 0x077f) || // Arabic Supplement
		(code >= 0x0780 && code <= 0x07bf) || // Thaana
		(code >= 0x08a0 && code <= 0x08ff) || // Arabic Extended-A
		(code >= 0xfb50 && code <= 0xfdff) || // Arabic Presentation Forms-A
		(code >= 0xfe70 && code <= 0xfeff) // Arabic Presentation Forms-B
	)
}

function isLtrCodePoint(code: number): boolean {
	return (
		(code >= 0x0041 && code <= 0x005a) || // A-Z
		(code >= 0x0061 && code <= 0x007a) || // a-z
		(code >= 0x00c0 && code <= 0x02af) || // Latin Extended
		(code >= 0x0370 && code <= 0x052f) || // Greek & Cyrillic
		(code >= 0x4e00 && code <= 0x9fff) // CJK
	)
}

/** Returns `true` if `text` contains at least one strong RTL character. */
export function containsRtlText(text: string): boolean {
	for (let i = 0; i < text.length; i++) {
		const code = text.codePointAt(i)!
		if (isRtlCodePoint(code)) {
			return true
		}
		if (code > 0xffff) {
			i++
		}
	}
	return false
}

/** Determines the dominant strong direction of a text string (`'ltr'`, `'rtl'`, or `'neutral'`). */
export function detectStrongDirection(text: string): 'ltr' | 'rtl' | 'neutral' {
	for (let i = 0; i < text.length; i++) {
		const code = text.codePointAt(i)!
		if (isRtlCodePoint(code)) {
			return 'rtl'
		}
		if (isLtrCodePoint(code)) {
			return 'ltr'
		}
		if (code > 0xffff) {
			i++
		}
	}
	return 'neutral'
}

/**
 * Applies UAX #9 L2 visual run reordering to a line's fragments when RTL text or a BiDi
 * paragraph (`<w:bidi/>`) is active. Leaves pure-LTR lines untouched.
 */
export function reorderLineFragmentsBidi(
	fragments: readonly LayoutFragment[],
	isRtlParagraph: boolean,
): LayoutFragment[] {
	if (fragments.length <= 1) {
		return [...fragments]
	}

	const hasAnyRtl =
		isRtlParagraph ||
		fragments.some(f => f.kind === 'text' && containsRtlText(f.text))
	if (!hasAnyRtl) {
		return [...fragments]
	}

	const baseLevel = isRtlParagraph ? 1 : 0
	const levels: number[] = fragments.map(frag => {
		if (frag.kind !== 'text') {
			return baseLevel
		}
		const dir = detectStrongDirection(frag.text)
		if (dir === 'rtl') {
			return 1
		}
		if (dir === 'ltr') {
			return isRtlParagraph ? 2 : 0
		}
		return baseLevel
	})

	// Capture original bounding span and inter-fragment gaps before reordering.
	const minX = fragments[0]!.xPt
	const maxRight = fragments[fragments.length - 1]!.xPt + fragments[fragments.length - 1]!.widthPt
	const totalSpan = maxRight - minX

	const order = fragments.map((_, idx) => idx)
	const maxLevel = Math.max(...levels)

	// UAX #9 Rule L2: reverse contiguous sequences at each level from maxLevel down to 1.
	for (let lvl = maxLevel; lvl >= 1; lvl--) {
		let start = 0
		while (start < order.length) {
			if (levels[order[start]!]! < lvl) {
				start++
				continue
			}
			let end = start
			while (end + 1 < order.length && levels[order[end + 1]!]! >= lvl) {
				end++
			}
			// Reverse [start..end] in place
			let lo = start
			let hi = end
			while (lo < hi) {
				const tmp = order[lo]!
				order[lo] = order[hi]!
				order[hi] = tmp
				lo++
				hi--
			}
			start = end + 1
		}
	}

	const totalFragWidth = fragments.reduce((sum, f) => sum + f.widthPt, 0)
	const extraSlack = Math.max(0, totalSpan - totalFragWidth)
	const gapPerStep = order.length > 1 ? extraSlack / (order.length - 1) : 0

	const reordered: LayoutFragment[] = []
	let x = minX
	for (let i = 0; i < order.length; i++) {
		const frag = fragments[order[i]!]!
		reordered.push({ ...frag, xPt: x })
		x += frag.widthPt + (i < order.length - 1 ? gapPerStep : 0)
	}

	return reordered
}
