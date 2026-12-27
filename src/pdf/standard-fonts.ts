// Approximate Adobe AFM advance widths (in 1000-unit em space) for ASCII 32..126 in Helvetica.
// Used when falling back to PDF Standard 14 fonts to compute accurate horizontal scaling (`Tz`).
const HELVETICA_WIDTHS: readonly number[] = [
	278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278,
	556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556,
	1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778,
	667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556,
	333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556,
	556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584,
]

const TIMES_WIDTHS: readonly number[] = [
	250, 333, 408, 500, 500, 833, 778, 180, 333, 333, 500, 564, 250, 333, 250, 278,
	500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 278, 278, 564, 564, 564, 444,
	921, 722, 667, 667, 722, 611, 556, 722, 722, 333, 389, 722, 611, 889, 722, 722,
	556, 722, 667, 556, 611, 722, 722, 944, 722, 722, 611, 333, 278, 333, 469, 500,
	333, 444, 500, 444, 500, 444, 333, 500, 500, 278, 278, 500, 278, 778, 500, 500,
	500, 500, 333, 389, 278, 500, 500, 722, 500, 500, 444, 480, 200, 480, 541,
]

/** Estimates rendered width in `pt` for a PDF Standard 14 font (`Helvetica`, `Times`, `Courier`). */
export function estimateStandard14WidthPt(
	text: string,
	baseFont: string,
	fontSizePt: number,
): number {
	const isCourier = baseFont.startsWith('Courier')
	if (isCourier) {
		return (text.length * 600 * fontSizePt) / 1000
	}

	const isTimes = baseFont.startsWith('Times')
	const table = isTimes ? TIMES_WIDTHS : HELVETICA_WIDTHS
	const boldFactor = baseFont.includes('Bold') ? 1.05 : 1

	let sum1000 = 0
	for (let i = 0; i < text.length; i++) {
		const code = text.charCodeAt(i)
		if (code >= 32 && code <= 126) {
			sum1000 += table[code - 32]!
		}
		else if (code === 0x2018 || code === 0x2019) {
			sum1000 += 222
		}
		else if (code === 0x201c || code === 0x201d) {
			sum1000 += 355
		}
		else if (code === 0x2022) {
			sum1000 += 350
		}
		else if (code === 0x2013 || code === 0x2014) {
			sum1000 += 556
		}
		else {
			sum1000 += 556
		}
	}

	return (sum1000 * boldFactor * fontSizePt) / 1000
}
