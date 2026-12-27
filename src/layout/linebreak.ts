/** A breakable text segment produced by `tokenizeForLineBreak`. */
export interface TextToken {
	readonly text: string
	readonly isWhitespace: boolean
	/** Whether a line break is permitted immediately after this token. */
	readonly breakAfter: boolean
}

function isCjkCodePoint(code: number): boolean {
	return (
		(code >= 0x4e00 && code <= 0x9fff) || // CJK Unified Ideographs
		(code >= 0x3400 && code <= 0x4dbf) || // CJK Extension A
		(code >= 0x3040 && code <= 0x30ff) || // Hiragana & Katakana
		(code >= 0xac00 && code <= 0xd7af) || // Hangul Syllables
		(code >= 0x3000 && code <= 0x303f) // CJK Punctuation
	)
}

function isBreakableSpace(ch: string): boolean {
	return ch === ' ' || ch === '\t'
}

/**
 * Splits a run's text into word, whitespace, hyphen, and CJK tokens for greedy
 * line-breaking (lightweight subset of UAX #14).
 */
export function tokenizeForLineBreak(text: string): TextToken[] {
	if (text.length === 0) {
		return []
	}

	const tokens: TextToken[] = []
	let i = 0
	const len = text.length

	while (i < len) {
		const ch = text[i]!
		if (isBreakableSpace(ch)) {
			const start = i
			while (i < len && isBreakableSpace(text[i]!)) {
				i++
			}
			tokens.push({
				text: text.slice(start, i),
				isWhitespace: true,
				breakAfter: true,
			})
			continue
		}

		const code = text.codePointAt(i)!
		const charLen = code > 0xffff ? 2 : 1
		if (isCjkCodePoint(code)) {
			tokens.push({
				text: text.slice(i, i + charLen),
				isWhitespace: false,
				breakAfter: true,
			})
			i += charLen
			continue
		}

		const start = i
		while (i < len) {
			const curr = text[i]!
			if (isBreakableSpace(curr)) {
				break
			}
			const currCode = text.codePointAt(i)!
			if (isCjkCodePoint(currCode)) {
				break
			}
			const step = currCode > 0xffff ? 2 : 1
			i += step
			// Allow breaking right after ASCII hyphen or soft hyphen.
			if (curr === '-' || curr === '\u00ad') {
				break
			}
		}

		tokens.push({
			text: text.slice(start, i),
			isWhitespace: false,
			breakAfter: true,
		})
	}

	return tokens
}
