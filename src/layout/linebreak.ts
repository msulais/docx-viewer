/** A breakable text segment produced by `tokenizeForLineBreak`. */
export interface TextToken {
	readonly text: string
	readonly isWhitespace: boolean
	/** Whether a line break is permitted immediately after this token. */
	readonly breakAfter: boolean
}

const NO_BREAK_AFTER = new Set(['(', '[', '{', '“', '‘', '«', '（', '「', '『', '【', '《', '\u00a0', '\u202f', '\u2011'])
const NO_BREAK_BEFORE = new Set([
	'.', ',', '!', '?', ';', ':', ')', ']', '}', '”', '’', '»',
	'。', '、', '，', '！', '？', '；', '：', '）', '」', '』', '】', '》',
	'\u00a0', '\u202f', '\u2011',
])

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
 * Splits a run's text into breakable tokens following key UAX #14 rules:
 * - Breaks at ASCII spaces/tabs and after hyphens/soft hyphens
 * - Keeps non-breaking spaces (`\u00A0`, `\u202F`) and non-breaking hyphens (`\u2011`) glued
 * - Supports CJK ideographic breaks while keeping opening punctuation (LB14)
 *   and closing/end punctuation (LB13) attached to adjacent characters
 */
export function tokenizeForLineBreak(text: string): TextToken[] {
	if (text.length === 0) {
		return []
	}

	const rawTokens: TextToken[] = []
	let i = 0
	const len = text.length

	while (i < len) {
		const ch = text[i]!
		if (isBreakableSpace(ch)) {
			const start = i
			while (i < len && isBreakableSpace(text[i]!)) {
				i++
			}
			rawTokens.push({
				text: text.slice(start, i),
				isWhitespace: true,
				breakAfter: true,
			})
			continue
		}

		const code = text.codePointAt(i)!
		const charLen = code > 0xffff ? 2 : 1
		const singleChar = text.slice(i, i + charLen)

		if (isCjkCodePoint(code)) {
			rawTokens.push({
				text: singleChar,
				isWhitespace: false,
				breakAfter: !NO_BREAK_AFTER.has(singleChar),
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
			if (curr === '-' || curr === '\u00ad') {
				break
			}
		}

		const slice = text.slice(start, i)
		const lastChar = slice[slice.length - 1] ?? ''
		rawTokens.push({
			text: slice,
			isWhitespace: false,
			breakAfter: !NO_BREAK_AFTER.has(lastChar),
		})
	}

	// Merge adjacent non-whitespace tokens where UAX #14 forbids breaking (LB13 / LB14).
	const merged: TextToken[] = []
	for (const token of rawTokens) {
		const prev = merged[merged.length - 1]
		const firstChar = token.text[0] ?? ''
		const forbidBreakBefore = !token.isWhitespace && NO_BREAK_BEFORE.has(firstChar)
		const forbidBreakAfterPrev = prev !== undefined && !prev.isWhitespace && !prev.breakAfter

		if (prev && !prev.isWhitespace && !token.isWhitespace && (forbidBreakBefore || forbidBreakAfterPrev)) {
			merged[merged.length - 1] = {
				text: prev.text + token.text,
				isWhitespace: false,
				breakAfter: token.breakAfter,
			}
		}
		else {
			merged.push(token)
		}
	}

	return merged
}
