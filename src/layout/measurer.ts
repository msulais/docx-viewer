import type { TextMeasurer, TextMetricsResult } from '../model/layout.ts'
import { VerticalAlignRun } from '../model/style.ts'
import type { ResolvedRunStyle } from '../model/style.ts'

const PT_TO_PX = 96 / 72
const PX_TO_PT = 72 / 96
const SUB_SUP_SCALE = 0.65
const MAX_CACHE_ENTRIES = 8000

/** Metric-friendly system fallback stacks for common Microsoft Office fonts. */
export const FONT_FALLBACK_MAP: Readonly<Record<string, string>> = {
	calibri: '"Calibri", "Carlito", "Segoe UI", system-ui, -apple-system, sans-serif',
	'calibri light': '"Calibri Light", "Calibri", "Carlito", "Segoe UI", system-ui, sans-serif',
	aptos: '"Aptos", "Segoe UI", system-ui, -apple-system, sans-serif',
	'aptos display': '"Aptos Display", "Aptos", "Segoe UI", system-ui, sans-serif',
	cambria: '"Cambria", "Caladea", Georgia, "Times New Roman", serif',
	'times new roman': '"Times New Roman", "Liberation Serif", Times, Georgia, serif',
	arial: '"Arial", "Liberation Sans", Helvetica, sans-serif',
	consolas: '"Consolas", "Liberation Mono", "Courier New", monospace',
	'courier new': '"Courier New", "Liberation Mono", monospace',
	verdana: '"Verdana", "DejaVu Sans", sans-serif',
	georgia: '"Georgia", "Times New Roman", serif',
	tahoma: '"Tahoma", "Segoe UI", sans-serif',
	'segoe ui': '"Segoe UI", system-ui, -apple-system, sans-serif',
}

/** Returns the effective font size in `pt`, applying sub/superscript scaling. */
export function getEffectiveFontSizePt(style: ResolvedRunStyle): number {
	if (
		style.verticalAlign === VerticalAlignRun.Superscript ||
		style.verticalAlign === VerticalAlignRun.Subscript
	) {
		return style.fontSizePt * SUB_SUP_SCALE
	}
	return style.fontSizePt
}

/** Resolves a DOCX font family name into a CSS font-family stack with fallbacks. */
export function resolveFontStack(fontFamily: string): string {
	const mapped = FONT_FALLBACK_MAP[fontFamily.trim().toLowerCase()]
	if (mapped) {
		return mapped
	}
	const escaped = fontFamily.replaceAll('"', '\\"')
	return `"${escaped}", sans-serif`
}

/**
 * Builds a CSS font shorthand string for `CanvasRenderingContext2D.font`.
 * Pass `scaleToCssPx = true` for unscaled 1:1 pixel contexts (`CanvasTextMeasurer`),
 * or `false` when the context transform already maps 1 user-space unit to 1 `pt`.
 */
export function buildCanvasFont(style: ResolvedRunStyle, scaleToCssPx = false): string {
	const fontStyle = style.italic ? 'italic' : 'normal'
	const fontVariant = style.smallCaps ? 'small-caps' : 'normal'
	const fontWeight = style.bold ? '700' : '400'
	const sizePt = getEffectiveFontSizePt(style)
	const sizeUserUnits = scaleToCssPx ? sizePt * PT_TO_PX : sizePt
	const family = resolveFontStack(style.fontFamily)
	return `${fontStyle} ${fontVariant} ${fontWeight} ${sizeUserUnits}px ${family}`
}

/** Transforms display text for `allCaps` runs prior to measurement and painting. */
export function getDisplayText(text: string, style: ResolvedRunStyle): string {
	return style.allCaps ? text.toUpperCase() : text
}

/**
 * Browser / Worker Canvas 2D `TextMeasurer` backed by an offscreen 2D context
 * with bounded metric caching.
 */
export class CanvasTextMeasurer implements TextMeasurer {
	readonly #ctx: CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D
	readonly #cache: Map<string, TextMetricsResult> = new Map()

	constructor(ctx?: CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D) {
		if (ctx) {
			this.#ctx = ctx
		}
		else if (typeof document !== 'undefined') {
			const canvas = document.createElement('canvas')
			const created = canvas.getContext('2d')
			if (!created) {
				throw new Error('Failed to create 2D context for CanvasTextMeasurer')
			}
			this.#ctx = created
		}
		else if (typeof OffscreenCanvas !== 'undefined') {
			const canvas = new OffscreenCanvas(1, 1)
			const created = canvas.getContext('2d')
			if (!created) {
				throw new Error('Failed to create OffscreenCanvas 2D context')
			}
			this.#ctx = created
		}
		else {
			throw new Error('No Canvas 2D implementation available in this environment')
		}
	}

	/** Measures `text` with `style` and returns metrics normalized to points (`pt`). */
	public measure(text: string, style: ResolvedRunStyle): TextMetricsResult {
		const displayText = getDisplayText(text, style)
		const font = buildCanvasFont(style, true)
		const cacheKey = `${font}\u0000${style.letterSpacingPt}\u0000${displayText}`
		const cached = this.#cache.get(cacheKey)
		if (cached) {
			return cached
		}

		this.#ctx.font = font
		const metrics = this.#ctx.measureText(displayText)
		const sizePt = getEffectiveFontSizePt(style)

		const extraSpacingPt =
			displayText.length > 1 && style.letterSpacingPt !== 0
				? (displayText.length - 1) * style.letterSpacingPt
				: 0
		const widthPt = metrics.width * PX_TO_PT + extraSpacingPt

		const ascentPx =
			typeof metrics.fontBoundingBoxAscent === 'number' && metrics.fontBoundingBoxAscent > 0
				? metrics.fontBoundingBoxAscent
				: sizePt * PT_TO_PX * 0.8
		const descentPx =
			typeof metrics.fontBoundingBoxDescent === 'number' && metrics.fontBoundingBoxDescent > 0
				? metrics.fontBoundingBoxDescent
				: sizePt * PT_TO_PX * 0.2

		const result: TextMetricsResult = {
			widthPt,
			ascentPt: ascentPx * PX_TO_PT,
			descentPt: descentPx * PX_TO_PT,
		}

		if (this.#cache.size >= MAX_CACHE_ENTRIES) {
			this.#cache.clear()
		}
		this.#cache.set(cacheKey, result)
		return result
	}
}

/**
 * Deterministic headless `TextMeasurer` for fast, reproducible layout unit tests
 * in Bun without requiring a browser Canvas implementation.
 */
export class MockTextMeasurer implements TextMeasurer {
	readonly #charWidthRatio: number

	constructor(charWidthRatio = 0.5) {
		this.#charWidthRatio = charWidthRatio
	}

	/** Estimates metrics deterministically from character count and font size (`pt`). */
	public measure(text: string, style: ResolvedRunStyle): TextMetricsResult {
		const displayText = getDisplayText(text, style)
		const sizePt = getEffectiveFontSizePt(style)
		const boldFactor = style.bold ? 1.06 : 1
		const extraSpacingPt =
			displayText.length > 1 && style.letterSpacingPt !== 0
				? (displayText.length - 1) * style.letterSpacingPt
				: 0

		return {
			widthPt: displayText.length * sizePt * this.#charWidthRatio * boldFactor + extraSpacingPt,
			ascentPt: sizePt * 0.8,
			descentPt: sizePt * 0.2,
		}
	}
}
