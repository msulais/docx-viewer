import { BreakType, FieldKind, ListLevelSuffix } from '../model/document.ts'
import type { HyperlinkTarget, ParagraphBlock } from '../model/document.ts'
import type { LayoutFragment, LayoutLine, TextMeasurer } from '../model/layout.ts'
import { LineSpacingRule, TabStopAlign, TextAlign, VerticalAlignRun } from '../model/style.ts'
import type { ResolvedRunStyle, TabStop, TabStopAlignValue } from '../model/style.ts'
import { reorderLineFragmentsBidi } from './bidi.ts'
import { tokenizeForLineBreak } from './linebreak.ts'
import { getDisplayText } from './measurer.ts'

/** Dynamic page-counter context supplied when laying out headers, footers, or body fields. */
export interface PageFieldContext {
	readonly pageNumber: number
	readonly totalPages: number
}

/**
 * Floating exclusion rectangle in paragraph-relative vertical coords (`topPt..bottomPt`)
 * and column-relative horizontal coords (`leftPt..rightPt`).
 */
export interface FloatExclusion {
	readonly topPt: number
	readonly bottomPt: number
	readonly leftPt: number
	readonly rightPt: number
}

interface PendingItem {
	readonly kind: 'text' | 'tab' | 'image'
	readonly text: string
	readonly isWhitespace: boolean
	xPt: number
	readonly widthPt: number
	readonly ascentPt: number
	readonly descentPt: number
	readonly style: ResolvedRunStyle
	readonly hyperlink?: HyperlinkTarget
	readonly mediaId?: string
	readonly altText?: string
	readonly tabAlign?: TabStopAlignValue
	readonly tabStopXPt?: number
}

/** A wrapped line produced by `layoutParagraphLines`, before absolute page Y placement. */
export interface WrappedParagraphLine {
	readonly line: LayoutLine
	readonly pageBreakAfter: boolean
	readonly columnBreakAfter: boolean
}

function getVerticalShiftPt(style: ResolvedRunStyle): number {
	if (style.verticalAlign === VerticalAlignRun.Superscript) {
		return -style.fontSizePt * 0.32
	}
	if (style.verticalAlign === VerticalAlignRun.Subscript) {
		return style.fontSizePt * 0.2
	}
	return 0
}

function resolveNextTabStop(
	currentXPt: number,
	customTabs: readonly TabStop[],
	defaultTabStopPt: number,
	hangingTabStopPt: number | null,
): { positionPt: number; align: TabStopAlignValue } {
	let best: { positionPt: number; align: TabStopAlignValue } | null = null

	for (const tab of customTabs) {
		if (tab.positionPt > currentXPt + 0.01) {
			if (best === null || tab.positionPt < best.positionPt) {
				best = { positionPt: tab.positionPt, align: tab.align }
			}
		}
	}

	if (hangingTabStopPt !== null && hangingTabStopPt > currentXPt + 0.01) {
		if (best === null || hangingTabStopPt < best.positionPt) {
			best = { positionPt: hangingTabStopPt, align: TabStopAlign.Left }
		}
	}

	if (best !== null) {
		return best
	}

	const step = defaultTabStopPt > 0 ? defaultTabStopPt : 36
	return {
		positionPt: (Math.floor(currentXPt / step) + 1) * step,
		align: TabStopAlign.Left,
	}
}

function splitOversizedToken(
	text: string,
	style: ResolvedRunStyle,
	measurer: TextMeasurer,
	maxWidthPt: number,
): string[] {
	const chars = Array.from(text)
	if (chars.length <= 1) {
		return [text]
	}

	const chunks: string[] = []
	let current = ''
	for (const ch of chars) {
		const candidate = current + ch
		if (current.length > 0 && measurer.measure(candidate, style).widthPt > maxWidthPt) {
			chunks.push(current)
			current = ch
		}
		else {
			current = candidate
		}
	}
	if (current.length > 0) {
		chunks.push(current)
	}
	return chunks
}

function applyTabStopAlignments(items: PendingItem[], lineStartXPt: number): void {
	for (let i = 0; i < items.length; i++) {
		const tab = items[i]!
		if (
			tab.kind !== 'tab' ||
			tab.tabStopXPt === undefined ||
			(tab.tabAlign !== TabStopAlign.Right && tab.tabAlign !== TabStopAlign.Center)
		) {
			continue
		}

		let segEnd = i + 1
		while (segEnd < items.length && items[segEnd]!.kind !== 'tab') {
			segEnd++
		}
		if (segEnd === i + 1) {
			continue
		}

		const firstAfter = items[i + 1]!
		const lastAfter = items[segEnd - 1]!
		const segWidth = lastAfter.xPt + lastAfter.widthPt - firstAfter.xPt
		const minAllowedX = i > 0 ? items[i - 1]!.xPt + items[i - 1]!.widthPt : lineStartXPt

		const desiredStartX =
			tab.tabAlign === TabStopAlign.Right
				? tab.tabStopXPt - segWidth
				: tab.tabStopXPt - segWidth / 2
		const clampedStartX = Math.max(minAllowedX, desiredStartX)
		const delta = clampedStartX - firstAfter.xPt

		if (Math.abs(delta) > 0.01) {
			for (let j = i + 1; j < segEnd; j++) {
				items[j]!.xPt += delta
			}
		}
	}
}

function finalizeLine(
	rawItems: PendingItem[],
	lineStartXPt: number,
	availableWidthPt: number,
	paragraph: ParagraphBlock,
	measurer: TextMeasurer,
	isLastLine: boolean,
	pageBreakAfter: boolean,
	columnBreakAfter: boolean,
): WrappedParagraphLine {
	let endIndex = rawItems.length
	while (
		endIndex > 0 &&
		rawItems[endIndex - 1]!.kind === 'text' &&
		rawItems[endIndex - 1]!.isWhitespace
	) {
		endIndex--
	}
	const items = rawItems.slice(0, endIndex)
	applyTabStopAlignments(items, lineStartXPt)

	let maxTextAscent = 0
	let maxTextDescent = 0
	let maxTextFontSize = 0
	let maxImageHeight = 0

	for (const item of items) {
		if (item.kind === 'image') {
			if (item.ascentPt > maxImageHeight) {
				maxImageHeight = item.ascentPt
			}
			continue
		}
		if (item.ascentPt > maxTextAscent) {
			maxTextAscent = item.ascentPt
		}
		if (item.descentPt > maxTextDescent) {
			maxTextDescent = item.descentPt
		}
		if (item.style.fontSizePt > maxTextFontSize) {
			maxTextFontSize = item.style.fontSizePt
		}
	}

	if (maxTextFontSize === 0) {
		const fallbackStyle = paragraph.style.defaultRunStyle
		const fallbackMetrics = measurer.measure(' ', fallbackStyle)
		maxTextAscent = fallbackMetrics.ascentPt
		maxTextDescent = fallbackMetrics.descentPt
		maxTextFontSize = fallbackStyle.fontSizePt
	}

	const maxAscent = Math.max(maxTextAscent, maxImageHeight)
	const maxDescent = maxTextDescent
	const textNaturalHeight = Math.max(maxTextAscent + maxTextDescent, maxTextFontSize * 1.15)
	const { line, lineRule } = paragraph.style.spacing

	let lineHeightPt: number
	if (lineRule === LineSpacingRule.Exact) {
		lineHeightPt = line
	}
	else if (lineRule === LineSpacingRule.AtLeast) {
		lineHeightPt = Math.max(textNaturalHeight, maxAscent + maxDescent, line)
	}
	else {
		lineHeightPt = Math.max(textNaturalHeight * line, maxImageHeight + maxDescent)
	}

	const extraLeading = Math.max(0, lineHeightPt - (maxAscent + maxDescent))
	const baselineOffsetPt = maxAscent + extraLeading * 0.5

	let maxItemRight = lineStartXPt
	for (const item of items) {
		if (item.kind !== 'tab') {
			const r = item.xPt + item.widthPt
			if (r > maxItemRight) {
				maxItemRight = r
			}
		}
	}
	const usedWidthPt = maxItemRight - lineStartXPt

	const align = paragraph.style.align
	let xShiftPt = 0
	let extraPerGapPt = 0

	if (align === TextAlign.Center) {
		xShiftPt = Math.max(0, (availableWidthPt - usedWidthPt) / 2)
	}
	else if (align === TextAlign.Right) {
		xShiftPt = Math.max(0, availableWidthPt - usedWidthPt)
	}
	else if (align === TextAlign.Justify && !isLastLine && items.length > 1) {
		const slack = availableWidthPt - usedWidthPt
		if (slack > 0) {
			let gapCount = 0
			for (let i = 0; i < items.length; i++) {
				const item = items[i]!
				if (item.kind === 'text' && item.isWhitespace && i > 0 && i < items.length - 1) {
					gapCount++
				}
			}
			if (gapCount > 0) {
				extraPerGapPt = slack / gapCount
			}
		}
	}

	let fragments: LayoutFragment[] = []
	let cumulativeJustifyShift = 0

	for (let i = 0; i < items.length; i++) {
		const item = items[i]!
		if (item.kind === 'tab') {
			continue
		}

		const fragX = item.xPt + xShiftPt + cumulativeJustifyShift

		if (item.kind === 'image' && item.mediaId) {
			const imgY = baselineOffsetPt - item.ascentPt
			fragments.push(
				item.hyperlink
					? {
							kind: 'image',
							xPt: fragX,
							yPt: imgY,
							widthPt: item.widthPt,
							heightPt: item.ascentPt,
							mediaId: item.mediaId,
							altText: item.altText ?? '',
							hyperlink: item.hyperlink,
						}
					: {
							kind: 'image',
							xPt: fragX,
							yPt: imgY,
							widthPt: item.widthPt,
							heightPt: item.ascentPt,
							mediaId: item.mediaId,
							altText: item.altText ?? '',
						},
			)
			continue
		}

		const isJustifyGap =
			extraPerGapPt > 0 && item.isWhitespace && i > 0 && i < items.length - 1
		const displayText = getDisplayText(item.text, item.style)
		const baselineYPt = baselineOffsetPt + getVerticalShiftPt(item.style)

		const prev = fragments[fragments.length - 1]
		const canCoalesce =
			extraPerGapPt === 0 &&
			!paragraph.style.bidi &&
			prev !== undefined &&
			prev.kind === 'text' &&
			prev.style === item.style &&
			prev.hyperlink === item.hyperlink &&
			Math.abs(prev.xPt + prev.widthPt - fragX) < 0.05

		if (canCoalesce && prev && prev.kind === 'text') {
			fragments[fragments.length - 1] = {
				...prev,
				text: prev.text + displayText,
				widthPt: prev.widthPt + item.widthPt,
			}
		}
		else {
			fragments.push(
				item.hyperlink
					? {
							kind: 'text',
							xPt: fragX,
							baselineYPt,
							widthPt: item.widthPt,
							ascentPt: item.ascentPt,
							descentPt: item.descentPt,
							text: displayText,
							style: item.style,
							hyperlink: item.hyperlink,
						}
					: {
							kind: 'text',
							xPt: fragX,
							baselineYPt,
							widthPt: item.widthPt,
							ascentPt: item.ascentPt,
							descentPt: item.descentPt,
							text: displayText,
							style: item.style,
						},
			)
		}

		if (isJustifyGap) {
			cumulativeJustifyShift += extraPerGapPt
		}
	}

	fragments = reorderLineFragmentsBidi(fragments, paragraph.style.bidi)

	return {
		pageBreakAfter,
		columnBreakAfter,
		line: {
			xPt: lineStartXPt,
			yPt: 0,
			widthPt: availableWidthPt,
			heightPt: lineHeightPt,
			baselineOffsetPt,
			align,
			isLastLine,
			fragments,
		},
	}
}

/**
 * Wraps a `ParagraphBlock` into positioned `WrappedParagraphLine`s relative to
 * the container's content box (`0 .. contentWidthPt`), respecting float exclusions and BiDi.
 */
export function layoutParagraphLines(
	paragraph: ParagraphBlock,
	measurer: TextMeasurer,
	contentWidthPt: number,
	defaultTabStopPt: number,
	fieldContext?: PageFieldContext,
	floatExclusions?: readonly FloatExclusion[],
): WrappedParagraphLine[] {
	const { leftPt, rightPt, firstLinePt } = paragraph.style.indent
	const baseRightEdgePt = Math.max(1, contentWidthPt - rightPt)
	const hangingTabStopPt = firstLinePt < 0 && leftPt > 0 ? leftPt : null
	const estLineHeightPt = Math.max(10, paragraph.style.defaultRunStyle.fontSizePt * 1.2)

	const getLineGeometry = (
		lineIndex: number,
		paraYPt: number,
	): { startXPt: number; rightEdgePt: number; availWidthPt: number } => {
		let startXPt = lineIndex === 0 ? leftPt + firstLinePt : leftPt
		let rightEdgePt = baseRightEdgePt

		if (floatExclusions && floatExclusions.length > 0) {
			const bandTop = paraYPt
			const bandBottom = paraYPt + estLineHeightPt
			const midX = contentWidthPt / 2

			for (const ex of floatExclusions) {
				if (ex.bottomPt <= bandTop + 0.5 || ex.topPt >= bandBottom - 0.5) {
					continue
				}
				const exCenter = (ex.leftPt + ex.rightPt) / 2
				if (exCenter <= midX) {
					startXPt = Math.max(startXPt, ex.rightPt)
				}
				else {
					rightEdgePt = Math.min(rightEdgePt, ex.leftPt)
				}
			}
		}

		const availWidthPt = Math.max(12, rightEdgePt - startXPt)
		return { startXPt, rightEdgePt: startXPt + availWidthPt, availWidthPt }
	}

	const wrappedLines: WrappedParagraphLine[] = []
	let lineIndex = 0
	let cumulativeYPt = 0
	let { startXPt, rightEdgePt: lineRightEdgePt, availWidthPt } = getLineGeometry(0, 0)
	let cursorXPt = startXPt
	let currentItems: PendingItem[] = []
	let activeTabAlign: TabStopAlignValue | null = null
	let activeTabStopXPt = 0
	let activeTabPrevRightXPt = 0
	let activeTabContentWidthPt = 0

	const resetActiveTab = (): void => {
		activeTabAlign = null
		activeTabStopXPt = 0
		activeTabPrevRightXPt = 0
		activeTabContentWidthPt = 0
	}

	const commitLine = (
		isLastLine: boolean,
		pageBreakAfter: boolean,
		columnBreakAfter: boolean,
	): void => {
		const finalized = finalizeLine(
			currentItems,
			startXPt,
			availWidthPt,
			paragraph,
			measurer,
			isLastLine,
			pageBreakAfter,
			columnBreakAfter,
		)
		wrappedLines.push(finalized)
		cumulativeYPt += finalized.line.heightPt
		lineIndex++
		const geom = getLineGeometry(lineIndex, cumulativeYPt)
		startXPt = geom.startXPt
		lineRightEdgePt = geom.rightEdgePt
		availWidthPt = geom.availWidthPt
		cursorXPt = startXPt
		currentItems = []
		resetActiveTab()
	}

	const doesWidthFitCurrentLine = (widthPt: number): boolean => {
		if (activeTabAlign === TabStopAlign.Right) {
			return activeTabPrevRightXPt + activeTabContentWidthPt + widthPt <= activeTabStopXPt + 0.01
		}
		if (activeTabAlign === TabStopAlign.Center) {
			const halfWidth = (activeTabContentWidthPt + widthPt) / 2
			const maxHalf = Math.min(
				activeTabStopXPt - activeTabPrevRightXPt,
				lineRightEdgePt - activeTabStopXPt,
			)
			return halfWidth <= maxHalf + 0.01
		}
		return cursorXPt + widthPt <= lineRightEdgePt + 0.01
	}

	const marker = paragraph.listMarker
	if (marker && marker.text.length > 0) {
		const markerMetrics = measurer.measure(marker.text, marker.style)
		currentItems.push({
			kind: 'text',
			text: marker.text,
			isWhitespace: false,
			xPt: cursorXPt,
			widthPt: markerMetrics.widthPt,
			ascentPt: markerMetrics.ascentPt,
			descentPt: markerMetrics.descentPt,
			style: marker.style,
		})
		cursorXPt += markerMetrics.widthPt

		if (marker.suffix === ListLevelSuffix.Tab) {
			const stop = resolveNextTabStop(
				cursorXPt,
				paragraph.style.tabs,
				defaultTabStopPt,
				hangingTabStopPt,
			)
			const nextX = Math.min(stop.positionPt, lineRightEdgePt)
			currentItems.push({
				kind: 'tab',
				text: '\t',
				isWhitespace: true,
				xPt: cursorXPt,
				widthPt: Math.max(0, nextX - cursorXPt),
				ascentPt: markerMetrics.ascentPt,
				descentPt: markerMetrics.descentPt,
				style: marker.style,
				tabAlign: stop.align,
				tabStopXPt: nextX,
			})
			cursorXPt = nextX
		}
		else if (marker.suffix === ListLevelSuffix.Space) {
			const spaceMetrics = measurer.measure(' ', marker.style)
			currentItems.push({
				kind: 'tab',
				text: ' ',
				isWhitespace: true,
				xPt: cursorXPt,
				widthPt: spaceMetrics.widthPt,
				ascentPt: spaceMetrics.ascentPt,
				descentPt: spaceMetrics.descentPt,
				style: marker.style,
			})
			cursorXPt += spaceMetrics.widthPt
		}
	}

	const appendTextTokens = (
		text: string,
		style: ResolvedRunStyle,
		hyperlink: HyperlinkTarget | undefined,
	): void => {
		const tokens = tokenizeForLineBreak(text)
		for (const token of tokens) {
			if (token.isWhitespace && currentItems.length === 0 && lineIndex > 0) {
				continue
			}

			const metrics = measurer.measure(token.text, style)
			const fitsCurrent = doesWidthFitCurrentLine(metrics.widthPt)

			if (!fitsCurrent && !token.isWhitespace && currentItems.length > 0) {
				commitLine(false, false, false)
			}

			const freshMetrics = measurer.measure(token.text, style)
			if (!token.isWhitespace && freshMetrics.widthPt > availWidthPt && currentItems.length === 0) {
				const parts = splitOversizedToken(token.text, style, measurer, availWidthPt)
				for (let p = 0; p < parts.length; p++) {
					const part = parts[p]!
					const partMetrics = measurer.measure(part, style)
					currentItems.push({
						kind: 'text',
						text: part,
						isWhitespace: false,
						xPt: cursorXPt,
						widthPt: partMetrics.widthPt,
						ascentPt: partMetrics.ascentPt,
						descentPt: partMetrics.descentPt,
						style,
						hyperlink,
					})
					cursorXPt += partMetrics.widthPt
					if (p < parts.length - 1) {
						commitLine(false, false, false)
					}
				}
				continue
			}

			currentItems.push({
				kind: 'text',
				text: token.text,
				isWhitespace: token.isWhitespace,
				xPt: cursorXPt,
				widthPt: freshMetrics.widthPt,
				ascentPt: freshMetrics.ascentPt,
				descentPt: freshMetrics.descentPt,
				style,
				hyperlink,
			})
			cursorXPt += freshMetrics.widthPt
			if (activeTabAlign !== null) {
				activeTabContentWidthPt += freshMetrics.widthPt
			}
		}
	}

	for (const inline of paragraph.inlines) {
		if (inline.style.vanish) {
			continue
		}

		if (inline.kind === 'break') {
			commitLine(
				true,
				inline.breakType === BreakType.Page,
				inline.breakType === BreakType.Column,
			)
			continue
		}

		if (inline.kind === 'tab') {
			let stop = resolveNextTabStop(
				cursorXPt,
				paragraph.style.tabs,
				defaultTabStopPt,
				hangingTabStopPt,
			)
			if (stop.positionPt > lineRightEdgePt + 0.01 && currentItems.length > 0) {
				commitLine(false, false, false)
				stop = resolveNextTabStop(
					cursorXPt,
					paragraph.style.tabs,
					defaultTabStopPt,
					hangingTabStopPt,
				)
			}
			const prevRightX = cursorXPt
			const targetX = Math.min(stop.positionPt, lineRightEdgePt)
			const metrics = measurer.measure(' ', inline.style)
			currentItems.push({
				kind: 'tab',
				text: '\t',
				isWhitespace: true,
				xPt: cursorXPt,
				widthPt: Math.max(0, targetX - cursorXPt),
				ascentPt: metrics.ascentPt,
				descentPt: metrics.descentPt,
				style: inline.style,
				hyperlink: inline.hyperlink,
				tabAlign: stop.align,
				tabStopXPt: targetX,
			})
			cursorXPt = targetX
			if (stop.align === TabStopAlign.Right || stop.align === TabStopAlign.Center) {
				activeTabAlign = stop.align
				activeTabStopXPt = targetX
				activeTabPrevRightXPt = prevRightX
				activeTabContentWidthPt = 0
			}
			else {
				resetActiveTab()
			}
			continue
		}

		if (inline.kind === 'image') {
			let drawW = inline.widthPt
			let drawH = inline.heightPt
			if (cursorXPt + drawW > lineRightEdgePt + 0.01 && currentItems.length > 0) {
				commitLine(false, false, false)
			}
			if (drawW > availWidthPt) {
				const ratio = availWidthPt / drawW
				drawW = availWidthPt
				drawH = drawH * ratio
			}
			currentItems.push({
				kind: 'image',
				text: '',
				isWhitespace: false,
				xPt: cursorXPt,
				widthPt: drawW,
				ascentPt: drawH,
				descentPt: 0,
				style: inline.style,
				hyperlink: inline.hyperlink,
				mediaId: inline.mediaId,
				altText: inline.altText,
			})
			cursorXPt += drawW
			continue
		}

		if (inline.kind === 'field') {
			let resolved = inline.fallbackText
			if (fieldContext) {
				resolved =
					inline.fieldKind === FieldKind.Page
						? String(fieldContext.pageNumber)
						: String(fieldContext.totalPages)
			}
			appendTextTokens(resolved, inline.style, inline.hyperlink)
			continue
		}

		appendTextTokens(inline.text, inline.style, inline.hyperlink)
	}

	if (currentItems.length > 0 || wrappedLines.length === 0) {
		commitLine(true, false, false)
	}

	return wrappedLines
}
