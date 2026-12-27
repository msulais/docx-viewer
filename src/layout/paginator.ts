import {
	AnchorHorizontalOrigin,
	AnchorVerticalOrigin,
	AnchorWrapMode,
	SectionBreakType,
} from '../model/document.ts'
import type {
	AnchoredImageNode,
	DocumentBlock,
	DocumentSection,
	DocxDocument,
	HeaderFooterContent,
	SectionProperties,
} from '../model/document.ts'
import type {
	LayoutBlock,
	LayoutFloatingImage,
	LayoutFragment,
	LayoutLine,
	LayoutPage,
	LayoutParagraphBlock,
	LayoutResult,
	TextMeasurer,
} from '../model/layout.ts'
import { layoutParagraphLines } from './paragraph.ts'
import type { FloatExclusion, PageFieldContext } from './paragraph.ts'
import { layoutFlowBlocks, measureTable } from './table.ts'

const PLACEHOLDER_HEIGHT_PT = 24

function samePageGeometry(a: SectionProperties, b: SectionProperties): boolean {
	return (
		a.widthPt === b.widthPt &&
		a.heightPt === b.heightPt &&
		a.margins.topPt === b.margins.topPt &&
		a.margins.rightPt === b.margins.rightPt &&
		a.margins.bottomPt === b.margins.bottomPt &&
		a.margins.leftPt === b.margins.leftPt &&
		a.columns === b.columns &&
		a.columnSpacePt === b.columnSpacePt
	)
}

function positionParagraphSlice(
	lines: readonly LayoutLine[],
	columnLeftPt: number,
	columnWidthPt: number,
	startYPt: number,
	style: LayoutParagraphBlock['style'],
): LayoutParagraphBlock {
	let y = startYPt
	const positionedLines: LayoutLine[] = []

	for (const line of lines) {
		const fragments: LayoutFragment[] = line.fragments.map(frag => {
			if (frag.kind === 'image') {
				return {
					...frag,
					xPt: columnLeftPt + frag.xPt,
					yPt: y + frag.yPt,
				}
			}
			return {
				...frag,
				xPt: columnLeftPt + frag.xPt,
				baselineYPt: y + frag.baselineYPt,
			}
		})

		positionedLines.push({
			...line,
			xPt: columnLeftPt + line.xPt,
			yPt: y,
			fragments,
		})
		y += line.heightPt
	}

	return {
		kind: 'paragraph',
		xPt: columnLeftPt + style.indent.leftPt,
		yPt: startYPt,
		widthPt: Math.max(1, columnWidthPt - style.indent.leftPt - style.indent.rightPt),
		heightPt: y - startYPt,
		style,
		lines: positionedLines,
	}
}

function shiftBlocks(blocks: readonly LayoutBlock[], dxPt: number, dyPt: number): LayoutBlock[] {
	return blocks.map(block => {
		if (block.kind === 'placeholder') {
			return { ...block, xPt: block.xPt + dxPt, yPt: block.yPt + dyPt }
		}
		if (block.kind === 'table') {
			return {
				...block,
				xPt: block.xPt + dxPt,
				yPt: block.yPt + dyPt,
				cells: block.cells.map(cell => ({
					...cell,
					xPt: cell.xPt + dxPt,
					yPt: cell.yPt + dyPt,
					blocks: shiftBlocks(cell.blocks, dxPt, dyPt),
				})),
			}
		}
		return {
			...block,
			xPt: block.xPt + dxPt,
			yPt: block.yPt + dyPt,
			lines: block.lines.map(line => ({
				...line,
				xPt: line.xPt + dxPt,
				yPt: line.yPt + dyPt,
				fragments: line.fragments.map(frag =>
					frag.kind === 'image'
						? { ...frag, xPt: frag.xPt + dxPt, yPt: frag.yPt + dyPt }
						: { ...frag, xPt: frag.xPt + dxPt, baselineYPt: frag.baselineYPt + dyPt },
				),
			})),
		}
	})
}

function selectHeaderFooter(
	section: DocumentSection,
	isFirstPageOfSection: boolean,
	pageNumber: number,
): { header?: HeaderFooterContent; footer?: HeaderFooterContent } {
	const hf = section.headersFooters
	if (!hf) {
		return {}
	}

	const isEven = pageNumber % 2 === 0
	let header = hf.defaultHeader
	let footer = hf.defaultFooter

	if (section.properties.differentFirstPage && isFirstPageOfSection) {
		header = hf.firstHeader
		footer = hf.firstFooter
	}
	else if (isEven) {
		header = hf.evenHeader ?? hf.defaultHeader
		footer = hf.evenFooter ?? hf.defaultFooter
	}

	return { header, footer }
}

function resolveAnchorPosition(
	anchor: AnchoredImageNode,
	props: SectionProperties,
	columnLeftPt: number,
	columnWidthPt: number,
	paragraphYPt: number,
): LayoutFloatingImage {
	const marginWidthPt = Math.max(1, props.widthPt - props.margins.leftPt - props.margins.rightPt)
	const marginHeightPt = Math.max(1, props.heightPt - props.margins.topPt - props.margins.bottomPt)

	let refX = columnLeftPt
	let refW = columnWidthPt
	if (anchor.horizontalOrigin === AnchorHorizontalOrigin.Page) {
		refX = 0
		refW = props.widthPt
	}
	else if (anchor.horizontalOrigin === AnchorHorizontalOrigin.Margin) {
		refX = props.margins.leftPt
		refW = marginWidthPt
	}

	let xPt: number
	if (anchor.horizontalAlign === 'center') {
		xPt = refX + (refW - anchor.widthPt) / 2
	}
	else if (anchor.horizontalAlign === 'right') {
		xPt = refX + refW - anchor.widthPt
	}
	else if (anchor.horizontalAlign === 'left') {
		xPt = refX
	}
	else {
		xPt = refX + anchor.horizontalOffsetPt
	}

	let refY = paragraphYPt
	let refH = marginHeightPt
	if (anchor.verticalOrigin === AnchorVerticalOrigin.Page) {
		refY = 0
		refH = props.heightPt
	}
	else if (anchor.verticalOrigin === AnchorVerticalOrigin.Margin) {
		refY = props.margins.topPt
		refH = marginHeightPt
	}

	let yPt: number
	if (anchor.verticalAlign === 'center') {
		yPt = refY + (refH - anchor.heightPt) / 2
	}
	else if (anchor.verticalAlign === 'bottom') {
		yPt = refY + refH - anchor.heightPt
	}
	else if (anchor.verticalAlign === 'top') {
		yPt = refY
	}
	else {
		yPt = refY + anchor.verticalOffsetPt
	}

	return {
		xPt,
		yPt,
		widthPt: anchor.widthPt,
		heightPt: anchor.heightPt,
		mediaId: anchor.mediaId,
		altText: anchor.altText,
		behindDoc: anchor.behindDoc,
		...(anchor.hyperlink ? { hyperlink: anchor.hyperlink } : {}),
	}
}

interface PageFloatBox {
	readonly topPt: number
	readonly bottomPt: number
	readonly leftPt: number
	readonly rightPt: number
}

interface DraftPage {
	readonly pageNumber: number
	readonly sectionIndex: number
	readonly isFirstPageOfSection: boolean
	readonly widthPt: number
	readonly heightPt: number
	readonly margins: SectionProperties['margins']
	readonly backgroundFloats: readonly LayoutFloatingImage[]
	readonly foregroundFloats: readonly LayoutFloatingImage[]
	readonly blocks: readonly LayoutBlock[]
}

function estimateBlockMinHeight(
	block: DocumentBlock | undefined,
	measurer: TextMeasurer,
	columnWidthPt: number,
	defaultTabStopPt: number,
): number {
	if (!block) {
		return 0
	}
	if (block.kind === 'unsupported') {
		return PLACEHOLDER_HEIGHT_PT
	}
	if (block.kind === 'table') {
		const measured = measureTable(block, measurer, columnWidthPt, defaultTabStopPt)
		return measured.rows[0]?.heightPt ?? 0
	}
	const wrapped = layoutParagraphLines(block, measurer, columnWidthPt, defaultTabStopPt)
	return wrapped[0]?.line.heightPt ?? 0
}

/**
 * Lays out and paginates an entire `DocxDocument` into pure geometric `LayoutPage[]`
 * (supporting multi-column flow, floating images, keepNext, widowControl, tables, and headers/footers).
 */
export function layoutDocument(doc: DocxDocument, measurer: TextMeasurer): LayoutResult {
	const draftPages: DraftPage[] = []
	let activeBlocks: LayoutBlock[] = []
	let activeBgFloats: LayoutFloatingImage[] = []
	let activeFgFloats: LayoutFloatingImage[] = []
	let activeFloatExclusions: PageFloatBox[] = []
	let activeSectionIndex = 0
	let activeProps: SectionProperties | null = null
	let activeIsFirstOfSection = true
	let activeColumnIndex = 0
	let columnBlockCount = 0
	let cursorYPt = 0
	let lastAfterSpacingPt = 0

	const flushPage = (): void => {
		if (!activeProps) {
			return
		}
		draftPages.push({
			pageNumber: draftPages.length + 1,
			sectionIndex: activeSectionIndex,
			isFirstPageOfSection: activeIsFirstOfSection,
			widthPt: activeProps.widthPt,
			heightPt: activeProps.heightPt,
			margins: activeProps.margins,
			backgroundFloats: activeBgFloats,
			foregroundFloats: activeFgFloats,
			blocks: activeBlocks,
		})
		activeBlocks = []
		activeBgFloats = []
		activeFgFloats = []
		activeFloatExclusions = []
	}

	const startNewPage = (
		sectionIndex: number,
		props: SectionProperties,
		isFirstOfSection: boolean,
	): void => {
		if (activeProps !== null) {
			flushPage()
		}
		activeSectionIndex = sectionIndex
		activeProps = props
		activeIsFirstOfSection = isFirstOfSection
		activeBlocks = []
		activeBgFloats = []
		activeFgFloats = []
		activeFloatExclusions = []
		activeColumnIndex = 0
		columnBlockCount = 0
		cursorYPt = props.margins.topPt
		lastAfterSpacingPt = 0
	}

	const advanceColumnOrPage = (sectionIndex: number, props: SectionProperties): void => {
		if (activeColumnIndex + 1 < props.columns) {
			activeColumnIndex++
			columnBlockCount = 0
			cursorYPt = props.margins.topPt
			lastAfterSpacingPt = 0
		}
		else {
			startNewPage(sectionIndex, props, false)
		}
	}

	for (let secIdx = 0; secIdx < doc.sections.length; secIdx++) {
		const section = doc.sections[secIdx]!
		const props = section.properties

		const canContinue =
			secIdx > 0 &&
			props.breakType === SectionBreakType.Continuous &&
			activeProps !== null &&
			samePageGeometry(activeProps, props)

		if (!canContinue) {
			startNewPage(secIdx, props, true)
		}
		else {
			activeSectionIndex = secIdx
		}

		const fullContentWidthPt = Math.max(
			1,
			props.widthPt - props.margins.leftPt - props.margins.rightPt,
		)
		const columns = Math.max(1, props.columns)
		const totalGapsPt = (columns - 1) * props.columnSpacePt
		const columnWidthPt = Math.max(1, (fullContentWidthPt - totalGapsPt) / columns)
		const contentBottomPt = props.heightPt - props.margins.bottomPt
		const maxContentHeightPt = Math.max(1, contentBottomPt - props.margins.topPt)

		const getColumnLeftPt = (): number =>
			props.margins.leftPt + activeColumnIndex * (columnWidthPt + props.columnSpacePt)

		const getParagraphExclusions = (paraStartYPt: number, colLeftPt: number): FloatExclusion[] => {
			const result: FloatExclusion[] = []
			for (const ex of activeFloatExclusions) {
				if (ex.rightPt <= colLeftPt || ex.leftPt >= colLeftPt + columnWidthPt) {
					continue
				}
				result.push({
					topPt: ex.topPt - paraStartYPt,
					bottomPt: ex.bottomPt - paraStartYPt,
					leftPt: Math.max(0, ex.leftPt - colLeftPt),
					rightPt: Math.min(columnWidthPt, ex.rightPt - colLeftPt),
				})
			}
			return result
		}

		for (let blockIdx = 0; blockIdx < section.blocks.length; blockIdx++) {
			const block = section.blocks[blockIdx]!

			if (block.kind === 'unsupported') {
				const topGap = columnBlockCount === 0 ? 0 : Math.max(lastAfterSpacingPt, 6)
				if (
					columnBlockCount > 0 &&
					cursorYPt + topGap + PLACEHOLDER_HEIGHT_PT > contentBottomPt
				) {
					advanceColumnOrPage(secIdx, props)
				}
				const yPt = columnBlockCount === 0 ? cursorYPt : cursorYPt + topGap
				activeBlocks.push({
					kind: 'placeholder',
					xPt: getColumnLeftPt(),
					yPt,
					widthPt: columnWidthPt,
					heightPt: PLACEHOLDER_HEIGHT_PT,
					label: `Unsupported block <${block.tagName}>`,
				})
				columnBlockCount++
				cursorYPt = yPt + PLACEHOLDER_HEIGHT_PT
				lastAfterSpacingPt = 6
				continue
			}

			if (block.kind === 'table') {
				const measured = measureTable(block, measurer, columnWidthPt, doc.defaultTabStopPt)
				if (measured.rows.length === 0) {
					continue
				}

				const headerRowIndices: number[] = []
				for (const row of measured.rows) {
					if (row.isHeader) {
						headerRowIndices.push(row.rowIndex)
					}
					else {
						break
					}
				}

				const topGap = columnBlockCount === 0 ? 0 : lastAfterSpacingPt
				let sliceOriginY = cursorYPt + topGap
				let sliceRowIndices: number[] = []
				let sliceHeight = 0

				const commitTableSlice = (): void => {
					if (sliceRowIndices.length === 0) {
						return
					}
					const tbl = measured.buildSlice(sliceRowIndices, getColumnLeftPt(), sliceOriginY)
					activeBlocks.push(tbl)
					columnBlockCount++
					cursorYPt = sliceOriginY + tbl.heightPt
					sliceRowIndices = []
					sliceHeight = 0
				}

				for (let r = 0; r < measured.rows.length; r++) {
					const row = measured.rows[r]!
					const overflows = sliceOriginY + sliceHeight + row.heightPt > contentBottomPt + 0.01

					if (overflows && (columnBlockCount > 0 || sliceRowIndices.length > 0)) {
						commitTableSlice()
						advanceColumnOrPage(secIdx, props)
						sliceOriginY = cursorYPt
						sliceRowIndices = []
						sliceHeight = 0

						if (headerRowIndices.length > 0 && r >= headerRowIndices.length) {
							let headersHeight = 0
							for (const hIdx of headerRowIndices) {
								headersHeight += measured.rows[hIdx]!.heightPt
							}
							if (headersHeight + row.heightPt <= maxContentHeightPt) {
								for (const hIdx of headerRowIndices) {
									sliceRowIndices.push(hIdx)
									sliceHeight += measured.rows[hIdx]!.heightPt
								}
							}
						}
					}

					sliceRowIndices.push(row.rowIndex)
					sliceHeight += row.heightPt
				}

				commitTableSlice()
				lastAfterSpacingPt = 0
				continue
			}

			if (block.style.pageBreakBefore && activeBlocks.length > 0) {
				startNewPage(secIdx, props, false)
			}

			const spacingBefore =
				columnBlockCount === 0
					? 0
					: Math.max(lastAfterSpacingPt, block.style.spacing.beforePt)
			let paraStartYPt = cursorYPt + spacingBefore

			// Register anchored floating images attached to this paragraph.
			if (block.anchors && block.anchors.length > 0) {
				const colLeft = getColumnLeftPt()
				for (const anchor of block.anchors) {
					const placed = resolveAnchorPosition(
						anchor,
						props,
						colLeft,
						columnWidthPt,
						paraStartYPt,
					)
					if (placed.behindDoc) {
						activeBgFloats.push(placed)
					}
					else {
						activeFgFloats.push(placed)
					}

					if (anchor.wrapMode === AnchorWrapMode.Square) {
						activeFloatExclusions.push({
							topPt: placed.yPt - anchor.distTopPt,
							bottomPt: placed.yPt + placed.heightPt + anchor.distBottomPt,
							leftPt: placed.xPt - anchor.distLeftPt,
							rightPt: placed.xPt + placed.widthPt + anchor.distRightPt,
						})
					}
					else if (anchor.wrapMode === AnchorWrapMode.TopAndBottom) {
						const afterFloatY = placed.yPt + placed.heightPt + anchor.distBottomPt
						if (afterFloatY > paraStartYPt) {
							paraStartYPt = afterFloatY
						}
					}
				}
			}

			const exclusions = getParagraphExclusions(paraStartYPt, getColumnLeftPt())
			const wrapped = layoutParagraphLines(
				block,
				measurer,
				columnWidthPt,
				doc.defaultTabStopPt,
				undefined,
				exclusions,
			)

			const totalParagraphHeight = wrapped.reduce((sum, w) => sum + w.line.heightPt, 0)

			// keepNext: keep heading/paragraph together with at least the first line of the next block.
			if (block.style.keepNext && columnBlockCount > 0 && blockIdx + 1 < section.blocks.length) {
				const nextBlock = section.blocks[blockIdx + 1]
				const nextMinH = estimateBlockMinHeight(
					nextBlock,
					measurer,
					columnWidthPt,
					doc.defaultTabStopPt,
				)
				const nextGap =
					nextBlock?.kind === 'paragraph'
						? Math.max(block.style.spacing.afterPt, nextBlock.style.spacing.beforePt)
						: block.style.spacing.afterPt
				const neededWithNext = totalParagraphHeight + nextGap + nextMinH
				if (
					paraStartYPt + neededWithNext > contentBottomPt + 0.01 &&
					neededWithNext <= maxContentHeightPt
				) {
					advanceColumnOrPage(secIdx, props)
					paraStartYPt = cursorYPt
				}
			}

			// keepLines: keep paragraph lines together if the whole paragraph fits on a fresh column.
			if (
				block.style.keepLines &&
				columnBlockCount > 0 &&
				paraStartYPt + totalParagraphHeight > contentBottomPt + 0.01 &&
				totalParagraphHeight <= maxContentHeightPt
			) {
				advanceColumnOrPage(secIdx, props)
				paraStartYPt = cursorYPt
			}

			// widowControl: avoid leaving a 1-line orphan at bottom or 1-line widow at top (>= 4 lines).
			let forceSplitIndex: number | null = null
			if (
				block.style.widowControl &&
				wrapped.length >= 4 &&
				!wrapped.some(w => w.pageBreakAfter || w.columnBreakAfter)
			) {
				let fitCount = 0
				let accH = 0
				for (const item of wrapped) {
					if (paraStartYPt + accH + item.line.heightPt <= contentBottomPt + 0.01) {
						accH += item.line.heightPt
						fitCount++
					}
					else {
						break
					}
				}
				if (fitCount === 1 && columnBlockCount > 0) {
					// Orphan prevention: move entire paragraph start to next column/page
					advanceColumnOrPage(secIdx, props)
					paraStartYPt = cursorYPt
				}
				else if (fitCount === wrapped.length - 1 && fitCount >= 3) {
					// Widow prevention: pull second-to-last line onto the next column/page
					forceSplitIndex = fitCount - 1
				}
			}

			let sliceLines: LayoutLine[] = []
			let sliceStartYPt = paraStartYPt
			let sliceHeightPt = 0

			const commitSlice = (): void => {
				if (sliceLines.length === 0) {
					return
				}
				const positioned = positionParagraphSlice(
					sliceLines,
					getColumnLeftPt(),
					columnWidthPt,
					sliceStartYPt,
					block.style,
				)
				activeBlocks.push(positioned)
				columnBlockCount++
				cursorYPt = sliceStartYPt + positioned.heightPt
				sliceLines = []
				sliceHeightPt = 0
			}

			for (let i = 0; i < wrapped.length; i++) {
				const item = wrapped[i]!
				const lineHeight = item.line.heightPt
				const hitForcedSplit = forceSplitIndex !== null && i === forceSplitIndex
				const overflows = sliceStartYPt + sliceHeightPt + lineHeight > contentBottomPt + 0.01

				if ((hitForcedSplit || overflows) && (columnBlockCount > 0 || sliceLines.length > 0)) {
					commitSlice()
					advanceColumnOrPage(secIdx, props)
					sliceStartYPt = cursorYPt
					sliceHeightPt = 0
				}

				sliceLines.push(item.line)
				sliceHeightPt += lineHeight

				if (item.pageBreakAfter) {
					commitSlice()
					startNewPage(secIdx, props, false)
					sliceStartYPt = cursorYPt
					sliceHeightPt = 0
				}
				else if (item.columnBreakAfter) {
					commitSlice()
					advanceColumnOrPage(secIdx, props)
					sliceStartYPt = cursorYPt
					sliceHeightPt = 0
				}
			}

			commitSlice()
			lastAfterSpacingPt = block.style.spacing.afterPt
		}
	}

	if (activeProps !== null && (activeBlocks.length > 0 || draftPages.length === 0)) {
		flushPage()
	}

	const totalPages = draftPages.length
	const pages: LayoutPage[] = draftPages.map(draft => {
		const section = doc.sections[draft.sectionIndex]
		const fieldCtx: PageFieldContext = {
			pageNumber: draft.pageNumber,
			totalPages,
		}
		const contentLeftPt = draft.margins.leftPt
		const contentWidthPt = Math.max(
			1,
			draft.widthPt - draft.margins.leftPt - draft.margins.rightPt,
		)

		let headerBlocks: LayoutBlock[] = []
		let footerBlocks: LayoutBlock[] = []

		if (section) {
			const { header, footer } = selectHeaderFooter(
				section,
				draft.isFirstPageOfSection,
				draft.pageNumber,
			)
			if (header && header.blocks.length > 0) {
				const flowed = layoutFlowBlocks(
					header.blocks,
					measurer,
					contentWidthPt,
					doc.defaultTabStopPt,
					fieldCtx,
				)
				headerBlocks = shiftBlocks(flowed.blocks, contentLeftPt, draft.margins.headerPt)
			}
			if (footer && footer.blocks.length > 0) {
				const flowed = layoutFlowBlocks(
					footer.blocks,
					measurer,
					contentWidthPt,
					doc.defaultTabStopPt,
					fieldCtx,
				)
				const footerY = Math.max(
					draft.heightPt - draft.margins.bottomPt,
					draft.heightPt - draft.margins.footerPt - flowed.totalHeightPt,
				)
				footerBlocks = shiftBlocks(flowed.blocks, contentLeftPt, footerY)
			}
		}

		return {
			pageNumber: draft.pageNumber,
			sectionIndex: draft.sectionIndex,
			widthPt: draft.widthPt,
			heightPt: draft.heightPt,
			margins: draft.margins,
			headerBlocks,
			footerBlocks,
			...(draft.backgroundFloats.length > 0
				? { backgroundFloats: draft.backgroundFloats }
				: {}),
			...(draft.foregroundFloats.length > 0
				? { foregroundFloats: draft.foregroundFloats }
				: {}),
			blocks: draft.blocks,
		}
	})

	return {
		pages,
		totalPages,
	}
}
