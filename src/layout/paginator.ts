import { SectionBreakType } from '../model/document.ts'
import type {
	DocumentSection,
	DocxDocument,
	HeaderFooterContent,
	SectionProperties,
} from '../model/document.ts'
import type {
	LayoutBlock,
	LayoutFragment,
	LayoutLine,
	LayoutPage,
	LayoutParagraphBlock,
	LayoutResult,
	TextMeasurer,
} from '../model/layout.ts'
import { layoutParagraphLines } from './paragraph.ts'
import type { PageFieldContext } from './paragraph.ts'
import { layoutFlowBlocks, measureTable } from './table.ts'

const PLACEHOLDER_HEIGHT_PT = 24

function samePageGeometry(a: SectionProperties, b: SectionProperties): boolean {
	return (
		a.widthPt === b.widthPt &&
		a.heightPt === b.heightPt &&
		a.margins.topPt === b.margins.topPt &&
		a.margins.rightPt === b.margins.rightPt &&
		a.margins.bottomPt === b.margins.bottomPt &&
		a.margins.leftPt === b.margins.leftPt
	)
}

function positionParagraphSlice(
	lines: readonly LayoutLine[],
	contentLeftPt: number,
	contentWidthPt: number,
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
					xPt: contentLeftPt + frag.xPt,
					yPt: y + frag.yPt,
				}
			}
			return {
				...frag,
				xPt: contentLeftPt + frag.xPt,
				baselineYPt: y + frag.baselineYPt,
			}
		})

		positionedLines.push({
			...line,
			xPt: contentLeftPt + line.xPt,
			yPt: y,
			fragments,
		})
		y += line.heightPt
	}

	return {
		kind: 'paragraph',
		xPt: contentLeftPt + style.indent.leftPt,
		yPt: startYPt,
		widthPt: Math.max(1, contentWidthPt - style.indent.leftPt - style.indent.rightPt),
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

interface DraftPage {
	readonly pageNumber: number
	readonly sectionIndex: number
	readonly isFirstPageOfSection: boolean
	readonly widthPt: number
	readonly heightPt: number
	readonly margins: SectionProperties['margins']
	readonly blocks: readonly LayoutBlock[]
}

/**
 * Lays out and paginates an entire `DocxDocument` into pure geometric `LayoutPage[]`
 * (including tables with repeating header rows, section headers/footers, and PAGE/NUMPAGES fields).
 */
export function layoutDocument(doc: DocxDocument, measurer: TextMeasurer): LayoutResult {
	const draftPages: DraftPage[] = []
	let activeBlocks: LayoutBlock[] = []
	let activeSectionIndex = 0
	let activeProps: SectionProperties | null = null
	let activeIsFirstOfSection = true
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
			blocks: activeBlocks,
		})
		activeBlocks = []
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
		cursorYPt = props.margins.topPt
		lastAfterSpacingPt = 0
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

		const contentLeftPt = props.margins.leftPt
		const contentWidthPt = Math.max(1, props.widthPt - props.margins.leftPt - props.margins.rightPt)
		const contentBottomPt = props.heightPt - props.margins.bottomPt
		const maxContentHeightPt = Math.max(1, contentBottomPt - props.margins.topPt)

		for (const block of section.blocks) {
			if (block.kind === 'unsupported') {
				const topGap = activeBlocks.length === 0 ? 0 : Math.max(lastAfterSpacingPt, 6)
				if (
					activeBlocks.length > 0 &&
					cursorYPt + topGap + PLACEHOLDER_HEIGHT_PT > contentBottomPt
				) {
					startNewPage(secIdx, props, false)
				}
				const yPt = activeBlocks.length === 0 ? cursorYPt : cursorYPt + topGap
				activeBlocks.push({
					kind: 'placeholder',
					xPt: contentLeftPt,
					yPt,
					widthPt: contentWidthPt,
					heightPt: PLACEHOLDER_HEIGHT_PT,
					label: `Unsupported block <${block.tagName}>`,
				})
				cursorYPt = yPt + PLACEHOLDER_HEIGHT_PT
				lastAfterSpacingPt = 6
				continue
			}

			if (block.kind === 'table') {
				const measured = measureTable(block, measurer, contentWidthPt, doc.defaultTabStopPt)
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

				const topGap = activeBlocks.length === 0 ? 0 : lastAfterSpacingPt
				let sliceOriginY = cursorYPt + topGap
				let sliceRowIndices: number[] = []
				let sliceHeight = 0

				const commitTableSlice = (): void => {
					if (sliceRowIndices.length === 0) {
						return
					}
					const tbl = measured.buildSlice(sliceRowIndices, contentLeftPt, sliceOriginY)
					activeBlocks.push(tbl)
					cursorYPt = sliceOriginY + tbl.heightPt
					sliceRowIndices = []
					sliceHeight = 0
				}

				for (let r = 0; r < measured.rows.length; r++) {
					const row = measured.rows[r]!
					const overflows = sliceOriginY + sliceHeight + row.heightPt > contentBottomPt + 0.01

					if (overflows && (activeBlocks.length > 0 || sliceRowIndices.length > 0)) {
						commitTableSlice()
						startNewPage(secIdx, props, false)
						sliceOriginY = cursorYPt
						sliceRowIndices = []
						sliceHeight = 0

						// Repeat leading tblHeader rows on continuation pages when space allows.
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

			const wrapped = layoutParagraphLines(
				block,
				measurer,
				contentWidthPt,
				doc.defaultTabStopPt,
			)

			const spacingBefore =
				activeBlocks.length === 0
					? 0
					: Math.max(lastAfterSpacingPt, block.style.spacing.beforePt)

			const totalParagraphHeight = wrapped.reduce((sum, w) => sum + w.line.heightPt, 0)
			if (
				block.style.keepLines &&
				activeBlocks.length > 0 &&
				cursorYPt + spacingBefore + totalParagraphHeight > contentBottomPt &&
				totalParagraphHeight <= maxContentHeightPt
			) {
				startNewPage(secIdx, props, false)
			}

			let appliedTopGap = activeBlocks.length === 0 ? 0 : spacingBefore
			let sliceLines: LayoutLine[] = []
			let sliceStartYPt = cursorYPt + appliedTopGap
			let sliceHeightPt = 0

			const commitSlice = (): void => {
				if (sliceLines.length === 0) {
					return
				}
				const positioned = positionParagraphSlice(
					sliceLines,
					contentLeftPt,
					contentWidthPt,
					sliceStartYPt,
					block.style,
				)
				activeBlocks.push(positioned)
				cursorYPt = sliceStartYPt + positioned.heightPt
				sliceLines = []
				sliceHeightPt = 0
			}

			for (let i = 0; i < wrapped.length; i++) {
				const item = wrapped[i]!
				const lineHeight = item.line.heightPt
				const overflowsPage = sliceStartYPt + sliceHeightPt + lineHeight > contentBottomPt + 0.01

				if (overflowsPage && (activeBlocks.length > 0 || sliceLines.length > 0)) {
					commitSlice()
					startNewPage(secIdx, props, false)
					appliedTopGap = 0
					sliceStartYPt = cursorYPt
					sliceHeightPt = 0
				}

				sliceLines.push(item.line)
				sliceHeightPt += lineHeight

				if (item.pageBreakAfter) {
					commitSlice()
					startNewPage(secIdx, props, false)
					appliedTopGap = 0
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
			blocks: draft.blocks,
		}
	})

	return {
		pages,
		totalPages,
	}
}
