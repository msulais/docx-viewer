import {
	BreakType,
	FieldKind,
	PageOrientation,
	SectionBreakType,
} from '../model/document.ts'
import type {
	AnchoredImageNode,
	BreakTypeValue,
	DocumentBlock,
	DocumentSection,
	DocxDocument,
	DocxTheme,
	FieldKindValue,
	HeaderFooterContent,
	HyperlinkTarget,
	InlineNode,
	MediaAsset,
	PageOrientationValue,
	ParagraphBlock,
	SectionBreakTypeValue,
	SectionHeadersFooters,
	SectionProperties,
} from '../model/document.ts'
import type { ResolvedRunStyle } from '../model/style.ts'
import { OpcError, OpcPackage } from '../opc/package.ts'
import { OpcRelationshipKind } from '../opc/relationships.ts'
import type { OpcRelationship } from '../opc/relationships.ts'
import { getTextContent } from '../opc/xml.ts'
import type { XmlElement } from '../opc/xml.ts'
import { loadEmbeddedFonts } from './fonts.ts'
import { parseAnchoredDrawing, parseInlineDrawing } from './media.ts'
import { NumberingRegistry, NumberingTracker } from './numbering.ts'
import { StyleRegistry } from './styles.ts'
import { parseTableElement } from './table.ts'
import { loadDocxTheme } from './theme.ts'
import { parseIntAttr, parseTwipsToPt } from './units.ts'
import {
	attrByAnyLocalName,
	attrByLocalName,
	childByLocalName,
	childrenByLocalName,
	parseOnOffElement,
} from './xml-helpers.ts'

const DEFAULT_PAGE_WIDTH_PT = 612 // 8.5 in (US Letter)
const DEFAULT_PAGE_HEIGHT_PT = 792 // 11 in (US Letter)
const DEFAULT_MARGIN_PT = 72 // 1 in
const DEFAULT_HEADER_FOOTER_PT = 36 // 0.5 in
const DEFAULT_TAB_STOP_PT = 36 // 720 twips (0.5 in)

/** Default US Letter section geometry used when `<w:sectPr>` omits fields. */
export const DEFAULT_SECTION_PROPERTIES: SectionProperties = {
	widthPt: DEFAULT_PAGE_WIDTH_PT,
	heightPt: DEFAULT_PAGE_HEIGHT_PT,
	orientation: PageOrientation.Portrait,
	margins: {
		topPt: DEFAULT_MARGIN_PT,
		rightPt: DEFAULT_MARGIN_PT,
		bottomPt: DEFAULT_MARGIN_PT,
		leftPt: DEFAULT_MARGIN_PT,
		headerPt: DEFAULT_HEADER_FOOTER_PT,
		footerPt: DEFAULT_HEADER_FOOTER_PT,
		gutterPt: 0,
	},
	breakType: SectionBreakType.NextPage,
	columns: 1,
	columnSpacePt: 36,
	differentFirstPage: false,
}

function mapSectionBreakType(raw: string | undefined): SectionBreakTypeValue {
	const lower = raw?.toLowerCase()
	if (lower === 'continuous') {
		return SectionBreakType.Continuous
	}
	if (lower === 'evenpage') {
		return SectionBreakType.EvenPage
	}
	if (lower === 'oddpage') {
		return SectionBreakType.OddPage
	}
	return SectionBreakType.NextPage
}

function mapBreakType(raw: string | undefined): BreakTypeValue {
	const lower = raw?.toLowerCase()
	if (lower === 'page') {
		return BreakType.Page
	}
	if (lower === 'column') {
		return BreakType.Column
	}
	return BreakType.Line
}

function parseFieldKindFromInstr(instr: string): FieldKindValue | undefined {
	const token = instr.trim().split(/\s+/)[0]?.toUpperCase()
	if (token === 'PAGE') {
		return FieldKind.Page
	}
	if (token === 'NUMPAGES') {
		return FieldKind.NumPages
	}
	return undefined
}

/** Parses a WordprocessingML `<w:sectPr>` element into normalized `SectionProperties`. */
export function parseSectionProperties(sectPr: XmlElement | undefined): SectionProperties {
	if (!sectPr) {
		return DEFAULT_SECTION_PROPERTIES
	}

	const pgSz = childByLocalName(sectPr, 'pgSz')
	const widthPt = (pgSz ? parseTwipsToPt(attrByLocalName(pgSz, 'w')) : undefined) ??
		DEFAULT_PAGE_WIDTH_PT
	const heightPt = (pgSz ? parseTwipsToPt(attrByLocalName(pgSz, 'h')) : undefined) ??
		DEFAULT_PAGE_HEIGHT_PT
	const rawOrient = pgSz ? attrByLocalName(pgSz, 'orient')?.toLowerCase() : undefined
	const orientation: PageOrientationValue =
		rawOrient === 'landscape' ? PageOrientation.Landscape : PageOrientation.Portrait

	const pgMar = childByLocalName(sectPr, 'pgMar')
	const margins = {
		topPt: (pgMar ? parseTwipsToPt(attrByLocalName(pgMar, 'top')) : undefined) ??
			DEFAULT_MARGIN_PT,
		rightPt: (pgMar ? parseTwipsToPt(attrByLocalName(pgMar, 'right')) : undefined) ??
			DEFAULT_MARGIN_PT,
		bottomPt: (pgMar ? parseTwipsToPt(attrByLocalName(pgMar, 'bottom')) : undefined) ??
			DEFAULT_MARGIN_PT,
		leftPt: (pgMar ? parseTwipsToPt(attrByLocalName(pgMar, 'left')) : undefined) ??
			DEFAULT_MARGIN_PT,
		headerPt: (pgMar ? parseTwipsToPt(attrByLocalName(pgMar, 'header')) : undefined) ??
			DEFAULT_HEADER_FOOTER_PT,
		footerPt: (pgMar ? parseTwipsToPt(attrByLocalName(pgMar, 'footer')) : undefined) ??
			DEFAULT_HEADER_FOOTER_PT,
		gutterPt: (pgMar ? parseTwipsToPt(attrByLocalName(pgMar, 'gutter')) : undefined) ?? 0,
	}

	const typeEl = childByLocalName(sectPr, 'type')
	const breakType = mapSectionBreakType(typeEl ? attrByLocalName(typeEl, 'val') : undefined)

	const colsEl = childByLocalName(sectPr, 'cols')
	const columns = Math.max(1, (colsEl ? parseIntAttr(attrByLocalName(colsEl, 'num')) : undefined) ?? 1)
	const columnSpacePt =
		(colsEl ? parseTwipsToPt(attrByLocalName(colsEl, 'space')) : undefined) ?? 36

	const differentFirstPage = parseOnOffElement(childByLocalName(sectPr, 'titlePg')) ?? false

	return {
		widthPt,
		heightPt,
		orientation,
		margins,
		breakType,
		columns,
		columnSpacePt,
		differentFirstPage,
	}
}

interface ComplexFieldState {
	phase: 'idle' | 'instr' | 'result'
	instr: string
	resultNodes: InlineNode[]
	style?: ResolvedRunStyle
	hyperlink?: HyperlinkTarget
}

function createFieldState(): ComplexFieldState {
	return { phase: 'idle', instr: '', resultNodes: [] }
}

function finalizeComplexField(field: ComplexFieldState, out: InlineNode[]): void {
	const kind = parseFieldKindFromInstr(field.instr)
	if (kind) {
		const firstText = field.resultNodes.find(n => n.kind === 'text')
		const fallbackText =
			firstText && firstText.kind === 'text' ? firstText.text : '1'
		const style = firstText?.style ?? field.style
		if (style) {
			out.push(
				field.hyperlink
					? {
							kind: 'field',
							fieldKind: kind,
							fallbackText,
							style,
							hyperlink: field.hyperlink,
						}
					: { kind: 'field', fieldKind: kind, fallbackText, style },
			)
		}
	}
	else {
		for (const node of field.resultNodes) {
			out.push(node)
		}
	}

	field.phase = 'idle'
	field.instr = ''
	field.resultNodes = []
	field.style = undefined
	field.hyperlink = undefined
}

function parseRunInto(
	rEl: XmlElement,
	paragraphStyleId: string | null,
	styles: StyleRegistry,
	relsById: ReadonlyMap<string, OpcRelationship>,
	referencedMedia: Set<string>,
	hyperlink: HyperlinkTarget | undefined,
	fieldState: ComplexFieldState,
	anchors: AnchoredImageNode[],
	out: InlineNode[],
): void {
	const rPrEl = childByLocalName(rEl, 'rPr')
	const style = styles.resolveRunStyle(paragraphStyleId, rPrEl)

	const targetOut = (): InlineNode[] => (fieldState.phase === 'result' ? fieldState.resultNodes : out)

	let bufferedText = ''
	const flushText = (): void => {
		if (bufferedText.length > 0 && fieldState.phase !== 'instr') {
			targetOut().push(
				hyperlink
					? { kind: 'text', text: bufferedText, style, hyperlink }
					: { kind: 'text', text: bufferedText, style },
			)
		}
		bufferedText = ''
	}

	for (const child of childrenByLocalName(rEl)) {
		if (child.localName === 'fldChar') {
			flushText()
			const charType = attrByLocalName(child, 'fldCharType')?.toLowerCase()
			if (charType === 'begin') {
				fieldState.phase = 'instr'
				fieldState.instr = ''
				fieldState.resultNodes = []
				fieldState.style = style
				fieldState.hyperlink = hyperlink
			}
			else if (charType === 'separate' && fieldState.phase === 'instr') {
				fieldState.phase = 'result'
			}
			else if (charType === 'end' && fieldState.phase !== 'idle') {
				finalizeComplexField(fieldState, out)
			}
			continue
		}

		if (child.localName === 'instrText') {
			if (fieldState.phase === 'instr') {
				fieldState.instr += getTextContent(child)
			}
			continue
		}

		if (fieldState.phase === 'instr') {
			continue
		}

		if (child.localName === 't') {
			bufferedText += getTextContent(child)
		}
		else if (child.localName === 'noBreakHyphen') {
			bufferedText += '\u2011'
		}
		else if (child.localName === 'softHyphen') {
			bufferedText += '\u00AD'
		}
		else if (child.localName === 'tab') {
			flushText()
			targetOut().push(hyperlink ? { kind: 'tab', style, hyperlink } : { kind: 'tab', style })
		}
		else if (child.localName === 'br') {
			flushText()
			targetOut().push({
				kind: 'break',
				breakType: mapBreakType(attrByLocalName(child, 'type')),
				style,
			})
		}
		else if (child.localName === 'cr') {
			flushText()
			targetOut().push({ kind: 'break', breakType: BreakType.Line, style })
		}
		else if (child.localName === 'drawing') {
			const img = parseInlineDrawing(child, relsById, style, hyperlink)
			if (img) {
				flushText()
				referencedMedia.add(img.mediaId)
				targetOut().push(img)
			}
			else {
				const anchored = parseAnchoredDrawing(child, relsById, hyperlink)
				if (anchored) {
					referencedMedia.add(anchored.mediaId)
					anchors.push(anchored)
				}
			}
		}
		else if (child.localName === 'AlternateContent') {
			const choice = childByLocalName(child, 'Choice')
			const fallback = childByLocalName(child, 'Fallback')
			const drawing =
				(choice ? childByLocalName(choice, 'drawing') : undefined) ??
				(fallback ? childByLocalName(fallback, 'drawing') : undefined)
			if (drawing) {
				const img = parseInlineDrawing(drawing, relsById, style, hyperlink)
				if (img) {
					flushText()
					referencedMedia.add(img.mediaId)
					targetOut().push(img)
				}
				else {
					const anchored = parseAnchoredDrawing(drawing, relsById, hyperlink)
					if (anchored) {
						referencedMedia.add(anchored.mediaId)
						anchors.push(anchored)
					}
				}
			}
		}
	}

	flushText()
}

function parseParagraphInlineContainer(
	container: XmlElement,
	paragraphStyleId: string | null,
	styles: StyleRegistry,
	relsById: ReadonlyMap<string, OpcRelationship>,
	referencedMedia: Set<string>,
	hyperlink: HyperlinkTarget | undefined,
	fieldState: ComplexFieldState,
	anchors: AnchoredImageNode[],
	out: InlineNode[],
): void {
	for (const child of childrenByLocalName(container)) {
		if (child.localName === 'r') {
			parseRunInto(
				child,
				paragraphStyleId,
				styles,
				relsById,
				referencedMedia,
				hyperlink,
				fieldState,
				anchors,
				out,
			)
		}
		else if (child.localName === 'fldSimple') {
			const instr = attrByLocalName(child, 'instr') ?? ''
			const fieldKind = parseFieldKindFromInstr(instr)
			if (fieldKind) {
				const fallbackText = getTextContent(child).trim() || '1'
				const firstRun = childByLocalName(child, 'r')
				const rPr = firstRun ? childByLocalName(firstRun, 'rPr') : undefined
				const style = styles.resolveRunStyle(paragraphStyleId, rPr)
				out.push(
					hyperlink
						? { kind: 'field', fieldKind, fallbackText, style, hyperlink }
						: { kind: 'field', fieldKind, fallbackText, style },
				)
			}
			else {
				parseParagraphInlineContainer(
					child,
					paragraphStyleId,
					styles,
					relsById,
					referencedMedia,
					hyperlink,
					fieldState,
					anchors,
					out,
				)
			}
		}
		else if (child.localName === 'hyperlink') {
			const relId = attrByLocalName(child, 'id')
			const rel = relId ? relsById.get(relId) : undefined
			const target: HyperlinkTarget = {
				url: rel ? rel.target : null,
				anchor: attrByLocalName(child, 'anchor') ?? null,
				tooltip: attrByLocalName(child, 'tooltip') ?? null,
			}
			parseParagraphInlineContainer(
				child,
				paragraphStyleId,
				styles,
				relsById,
				referencedMedia,
				target,
				fieldState,
				anchors,
				out,
			)
		}
		else if (child.localName === 'ins' || child.localName === 'smartTag') {
			parseParagraphInlineContainer(
				child,
				paragraphStyleId,
				styles,
				relsById,
				referencedMedia,
				hyperlink,
				fieldState,
				anchors,
				out,
			)
		}
		else if (child.localName === 'sdt') {
			const sdtContent = childByLocalName(child, 'sdtContent')
			if (sdtContent) {
				parseParagraphInlineContainer(
					sdtContent,
					paragraphStyleId,
					styles,
					relsById,
					referencedMedia,
					hyperlink,
					fieldState,
					anchors,
					out,
				)
			}
		}
	}
}

function hasDirectIndentAttr(pPrEl: XmlElement | undefined, attrs: readonly string[]): boolean {
	const indEl = pPrEl ? childByLocalName(pPrEl, 'ind') : undefined
	return indEl !== undefined && attrByAnyLocalName(indEl, attrs) !== undefined
}

interface BlockParseContext {
	readonly styles: StyleRegistry
	readonly theme: DocxTheme
	readonly numberingTracker: NumberingTracker
	readonly relsById: ReadonlyMap<string, OpcRelationship>
	readonly referencedMedia: Set<string>
}

function parseParagraph(
	pEl: XmlElement,
	ctx: BlockParseContext,
): { block: ParagraphBlock; sectionBreak: XmlElement | undefined } {
	const pPrEl = childByLocalName(pEl, 'pPr')
	let style = ctx.styles.resolveParagraphStyle(pPrEl)
	let listMarker: ParagraphBlock['listMarker']

	if (style.listRef) {
		const numEntry = ctx.numberingTracker.next(
			style.listRef.numId,
			style.listRef.ilvl,
			style.defaultRunStyle,
		)
		if (numEntry) {
			listMarker = numEntry.marker

			const leftPt = hasDirectIndentAttr(pPrEl, ['left', 'start'])
				? style.indent.leftPt
				: (numEntry.indent.leftPt ?? style.indent.leftPt)
			const rightPt = hasDirectIndentAttr(pPrEl, ['right', 'end'])
				? style.indent.rightPt
				: (numEntry.indent.rightPt ?? style.indent.rightPt)
			const firstLinePt = hasDirectIndentAttr(pPrEl, ['hanging', 'firstLine'])
				? style.indent.firstLinePt
				: (numEntry.indent.firstLinePt ?? style.indent.firstLinePt)

			style = {
				...style,
				indent: { leftPt, rightPt, firstLinePt },
			}
		}
	}

	const inlines: InlineNode[] = []
	const anchors: AnchoredImageNode[] = []
	const fieldState = createFieldState()
	parseParagraphInlineContainer(
		pEl,
		style.styleId,
		ctx.styles,
		ctx.relsById,
		ctx.referencedMedia,
		undefined,
		fieldState,
		anchors,
		inlines,
	)
	if (fieldState.phase !== 'idle') {
		finalizeComplexField(fieldState, inlines)
	}

	const sectionBreak = pPrEl ? childByLocalName(pPrEl, 'sectPr') : undefined
	const block: ParagraphBlock = {
		kind: 'paragraph',
		style,
		...(listMarker ? { listMarker } : {}),
		...(anchors.length > 0 ? { anchors } : {}),
		inlines,
	}
	return { block, sectionBreak }
}

function collectContainerElements(container: XmlElement, out: XmlElement[]): void {
	for (const child of childrenByLocalName(container)) {
		if (child.localName === 'sdt') {
			const sdtContent = childByLocalName(child, 'sdtContent')
			if (sdtContent) {
				collectContainerElements(sdtContent, out)
			}
		}
		else {
			out.push(child)
		}
	}
}

function parseBlockList(container: XmlElement, ctx: BlockParseContext): DocumentBlock[] {
	const elements: XmlElement[] = []
	collectContainerElements(container, elements)
	const blocks: DocumentBlock[] = []

	for (const el of elements) {
		if (el.localName === 'p') {
			blocks.push(parseParagraph(el, ctx).block)
		}
		else if (el.localName === 'tbl') {
			blocks.push(
				parseTableElement(el, {
					styles: ctx.styles,
					theme: ctx.theme,
					parseBlocks: nested => parseBlockList(nested, ctx),
				}),
			)
		}
	}

	return blocks
}

async function loadHeaderFooterPart(
	pkg: OpcPackage,
	partPath: string,
	styles: StyleRegistry,
	theme: DocxTheme,
	numbering: NumberingRegistry,
	referencedMedia: Set<string>,
): Promise<HeaderFooterContent | undefined> {
	if (!pkg.hasPart(partPath)) {
		return undefined
	}

	try {
		const [xml, rels] = await Promise.all([
			pkg.readPartXml(partPath),
			pkg.getRelationships(partPath),
		])
		const relsById = new Map<string, OpcRelationship>()
		for (const rel of rels) {
			relsById.set(rel.id, rel)
		}
		const blocks = parseBlockList(xml, {
			styles,
			theme,
			numberingTracker: numbering.createTracker(),
			relsById,
			referencedMedia,
		})
		return { blocks }
	}
	catch {
		return undefined
	}
}

async function loadSectionHeadersFooters(
	sectPr: XmlElement | undefined,
	prev: SectionHeadersFooters | undefined,
	pkg: OpcPackage,
	docRelsById: ReadonlyMap<string, OpcRelationship>,
	styles: StyleRegistry,
	theme: DocxTheme,
	numbering: NumberingRegistry,
	referencedMedia: Set<string>,
): Promise<SectionHeadersFooters | undefined> {
	const result: {
		defaultHeader?: HeaderFooterContent
		firstHeader?: HeaderFooterContent
		evenHeader?: HeaderFooterContent
		defaultFooter?: HeaderFooterContent
		firstFooter?: HeaderFooterContent
		evenFooter?: HeaderFooterContent
	} = prev ? { ...prev } : {}

	if (sectPr) {
		const loadRef = async (refEl: XmlElement): Promise<HeaderFooterContent | undefined> => {
			const relId = attrByLocalName(refEl, 'id')
			const rel = relId ? docRelsById.get(relId) : undefined
			if (!rel || !rel.resolvedTarget) {
				return undefined
			}
			return loadHeaderFooterPart(
				pkg,
				rel.resolvedTarget,
				styles,
				theme,
				numbering,
				referencedMedia,
			)
		}

		for (const hdrRef of childrenByLocalName(sectPr, 'headerReference')) {
			const type = attrByLocalName(hdrRef, 'type')?.toLowerCase() ?? 'default'
			const content = await loadRef(hdrRef)
			if (!content) {
				continue
			}
			if (type === 'first') {
				result.firstHeader = content
			}
			else if (type === 'even') {
				result.evenHeader = content
			}
			else {
				result.defaultHeader = content
			}
		}

		for (const ftrRef of childrenByLocalName(sectPr, 'footerReference')) {
			const type = attrByLocalName(ftrRef, 'type')?.toLowerCase() ?? 'default'
			const content = await loadRef(ftrRef)
			if (!content) {
				continue
			}
			if (type === 'first') {
				result.firstFooter = content
			}
			else if (type === 'even') {
				result.evenFooter = content
			}
			else {
				result.defaultFooter = content
			}
		}
	}

	const hasAny =
		result.defaultHeader ||
		result.firstHeader ||
		result.evenHeader ||
		result.defaultFooter ||
		result.firstFooter ||
		result.evenFooter

	return hasAny ? result : undefined
}

async function loadDefaultTabStopPt(pkg: OpcPackage, mainDocPath: string): Promise<number> {
	const rels = await pkg.getRelationshipsByKind(mainDocPath, OpcRelationshipKind.Settings)
	const target = rels.find(r => r.resolvedTarget !== null)?.resolvedTarget
	if (!target || !pkg.hasPart(target)) {
		return DEFAULT_TAB_STOP_PT
	}

	try {
		const settingsXml = await pkg.readPartXml(target)
		const tabStopEl = childByLocalName(settingsXml, 'defaultTabStop')
		const parsed = tabStopEl ? parseTwipsToPt(attrByLocalName(tabStopEl, 'val')) : undefined
		return parsed !== undefined && parsed > 0 ? parsed : DEFAULT_TAB_STOP_PT
	}
	catch {
		return DEFAULT_TAB_STOP_PT
	}
}

async function loadReferencedMedia(
	pkg: OpcPackage,
	mediaIds: ReadonlySet<string>,
): Promise<Map<string, MediaAsset>> {
	const media = new Map<string, MediaAsset>()
	await Promise.all(
		Array.from(mediaIds).map(async mediaId => {
			if (!pkg.hasPart(mediaId)) {
				return
			}
			try {
				const bytes = await pkg.readPartBytes(mediaId)
				const contentType = pkg.getContentType(mediaId) ?? 'application/octet-stream'
				media.set(mediaId, { id: mediaId, partPath: mediaId, contentType, bytes })
			}
			catch {
				// Gracefully skip unreadable media parts
			}
		}),
	)
	return media
}

/**
 * Parses a WordprocessingML `.docx` archive (or pre-opened `OpcPackage`) into
 * a normalized, style-resolved `DocxDocument` intermediate representation.
 */
export async function parseDocx(
	input: ArrayBuffer | Uint8Array | OpcPackage,
): Promise<DocxDocument> {
	const pkg = input instanceof OpcPackage ? input : await OpcPackage.from(input)
	const mainDocPath = await pkg.getMainDocumentPartPath()

	const [docXml, theme, docRels, defaultTabStopPt] = await Promise.all([
		pkg.readPartXml(mainDocPath),
		loadDocxTheme(pkg, mainDocPath),
		pkg.getRelationships(mainDocPath),
		loadDefaultTabStopPt(pkg, mainDocPath),
	])

	const [styles, numbering] = await Promise.all([
		StyleRegistry.load(pkg, mainDocPath, theme),
		NumberingRegistry.load(pkg, mainDocPath, theme),
	])

	const relsById = new Map<string, OpcRelationship>()
	for (const rel of docRels) {
		relsById.set(rel.id, rel)
	}

	const bodyEl = childByLocalName(docXml, 'body')
	if (!bodyEl) {
		throw new OpcError(`Main document part "${mainDocPath}" has no <body> element`)
	}

	const rawSections: { sectPr: XmlElement | undefined; blocks: DocumentBlock[] }[] = []
	let currentBlocks: DocumentBlock[] = []
	let trailingSectPr: XmlElement | undefined
	const referencedMedia = new Set<string>()
	const bodyCtx: BlockParseContext = {
		styles,
		theme,
		numberingTracker: numbering.createTracker(),
		relsById,
		referencedMedia,
	}

	const bodyElements: XmlElement[] = []
	collectContainerElements(bodyEl, bodyElements)

	for (const el of bodyElements) {
		if (el.localName === 'p') {
			const { block, sectionBreak } = parseParagraph(el, bodyCtx)
			currentBlocks.push(block)
			if (sectionBreak) {
				rawSections.push({ sectPr: sectionBreak, blocks: currentBlocks })
				currentBlocks = []
			}
		}
		else if (el.localName === 'tbl') {
			currentBlocks.push(
				parseTableElement(el, {
					styles,
					theme,
					parseBlocks: nested => parseBlockList(nested, bodyCtx),
				}),
			)
		}
		else if (el.localName === 'sectPr') {
			trailingSectPr = el
		}
	}

	if (currentBlocks.length > 0 || rawSections.length === 0) {
		rawSections.push({ sectPr: trailingSectPr, blocks: currentBlocks })
	}

	const sections: DocumentSection[] = []
	let prevHeadersFooters: SectionHeadersFooters | undefined
	for (const raw of rawSections) {
		const headersFooters = await loadSectionHeadersFooters(
			raw.sectPr,
			prevHeadersFooters,
			pkg,
			relsById,
			styles,
			theme,
			numbering,
			referencedMedia,
		)
		prevHeadersFooters = headersFooters
		sections.push(
			headersFooters
				? {
						properties: parseSectionProperties(raw.sectPr),
						headersFooters,
						blocks: raw.blocks,
					}
				: {
						properties: parseSectionProperties(raw.sectPr),
						blocks: raw.blocks,
					},
		)
	}

	const [media, embeddedFonts] = await Promise.all([
		loadReferencedMedia(pkg, referencedMedia),
		loadEmbeddedFonts(pkg, mainDocPath),
	])

	return {
		sections,
		theme,
		stylesCount: styles.size,
		defaultTabStopPt,
		media,
		embeddedFonts,
	}
}
