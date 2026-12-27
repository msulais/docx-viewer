import {
	AnchorHorizontalOrigin,
	AnchorVerticalOrigin,
	AnchorWrapMode,
} from '../model/document.ts'
import type {
	AnchoredImageNode,
	AnchorHorizontalOriginValue,
	AnchorVerticalOriginValue,
	AnchorWrapModeValue,
	HyperlinkTarget,
	InlineImageNode,
} from '../model/document.ts'
import type { ResolvedRunStyle } from '../model/style.ts'
import type { OpcRelationship } from '../opc/relationships.ts'
import { getTextContent } from '../opc/xml.ts'
import type { XmlElement } from '../opc/xml.ts'
import { emuToPt } from './units.ts'
import {
	attrByLocalName,
	childByLocalName,
	childrenByLocalName,
	parseOnOffValue,
} from './xml-helpers.ts'

function findDescendantByLocalName(root: XmlElement, localName: string): XmlElement | undefined {
	for (const child of childrenByLocalName(root)) {
		if (child.localName === localName) {
			return child
		}
		const found = findDescendantByLocalName(child, localName)
		if (found) {
			return found
		}
	}
	return undefined
}

function parsePositiveEmuToPt(raw: string | undefined): number | undefined {
	if (raw === undefined) {
		return undefined
	}
	const val = Number.parseFloat(raw)
	return Number.isFinite(val) && val > 0 ? emuToPt(val) : undefined
}

function parseSignedEmuToPt(raw: string | undefined, fallback = 0): number {
	if (raw === undefined) {
		return fallback
	}
	const val = Number.parseFloat(raw.trim())
	return Number.isFinite(val) ? emuToPt(val) : fallback
}

function extractImageRef(
	container: XmlElement,
	relsById: ReadonlyMap<string, OpcRelationship>,
): { mediaId: string; widthPt: number; heightPt: number; altText: string } | undefined {
	const extentEl = childByLocalName(container, 'extent')
	const widthPt = parsePositiveEmuToPt(extentEl ? attrByLocalName(extentEl, 'cx') : undefined)
	const heightPt = parsePositiveEmuToPt(extentEl ? attrByLocalName(extentEl, 'cy') : undefined)
	if (widthPt === undefined || heightPt === undefined) {
		return undefined
	}

	const blipEl = findDescendantByLocalName(container, 'blip')
	if (!blipEl) {
		return undefined
	}

	const relId = attrByLocalName(blipEl, 'embed') ?? attrByLocalName(blipEl, 'link')
	if (!relId) {
		return undefined
	}

	const rel = relsById.get(relId)
	if (!rel || !rel.resolvedTarget) {
		return undefined
	}

	const docPrEl = childByLocalName(container, 'docPr')
	const altText =
		(docPrEl
			? (attrByLocalName(docPrEl, 'descr') ??
				attrByLocalName(docPrEl, 'title') ??
				attrByLocalName(docPrEl, 'name'))
			: undefined) ?? ''

	return { mediaId: rel.resolvedTarget, widthPt, heightPt, altText }
}

/**
 * Extracts an `InlineImageNode` from a WordprocessingML `<w:drawing>` element
 * containing a DrawingML `<wp:inline>` picture (`<a:blip r:embed="...">`).
 */
export function parseInlineDrawing(
	drawingEl: XmlElement,
	relsById: ReadonlyMap<string, OpcRelationship>,
	style: ResolvedRunStyle,
	hyperlink?: HyperlinkTarget,
): InlineImageNode | undefined {
	const inlineEl = childByLocalName(drawingEl, 'inline')
	if (!inlineEl) {
		return undefined
	}

	const info = extractImageRef(inlineEl, relsById)
	if (!info) {
		return undefined
	}

	return hyperlink
		? {
				kind: 'image',
				mediaId: info.mediaId,
				widthPt: info.widthPt,
				heightPt: info.heightPt,
				altText: info.altText,
				style,
				hyperlink,
			}
		: {
				kind: 'image',
				mediaId: info.mediaId,
				widthPt: info.widthPt,
				heightPt: info.heightPt,
				altText: info.altText,
				style,
			}
}

function mapHorizontalOrigin(raw: string | undefined): AnchorHorizontalOriginValue {
	const lower = raw?.toLowerCase()
	if (lower === 'page') {
		return AnchorHorizontalOrigin.Page
	}
	if (lower === 'margin') {
		return AnchorHorizontalOrigin.Margin
	}
	return AnchorHorizontalOrigin.Column
}

function mapVerticalOrigin(raw: string | undefined): AnchorVerticalOriginValue {
	const lower = raw?.toLowerCase()
	if (lower === 'page') {
		return AnchorVerticalOrigin.Page
	}
	if (lower === 'margin') {
		return AnchorVerticalOrigin.Margin
	}
	return AnchorVerticalOrigin.Paragraph
}

function detectAnchorWrapMode(anchorEl: XmlElement): AnchorWrapModeValue {
	if (childByLocalName(anchorEl, 'wrapTopAndBottom')) {
		return AnchorWrapMode.TopAndBottom
	}
	if (
		childByLocalName(anchorEl, 'wrapSquare') ||
		childByLocalName(anchorEl, 'wrapTight') ||
		childByLocalName(anchorEl, 'wrapThrough')
	) {
		return AnchorWrapMode.Square
	}
	return AnchorWrapMode.None
}

/**
 * Extracts an `AnchoredImageNode` from a WordprocessingML `<w:drawing>` element
 * containing a floating DrawingML `<wp:anchor>` picture.
 */
export function parseAnchoredDrawing(
	drawingEl: XmlElement,
	relsById: ReadonlyMap<string, OpcRelationship>,
	hyperlink?: HyperlinkTarget,
): AnchoredImageNode | undefined {
	const anchorEl = childByLocalName(drawingEl, 'anchor')
	if (!anchorEl) {
		return undefined
	}

	const info = extractImageRef(anchorEl, relsById)
	if (!info) {
		return undefined
	}

	const behindDoc = parseOnOffValue(attrByLocalName(anchorEl, 'behindDoc'), false)
	const wrapMode = detectAnchorWrapMode(anchorEl)

	const posHEl = childByLocalName(anchorEl, 'positionH')
	const horizontalOrigin = mapHorizontalOrigin(
		posHEl ? attrByLocalName(posHEl, 'relativeFrom') : undefined,
	)
	const posHOffsetEl = posHEl ? childByLocalName(posHEl, 'posOffset') : undefined
	const horizontalOffsetPt = posHOffsetEl
		? parseSignedEmuToPt(getTextContent(posHOffsetEl), 0)
		: 0
	const rawHAlign = posHEl
		? childByLocalName(posHEl, 'align')
			? getTextContent(childByLocalName(posHEl, 'align')!).trim().toLowerCase()
			: undefined
		: undefined
	const horizontalAlign =
		rawHAlign === 'left' || rawHAlign === 'center' || rawHAlign === 'right'
			? rawHAlign
			: undefined

	const posVEl = childByLocalName(anchorEl, 'positionV')
	const verticalOrigin = mapVerticalOrigin(
		posVEl ? attrByLocalName(posVEl, 'relativeFrom') : undefined,
	)
	const posVOffsetEl = posVEl ? childByLocalName(posVEl, 'posOffset') : undefined
	const verticalOffsetPt = posVOffsetEl
		? parseSignedEmuToPt(getTextContent(posVOffsetEl), 0)
		: 0
	const rawVAlign = posVEl
		? childByLocalName(posVEl, 'align')
			? getTextContent(childByLocalName(posVEl, 'align')!).trim().toLowerCase()
			: undefined
		: undefined
	const verticalAlign =
		rawVAlign === 'top' || rawVAlign === 'center' || rawVAlign === 'bottom'
			? rawVAlign
			: undefined

	const distTopPt = parseSignedEmuToPt(attrByLocalName(anchorEl, 'distT'), 0)
	const distBottomPt = parseSignedEmuToPt(attrByLocalName(anchorEl, 'distB'), 0)
	const distLeftPt = parseSignedEmuToPt(attrByLocalName(anchorEl, 'distL'), 9)
	const distRightPt = parseSignedEmuToPt(attrByLocalName(anchorEl, 'distR'), 9)

	return {
		mediaId: info.mediaId,
		widthPt: info.widthPt,
		heightPt: info.heightPt,
		altText: info.altText,
		behindDoc,
		wrapMode,
		horizontalOrigin,
		horizontalOffsetPt,
		horizontalAlign,
		verticalOrigin,
		verticalOffsetPt,
		verticalAlign,
		distTopPt,
		distBottomPt,
		distLeftPt,
		distRightPt,
		hyperlink,
	}
}
