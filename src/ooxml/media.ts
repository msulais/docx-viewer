import type { HyperlinkTarget, InlineImageNode } from '../model/document.ts'
import type { ResolvedRunStyle } from '../model/style.ts'
import type { OpcRelationship } from '../opc/relationships.ts'
import type { XmlElement } from '../opc/xml.ts'
import { emuToPt } from './units.ts'
import { attrByLocalName, childByLocalName, childrenByLocalName } from './xml-helpers.ts'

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

	const extentEl = childByLocalName(inlineEl, 'extent')
	const widthPt = parsePositiveEmuToPt(extentEl ? attrByLocalName(extentEl, 'cx') : undefined)
	const heightPt = parsePositiveEmuToPt(extentEl ? attrByLocalName(extentEl, 'cy') : undefined)
	if (widthPt === undefined || heightPt === undefined) {
		return undefined
	}

	const blipEl = findDescendantByLocalName(inlineEl, 'blip')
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

	const docPrEl = childByLocalName(inlineEl, 'docPr')
	const altText =
		(docPrEl
			? (attrByLocalName(docPrEl, 'descr') ??
				attrByLocalName(docPrEl, 'title') ??
				attrByLocalName(docPrEl, 'name'))
			: undefined) ?? ''

	return hyperlink
		? {
				kind: 'image',
				mediaId: rel.resolvedTarget,
				widthPt,
				heightPt,
				altText,
				style,
				hyperlink,
			}
		: {
				kind: 'image',
				mediaId: rel.resolvedTarget,
				widthPt,
				heightPt,
				altText,
				style,
			}
}
