import type { XmlElement, XmlNode } from '../opc/xml.ts'

/** Options for `serializeXml`. */
export interface SerializeXmlOptions {
	/** Prepends `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`. Defaults to `true`. */
	readonly includeDeclaration?: boolean
}

/** Escapes special XML characters inside text node content. */
export function escapeXmlText(text: string): string {
	return text
		.replaceAll('&', '&amp;')
		.replaceAll('<', '&lt;')
		.replaceAll('>', '&gt;')
}

/** Escapes special XML characters inside double-quoted attribute values. */
export function escapeXmlAttr(value: string): string {
	return value
		.replaceAll('&', '&amp;')
		.replaceAll('<', '&lt;')
		.replaceAll('>', '&gt;')
		.replaceAll('"', '&quot;')
		.replaceAll('\r', '&#xD;')
		.replaceAll('\n', '&#xA;')
		.replaceAll('\t', '&#x9;')
}

function serializeNode(node: XmlNode): string {
	if (node.kind === 'text') {
		return escapeXmlText(node.value)
	}

	let out = `<${node.name}`

	for (const ns of node.namespaces) {
		const attrName = ns.prefix === null ? 'xmlns' : `xmlns:${ns.prefix}`
		out += ` ${attrName}="${escapeXmlAttr(ns.uri)}"`
	}

	for (const attr of node.attributes) {
		out += ` ${attr.name}="${escapeXmlAttr(attr.value)}"`
	}

	if (node.children.length === 0) {
		return `${out}/>`
	}

	out += '>'
	for (const child of node.children) {
		out += serializeNode(child)
	}
	out += `</${node.name}>`
	return out
}

/** Serializes an `XmlElement` tree back into a valid UTF-8 XML string. */
export function serializeXml(element: XmlElement, options: SerializeXmlOptions = {}): string {
	const includeDecl = options.includeDeclaration ?? true
	const body = serializeNode(element)
	if (!includeDecl) {
		return body
	}
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${body}`
}
