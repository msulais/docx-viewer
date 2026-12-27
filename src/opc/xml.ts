const XML_NAMESPACE = 'http://www.w3.org/XML/1998/namespace'
const XMLNS_NAMESPACE = 'http://www.w3.org/2000/xmlns/'

/** Represents a parsed XML attribute with namespace resolution. */
export interface XmlAttribute {
	readonly name: string
	readonly localName: string
	readonly prefix: string | null
	readonly namespaceUri: string | null
	readonly value: string
}

/** Represents a text node inside an XML element. */
export interface XmlTextNode {
	readonly kind: 'text'
	readonly value: string
}

/** Represents an `xmlns` or `xmlns:prefix` declaration declared directly on an element. */
export interface XmlNamespaceDeclaration {
	readonly prefix: string | null
	readonly uri: string
}

/** Represents an XML element node with attributes, namespace metadata, and children. */
export interface XmlElement {
	readonly kind: 'element'
	readonly name: string
	readonly localName: string
	readonly prefix: string | null
	readonly namespaceUri: string | null
	readonly namespaces: readonly XmlNamespaceDeclaration[]
	readonly attributes: readonly XmlAttribute[]
	readonly children: readonly XmlNode[]
}

/** Discriminated union of XML DOM nodes produced by `parseXml`. */
export type XmlNode = XmlElement | XmlTextNode

/** Error thrown when `parseXml` encounters malformed XML syntax. */
export class XmlError extends Error {
	constructor(message: string) {
		super(message)
		this.name = 'XmlError'
	}
}

const NAMED_ENTITIES: Record<string, string> = {
	amp: '&',
	lt: '<',
	gt: '>',
	quot: '"',
	apos: "'",
}

/** Decodes standard XML character and named entity references. */
export function decodeXmlEntities(raw: string): string {
	if (!raw.includes('&')) {
		return raw
	}

	return raw.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);/g, (match, entity: string) => {
		if (entity.startsWith('#x') || entity.startsWith('#X')) {
			const code = Number.parseInt(entity.slice(2), 16)
			if (Number.isFinite(code)) {
				return String.fromCodePoint(code)
			}
			return match
		}
		if (entity.startsWith('#')) {
			const code = Number.parseInt(entity.slice(1), 10)
			if (Number.isFinite(code)) {
				return String.fromCodePoint(code)
			}
			return match
		}
		const mapped = NAMED_ENTITIES[entity]
		return mapped !== undefined ? mapped : match
	})
}

function splitQualifiedName(name: string): { prefix: string | null; localName: string } {
	const colonIndex = name.indexOf(':')
	if (colonIndex === -1) {
		return { prefix: null, localName: name }
	}
	return {
		prefix: name.slice(0, colonIndex),
		localName: name.slice(colonIndex + 1),
	}
}

function isWhitespaceCode(code: number): boolean {
	return code === 0x20 || code === 0x09 || code === 0x0a || code === 0x0d
}

function isNameStopChar(code: number): boolean {
	return (
		isWhitespaceCode(code) ||
		code === 0x3e || // >
		code === 0x2f || // /
		code === 0x3d // =
	)
}

interface MutableElement {
	readonly kind: 'element'
	readonly name: string
	readonly localName: string
	readonly prefix: string | null
	readonly namespaceUri: string | null
	readonly namespaces: XmlNamespaceDeclaration[]
	readonly attributes: XmlAttribute[]
	readonly children: XmlNode[]
}

/**
 * Parses an XML document string into a namespace-resolved `XmlElement` tree.
 * Runs identically in browsers, Web Workers, and Bun/Node without external dependencies.
 */
export function parseXml(xml: string): XmlElement {
	const source = xml.startsWith('\ufeff') ? xml.slice(1) : xml
	const len = source.length
	let pos = 0

	const stack: MutableElement[] = []
	const nsStack: Map<string, string | null>[] = [
		new Map<string, string | null>([
			['', null],
			['xml', XML_NAMESPACE],
			['xmlns', XMLNS_NAMESPACE],
		]),
	]
	let root: MutableElement | null = null

	const skipWhitespace = (): void => {
		while (pos < len && isWhitespaceCode(source.charCodeAt(pos))) {
			pos++
		}
	}

	const readName = (): string => {
		const start = pos
		while (pos < len && !isNameStopChar(source.charCodeAt(pos))) {
			pos++
		}
		if (pos === start) {
			throw new XmlError(`Expected XML name at offset ${pos}`)
		}
		return source.slice(start, pos)
	}

	const appendText = (text: string): void => {
		const current = stack[stack.length - 1]
		if (!current || text.length === 0) {
			return
		}
		current.children.push({ kind: 'text', value: text })
	}

	while (pos < len) {
		const ltIndex = source.indexOf('<', pos)
		if (ltIndex === -1) {
			const tail = source.slice(pos)
			if (stack.length > 0) {
				appendText(decodeXmlEntities(tail))
			}
			else if (tail.trim().length > 0) {
				throw new XmlError('Unexpected trailing text outside root element')
			}
			break
		}

		if (ltIndex > pos) {
			const chunk = source.slice(pos, ltIndex)
			if (stack.length > 0) {
				appendText(decodeXmlEntities(chunk))
			}
			else if (chunk.trim().length > 0) {
				throw new XmlError('Unexpected text before root element')
			}
		}

		pos = ltIndex + 1
		if (pos >= len) {
			throw new XmlError('Unexpected end of XML after "<"')
		}

		const nextChar = source[pos]!

		// Comment, CDATA, or DOCTYPE
		if (nextChar === '!') {
			if (source.startsWith('!--', pos)) {
				const end = source.indexOf('-->', pos + 3)
				if (end === -1) {
					throw new XmlError('Unterminated XML comment')
				}
				pos = end + 3
				continue
			}
			if (source.startsWith('![CDATA[', pos)) {
				const end = source.indexOf(']]>', pos + 8)
				if (end === -1) {
					throw new XmlError('Unterminated CDATA section')
				}
				appendText(source.slice(pos + 8, end))
				pos = end + 3
				continue
			}
			throw new XmlError(`Unsupported XML declaration at offset ${pos}`)
		}

		// Processing instruction / XML declaration
		if (nextChar === '?') {
			const end = source.indexOf('?>', pos + 1)
			if (end === -1) {
				throw new XmlError('Unterminated processing instruction')
			}
			pos = end + 2
			continue
		}

		// Closing tag
		if (nextChar === '/') {
			pos++
			const closeName = readName()
			skipWhitespace()
			if (source[pos] !== '>') {
				throw new XmlError(`Expected ">" to close </${closeName}> at offset ${pos}`)
			}
			pos++

			const popped = stack.pop()
			nsStack.pop()
			if (!popped || popped.name !== closeName) {
				const expected = popped ? popped.name : '<none>'
				throw new XmlError(`Mismatched closing tag </${closeName}>, expected </${expected}>`)
			}
			continue
		}

		// Opening or self-closing tag
		const tagName = readName()
		const rawAttrs: { name: string; value: string }[] = []
		let selfClosing = false

		while (pos < len) {
			skipWhitespace()
			if (pos >= len) {
				throw new XmlError(`Unterminated tag <${tagName}>`)
			}
			const ch = source[pos]!
			if (ch === '>') {
				pos++
				break
			}
			if (ch === '/') {
				if (source[pos + 1] !== '>') {
					throw new XmlError(`Expected "/>" in tag <${tagName}> at offset ${pos}`)
				}
				selfClosing = true
				pos += 2
				break
			}

			const attrName = readName()
			skipWhitespace()
			if (source[pos] !== '=') {
				throw new XmlError(`Expected "=" after attribute ${attrName} at offset ${pos}`)
			}
			pos++
			skipWhitespace()

			const quote = source[pos]
			if (quote !== '"' && quote !== "'") {
				throw new XmlError(`Expected quoted attribute value for ${attrName} at offset ${pos}`)
			}
			pos++
			const valEnd = source.indexOf(quote, pos)
			if (valEnd === -1) {
				throw new XmlError(`Unterminated attribute value for ${attrName}`)
			}
			const attrValue = decodeXmlEntities(source.slice(pos, valEnd))
			pos = valEnd + 1
			rawAttrs.push({ name: attrName, value: attrValue })
		}

		const parentNs = nsStack[nsStack.length - 1]!
		const currentNs = new Map<string, string | null>(parentNs)
		const declaredNamespaces: XmlNamespaceDeclaration[] = []

		// Process namespace declarations first so attributes and tag name resolve in this scope.
		for (const attr of rawAttrs) {
			if (attr.name === 'xmlns') {
				currentNs.set('', attr.value.length > 0 ? attr.value : null)
				declaredNamespaces.push({ prefix: null, uri: attr.value })
			}
			else if (attr.name.startsWith('xmlns:')) {
				const nsPrefix = attr.name.slice(6)
				currentNs.set(nsPrefix, attr.value.length > 0 ? attr.value : null)
				declaredNamespaces.push({ prefix: nsPrefix, uri: attr.value })
			}
		}

		const { prefix: tagPrefix, localName: tagLocal } = splitQualifiedName(tagName)
		const tagNs = tagPrefix !== null
			? (currentNs.get(tagPrefix) ?? null)
			: (currentNs.get('') ?? null)

		const attributes: XmlAttribute[] = []
		for (const attr of rawAttrs) {
			if (attr.name === 'xmlns' || attr.name.startsWith('xmlns:')) {
				continue
			}
			const { prefix, localName } = splitQualifiedName(attr.name)
			// Per XML Namespaces 1.0, unprefixed attributes do not inherit the default namespace.
			const namespaceUri = prefix !== null ? (currentNs.get(prefix) ?? null) : null
			attributes.push({
				name: attr.name,
				localName,
				prefix,
				namespaceUri,
				value: attr.value,
			})
		}

		const element: MutableElement = {
			kind: 'element',
			name: tagName,
			localName: tagLocal,
			prefix: tagPrefix,
			namespaceUri: tagNs,
			namespaces: declaredNamespaces,
			attributes,
			children: [],
		}

		const parent = stack[stack.length - 1]
		if (parent) {
			parent.children.push(element)
		}
		else {
			if (root !== null) {
				throw new XmlError('XML document must have a single root element')
			}
			root = element
		}

		if (!selfClosing) {
			stack.push(element)
			nsStack.push(currentNs)
		}
	}

	if (stack.length > 0) {
		throw new XmlError(`Unclosed XML element <${stack[stack.length - 1]!.name}>`)
	}
	if (root === null) {
		throw new XmlError('XML document is empty')
	}

	return root
}

/** Returns all direct child elements of an XML element, optionally filtered by `localName`. */
export function getChildElements(parent: XmlElement, localName?: string): XmlElement[] {
	const result: XmlElement[] = []
	for (const child of parent.children) {
		if (child.kind === 'element') {
			if (localName === undefined || child.localName === localName) {
				result.push(child)
			}
		}
	}
	return result
}

/** Finds the first direct child element matching `localName`. */
export function findChildElement(parent: XmlElement, localName: string): XmlElement | undefined {
	for (const child of parent.children) {
		if (child.kind === 'element' && child.localName === localName) {
			return child
		}
	}
	return undefined
}

/** Returns the value of an attribute matching `localName` (and optional `namespaceUri`). */
export function getAttribute(
	element: XmlElement,
	localName: string,
	namespaceUri?: string | null,
): string | undefined {
	for (const attr of element.attributes) {
		if (attr.localName !== localName) {
			continue
		}
		if (namespaceUri !== undefined && attr.namespaceUri !== namespaceUri) {
			continue
		}
		return attr.value
	}
	return undefined
}

/** Concatenates all descendant text node contents of an element. */
export function getTextContent(element: XmlElement): string {
	let result = ''
	for (const child of element.children) {
		if (child.kind === 'text') {
			result += child.value
		}
		else {
			result += getTextContent(child)
		}
	}
	return result
}
