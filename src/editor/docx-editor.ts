import {
	findChildElement,
	normalizePartPath,
	OpcError,
	OpcPackage,
	parseXml,
} from '../opc/index.ts'
import type { XmlAttribute, XmlElement, XmlNode } from '../opc/index.ts'
import { ZipCompressionMethod, ZipWriter } from '../zip/index.ts'
import type { ZipCompressionMethodValue } from '../zip/index.ts'
import { serializeXml } from './xml-serializer.ts'

const XML_NAMESPACE = 'http://www.w3.org/XML/1998/namespace'
const DEFAULT_WML_NAMESPACE = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

/** Standard MIME type for WordprocessingML `.docx` files. */
export const DOCX_MIME_TYPE =
	'application/vnd.openxmlformats-officedocument.wordprocessingml.document'

/** Formatting and placement options for `DocxEditor.appendParagraph`. */
export interface InjectParagraphOptions {
	readonly bold?: boolean
	readonly italic?: boolean
	/** Font size in typographic points (e.g. `12` for 12pt). */
	readonly fontSizePt?: number
	/** Hex RGB color string with or without leading `#` (e.g. `"2563EB"`). */
	readonly color?: string
	/** Inserts at the beginning or end (before `<w:sectPr>`) of `<w:body>`. Defaults to `'end'`. */
	readonly position?: 'start' | 'end'
}

/** Result returned by `DocxEditor.replaceText`. */
export interface ReplaceTextResult {
	readonly replacements: number
}

interface StagedPart {
	readonly path: string
	readonly data: Uint8Array | string
	readonly compressionMethod: ZipCompressionMethodValue
}

const textDecoder = new TextDecoder('utf-8')
const textEncoder = new TextEncoder()

function needsSpacePreserve(text: string): boolean {
	return text.length > 0 && (/^\s/.test(text) || /\s$/.test(text) || /\s{2,}/.test(text))
}

function makeWmlElement(
	prefix: string | null,
	namespaceUri: string,
	localName: string,
	attributes: readonly XmlAttribute[] = [],
	children: readonly XmlNode[] = [],
): XmlElement {
	return {
		kind: 'element',
		name: prefix ? `${prefix}:${localName}` : localName,
		localName,
		prefix,
		namespaceUri,
		namespaces: [],
		attributes,
		children,
	}
}

function makeWmlAttr(
	prefix: string | null,
	namespaceUri: string,
	localName: string,
	value: string,
): XmlAttribute {
	return {
		name: prefix ? `${prefix}:${localName}` : localName,
		localName,
		prefix,
		namespaceUri: prefix ? namespaceUri : null,
		value,
	}
}

function withTextContent(textEl: XmlElement, newText: string): XmlElement {
	const attrs = textEl.attributes.filter(a => a.localName !== 'space')
	if (needsSpacePreserve(newText)) {
		attrs.push({
			name: 'xml:space',
			localName: 'space',
			prefix: 'xml',
			namespaceUri: XML_NAMESPACE,
			value: 'preserve',
		})
	}

	return {
		...textEl,
		attributes: attrs,
		children: newText.length > 0 ? [{ kind: 'text', value: newText }] : [],
	}
}

function extractElementText(element: XmlElement): string {
	let text = ''
	for (const child of element.children) {
		if (child.kind === 'text') {
			text += child.value
		}
		else {
			text += extractElementText(child)
		}
	}
	return text
}

interface TextRef {
	readonly element: XmlElement
	readonly start: number
	readonly end: number
	text: string
}

function collectParagraphTextElements(node: XmlElement, out: XmlElement[]): void {
	for (const child of node.children) {
		if (child.kind !== 'element') {
			continue
		}
		// Do not cross into nested paragraphs (e.g. textboxes or footnotes inside a run).
		if (child.localName === 'p') {
			continue
		}
		if (child.localName === 't') {
			out.push(child)
		}
		else {
			collectParagraphTextElements(child, out)
		}
	}
}

function replaceElementsMap(node: XmlElement, updates: Map<XmlElement, XmlElement>): XmlElement {
	const direct = updates.get(node)
	if (direct) {
		return direct
	}

	let changed = false
	const nextChildren: XmlNode[] = []
	for (const child of node.children) {
		if (child.kind === 'element') {
			const updated = replaceElementsMap(child, updates)
			if (updated !== child) {
				changed = true
			}
			nextChildren.push(updated)
		}
		else {
			nextChildren.push(child)
		}
	}

	if (!changed) {
		return node
	}

	return { ...node, children: nextChildren }
}

/**
 * Replaces all occurrences of `search` within a `<w:p>` element, including tokens
 * split across multiple `<w:r><w:t>` runs by Microsoft Word.
 */
function replaceInParagraph(
	paragraph: XmlElement,
	search: string,
	replacement: string,
): { element: XmlElement; count: number } {
	const textElements: XmlElement[] = []
	collectParagraphTextElements(paragraph, textElements)
	if (textElements.length === 0) {
		return { element: paragraph, count: 0 }
	}

	const refs: TextRef[] = []
	let fullText = ''
	for (const el of textElements) {
		const value = extractElementText(el)
		const start = fullText.length
		fullText += value
		refs.push({ element: el, start, end: fullText.length, text: value })
	}

	const matchStarts: number[] = []
	let searchFrom = 0
	while (searchFrom <= fullText.length - search.length) {
		const idx = fullText.indexOf(search, searchFrom)
		if (idx === -1) {
			break
		}
		matchStarts.push(idx)
		searchFrom = idx + search.length
	}

	if (matchStarts.length === 0) {
		return { element: paragraph, count: 0 }
	}

	// Apply matches from end to start so earlier character offsets remain valid.
	for (let m = matchStarts.length - 1; m >= 0; m--) {
		const matchStart = matchStarts[m]!
		const matchEnd = matchStart + search.length

		let firstTouched = true
		for (const ref of refs) {
			if (ref.end <= matchStart || ref.start >= matchEnd) {
				continue
			}

			const localStart = Math.max(0, matchStart - ref.start)
			const localEnd = Math.min(ref.text.length, matchEnd - ref.start)
			const before = ref.text.slice(0, localStart)
			const after = ref.text.slice(localEnd)

			if (firstTouched) {
				ref.text = `${before}${replacement}${after}`
				firstTouched = false
			}
			else {
				ref.text = `${before}${after}`
			}
		}
	}

	const updates = new Map<XmlElement, XmlElement>()
	for (const ref of refs) {
		updates.set(ref.element, withTextContent(ref.element, ref.text))
	}

	return {
		element: replaceElementsMap(paragraph, updates),
		count: matchStarts.length,
	}
}

function replaceTextRecursive(
	element: XmlElement,
	search: string,
	replacement: string,
): { element: XmlElement; count: number } {
	let current = element
	let totalCount = 0

	if (current.localName === 'p') {
		const result = replaceInParagraph(current, search, replacement)
		current = result.element
		totalCount += result.count
	}

	let childrenChanged = false
	const nextChildren: XmlNode[] = []
	for (const child of current.children) {
		if (child.kind === 'element') {
			const res = replaceTextRecursive(child, search, replacement)
			if (res.element !== child) {
				childrenChanged = true
			}
			totalCount += res.count
			nextChildren.push(res.element)
		}
		else {
			nextChildren.push(child)
		}
	}

	if (!childrenChanged) {
		return { element: current, count: totalCount }
	}

	return { element: { ...current, children: nextChildren }, count: totalCount }
}

/**
 * Round-trip DOCX editor for mutating OPC parts, injecting paragraphs, replacing text
 * (including split WordprocessingML runs), and repackaging back into a valid `.docx`.
 */
export class DocxEditor {
	readonly #basePackage: OpcPackage
	readonly #staged: Map<string, StagedPart> = new Map()
	readonly #deleted: Set<string> = new Set()

	private constructor(basePackage: OpcPackage) {
		this.#basePackage = basePackage
	}

	/** Opens a `.docx` binary buffer for editing and repackaging. */
	public static async from(input: ArrayBuffer | Uint8Array): Promise<DocxEditor> {
		const pkg = await OpcPackage.from(input)
		return new DocxEditor(pkg)
	}

	/** Creates an editor backed by an already-loaded `OpcPackage`. */
	public static fromPackage(pkg: OpcPackage): DocxEditor {
		return new DocxEditor(pkg)
	}

	/** Original read-only `OpcPackage` backing this editor. */
	public get basePackage(): OpcPackage {
		return this.#basePackage
	}

	/** Set of normalized part paths currently staged for modification or addition. */
	public get modifiedParts(): ReadonlySet<string> {
		const paths = new Set<string>()
		for (const staged of this.#staged.values()) {
			paths.add(staged.path)
		}
		return paths
	}

	private resolveCanonicalPath(partPath: string): string {
		const normalized = normalizePartPath(partPath)
		const lower = normalized.toLowerCase()
		const existingStaged = this.#staged.get(lower)
		if (existingStaged) {
			return existingStaged.path
		}
		for (const part of this.#basePackage.listParts()) {
			if (part.path.toLowerCase() === lower) {
				return part.path
			}
		}
		return normalized
	}

	/** Lists all active part paths after applying staged additions and deletions. */
	public listPartPaths(): string[] {
		const seen = new Map<string, string>()
		for (const part of this.#basePackage.listParts()) {
			const lower = part.path.toLowerCase()
			if (!this.#deleted.has(lower)) {
				seen.set(lower, part.path)
			}
		}
		for (const [lower, staged] of this.#staged) {
			seen.set(lower, staged.path)
		}
		return Array.from(seen.values())
	}

	/** Checks whether a part exists in the current edited package state. */
	public hasPart(partPath: string): boolean {
		const lower = normalizePartPath(partPath).toLowerCase()
		if (this.#deleted.has(lower)) {
			return false
		}
		if (this.#staged.has(lower)) {
			return true
		}
		return this.#basePackage.hasPart(partPath)
	}

	/** Reads raw bytes of a part, reflecting any staged edits. */
	public async readPartBytes(partPath: string): Promise<Uint8Array> {
		const lower = normalizePartPath(partPath).toLowerCase()
		if (this.#deleted.has(lower)) {
			throw new OpcError(`OPC part has been deleted: ${partPath}`)
		}
		const staged = this.#staged.get(lower)
		if (staged) {
			return typeof staged.data === 'string' ? textEncoder.encode(staged.data) : staged.data
		}
		return this.#basePackage.readPartBytes(partPath)
	}

	/** Reads UTF-8 text of a part, reflecting any staged edits. */
	public async readPartText(partPath: string): Promise<string> {
		const lower = normalizePartPath(partPath).toLowerCase()
		if (this.#deleted.has(lower)) {
			throw new OpcError(`OPC part has been deleted: ${partPath}`)
		}
		const staged = this.#staged.get(lower)
		if (staged) {
			return typeof staged.data === 'string' ? staged.data : textDecoder.decode(staged.data)
		}
		return this.#basePackage.readPartText(partPath)
	}

	/** Parses an XML part from the current edited package state. */
	public async readPartXml(partPath: string): Promise<XmlElement> {
		const xml = await this.readPartText(partPath)
		return parseXml(xml)
	}

	/** Stages raw bytes for an existing or new OPC part. */
	public setPartBytes(
		partPath: string,
		bytes: Uint8Array,
		compressionMethod: ZipCompressionMethodValue = ZipCompressionMethod.Deflate,
	): this {
		const path = this.resolveCanonicalPath(partPath)
		const lower = path.toLowerCase()
		this.#deleted.delete(lower)
		this.#staged.set(lower, { path, data: bytes, compressionMethod })
		return this
	}

	/** Stages UTF-8 text (e.g. raw XML) for an existing or new OPC part. */
	public setPartText(partPath: string, text: string): this {
		const path = this.resolveCanonicalPath(partPath)
		const lower = path.toLowerCase()
		this.#deleted.delete(lower)
		this.#staged.set(lower, {
			path,
			data: text,
			compressionMethod: ZipCompressionMethod.Deflate,
		})
		return this
	}

	/** Serializes an `XmlElement` tree and stages it as the new content of `partPath`. */
	public setPartXml(partPath: string, element: XmlElement): this {
		return this.setPartText(partPath, serializeXml(element))
	}

	/** Marks a part for removal when the `.docx` archive is rebuilt. */
	public deletePart(partPath: string): this {
		const lower = normalizePartPath(partPath).toLowerCase()
		this.#staged.delete(lower)
		this.#deleted.add(lower)
		return this
	}

	/**
	 * Injects a new `<w:p>` paragraph into the main WordprocessingML document body.
	 * Preserves body-level `<w:sectPr>` as the last child per ECMA-376 §17.6.17.
	 */
	public async appendParagraph(
		text: string,
		options: InjectParagraphOptions = {},
	): Promise<this> {
		const mainPath = await this.#basePackage.getMainDocumentPartPath()
		const docEl = await this.readPartXml(mainPath)
		const bodyEl = findChildElement(docEl, 'body')
		if (!bodyEl) {
			throw new OpcError(`Main document part "${mainPath}" has no <body> element`)
		}

		const wPrefix = docEl.prefix
		const wNs = docEl.namespaceUri ?? DEFAULT_WML_NAMESPACE

		const rPrChildren: XmlNode[] = []
		if (options.bold) {
			rPrChildren.push(makeWmlElement(wPrefix, wNs, 'b'))
		}
		if (options.italic) {
			rPrChildren.push(makeWmlElement(wPrefix, wNs, 'i'))
		}
		if (options.color) {
			const cleanHex = options.color.replace(/^#/, '').toUpperCase()
			rPrChildren.push(
				makeWmlElement(wPrefix, wNs, 'color', [makeWmlAttr(wPrefix, wNs, 'val', cleanHex)]),
			)
		}
		if (options.fontSizePt !== undefined && options.fontSizePt > 0) {
			const halfPoints = String(Math.round(options.fontSizePt * 2))
			rPrChildren.push(
				makeWmlElement(wPrefix, wNs, 'sz', [makeWmlAttr(wPrefix, wNs, 'val', halfPoints)]),
				makeWmlElement(wPrefix, wNs, 'szCs', [makeWmlAttr(wPrefix, wNs, 'val', halfPoints)]),
			)
		}

		const runChildren: XmlNode[] = []
		if (rPrChildren.length > 0) {
			runChildren.push(makeWmlElement(wPrefix, wNs, 'rPr', [], rPrChildren))
		}

		const textEl = withTextContent(makeWmlElement(wPrefix, wNs, 't'), text)
		runChildren.push(textEl)

		const runEl = makeWmlElement(wPrefix, wNs, 'r', [], runChildren)
		const paragraphEl = makeWmlElement(wPrefix, wNs, 'p', [], [runEl])

		const nextBodyChildren = [...bodyEl.children]
		if (options.position === 'start') {
			nextBodyChildren.unshift(paragraphEl)
		}
		else {
			let insertIndex = nextBodyChildren.length
			for (let i = nextBodyChildren.length - 1; i >= 0; i--) {
				const child = nextBodyChildren[i]
				if (child && child.kind === 'element' && child.localName === 'sectPr') {
					insertIndex = i
					break
				}
			}
			nextBodyChildren.splice(insertIndex, 0, paragraphEl)
		}

		const updatedBody: XmlElement = { ...bodyEl, children: nextBodyChildren }
		const updatedDoc: XmlElement = {
			...docEl,
			children: docEl.children.map(child => (child === bodyEl ? updatedBody : child)),
		}

		return this.setPartXml(mainPath, updatedDoc)
	}

	/**
	 * Replaces all occurrences of `search` with `replacement` in the main document body,
	 * seamlessly handling tokens split across multiple `<w:r><w:t>` runs.
	 */
	public async replaceText(search: string, replacement: string): Promise<ReplaceTextResult> {
		if (search.length === 0) {
			return { replacements: 0 }
		}

		const mainPath = await this.#basePackage.getMainDocumentPartPath()
		const docEl = await this.readPartXml(mainPath)
		const { element: updatedDoc, count } = replaceTextRecursive(docEl, search, replacement)

		if (count > 0) {
			this.setPartXml(mainPath, updatedDoc)
		}

		return { replacements: count }
	}

	/** Rebuilds all untouched, modified, and added parts into a valid `.docx` binary buffer. */
	public async toBytes(): Promise<Uint8Array> {
		const writer = new ZipWriter()
		const writtenLower = new Set<string>()

		for (const part of this.#basePackage.listParts()) {
			const lower = part.path.toLowerCase()
			if (this.#deleted.has(lower)) {
				continue
			}

			const staged = this.#staged.get(lower)
			if (staged) {
				writer.set(staged.path, staged.data, staged.compressionMethod)
			}
			else {
				const rawBytes = await this.#basePackage.readPartBytes(part.path)
				const method =
					part.compressionMethod === ZipCompressionMethod.Stored
						? ZipCompressionMethod.Stored
						: ZipCompressionMethod.Deflate
				writer.set(part.path, rawBytes, method)
			}
			writtenLower.add(lower)
		}

		for (const [lower, staged] of this.#staged) {
			if (!writtenLower.has(lower)) {
				writer.set(staged.path, staged.data, staged.compressionMethod)
			}
		}

		return writer.build()
	}

	/** Rebuilds the `.docx` archive as a `Blob` with the standard WordprocessingML MIME type. */
	public async toBlob(): Promise<Blob> {
		const bytes = await this.toBytes()
		return new Blob([bytes as BlobPart], { type: DOCX_MIME_TYPE })
	}
}
