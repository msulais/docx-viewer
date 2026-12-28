import {
	findChildElement,
	normalizePartPath,
	OpcError,
	OpcPackage,
	OpcRelationshipKind,
	parseXml,
} from '../opc/index.ts'
import type { OpcRelationshipKindValue, XmlAttribute, XmlElement, XmlNode } from '../opc/index.ts'
import { ZipCompressionMethod, ZipWriter } from '../zip/index.ts'
import type { ZipCompressionMethodValue } from '../zip/index.ts'
import { serializeXml } from './xml-serializer.ts'

const XML_NAMESPACE = 'http://www.w3.org/XML/1998/namespace'
const DEFAULT_WML_NAMESPACE = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const STRICT_WML_NAMESPACE = 'http://purl.oclc.org/ooxml/wordprocessingml/main'

/** Standard MIME type for WordprocessingML `.docx` files. */
export const DOCX_MIME_TYPE =
	'application/vnd.openxmlformats-officedocument.wordprocessingml.document'

/** WordprocessingML story scopes scanned during template extraction and replacement. */
export const StoryScope = {
	Document: 'document',
	Header: 'header',
	Footer: 'footer',
	Footnotes: 'footnotes',
	Endnotes: 'endnotes',
} as const

/** Type of `StoryScope` values. */
export type StoryScopeValue = (typeof StoryScope)[keyof typeof StoryScope]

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

/** Story part selection options shared by text replacement and placeholder extraction. */
export interface StoryPartsOptions {
	/** Include linked header parts (`word/header*.xml`). Defaults to `true`. */
	readonly includeHeaders?: boolean
	/** Include linked footer parts (`word/footer*.xml`). Defaults to `true`. */
	readonly includeFooters?: boolean
	/** Include linked footnotes part (`word/footnotes.xml`). Defaults to `true`. */
	readonly includeFootnotes?: boolean
	/** Include linked endnotes part (`word/endnotes.xml`). Defaults to `true`. */
	readonly includeEndnotes?: boolean
}

/** Options for `DocxEditor.replaceText` and `DocxEditor.replaceAll`. */
export interface ReplaceTextOptions extends StoryPartsOptions {
	/**
	 * Converts `\n` (and `\r\n`) in replacement values into WordprocessingML `<w:br/>`
	 * line breaks interleaved with `<w:t>` elements inside the run. Defaults to `true`.
	 */
	readonly preserveLineBreaks?: boolean
}

/** Result returned by `DocxEditor.replaceText` and `DocxEditor.replaceAll`. */
export interface ReplaceTextResult {
	/** Total number of replacements performed across all scanned parts. */
	readonly replacements: number
	/** Replacement count per modified OPC part path. */
	readonly byPart: Readonly<Record<string, number>>
}

/** Options for `DocxEditor.findPlaceholders` and `extractPlaceholders`. */
export interface FindPlaceholdersOptions extends StoryPartsOptions {
	/**
	 * Opening and closing literal delimiters for template tokens.
	 * Defaults to `['{{', '}}']`. Ignored when `pattern` is provided.
	 */
	readonly delimiters?: readonly [open: string, close: string]
	/**
	 * Custom regular expression matched against each paragraph's concatenated run text.
	 * Capturing group 1 (when present) is used as the inner key; otherwise the full match is used.
	 */
	readonly pattern?: RegExp
	/**
	 * Trims leading and trailing whitespace inside delimiters when deriving `key`.
	 * Defaults to `true` (so `{{ name }}` yields `key: "name"` and `raw: "{{ name }}"`).
	 */
	readonly trimKey?: boolean
}

/** A unique template placeholder discovered across a `.docx` package. */
export interface PlaceholderMatch {
	/** Normalized placeholder key (e.g. `"name"` for `{{ name }}`). */
	readonly key: string
	/** Exact raw token text of the first occurrence (e.g. `"{{ name }}"`). */
	readonly raw: string
	/** All distinct raw token spellings seen for this key, in order of first appearance. */
	readonly rawTokens: readonly string[]
	/** Total number of occurrences across all scanned story parts. */
	readonly count: number
	/** Unique OPC part paths where this placeholder appeared, in order of first appearance. */
	readonly parts: readonly string[]
	/** Unique story scopes where this placeholder appeared, in order of first appearance. */
	readonly scopes: readonly StoryScopeValue[]
}

interface StagedPart {
	readonly path: string
	readonly data: Uint8Array | string
	readonly compressionMethod: ZipCompressionMethodValue
}

interface TargetStoryPart {
	readonly path: string
	readonly scope: StoryScopeValue
}

interface TextRef {
	readonly element: XmlElement
	readonly start: number
	readonly end: number
	text: string
	modified: boolean
}

interface MatchSpan {
	readonly start: number
	readonly end: number
	readonly replacement: string
}

interface MutablePlaceholder {
	readonly key: string
	readonly raw: string
	readonly rawTokens: Set<string>
	count: number
	readonly parts: Set<string>
	readonly scopes: Set<StoryScopeValue>
}

const textDecoder = new TextDecoder('utf-8')
const textEncoder = new TextEncoder()

function needsSpacePreserve(text: string): boolean {
	return text.length > 0 && (/^\s/.test(text) || /\s$/.test(text) || /\s{2,}/.test(text))
}

function escapeRegExp(text: string): string {
	return text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
}

function isWmlTextElement(el: XmlElement): boolean {
	if (el.namespaceUri === DEFAULT_WML_NAMESPACE || el.namespaceUri === STRICT_WML_NAMESPACE) {
		return true
	}
	return el.namespaceUri === null && (el.prefix === 'w' || el.prefix === null)
}

function makeWmlElement(
	prefix: string | null,
	namespaceUri: string | null,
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

/**
 * Expands a modified `<w:t>` element into interleaved `<w:t>` and `<w:br/>` nodes when
 * `preserveLineBreaks` is active and the updated text contains line breaks.
 */
function buildReplacementNodes(
	textEl: XmlElement,
	newText: string,
	preserveLineBreaks: boolean,
): XmlElement[] {
	if (!preserveLineBreaks || !newText.includes('\n') || !isWmlTextElement(textEl)) {
		return [withTextContent(textEl, newText)]
	}

	const lines = newText.split(/\r?\n/)
	if (lines.length <= 1) {
		return [withTextContent(textEl, newText)]
	}

	const nodes: XmlElement[] = []
	for (let i = 0; i < lines.length; i++) {
		if (i > 0) {
			nodes.push(makeWmlElement(textEl.prefix, textEl.namespaceUri, 'br'))
		}
		const segment = lines[i]!
		if (segment.length > 0) {
			nodes.push(withTextContent(textEl, segment))
		}
	}
	return nodes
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

function replaceElementsMap(
	node: XmlElement,
	updates: ReadonlyMap<XmlElement, readonly XmlElement[]>,
): XmlElement {
	let changed = false
	const nextChildren: XmlNode[] = []
	for (const child of node.children) {
		if (child.kind === 'element') {
			const replacement = updates.get(child)
			if (replacement !== undefined) {
				changed = true
				for (const item of replacement) {
					nextChildren.push(item)
				}
				continue
			}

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

type MatchFinder = (fullText: string) => MatchSpan[]

function createSingleMatchFinder(search: string, replacement: string): MatchFinder {
	return fullText => {
		const matches: MatchSpan[] = []
		let searchFrom = 0
		while (searchFrom <= fullText.length - search.length) {
			const idx = fullText.indexOf(search, searchFrom)
			if (idx === -1) {
				break
			}
			matches.push({ start: idx, end: idx + search.length, replacement })
			searchFrom = idx + search.length
		}
		return matches
	}
}

function createBatchMatchFinder(replacements: ReadonlyMap<string, string>): MatchFinder {
	// Longest keys first so prefix tokens cannot shadow longer keys at the same offset.
	const sortedKeys = Array.from(replacements.keys()).sort((a, b) => b.length - a.length)
	const regex = new RegExp(sortedKeys.map(escapeRegExp).join('|'), 'g')

	return fullText => {
		regex.lastIndex = 0
		const matches: MatchSpan[] = []
		let match: RegExpExecArray | null
		while ((match = regex.exec(fullText)) !== null) {
			const matched = match[0]
			const replacement = replacements.get(matched)
			if (replacement !== undefined) {
				matches.push({
					start: match.index,
					end: match.index + matched.length,
					replacement,
				})
			}
		}
		return matches
	}
}

function normalizeReplacementMap(
	replacements: Record<string, string> | ReadonlyMap<string, string>,
): Map<string, string> {
	const map = new Map<string, string>()
	const maybeMap = replacements as Partial<ReadonlyMap<string, string>>
	if (
		replacements instanceof Map ||
		(typeof maybeMap.entries === 'function' && typeof maybeMap.forEach === 'function')
	) {
		for (const [key, value] of (replacements as ReadonlyMap<string, string>).entries()) {
			if (key.length > 0) {
				map.set(key, value)
			}
		}
	}
	else {
		for (const [key, value] of Object.entries(replacements)) {
			if (key.length > 0) {
				map.set(key, value)
			}
		}
	}
	return map
}

/**
 * Replaces all matched spans within a `<w:p>` element in a single pass, including tokens
 * split across multiple `<w:r><w:t>` runs by Microsoft Word.
 */
function replaceInParagraph(
	paragraph: XmlElement,
	findMatches: MatchFinder,
	preserveLineBreaks: boolean,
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
		refs.push({ element: el, start, end: fullText.length, text: value, modified: false })
	}

	const matches = findMatches(fullText)
	if (matches.length === 0) {
		return { element: paragraph, count: 0 }
	}

	// Apply matches from end to start so earlier character offsets remain valid.
	for (let m = matches.length - 1; m >= 0; m--) {
		const { start: matchStart, end: matchEnd, replacement } = matches[m]!

		let firstTouched = true
		for (const ref of refs) {
			if (ref.end <= matchStart || ref.start >= matchEnd) {
				continue
			}

			const origLen = ref.end - ref.start
			const localStart = Math.max(0, matchStart - ref.start)
			const localEnd = Math.min(origLen, matchEnd - ref.start)
			const before = ref.text.slice(0, localStart)
			const after = ref.text.slice(localEnd)

			if (firstTouched) {
				ref.text = `${before}${replacement}${after}`
				firstTouched = false
			}
			else {
				ref.text = `${before}${after}`
			}
			ref.modified = true
		}
	}

	const updates = new Map<XmlElement, readonly XmlElement[]>()
	for (const ref of refs) {
		if (ref.modified) {
			updates.set(ref.element, buildReplacementNodes(ref.element, ref.text, preserveLineBreaks))
		}
	}

	return {
		element: replaceElementsMap(paragraph, updates),
		count: matches.length,
	}
}

function replaceTextRecursive(
	element: XmlElement,
	findMatches: MatchFinder,
	preserveLineBreaks: boolean,
): { element: XmlElement; count: number } {
	let current = element
	let totalCount = 0

	if (current.localName === 'p') {
		const result = replaceInParagraph(current, findMatches, preserveLineBreaks)
		current = result.element
		totalCount += result.count
	}

	let childrenChanged = false
	const nextChildren: XmlNode[] = []
	for (const child of current.children) {
		if (child.kind === 'element') {
			const res = replaceTextRecursive(child, findMatches, preserveLineBreaks)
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

function buildPlaceholderRegex(options: FindPlaceholdersOptions): RegExp | null {
	if (options.pattern) {
		const flags = options.pattern.flags.includes('g')
			? options.pattern.flags
			: `${options.pattern.flags}g`
		return new RegExp(options.pattern.source, flags)
	}

	const [open, close] = options.delimiters ?? ['{{', '}}']
	if (open.length === 0 || close.length === 0) {
		return null
	}

	const escapedOpen = escapeRegExp(open)
	const escapedClose = escapeRegExp(close)
	return new RegExp(
		`${escapedOpen}((?:(?!${escapedOpen}|${escapedClose})[\\s\\S])+?)${escapedClose}`,
		'g',
	)
}

function scanPlaceholdersRecursive(
	element: XmlElement,
	regex: RegExp,
	trimKey: boolean,
	partPath: string,
	scope: StoryScopeValue,
	found: Map<string, MutablePlaceholder>,
): void {
	if (element.localName === 'p') {
		const textElements: XmlElement[] = []
		collectParagraphTextElements(element, textElements)
		if (textElements.length > 0) {
			let fullText = ''
			for (const el of textElements) {
				fullText += extractElementText(el)
			}

			regex.lastIndex = 0
			let match: RegExpExecArray | null
			while ((match = regex.exec(fullText)) !== null) {
				if (match[0].length === 0) {
					regex.lastIndex++
					continue
				}

				const raw = match[0]
				const inner = match[1] ?? raw
				const key = trimKey ? inner.trim() : inner
				if (key.length === 0) {
					continue
				}

				const existing = found.get(key)
				if (existing) {
					existing.count++
					existing.rawTokens.add(raw)
					existing.parts.add(partPath)
					existing.scopes.add(scope)
				}
				else {
					found.set(key, {
						key,
						raw,
						rawTokens: new Set([raw]),
						count: 1,
						parts: new Set([partPath]),
						scopes: new Set([scope]),
					})
				}
			}
		}
	}

	// Avoid double-counting AlternateContent Choice + Fallback duplicates during extraction.
	if (element.localName === 'AlternateContent') {
		const choice = findChildElement(element, 'Choice')
		const branch = choice ?? findChildElement(element, 'Fallback')
		if (branch) {
			scanPlaceholdersRecursive(branch, regex, trimKey, partPath, scope, found)
		}
		return
	}

	for (const child of element.children) {
		if (child.kind === 'element') {
			scanPlaceholdersRecursive(child, regex, trimKey, partPath, scope, found)
		}
	}
}

/**
 * Round-trip DOCX editor for mutating OPC parts, injecting paragraphs, extracting and
 * replacing template placeholders across split runs and story parts, and repackaging
 * back into a valid `.docx`.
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

	/**
	 * Creates an independent copy of this editor sharing the same immutable `OpcPackage`
	 * without re-parsing the underlying ZIP archive. Copies any staged edits and deletions.
	 */
	public clone(): DocxEditor {
		const copy = new DocxEditor(this.#basePackage)
		for (const [lower, staged] of this.#staged) {
			copy.#staged.set(lower, {
				path: staged.path,
				data: staged.data instanceof Uint8Array ? staged.data.slice() : staged.data,
				compressionMethod: staged.compressionMethod,
			})
		}
		for (const lower of this.#deleted) {
			copy.#deleted.add(lower)
		}
		return copy
	}

	/**
	 * Discards all staged part modifications and deletions, restoring the editor to the
	 * original `basePackage` state for fast multi-record mail-merge reuse.
	 */
	public reset(): this {
		this.#staged.clear()
		this.#deleted.clear()
		return this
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

	private async resolveStoryParts(options: StoryPartsOptions = {}): Promise<TargetStoryPart[]> {
		const mainPath = await this.#basePackage.getMainDocumentPartPath()
		const canonicalMain = this.resolveCanonicalPath(mainPath)
		const seen = new Set<string>()
		const targets: TargetStoryPart[] = []

		if (this.hasPart(canonicalMain)) {
			seen.add(canonicalMain.toLowerCase())
			targets.push({ path: canonicalMain, scope: StoryScope.Document })
		}

		const storyKinds: readonly {
			readonly enabled: boolean
			readonly kind: OpcRelationshipKindValue
			readonly scope: StoryScopeValue
		}[] = [
			{
				enabled: options.includeHeaders ?? true,
				kind: OpcRelationshipKind.Header,
				scope: StoryScope.Header,
			},
			{
				enabled: options.includeFooters ?? true,
				kind: OpcRelationshipKind.Footer,
				scope: StoryScope.Footer,
			},
			{
				enabled: options.includeFootnotes ?? true,
				kind: OpcRelationshipKind.Footnotes,
				scope: StoryScope.Footnotes,
			},
			{
				enabled: options.includeEndnotes ?? true,
				kind: OpcRelationshipKind.Endnotes,
				scope: StoryScope.Endnotes,
			},
		]

		for (const entry of storyKinds) {
			if (!entry.enabled) {
				continue
			}

			const rels = await this.#basePackage.getRelationshipsByKind(mainPath, entry.kind)
			for (const rel of rels) {
				if (rel.resolvedTarget === null || !this.hasPart(rel.resolvedTarget)) {
					continue
				}
				const canonical = this.resolveCanonicalPath(rel.resolvedTarget)
				const lower = canonical.toLowerCase()
				if (seen.has(lower)) {
					continue
				}
				seen.add(lower)
				targets.push({ path: canonical, scope: entry.scope })
			}
		}

		return targets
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

	private async applyReplacementPass(
		findMatches: MatchFinder,
		options: ReplaceTextOptions,
	): Promise<ReplaceTextResult> {
		const preserveLineBreaks = options.preserveLineBreaks ?? true
		const targets = await this.resolveStoryParts(options)
		const byPart: Record<string, number> = {}
		let total = 0

		for (const target of targets) {
			const xml = await this.readPartXml(target.path)
			const { element: updated, count } = replaceTextRecursive(
				xml,
				findMatches,
				preserveLineBreaks,
			)
			if (count > 0) {
				this.setPartXml(target.path, updated)
				byPart[target.path] = count
				total += count
			}
		}

		return { replacements: total, byPart }
	}

	/**
	 * Replaces all occurrences of `search` with `replacement` across the main document
	 * and linked story parts (headers, footers, footnotes, endnotes by default), seamlessly
	 * handling tokens split across multiple `<w:r><w:t>` runs and multiline values.
	 */
	public async replaceText(
		search: string,
		replacement: string,
		options: ReplaceTextOptions = {},
	): Promise<ReplaceTextResult> {
		if (search.length === 0) {
			return { replacements: 0, byPart: {} }
		}

		return this.applyReplacementPass(createSingleMatchFinder(search, replacement), options)
	}

	/**
	 * Applies a batch of literal search-and-replace pairs in a single pass per XML part,
	 * parsing and serializing each modified part once without recursive re-replacement.
	 */
	public async replaceAll(
		replacements: Record<string, string> | ReadonlyMap<string, string>,
		options: ReplaceTextOptions = {},
	): Promise<ReplaceTextResult> {
		const map = normalizeReplacementMap(replacements)
		if (map.size === 0) {
			return { replacements: 0, byPart: {} }
		}

		return this.applyReplacementPass(createBatchMatchFinder(map), options)
	}

	/**
	 * Extracts unique template placeholders in order of first appearance across the main
	 * document and included story parts, safely reconstructing tokens split across runs.
	 */
	public async findPlaceholders(
		options: FindPlaceholdersOptions = {},
	): Promise<PlaceholderMatch[]> {
		const regex = buildPlaceholderRegex(options)
		if (!regex) {
			return []
		}

		const trimKey = options.trimKey ?? true
		const targets = await this.resolveStoryParts(options)
		const found = new Map<string, MutablePlaceholder>()

		for (const target of targets) {
			const xml = await this.readPartXml(target.path)
			scanPlaceholdersRecursive(xml, regex, trimKey, target.path, target.scope, found)
		}

		const results: PlaceholderMatch[] = []
		for (const item of found.values()) {
			results.push({
				key: item.key,
				raw: item.raw,
				rawTokens: Array.from(item.rawTokens),
				count: item.count,
				parts: Array.from(item.parts),
				scopes: Array.from(item.scopes),
			})
		}
		return results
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

/**
 * Convenience helper that extracts unique template placeholders from a `.docx`
 * buffer, `OpcPackage`, or `DocxEditor` across the document and linked story parts.
 */
export async function extractPlaceholders(
	input: ArrayBuffer | Uint8Array | OpcPackage | DocxEditor,
	options: FindPlaceholdersOptions = {},
): Promise<PlaceholderMatch[]> {
	const editor =
		input instanceof DocxEditor
			? input
			: input instanceof OpcPackage
				? DocxEditor.fromPackage(input)
				: await DocxEditor.from(input)
	return editor.findPlaceholders(options)
}
