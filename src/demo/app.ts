import {
	BrButton,
	BrCard,
	BrCheckBox,
	BrConfig,
	BrElement,
	BrFilePickerArea,
	BrFor,
	BrHeading,
	BrIf,
	BrInput,
	BrTab,
	BrTabPanel,
	BrTabs,
	State,
} from '@biru/biru-ui'
import type { BrConfigTheme } from '@biru/biru-ui'
import { DocxEditor, downloadDocx } from '../editor/index.ts'
import type { PlaceholderMatch } from '../editor/index.ts'
import { DocxViewer, OpcPackage, parseDocx, ZipCompressionMethod } from '../index.ts'
import { downloadPdf, exportLayoutToPdf, PdfExportMode } from '../pdf/index.ts'
import type {
	DocumentBlock,
	DocxDocument,
	InlineNode,
	OpcPartInfo,
	OpcRelationship,
} from '../index.ts'
import { createSampleDocxBytes } from './sample-docx.ts'
import './styles.css'

interface LoadedPackageState {
	readonly fileName: string
	readonly fileSize: number
	readonly pkg: OpcPackage
	readonly editor: DocxEditor
	readonly parts: readonly OpcPartInfo[]
	readonly mainDocumentPath: string | null
	readonly rootRels: readonly OpcRelationship[]
	readonly docRels: readonly OpcRelationship[]
}

interface PartPreviewState {
	readonly path: string
	readonly contentType: string | undefined
	readonly kind: 'text' | 'image' | 'binary'
	readonly text?: string
	readonly imageUrl?: string
	readonly byteLength: number
	readonly modified: boolean
}

function formatBytes(bytes: number): string {
	if (bytes < 1024) {
		return `${bytes} B`
	}
	if (bytes < 1024 * 1024) {
		return `${(bytes / 1024).toFixed(1)} KB`
	}
	return `${(bytes / (1024 * 1024)).toFixed(2)} MB`
}

function formatMethod(method: number): string {
	if (method === ZipCompressionMethod.Stored) {
		return 'Stored (0)'
	}
	if (method === ZipCompressionMethod.Deflate) {
		return 'Deflate (8)'
	}
	return `Method (${method})`
}

function isTextPart(part: OpcPartInfo): boolean {
	const ct = part.contentType?.toLowerCase() ?? ''
	const lower = part.path.toLowerCase()
	return (
		ct.includes('xml') ||
		ct.startsWith('text/') ||
		lower.endsWith('.xml') ||
		lower.endsWith('.rels')
	)
}

function isImagePart(part: OpcPartInfo): boolean {
	const ct = part.contentType?.toLowerCase() ?? ''
	return ct.startsWith('image/') && !ct.includes('emf') && !ct.includes('wmf')
}

function createRelsCard(title: string, rels: readonly OpcRelationship[]): BrCard {
	const headerRow = new BrElement('tr', {}, [
		new BrElement('th', {}, ['Id']),
		new BrElement('th', {}, ['Mode']),
		new BrElement('th', {}, ['Target']),
		new BrElement('th', {}, ['Resolved Path']),
		new BrElement('th', {}, ['Type']),
	])

	const bodyRows = rels.map(rel =>
		new BrElement('tr', {}, [
			new BrElement('td', { className: 'demo-mono' }, [rel.id]),
			new BrElement('td', {}, [rel.targetMode]),
			new BrElement('td', { className: 'demo-mono' }, [rel.target]),
			new BrElement('td', { className: 'demo-mono' }, [rel.resolvedTarget ?? '—']),
			new BrElement('td', { className: 'demo-mono' }, [rel.type]),
		]),
	)

	return new BrCard({ variant: BrCard.Variant.Outlined, className: 'demo-rels-table-wrap' }, [
		new BrHeading({ level: BrHeading.Level.H3 }, [`${title} (${rels.length})`]),
		rels.length === 0
			? new BrElement('p', { className: 'demo-subtitle' }, ['No relationships found.'])
			: new BrElement('table', { className: 'demo-rels-table' }, [
					new BrElement('thead', {}, [headerRow]),
					new BrElement('tbody', {}, bodyRows),
				]),
	])
}

function renderInlineChip(inline: InlineNode): BrElement {
	if (inline.kind === 'tab') {
		return new BrElement('span', { className: 'demo-badge' }, ['[TAB]'])
	}
	if (inline.kind === 'break') {
		return new BrElement('span', { className: 'demo-badge' }, [`[BR:${inline.breakType}]`])
	}
	if (inline.kind === 'image') {
		return new BrElement('span', { className: 'demo-badge' }, [
			`[IMG:${inline.mediaId} ${Math.round(inline.widthPt)}×${Math.round(inline.heightPt)}pt]`,
		])
	}
	if (inline.kind === 'field') {
		return new BrElement('span', { className: 'demo-badge' }, [
			`[FIELD:${inline.fieldKind}]`,
		])
	}

	const style = inline.style
	const cssStyle: Record<string, string> = {
		fontWeight: style.bold ? '700' : '400',
		fontStyle: style.italic ? 'italic' : 'normal',
		textDecoration: style.underline !== 'none' ? 'underline' : style.strike ? 'line-through' : 'none',
		color: style.color,
	}
	if (style.highlight) {
		cssStyle['backgroundColor'] = style.highlight
	}
	else if (style.shading) {
		cssStyle['backgroundColor'] = style.shading
	}

	const title =
		`${style.fontFamily} ${style.fontSizePt}pt · ${style.color}` +
		(inline.hyperlink?.url ? ` · link: ${inline.hyperlink.url}` : '')

	return new BrElement(
		'span',
		{
			className: 'demo-run-chip',
			style: cssStyle,
			attributes: { title },
		},
		[inline.text],
	)
}

function renderBlockCard(block: DocumentBlock, index: number): BrElement {
	if (block.kind === 'table') {
		const totalCells = block.rows.reduce((sum, r) => sum + r.cells.length, 0)
		return new BrElement('div', { className: 'demo-ir-block' }, [
			new BrElement('div', { className: 'demo-ir-badges' }, [
				new BrElement('span', { className: 'demo-badge' }, [`#${index + 1}`]),
				new BrElement('span', { className: 'demo-badge' }, [
					`table: ${block.rows.length} rows · ${block.gridColumnWidthsPt.length || '?'} cols · ${totalCells} cells`,
				]),
				new BrElement('span', { className: 'demo-badge' }, [
					`style=${block.styleId ?? 'none'}`,
				]),
			]),
		])
	}
	if (block.kind === 'unsupported') {
		return new BrElement('div', { className: 'demo-ir-block' }, [
			new BrElement('div', { className: 'demo-ir-badges' }, [
				new BrElement('span', { className: 'demo-badge' }, [`#${index + 1}`]),
				new BrElement('span', { className: 'demo-badge' }, [`unsupported: <${block.tagName}>`]),
			]),
		])
	}

	const s = block.style
	const badges: string[] = [
		`#${index + 1}`,
		`style=${s.styleId ?? 'none'}`,
		`align=${s.align}`,
		`${s.defaultRunStyle.fontFamily} ${s.defaultRunStyle.fontSizePt}pt`,
		`space=${s.spacing.beforePt}/${s.spacing.afterPt}pt`,
		`line=${s.spacing.lineRule === 'auto' ? `${s.spacing.line.toFixed(2)}x` : `${s.spacing.line}pt (${s.spacing.lineRule})`}`,
	]
	if (s.indent.leftPt !== 0 || s.indent.rightPt !== 0 || s.indent.firstLinePt !== 0) {
		badges.push(`ind=${s.indent.leftPt}/${s.indent.rightPt}/${s.indent.firstLinePt}pt`)
	}
	if (block.listMarker) {
		badges.push(`marker="${block.listMarker.text}"`)
	}
	else if (s.listRef) {
		badges.push(`list=${s.listRef.numId}:${s.listRef.ilvl}`)
	}

	return new BrElement('div', { className: 'demo-ir-block' }, [
		new BrElement(
			'div',
			{ className: 'demo-ir-badges' },
			badges.map(text => new BrElement('span', { className: 'demo-badge' }, [text])),
		),
		block.inlines.length === 0
			? new BrElement('span', { className: 'demo-subtitle' }, ['(empty paragraph)'])
			: new BrElement('div', { className: 'demo-ir-runs' }, block.inlines.map(renderInlineChip)),
	])
}

/** Mounts the DOCX Canvas Viewer, Document IR, Package Inspector, and Editor demo into `container`. */
export function mountDemo(container: HTMLElement): void {
	const theme = new State<BrConfigTheme>(BrConfig.Theme.System)
	const errorMessage = new State<string | null>(null)
	const editorStatus = new State<string | null>(null)
	const loaded = new State<LoadedPackageState | null>(null)
	const parsedDoc = new State<DocxDocument | null>(null)
	const selectedPath = new State<string | null>(null)
	const preview = new State<PartPreviewState | null>(null)
	const activeTab = new State<'canvas' | 'ir' | 'parts' | 'rels' | 'editor'>('canvas')
	const modifiedCount = new State<number>(0)

	const zoom = new State<number>(1)
	const debugOverlay = new State<boolean>(false)
	const textLayerEnabled = new State<boolean>(true)
	const currentPage = new State<number>(1)
	const totalPages = new State<number>(0)
	const searchQuery = new State<string>('')
	const searchCount = new State<number>(0)
	const searchActiveIndex = new State<number>(-1)

	const injectText = new State<string>('Injected paragraph from docx-viewer/editor')
	const injectBold = new State<boolean>(true)
	const injectItalic = new State<boolean>(false)
	const findText = new State<string>('{{role}}')
	const replaceWith = new State<string>('Developer')
	const placeholders = new State<readonly PlaceholderMatch[]>([])
	const placeholderDrafts = new Map<string, string>()

	const syncPlaceholders = async (editor: DocxEditor): Promise<void> => {
		try {
			placeholders.set(await editor.findPlaceholders())
		}
		catch {
			placeholders.set([])
		}
	}

	let activeImageUrl: string | null = null
	let activeViewer: DocxViewer | null = null

	const revokeActiveImageUrl = (): void => {
		if (activeImageUrl) {
			URL.revokeObjectURL(activeImageUrl)
			activeImageUrl = null
		}
	}

	const disposeViewer = (): void => {
		if (activeViewer) {
			activeViewer.dispose()
			activeViewer = null
		}
	}

	const selectPart = async (editor: DocxEditor, part: OpcPartInfo): Promise<void> => {
		selectedPath.set(part.path)
		revokeActiveImageUrl()

		try {
			const modified = editor.modifiedParts.has(part.path)
			if (isTextPart(part)) {
				const text = await editor.readPartText(part.path)
				preview.set({
					path: part.path,
					contentType: part.contentType,
					kind: 'text',
					text,
					byteLength: new TextEncoder().encode(text).byteLength,
					modified,
				})
			}
			else if (isImagePart(part)) {
				const bytes = await editor.readPartBytes(part.path)
				const url = URL.createObjectURL(
					new Blob([bytes as BlobPart], { type: part.contentType ?? 'image/png' }),
				)
				activeImageUrl = url
				preview.set({
					path: part.path,
					contentType: part.contentType,
					kind: 'image',
					imageUrl: url,
					byteLength: bytes.byteLength,
					modified,
				})
			}
			else {
				const bytes = await editor.readPartBytes(part.path)
				const head = Array.from(bytes.subarray(0, 64))
					.map(b => b.toString(16).padStart(2, '0'))
					.join(' ')
				preview.set({
					path: part.path,
					contentType: part.contentType,
					kind: 'binary',
					text: `Binary part (${formatBytes(bytes.byteLength)})\nFirst bytes (hex):\n${head}`,
					byteLength: bytes.byteLength,
					modified,
				})
			}
		}
		catch (err) {
			const msg = err instanceof Error ? err.message : String(err)
			errorMessage.set(`Failed to read part "${part.path}": ${msg}`)
		}
	}

	const refreshAfterEdit = async (state: LoadedPackageState): Promise<void> => {
		modifiedCount.set(state.editor.modifiedParts.size)
		await syncPlaceholders(state.editor)
		const targetPath = selectedPath.value ?? state.mainDocumentPath
		if (targetPath) {
			const match = state.parts.find(p => p.path.toLowerCase() === targetPath.toLowerCase())
			if (match) {
				await selectPart(state.editor, match)
			}
		}

		try {
			const updatedBytes = await state.editor.toBytes()
			const nextDoc = await parseDocx(updatedBytes)
			parsedDoc.set(nextDoc)
			if (activeViewer) {
				const layout = await activeViewer.load(nextDoc)
				totalPages.set(layout.totalPages)
			}
		}
		catch {
			// Keep previous IR/Canvas if user staged invalid custom XML
		}
	}

	const loadBuffer = async (fileName: string, buffer: ArrayBuffer | Uint8Array): Promise<void> => {
		errorMessage.set(null)
		editorStatus.set(null)
		revokeActiveImageUrl()
		disposeViewer()
		preview.set(null)
		selectedPath.set(null)
		parsedDoc.set(null)
		modifiedCount.set(0)
		placeholders.set([])
		placeholderDrafts.clear()
		currentPage.set(1)
		totalPages.set(0)
		searchQuery.set('')
		searchCount.set(0)
		searchActiveIndex.set(-1)

		try {
			const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer)
			const pkg = await OpcPackage.from(bytes)
			const editor = DocxEditor.fromPackage(pkg)
			const parts = pkg.listParts()
			const rootRels = await pkg.getRelationships('')

			let mainDocumentPath: string | null = null
			let docRels: readonly OpcRelationship[] = []
			try {
				mainDocumentPath = await pkg.getMainDocumentPartPath()
				docRels = await pkg.getRelationships(mainDocumentPath)
				parsedDoc.set(await parseDocx(pkg))
			}
			catch {
				mainDocumentPath = null
			}

			loaded.set({
				fileName,
				fileSize: bytes.byteLength,
				pkg,
				editor,
				parts,
				mainDocumentPath,
				rootRels,
				docRels,
			})

			const defaultPart =
				parts.find(p => p.path.toLowerCase() === mainDocumentPath?.toLowerCase()) ?? parts[0]
			if (defaultPart) {
				await selectPart(editor, defaultPart)
			}
			await syncPlaceholders(editor)
		}
		catch (err) {
			loaded.set(null)
			const msg = err instanceof Error ? err.message : String(err)
			errorMessage.set(`Failed to open "${fileName}": ${msg}`)
		}
	}

	const handleLoadSample = async (): Promise<void> => {
		const sampleBytes = await createSampleDocxBytes()
		await loadBuffer('sample-docx-viewer.docx', sampleBytes)
	}

	const runSearch = (query: string): void => {
		searchQuery.set(query)
		if (!activeViewer || query.trim().length === 0) {
			activeViewer?.clearSearch()
			searchCount.set(0)
			searchActiveIndex.set(-1)
			return
		}
		const matches = activeViewer.search(query)
		searchCount.set(matches.length)
		searchActiveIndex.set(activeViewer.activeMatchIndex)
	}

	const toggleTheme = (): void => {
		const next = theme.value === BrConfig.Theme.Dark ? BrConfig.Theme.Light : BrConfig.Theme.Dark
		theme.set(next)
	}

	const applyZoom = (nextZoom: number): void => {
		const clamped = Math.max(0.25, Math.min(3, Math.round(nextZoom * 100) / 100))
		zoom.set(clamped)
		activeViewer?.setZoom(clamped)
	}

	const createInspectorPanels = (state: LoadedPackageState): {
		canvasPanel: BrTabPanel
		irPanel: BrTabPanel
		partsPanel: BrTabPanel
		relsPanel: BrTabPanel
		editorPanel: BrTabPanel
	} => {
		const canvasPanel = new BrTabPanel({}, () => [
			new BrIf(
				parsedDoc,
				{
					keyed: true,
					fallback: () => [
						new BrElement('p', { className: 'demo-subtitle' }, [
							'No WordprocessingML document body could be rendered.',
						]),
					],
				},
				doc => [
					new BrElement('div', { className: 'demo-canvas-section' }, [
						new BrCard({ variant: BrCard.Variant.Outlined, className: 'demo-canvas-toolbar' }, [
							new BrElement('div', { className: 'demo-toolbar-group' }, [
								new BrButton(
									{
										variant: [BrButton.Variant.Outlined],
										size: BrButton.Size.Small,
										events: { click: () => applyZoom(zoom.value - 0.15) },
									},
									['−'],
								),
								new BrElement('span', { className: 'demo-toolbar-label' }, [
									State.computed(() => `${Math.round(zoom.value * 100)}%`),
								]),
								new BrButton(
									{
										variant: [BrButton.Variant.Outlined],
										size: BrButton.Size.Small,
										events: { click: () => applyZoom(zoom.value + 0.15) },
									},
									['+'],
								),
								new BrButton(
									{
										variant: [BrButton.Variant.Outlined],
										size: BrButton.Size.Small,
										events: { click: () => applyZoom(1) },
									},
									['100%'],
								),
								new BrButton(
									{
										variant: [BrButton.Variant.Outlined],
										size: BrButton.Size.Small,
										events: {
											click: () => {
												if (activeViewer) {
													zoom.set(activeViewer.fitToWidth())
												}
											},
										},
									},
									['Fit Width'],
								),
							]),
							new BrElement('div', { className: 'demo-toolbar-group' }, [
								new BrButton(
									{
										variant: [BrButton.Variant.Outlined],
										size: BrButton.Size.Small,
										events: {
											click: () => activeViewer?.scrollToPage(currentPage.value - 1),
										},
									},
									['Prev'],
								),
								new BrElement('span', { className: 'demo-toolbar-label' }, [
									State.computed(() => `Page ${currentPage.value} / ${totalPages.value || 1}`),
								]),
								new BrButton(
									{
										variant: [BrButton.Variant.Outlined],
										size: BrButton.Size.Small,
										events: {
											click: () => activeViewer?.scrollToPage(currentPage.value + 1),
										},
									},
									['Next'],
								),
							]),
							new BrElement('div', { className: 'demo-toolbar-group' }, [
								new BrInput({
									value: searchQuery,
									placeholder: 'Find in document…',
									size: BrInput.Size.Small,
									style: { width: '170px' },
									inputEvents: {
										input: ev => {
											const target = ev.target as HTMLInputElement
											runSearch(target.value)
										},
									},
								}),
								new BrButton(
									{
										variant: [BrButton.Variant.Outlined],
										size: BrButton.Size.Small,
										events: {
											click: () => {
												activeViewer?.prevMatch()
												searchActiveIndex.set(activeViewer?.activeMatchIndex ?? -1)
											},
										},
									},
									['↑'],
								),
								new BrButton(
									{
										variant: [BrButton.Variant.Outlined],
										size: BrButton.Size.Small,
										events: {
											click: () => {
												activeViewer?.nextMatch()
												searchActiveIndex.set(activeViewer?.activeMatchIndex ?? -1)
											},
										},
									},
									['↓'],
								),
								new BrElement('span', { className: 'demo-toolbar-label' }, [
									State.computed(() => {
										if (searchQuery.value.trim().length === 0) {
											return ''
										}
										if (searchCount.value === 0) {
											return '0 / 0'
										}
										return `${searchActiveIndex.value + 1} / ${searchCount.value}`
									}),
								]),
							]),
							new BrElement('div', { className: 'demo-toolbar-group' }, [
								new BrCheckBox(
									{
										checked: textLayerEnabled,
										events: {
											change: () => {
												activeViewer?.setTextLayer(textLayerEnabled.value)
											},
										},
									},
									['Text Select'],
								),
								new BrCheckBox(
									{
										checked: debugOverlay,
										events: {
											change: () => {
												activeViewer?.setDebugOverlay(debugOverlay.value)
											},
										},
									},
									['Debug Guides'],
								),
								new BrButton(
									{
										variant: [BrButton.Variant.Filled],
										size: BrButton.Size.Small,
										events: {
											click: () => {
												void (async () => {
													if (!activeViewer?.layout) {
														return
													}
													try {
														errorMessage.set(null)
														const pdfBytes = await exportLayoutToPdf(
															activeViewer.layout,
															doc,
															{
																mode: PdfExportMode.Vector,
																useLocalFonts: true,
																title: state.fileName,
															},
														)
														const baseName = state.fileName.replace(/\.docx$/i, '')
														downloadPdf(pdfBytes, `${baseName}.pdf`)
													}
													catch (err) {
														const msg = err instanceof Error ? err.message : String(err)
														errorMessage.set(`PDF export failed: ${msg}`)
													}
												})()
											},
										},
									},
									['Export PDF'],
								),
							]),
						]),
						new BrElement('div', {
							className: 'demo-canvas-viewport',
							onCreate: host => {
								disposeViewer()
								const viewer = new DocxViewer({
									container: host,
									zoom: zoom.value,
									debugOverlay: debugOverlay.value,
									textLayer: textLayerEnabled.value,
									onPageChange: (page, total) => {
										currentPage.set(page)
										totalPages.set(total)
									},
								})
								activeViewer = viewer
								void viewer.load(doc).then(res => {
									totalPages.set(res.totalPages)
									if (searchQuery.value.trim().length > 0) {
										runSearch(searchQuery.value)
									}
								})
							},
							onRemove: () => {
								disposeViewer()
							},
						}),
					]),
				],
			),
		])

		const irPanel = new BrTabPanel({}, () => [
			new BrIf(
				parsedDoc,
				{
					keyed: true,
					fallback: () => [
						new BrElement('p', { className: 'demo-subtitle' }, [
							'No WordprocessingML document body could be parsed from this package.',
						]),
					],
				},
				doc => [
					new BrElement('div', { className: 'demo-ir-stack' }, [
						new BrCard({ variant: BrCard.Variant.Outlined, className: 'demo-ir-card' }, [
							new BrHeading({ level: BrHeading.Level.H3 }, [
								`Theme: ${doc.theme.name} (major: ${doc.theme.majorFont} · minor: ${doc.theme.minorFont})`,
							]),
							new BrElement('div', { className: 'demo-subtitle' }, [
								`Styles loaded: ${doc.stylesCount} · Default tab stop: ${doc.defaultTabStopPt}pt`,
							]),
							new BrElement(
								'div',
								{ className: 'demo-swatches' },
								Object.entries(doc.theme.colors).map(([key, hex]) =>
									new BrElement('span', { className: 'demo-swatch' }, [
										new BrElement('span', {
											className: 'demo-swatch-dot',
											style: { backgroundColor: hex },
										}),
										new BrElement('span', { className: 'demo-mono' }, [`${key} ${hex}`]),
									]),
								),
							),
						]),
						...doc.sections.map((section, secIndex) => {
							const props = section.properties
							const m = props.margins
							return new BrCard(
								{ variant: BrCard.Variant.Outlined, className: 'demo-ir-card' },
								[
									new BrHeading({ level: BrHeading.Level.H3 }, [
										`Section ${secIndex + 1} (${section.blocks.length} blocks)`,
									]),
									new BrElement('div', { className: 'demo-ir-badges' }, [
										new BrElement('span', { className: 'demo-badge' }, [
											`${props.widthPt}×${props.heightPt}pt (${props.orientation})`,
										]),
										new BrElement('span', { className: 'demo-badge' }, [
											`margins T:${m.topPt} R:${m.rightPt} B:${m.bottomPt} L:${m.leftPt}pt`,
										]),
										new BrElement('span', { className: 'demo-badge' }, [
											`cols=${props.columns}`,
										]),
										new BrElement('span', { className: 'demo-badge' }, [
											`break=${props.breakType}`,
										]),
									]),
									...section.blocks.map((block, bIdx) => renderBlockCard(block, bIdx)),
								],
							)
						}),
					]),
				],
			),
		])

		const partsPanel = new BrTabPanel({}, () => [
			new BrElement('div', { className: 'demo-inspector-grid' }, [
				new BrCard({ variant: BrCard.Variant.Outlined, className: 'demo-part-list' }, [
					new BrFor(state.parts, { key: p => p.path }, partState => {
						const part = partState.value
						const isSelected = State.computed(() => selectedPath.value === part.path)
						return new BrElement(
							'button',
							{
								className: 'demo-part-row',
								attributes: {
									type: 'button',
									'data-selected': State.computed(() => String(isSelected.value)),
								},
								events: {
									click: () => {
										void selectPart(state.editor, part)
									},
								},
							},
							[
								new BrElement('span', { className: 'demo-part-path' }, [part.path]),
								new BrElement('span', { className: 'demo-part-meta' }, [
									`${part.contentType ?? 'unknown'} · ${formatMethod(part.compressionMethod)} · ${formatBytes(part.compressedSize)} → ${formatBytes(part.uncompressedSize)}`,
								]),
							],
						)
					}),
				]),
				new BrCard({ variant: BrCard.Variant.Outlined, className: 'demo-preview-card' }, [
					new BrIf(
						preview,
						{
							keyed: true,
							fallback: () => [
								new BrElement('p', { className: 'demo-subtitle' }, [
									'Select a part on the left to inspect its contents.',
								]),
							],
						},
						p => [
							new BrElement('div', {}, [
								new BrElement('div', { className: 'demo-part-path' }, [
									p.modified ? `${p.path} (modified)` : p.path,
								]),
								new BrElement('div', { className: 'demo-part-meta' }, [
									`${p.contentType ?? 'unknown'} · ${formatBytes(p.byteLength)}`,
								]),
							]),
							p.kind === 'image' && p.imageUrl
								? new BrElement('img', {
										className: 'demo-image-preview',
										attributes: { src: p.imageUrl, alt: p.path },
									})
								: new BrElement('pre', { className: 'demo-code' }, [p.text ?? '']),
						],
					),
				]),
			]),
		])

		const relsPanel = new BrTabPanel({}, () => [
			new BrElement('div', { className: 'demo-rels-section' }, [
				createRelsCard('Package Relationships (_rels/.rels)', state.rootRels),
				createRelsCard(
					`Main Document Relationships (${state.mainDocumentPath ?? 'none'})`,
					state.docRels,
				),
			]),
		])

		const editorPanel = new BrTabPanel({}, () => [
			new BrElement('div', { className: 'demo-editor-grid' }, [
				new BrCard({ variant: BrCard.Variant.Outlined, className: 'demo-editor-card' }, [
					new BrHeading({ level: BrHeading.Level.H3 }, ['Inject Paragraph']),
					new BrElement('div', { className: 'demo-field' }, [
						new BrElement('span', { className: 'demo-field-label' }, ['Paragraph text']),
						new BrInput({
							value: injectText,
							placeholder: 'Enter text to append to word/document.xml',
						}),
					]),
					new BrElement('div', { className: 'demo-checkbox-row' }, [
						new BrCheckBox({ checked: injectBold }, ['Bold']),
						new BrCheckBox({ checked: injectItalic }, ['Italic']),
					]),
					new BrButton(
						{
							variant: [BrButton.Variant.Filled],
							events: {
								click: () => {
									void (async () => {
										try {
											errorMessage.set(null)
											await state.editor.appendParagraph(injectText.value, {
												bold: injectBold.value,
												italic: injectItalic.value,
											})
											modifiedCount.set(state.editor.modifiedParts.size)
											editorStatus.set(
												`Appended paragraph to ${state.mainDocumentPath ?? 'document.xml'}.`,
											)
											await refreshAfterEdit(state)
										}
										catch (err) {
											const msg = err instanceof Error ? err.message : String(err)
											errorMessage.set(`Inject failed: ${msg}`)
										}
									})()
								},
							},
						},
						['Append Paragraph'],
					),
				]),
				new BrCard({ variant: BrCard.Variant.Outlined, className: 'demo-editor-card' }, [
					new BrHeading({ level: BrHeading.Level.H3 }, ['Find & Replace (Split-Run Safe)']),
					new BrElement('div', { className: 'demo-field' }, [
						new BrElement('span', { className: 'demo-field-label' }, ['Search token']),
						new BrInput({ value: findText, placeholder: 'e.g. {{role}}' }),
					]),
					new BrElement('div', { className: 'demo-field' }, [
						new BrElement('span', { className: 'demo-field-label' }, ['Replace with']),
						new BrInput({ value: replaceWith, placeholder: 'Replacement text' }),
					]),
					new BrButton(
						{
							variant: [BrButton.Variant.Filled],
							events: {
								click: () => {
									void (async () => {
										try {
											errorMessage.set(null)
											const res = await state.editor.replaceText(
												findText.value,
												replaceWith.value,
											)
											const partCount = Object.keys(res.byPart).length
											editorStatus.set(
												`Replaced ${res.replacements} occurrence(s) of "${findText.value}" across ${partCount} part(s).`,
											)
											await refreshAfterEdit(state)
										}
										catch (err) {
											const msg = err instanceof Error ? err.message : String(err)
											errorMessage.set(`Replace failed: ${msg}`)
										}
									})()
								},
							},
						},
						['Replace All'],
					),
				]),
				new BrCard({ variant: BrCard.Variant.Outlined, className: 'demo-editor-card' }, [
					new BrHeading({ level: BrHeading.Level.H3 }, [
						'Template Placeholders (Mail Merge)',
					]),
					new BrIf(
						State.computed(() => placeholders.value.length > 0),
						{
							fallback: () => [
								new BrElement('p', { className: 'demo-subtitle' }, [
									'No {{placeholder}} tokens found across document, headers, footers, footnotes, or endnotes.',
								]),
							],
						},
						() => [
							new BrFor(placeholders, { key: p => p.key }, itemState => {
								const match = itemState.value
								const initial = placeholderDrafts.get(match.key) ?? ''
								return new BrElement('div', { className: 'demo-field' }, [
									new BrElement('div', { className: 'demo-ir-badges' }, [
										new BrElement('span', { className: 'demo-field-label demo-mono' }, [
											match.raw,
										]),
										new BrElement('span', { className: 'demo-badge' }, [
											`×${match.count}`,
										]),
										...match.scopes.map(
											scope => new BrElement('span', { className: 'demo-badge' }, [scope]),
										),
									]),
									new BrElement('textarea', {
										className: 'demo-textarea',
										attributes: {
											rows: '2',
											placeholder: `Value for ${match.key} (Enter for multiline <w:br/>)`,
										},
										onCreate: el => {
											const textarea = el as HTMLTextAreaElement
											textarea.value = initial
										},
										events: {
											input: ev => {
												const target = ev.target as HTMLTextAreaElement
												placeholderDrafts.set(match.key, target.value)
											},
										},
									}),
								])
							}),
							new BrButton(
								{
									variant: [BrButton.Variant.Filled],
									events: {
										click: () => {
											void (async () => {
												try {
													errorMessage.set(null)
													const batch: Record<string, string> = {}
													for (const match of placeholders.value) {
														const value = placeholderDrafts.get(match.key)
														if (value !== undefined && value.length > 0) {
															for (const token of match.rawTokens) {
																batch[token] = value
															}
														}
													}
													const res = await state.editor.replaceAll(batch)
													const partCount = Object.keys(res.byPart).length
													editorStatus.set(
														`Merged ${res.replacements} placeholder(s) across ${partCount} part(s).`,
													)
													await refreshAfterEdit(state)
												}
												catch (err) {
													const msg = err instanceof Error ? err.message : String(err)
													errorMessage.set(`Mail merge failed: ${msg}`)
												}
											})()
										},
									},
								},
								['Merge All Placeholders'],
							),
						],
					),
				]),
			]),
			new BrCard({ variant: BrCard.Variant.Outlined, className: 'demo-export-bar' }, [
				new BrElement('div', {}, [
					new BrElement('div', { className: 'demo-stat-value' }, ['Repackage & Export']),
					new BrElement('div', { className: 'demo-subtitle' }, [
						State.computed(
							() =>
								`Subpath: docx-viewer/editor · ${modifiedCount.value} modified part(s) staged`,
						),
					]),
				]),
				new BrElement('div', { className: 'demo-actions' }, [
					new BrButton(
						{
							variant: [BrButton.Variant.Outlined],
							events: {
								click: () => {
									void (async () => {
										errorMessage.set(null)
										state.editor.reset()
										placeholderDrafts.clear()
										editorStatus.set('Reset all staged edits back to original document.')
										await refreshAfterEdit(state)
									})()
								},
							},
						},
						['Reset Edits'],
					),
					new BrButton(
						{
							variant: [BrButton.Variant.Filled],
							events: {
								click: () => {
									void (async () => {
										try {
											errorMessage.set(null)
											const blob = await state.editor.toBlob()
											const baseName = state.fileName.replace(/\.docx$/i, '')
											downloadDocx(blob, `${baseName}-edited.docx`)
											editorStatus.set(
												`Downloaded ${baseName}-edited.docx (${formatBytes(blob.size)}).`,
											)
										}
										catch (err) {
											const msg = err instanceof Error ? err.message : String(err)
											errorMessage.set(`Export failed: ${msg}`)
										}
									})()
								},
							},
						},
						['Download .docx'],
					),
				]),
			]),
			new BrIf(editorStatus, { keyed: true }, msg => [
				new BrElement('div', { className: 'demo-status' }, [msg]),
			]),
		])

		return { canvasPanel, irPanel, partsPanel, relsPanel, editorPanel }
	}

	const app = new BrConfig({ theme, className: 'demo-shell' }, [
		new BrElement('header', { className: 'demo-header' }, [
			new BrElement('div', {}, [
				new BrHeading({ level: BrHeading.Level.H1 }, [
					'DOCX Viewer — Zero-Dependency Canvas Engine',
				]),
				new BrElement('p', { className: 'demo-subtitle' }, [
					'v0.1.0 · ZIP + OPC + Styles + Lists + Tables + Floats + Search + Selectable Text + Editor',
				]),
			]),
			new BrElement('div', { className: 'demo-actions' }, [
				new BrButton(
					{
						variant: [BrButton.Variant.Filled],
						events: {
							click: () => {
								void handleLoadSample()
							},
						},
					},
					['Load Sample .docx'],
				),
				new BrButton(
					{
						variant: [BrButton.Variant.Outlined],
						events: { click: toggleTheme },
					},
					[State.computed(() => (theme.value === BrConfig.Theme.Dark ? 'Light Mode' : 'Dark Mode'))],
				),
			]),
		]),
		new BrFilePickerArea({
			accept: '.docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document',
			multiple: false,
			showFileList: false,
			labels: {
				title: 'Drop a .docx file here or click to browse',
				description: 'Render directly on Canvas, inspect Document IR & OPC parts, or edit & export',
			},
			onChange: files => {
				const file = files[0]
				if (!file) {
					return
				}
				void file.arrayBuffer().then(buf => loadBuffer(file.name, buf))
			},
		}),
		new BrIf(errorMessage, { keyed: true }, msg => [
			new BrElement('div', { className: 'demo-error' }, [msg]),
		]),
		new BrIf(loaded, { keyed: true }, state => {
			const { canvasPanel, irPanel, partsPanel, relsPanel, editorPanel } =
				createInspectorPanels(state)
			return [
				new BrCard({ variant: BrCard.Variant.Outlined, className: 'demo-summary' }, [
					new BrElement('div', {}, [
						new BrElement('div', { className: 'demo-stat-label' }, ['File']),
						new BrElement('div', { className: 'demo-stat-value' }, [
							`${state.fileName} (${formatBytes(state.fileSize)})`,
						]),
					]),
					new BrElement('div', {}, [
						new BrElement('div', { className: 'demo-stat-label' }, ['Main Document']),
						new BrElement('div', { className: 'demo-stat-value demo-mono' }, [
							state.mainDocumentPath ?? 'Not found',
						]),
					]),
					new BrElement('div', {}, [
						new BrElement('div', { className: 'demo-stat-label' }, ['Pages']),
						new BrElement('div', { className: 'demo-stat-value' }, [
							State.computed(() => String(totalPages.value || '—')),
						]),
					]),
					new BrElement('div', {}, [
						new BrElement('div', { className: 'demo-stat-label' }, ['OPC Parts']),
						new BrElement('div', { className: 'demo-stat-value' }, [String(state.parts.length)]),
					]),
				]),
				new BrTabs<'canvas' | 'ir' | 'parts' | 'rels' | 'editor'>({ value: activeTab }, [
					new BrTab({ value: 'canvas', panel: canvasPanel }, ['Canvas Preview']),
					new BrTab({ value: 'ir', panel: irPanel }, ['Document IR']),
					new BrTab({ value: 'parts', panel: partsPanel }, [`Parts (${state.parts.length})`]),
					new BrTab({ value: 'rels', panel: relsPanel }, [
						`Relationships (${state.rootRels.length + state.docRels.length})`,
					]),
					new BrTab({ value: 'editor', panel: editorPanel }, ['Edit & Export']),
				]),
				canvasPanel,
				irPanel,
				partsPanel,
				relsPanel,
				editorPanel,
			]
		}),
	])

	container.replaceChildren(app.element())
}
