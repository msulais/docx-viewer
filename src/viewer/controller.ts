import { CanvasTextMeasurer, layoutDocument } from '../layout/index.ts'
import type { DocxDocument } from '../model/document.ts'
import type { HyperlinkHit, LayoutPage, LayoutResult, TextMeasurer } from '../model/layout.ts'
import { OpcPackage } from '../opc/package.ts'
import { parseDocx, ptToCssPx } from '../ooxml/index.ts'
import { DecodedImageCache, EmbeddedFontManager, renderPageToCanvas } from '../render/index.ts'
import { clientPointToPagePt, hitTestHyperlink } from './hit-test.ts'
import { searchLayout } from './search.ts'
import type { SearchHighlightRect, SearchMatch, SearchOptions } from './search.ts'
import { renderTextLayer } from './text-layer.ts'

const MIN_ZOOM = 0.25
const MAX_ZOOM = 4
const SAFE_LINK_PROTOCOL_RE = /^(https?:|mailto:)/i

/** Configuration options for `DocxViewer`. */
export interface DocxViewerOptions {
	/** Host element into which the scrollable multi-page Canvas viewport is mounted. */
	readonly container: HTMLElement
	/** Initial zoom factor (`1` = 100%). Defaults to `1`. */
	readonly zoom?: number
	/** Draws margin, paragraph, and baseline guides on rendered pages. Defaults to `false`. */
	readonly debugOverlay?: boolean
	/** Enables a transparent selectable DOM text overlay for native copy/paste. Defaults to `true`. */
	readonly textLayer?: boolean
	/** Vertical gap between rendered pages in CSS pixels. Defaults to `20`. */
	readonly pageGapPx?: number
	/** Custom `TextMeasurer` override (defaults to `CanvasTextMeasurer`). */
	readonly measurer?: TextMeasurer
	/** Invoked when the primary visible page changes during scroll or navigation. */
	readonly onPageChange?: (currentPage: number, totalPages: number) => void
	/**
	 * Invoked when a rendered hyperlink is clicked. Return `false` to prevent
	 * opening external URLs in a new tab.
	 */
	readonly onLinkClick?: (hit: HyperlinkHit, event: MouseEvent) => unknown
}

interface PageSlot {
	readonly page: LayoutPage
	readonly wrapper: HTMLDivElement
	readonly canvas: HTMLCanvasElement
	readonly textLayerEl: HTMLDivElement
	rendered: boolean
	textLayerRendered: boolean
	visible: boolean
}

function isDocxDocument(input: unknown): input is DocxDocument {
	return (
		typeof input === 'object' &&
		input !== null &&
		'sections' in input &&
		Array.isArray((input as DocxDocument).sections)
	)
}

/**
 * High-level interactive Canvas DOCX viewer managing parsing, layout,
 * embedded fonts, image decoding, HiDPI rendering, text selection, search,
 * hyperlink interaction, zoom, and virtualization.
 */
export class DocxViewer {
	readonly #container: HTMLElement
	readonly #viewport: HTMLDivElement
	readonly #measurer: TextMeasurer
	readonly #pageGapPx: number
	readonly #onPageChange?: (currentPage: number, totalPages: number) => void
	readonly #onLinkClick?: (hit: HyperlinkHit, event: MouseEvent) => unknown

	#zoom: number
	#debugOverlay: boolean
	#textLayerEnabled: boolean
	#document: DocxDocument | null = null
	#layout: LayoutResult | null = null
	#imageCache: DecodedImageCache | null = null
	#fontManager: EmbeddedFontManager | null = null
	#slots: PageSlot[] = []
	#observer: IntersectionObserver | null = null
	#currentPage = 1
	#searchMatches: SearchMatch[] = []
	#activeMatchIndex = -1

	constructor(options: DocxViewerOptions) {
		this.#container = options.container
		this.#zoom = this.clampZoom(options.zoom ?? 1)
		this.#debugOverlay = options.debugOverlay ?? false
		this.#textLayerEnabled = options.textLayer ?? true
		this.#pageGapPx = options.pageGapPx ?? 20
		this.#measurer = options.measurer ?? new CanvasTextMeasurer()
		this.#onPageChange = options.onPageChange
		this.#onLinkClick = options.onLinkClick

		this.#viewport = document.createElement('div')
		this.#viewport.style.display = 'flex'
		this.#viewport.style.flexDirection = 'column'
		this.#viewport.style.alignItems = 'center'
		this.#viewport.style.gap = `${this.#pageGapPx}px`
		this.#viewport.style.padding = `${this.#pageGapPx}px`
		this.#viewport.style.boxSizing = 'border-box'
		this.#viewport.style.width = '100%'

		this.#container.replaceChildren(this.#viewport)
	}

	private clampZoom(zoom: number): number {
		return Math.max(MIN_ZOOM, Math.min(MAX_ZOOM, Math.round(zoom * 100) / 100))
	}

	/** Currently loaded `DocxDocument`, or `null` before `load()` completes. */
	public get document(): DocxDocument | null {
		return this.#document
	}

	/** Latest `LayoutResult`, or `null` before `load()` completes. */
	public get layout(): LayoutResult | null {
		return this.#layout
	}

	/** Total number of paginated pages. */
	public get pageCount(): number {
		return this.#layout?.totalPages ?? 0
	}

	/** Current 1-based visible page number. */
	public get currentPage(): number {
		return this.#currentPage
	}

	/** Current zoom multiplier (`1` = 100%). */
	public get zoom(): number {
		return this.#zoom
	}

	/** Whether layout debug overlay guides are enabled. */
	public get debugOverlay(): boolean {
		return this.#debugOverlay
	}

	/** Whether the transparent selectable text layer is enabled. */
	public get textLayer(): boolean {
		return this.#textLayerEnabled
	}

	/** Current search matches from the latest `search()` call. */
	public get searchMatches(): readonly SearchMatch[] {
		return this.#searchMatches
	}

	/** 0-based index of the currently highlighted active search match, or `-1` when none. */
	public get activeMatchIndex(): number {
		return this.#activeMatchIndex
	}

	/** Loads a `.docx` binary buffer, `OpcPackage`, or pre-parsed `DocxDocument` and renders it. */
	public async load(
		input: ArrayBuffer | Uint8Array | OpcPackage | DocxDocument,
	): Promise<LayoutResult> {
		const doc = isDocxDocument(input) ? input : await parseDocx(input)
		this.#imageCache?.dispose()
		this.#fontManager?.dispose()
		const [imageCache, fontManager] = await Promise.all([
			DecodedImageCache.fromMediaMap(doc.media),
			EmbeddedFontManager.load(doc.embeddedFonts),
		])
		this.#imageCache = imageCache
		this.#fontManager = fontManager
		this.#document = doc
		this.#searchMatches = []
		this.#activeMatchIndex = -1
		const result = layoutDocument(doc, this.#measurer)
		this.#layout = result
		this.#currentPage = result.totalPages > 0 ? 1 : 0
		this.mountPageSlots(result)
		this.#onPageChange?.(this.#currentPage, result.totalPages)
		return result
	}

	private attachLinkHandlers(slot: PageSlot): void {
		const { wrapper, canvas, page } = slot

		wrapper.addEventListener('mousemove', ev => {
			const { xPt, yPt } = clientPointToPagePt(canvas, ev.clientX, ev.clientY, page)
			const hit = hitTestHyperlink(page, xPt, yPt)
			if (hit) {
				wrapper.style.cursor = 'pointer'
				wrapper.title = hit.hyperlink.tooltip ?? hit.hyperlink.url ?? ''
			}
			else {
				wrapper.style.cursor = ''
				if (wrapper.title) {
					wrapper.title = ''
				}
			}
		})

		wrapper.addEventListener('click', ev => {
			// Do not trigger links while the user is finishing a drag text selection.
			const sel = typeof window !== 'undefined' ? window.getSelection() : null
			if (sel && !sel.isCollapsed && sel.toString().length > 0) {
				return
			}

			const { xPt, yPt } = clientPointToPagePt(canvas, ev.clientX, ev.clientY, page)
			const hit = hitTestHyperlink(page, xPt, yPt)
			if (!hit) {
				return
			}
			const outcome = this.#onLinkClick?.(hit, ev)
			if (outcome === false) {
				return
			}
			const url = hit.hyperlink.url
			if (url && SAFE_LINK_PROTOCOL_RE.test(url)) {
				window.open(url, '_blank', 'noopener,noreferrer')
			}
		})
	}

	private mountPageSlots(result: LayoutResult): void {
		this.disconnectObserver()
		this.#slots = []
		this.#viewport.replaceChildren()

		const fragment = document.createDocumentFragment()

		for (const page of result.pages) {
			const wrapper = document.createElement('div')
			wrapper.dataset['pageNumber'] = String(page.pageNumber)
			wrapper.style.position = 'relative'
			wrapper.style.background = '#FFFFFF'
			wrapper.style.boxShadow = '0 2px 10px rgba(15, 23, 42, 0.14)'
			wrapper.style.borderRadius = '2px'
			wrapper.style.overflow = 'hidden'
			wrapper.style.flexShrink = '0'

			const canvas = document.createElement('canvas')
			canvas.style.display = 'block'
			wrapper.appendChild(canvas)

			const textLayerEl = document.createElement('div')
			textLayerEl.style.position = 'absolute'
			textLayerEl.style.inset = '0'
			textLayerEl.style.overflow = 'hidden'
			textLayerEl.style.lineHeight = '1'
			textLayerEl.style.pointerEvents = this.#textLayerEnabled ? 'auto' : 'none'
			wrapper.appendChild(textLayerEl)

			const slot: PageSlot = {
				page,
				wrapper,
				canvas,
				textLayerEl,
				rendered: false,
				textLayerRendered: false,
				visible: false,
			}
			this.attachLinkHandlers(slot)
			this.applySlotSize(slot)
			this.#slots.push(slot)
			fragment.appendChild(wrapper)
		}

		this.#viewport.appendChild(fragment)

		if (typeof IntersectionObserver !== 'undefined') {
			const slotByEl = new Map<Element, PageSlot>()
			for (const slot of this.#slots) {
				slotByEl.set(slot.wrapper, slot)
			}

			this.#observer = new IntersectionObserver(
				entries => {
					for (const entry of entries) {
						const slot = slotByEl.get(entry.target)
						if (!slot) {
							continue
						}
						slot.visible = entry.isIntersecting
						if (entry.isIntersecting && !slot.rendered) {
							this.paintSlot(slot)
						}
					}
					this.updateCurrentPageFromVisible()
				},
				{ rootMargin: '400px 0px' },
			)

			for (const slot of this.#slots) {
				this.#observer.observe(slot.wrapper)
			}

			if (this.#slots[0]) {
				this.#slots[0].visible = true
				this.paintSlot(this.#slots[0])
			}
		}
		else {
			for (const slot of this.#slots) {
				slot.visible = true
				this.paintSlot(slot)
			}
		}
	}

	private applySlotSize(slot: PageSlot): void {
		const cssW = ptToCssPx(slot.page.widthPt, this.#zoom)
		const cssH = ptToCssPx(slot.page.heightPt, this.#zoom)
		slot.wrapper.style.width = `${cssW}px`
		slot.wrapper.style.height = `${cssH}px`
	}

	private getPageHighlights(pageNumber: number): SearchHighlightRect[] {
		if (this.#searchMatches.length === 0) {
			return []
		}
		const rects: SearchHighlightRect[] = []
		for (const match of this.#searchMatches) {
			if (match.pageNumber !== pageNumber) {
				continue
			}
			const isActive = match.index === this.#activeMatchIndex
			for (const r of match.rects) {
				rects.push({ ...r, isActive })
			}
		}
		return rects
	}

	private paintSlot(slot: PageSlot): void {
		const highlights = this.getPageHighlights(slot.page.pageNumber)
		renderPageToCanvas(slot.page, slot.canvas, {
			zoom: this.#zoom,
			debugOverlay: this.#debugOverlay,
			images: this.#imageCache?.images,
			highlights: highlights.length > 0 ? highlights : undefined,
		})
		slot.rendered = true

		if (this.#textLayerEnabled && !slot.textLayerRendered) {
			slot.textLayerEl.style.pointerEvents = 'auto'
			renderTextLayer(slot.page, slot.textLayerEl, this.#zoom)
			slot.textLayerRendered = true
		}
		else if (!this.#textLayerEnabled && slot.textLayerRendered) {
			slot.textLayerEl.style.pointerEvents = 'none'
			slot.textLayerEl.replaceChildren()
			slot.textLayerRendered = false
		}
	}

	private updateCurrentPageFromVisible(): void {
		const firstVisible = this.#slots.find(s => s.visible)
		if (firstVisible && firstVisible.page.pageNumber !== this.#currentPage) {
			this.#currentPage = firstVisible.page.pageNumber
			this.#onPageChange?.(this.#currentPage, this.pageCount)
		}
	}

	private repaintVisible(rebuildTextLayer: boolean): void {
		for (const slot of this.#slots) {
			this.applySlotSize(slot)
			slot.rendered = false
			if (rebuildTextLayer) {
				slot.textLayerRendered = false
			}
			if (slot.visible) {
				this.paintSlot(slot)
			}
		}
	}

	/** Updates zoom scale and re-renders visible pages cleanly without re-running layout. */
	public setZoom(zoom: number): void {
		const clamped = this.clampZoom(zoom)
		if (clamped === this.#zoom) {
			return
		}
		this.#zoom = clamped
		this.repaintVisible(true)
	}

	/** Fits page 1 horizontally inside the container width and returns the applied zoom. */
	public fitToWidth(horizontalPaddingPx = 48): number {
		const firstPage = this.#layout?.pages[0]
		if (!firstPage) {
			return this.#zoom
		}
		const available = Math.max(200, this.#container.clientWidth - horizontalPaddingPx)
		const baseWidth = ptToCssPx(firstPage.widthPt, 1)
		const nextZoom = this.clampZoom(available / baseWidth)
		this.setZoom(nextZoom)
		return this.#zoom
	}

	/** Toggles margin, paragraph, and baseline debug guides on rendered pages. */
	public setDebugOverlay(enabled: boolean): void {
		if (enabled === this.#debugOverlay) {
			return
		}
		this.#debugOverlay = enabled
		this.repaintVisible(false)
	}

	/** Enables or disables the transparent selectable DOM text overlay. */
	public setTextLayer(enabled: boolean): void {
		if (enabled === this.#textLayerEnabled) {
			return
		}
		this.#textLayerEnabled = enabled
		for (const slot of this.#slots) {
			slot.textLayerEl.style.pointerEvents = enabled ? 'auto' : 'none'
			if (!enabled) {
				slot.textLayerEl.replaceChildren()
				slot.textLayerRendered = false
			}
			else if (slot.visible) {
				renderTextLayer(slot.page, slot.textLayerEl, this.#zoom)
				slot.textLayerRendered = true
			}
		}
	}

	/** Searches the document for `query`, highlights all matches, and scrolls to the first match. */
	public search(query: string, options?: SearchOptions): readonly SearchMatch[] {
		if (!this.#layout || query.length === 0) {
			this.clearSearch()
			return []
		}
		this.#searchMatches = searchLayout(this.#layout, query, options)
		this.#activeMatchIndex = this.#searchMatches.length > 0 ? 0 : -1
		this.repaintVisible(false)
		if (this.#activeMatchIndex >= 0) {
			const first = this.#searchMatches[0]!
			this.scrollToPage(first.pageNumber)
		}
		return this.#searchMatches
	}

	/** Advances to the next search match (wrapping around) and scrolls its page into view. */
	public nextMatch(): SearchMatch | undefined {
		if (this.#searchMatches.length === 0) {
			return undefined
		}
		this.#activeMatchIndex = (this.#activeMatchIndex + 1) % this.#searchMatches.length
		const match = this.#searchMatches[this.#activeMatchIndex]!
		this.repaintVisible(false)
		this.scrollToPage(match.pageNumber)
		return match
	}

	/** Moves to the previous search match (wrapping around) and scrolls its page into view. */
	public prevMatch(): SearchMatch | undefined {
		if (this.#searchMatches.length === 0) {
			return undefined
		}
		this.#activeMatchIndex =
			(this.#activeMatchIndex - 1 + this.#searchMatches.length) % this.#searchMatches.length
		const match = this.#searchMatches[this.#activeMatchIndex]!
		this.repaintVisible(false)
		this.scrollToPage(match.pageNumber)
		return match
	}

	/** Clears all active search highlights from the viewer. */
	public clearSearch(): void {
		if (this.#searchMatches.length === 0 && this.#activeMatchIndex === -1) {
			return
		}
		this.#searchMatches = []
		this.#activeMatchIndex = -1
		this.repaintVisible(false)
	}

	/** Smoothly scrolls the specified 1-based page into view. */
	public scrollToPage(pageNumber: number): void {
		const clamped = Math.max(1, Math.min(this.pageCount, pageNumber))
		const slot = this.#slots[clamped - 1]
		if (!slot) {
			return
		}
		if (!slot.rendered) {
			this.paintSlot(slot)
		}
		slot.wrapper.scrollIntoView({ behavior: 'smooth', block: 'start' })
		if (clamped !== this.#currentPage) {
			this.#currentPage = clamped
			this.#onPageChange?.(this.#currentPage, this.pageCount)
		}
	}

	private disconnectObserver(): void {
		if (this.#observer) {
			this.#observer.disconnect()
			this.#observer = null
		}
	}

	/** Releases observers, decoded image bitmaps, embedded fonts, and rendered DOM nodes. */
	public dispose(): void {
		this.disconnectObserver()
		this.#imageCache?.dispose()
		this.#imageCache = null
		this.#fontManager?.dispose()
		this.#fontManager = null
		this.#slots = []
		this.#document = null
		this.#layout = null
		this.#searchMatches = []
		this.#activeMatchIndex = -1
		this.#viewport.replaceChildren()
	}
}
