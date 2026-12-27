import { CanvasTextMeasurer, layoutDocument } from '../layout/index.ts'
import type { DocxDocument } from '../model/document.ts'
import type { HyperlinkHit, LayoutPage, LayoutResult, TextMeasurer } from '../model/layout.ts'
import { OpcPackage } from '../opc/package.ts'
import { parseDocx, ptToCssPx } from '../ooxml/index.ts'
import { DecodedImageCache, EmbeddedFontManager, renderPageToCanvas } from '../render/index.ts'
import { clientPointToPagePt, hitTestHyperlink } from './hit-test.ts'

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
	rendered: boolean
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
 * image decoding, HiDPI rendering, hyperlink interaction, zoom, and virtualization.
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
	#document: DocxDocument | null = null
	#layout: LayoutResult | null = null
	#imageCache: DecodedImageCache | null = null
	#fontManager: EmbeddedFontManager | null = null
	#slots: PageSlot[] = []
	#observer: IntersectionObserver | null = null
	#currentPage = 1

	constructor(options: DocxViewerOptions) {
		this.#container = options.container
		this.#zoom = this.clampZoom(options.zoom ?? 1)
		this.#debugOverlay = options.debugOverlay ?? false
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
		const result = layoutDocument(doc, this.#measurer)
		this.#layout = result
		this.#currentPage = result.totalPages > 0 ? 1 : 0
		this.mountPageSlots(result)
		this.#onPageChange?.(this.#currentPage, result.totalPages)
		return result
	}

	private attachLinkHandlers(canvas: HTMLCanvasElement, page: LayoutPage): void {
		canvas.addEventListener('mousemove', ev => {
			const { xPt, yPt } = clientPointToPagePt(canvas, ev.clientX, ev.clientY, page)
			const hit = hitTestHyperlink(page, xPt, yPt)
			if (hit) {
				canvas.style.cursor = 'pointer'
				canvas.title = hit.hyperlink.tooltip ?? hit.hyperlink.url ?? ''
			}
			else {
				canvas.style.cursor = ''
				if (canvas.title) {
					canvas.title = ''
				}
			}
		})

		canvas.addEventListener('click', ev => {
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
			this.attachLinkHandlers(canvas, page)
			wrapper.appendChild(canvas)

			const slot: PageSlot = {
				page,
				wrapper,
				canvas,
				rendered: false,
				visible: false,
			}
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

	private paintSlot(slot: PageSlot): void {
		renderPageToCanvas(slot.page, slot.canvas, {
			zoom: this.#zoom,
			debugOverlay: this.#debugOverlay,
			images: this.#imageCache?.images,
		})
		slot.rendered = true
	}

	private updateCurrentPageFromVisible(): void {
		const firstVisible = this.#slots.find(s => s.visible)
		if (firstVisible && firstVisible.page.pageNumber !== this.#currentPage) {
			this.#currentPage = firstVisible.page.pageNumber
			this.#onPageChange?.(this.#currentPage, this.pageCount)
		}
	}

	private repaintVisible(): void {
		for (const slot of this.#slots) {
			this.applySlotSize(slot)
			slot.rendered = false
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
		this.repaintVisible()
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
		this.repaintVisible()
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

	/** Releases observers, decoded image bitmaps, and rendered DOM nodes. */
	public dispose(): void {
		this.disconnectObserver()
		this.#imageCache?.dispose()
		this.#imageCache = null
		this.#fontManager?.dispose()
		this.#fontManager = null
		this.#slots = []
		this.#document = null
		this.#layout = null
		this.#viewport.replaceChildren()
	}
}
