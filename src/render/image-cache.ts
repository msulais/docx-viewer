import type { MediaAsset } from '../model/document.ts'

function isUnsupportedMetafile(asset: MediaAsset): boolean {
	const ct = asset.contentType.toLowerCase()
	const lower = asset.partPath.toLowerCase()
	return (
		ct.includes('emf') ||
		ct.includes('wmf') ||
		lower.endsWith('.emf') ||
		lower.endsWith('.wmf')
	)
}

function decodeViaHtmlImage(blob: Blob): Promise<HTMLImageElement | null> {
	if (typeof Image === 'undefined') {
		return Promise.resolve(null)
	}
	return new Promise(resolve => {
		const url = URL.createObjectURL(blob)
		const img = new Image()
		img.onload = () => {
			URL.revokeObjectURL(url)
			resolve(img)
		}
		img.onerror = () => {
			URL.revokeObjectURL(url)
			resolve(null)
		}
		img.src = url
	})
}

async function decodeMediaAsset(asset: MediaAsset): Promise<CanvasImageSource | null> {
	if (isUnsupportedMetafile(asset)) {
		return null
	}

	const blob = new Blob([asset.bytes as BlobPart], { type: asset.contentType })
	const isSvg =
		asset.contentType.toLowerCase().includes('svg') ||
		asset.partPath.toLowerCase().endsWith('.svg')

	if (!isSvg && typeof createImageBitmap === 'function') {
		try {
			return await createImageBitmap(blob)
		}
		catch {
			// Fall back to HTMLImageElement below
		}
	}

	return decodeViaHtmlImage(blob)
}

/** Decodes and manages `CanvasImageSource` handles for a document's embedded `MediaAsset`s. */
export class DecodedImageCache {
	readonly #images: Map<string, CanvasImageSource> = new Map()

	/** Decodes all supported raster/SVG assets in `media` in parallel. */
	public static async fromMediaMap(
		media: ReadonlyMap<string, MediaAsset>,
	): Promise<DecodedImageCache> {
		const cache = new DecodedImageCache()
		await Promise.all(
			Array.from(media.entries()).map(async ([id, asset]) => {
				const decoded = await decodeMediaAsset(asset)
				if (decoded) {
					cache.#images.set(id, decoded)
				}
			}),
		)
		return cache
	}

	/** Read-only map of `mediaId -> CanvasImageSource` ready for `renderPageToCanvas`. */
	public get images(): ReadonlyMap<string, CanvasImageSource> {
		return this.#images
	}

	/** Releases all decoded `ImageBitmap` GPU resources. */
	public dispose(): void {
		for (const source of this.#images.values()) {
			if (typeof ImageBitmap !== 'undefined' && source instanceof ImageBitmap) {
				source.close()
			}
		}
		this.#images.clear()
	}
}
