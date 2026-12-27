import type { EmbeddedFontAsset } from '../model/document.ts'

/** Registers and cleans up embedded DOCX fonts via the browser CSS Font Loading API. */
export class EmbeddedFontManager {
	readonly #loadedFaces: FontFace[] = []

	/** Loads all embedded fonts into `document.fonts` so Canvas measures and paints with them. */
	public static async load(
		fonts: readonly EmbeddedFontAsset[] | undefined,
	): Promise<EmbeddedFontManager> {
		const manager = new EmbeddedFontManager()
		if (
			!fonts ||
			fonts.length === 0 ||
			typeof FontFace === 'undefined' ||
			typeof document === 'undefined' ||
			!document.fonts
		) {
			return manager
		}

		await Promise.all(
			fonts.map(async asset => {
				try {
					const copy = new Uint8Array(asset.bytes.byteLength)
					copy.set(asset.bytes)
					const face = new FontFace(asset.family, copy.buffer, {
						weight: asset.weight,
						style: asset.style,
					})
					const loaded = await face.load()
					document.fonts.add(loaded)
					manager.#loadedFaces.push(loaded)
				}
				catch {
					// Skip malformed or unsupported font binaries gracefully
				}
			}),
		)

		return manager
	}

	/** Number of embedded fonts successfully registered in `document.fonts`. */
	public get count(): number {
		return this.#loadedFaces.length
	}

	/** Removes all fonts registered by this manager from `document.fonts`. */
	public dispose(): void {
		if (typeof document !== 'undefined' && document.fonts) {
			for (const face of this.#loadedFaces) {
				document.fonts.delete(face)
			}
		}
		this.#loadedFaces.length = 0
	}
}
