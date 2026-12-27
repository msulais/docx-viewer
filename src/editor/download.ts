import { DOCX_MIME_TYPE } from './docx-editor.ts'

/** Triggers a browser file download for a `.docx` `Uint8Array` or `Blob`. */
export function downloadDocx(data: Uint8Array | Blob, fileName = 'document.docx'): void {
	const safeName = fileName.toLowerCase().endsWith('.docx') ? fileName : `${fileName}.docx`
	const blob = data instanceof Blob ? data : new Blob([data as BlobPart], { type: DOCX_MIME_TYPE })
	const url = URL.createObjectURL(blob)

	const anchor = document.createElement('a')
	anchor.href = url
	anchor.download = safeName
	anchor.style.display = 'none'
	document.body.appendChild(anchor)
	anchor.click()
	anchor.remove()

	setTimeout(() => {
		URL.revokeObjectURL(url)
	}, 1000)
}
