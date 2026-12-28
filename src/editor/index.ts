/**
 * Round-trip `.docx` package editor for injecting paragraphs, extracting and replacing
 * template placeholders across split runs, tables, headers, footers, footnotes, and
 * endnotes, mutating raw OPC parts, and exporting valid `.docx` binaries without
 * third-party dependencies.
 *
 * @example
 * ```ts
 * import { DocxEditor, downloadDocx } from '@biru/docx-viewer/editor'
 *
 * const editor = await DocxEditor.from(docxBuffer)
 * const placeholders = await editor.findPlaceholders()
 * await editor.replaceAll({ '{{name}}': 'Alice', '{{address}}': '123 Main St\nSuite 400' })
 * await editor.appendParagraph('Generated automatically', { bold: true })
 * downloadDocx(await editor.toBlob(), 'updated.docx')
 * ```
 *
 * @module
 */

export { DOCX_MIME_TYPE, DocxEditor, extractPlaceholders, StoryScope } from './docx-editor.ts'
export type {
	FindPlaceholdersOptions,
	InjectParagraphOptions,
	PlaceholderMatch,
	ReplaceTextOptions,
	ReplaceTextResult,
	StoryPartsOptions,
	StoryScopeValue,
} from './docx-editor.ts'
export { downloadDocx } from './download.ts'
export { escapeXmlAttr, escapeXmlText, serializeXml } from './xml-serializer.ts'
export type { SerializeXmlOptions } from './xml-serializer.ts'
