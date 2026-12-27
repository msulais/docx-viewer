/**
 * Round-trip `.docx` package editor for injecting paragraphs, replacing placeholder
 * text across split runs and tables, mutating raw OPC parts, and exporting valid
 * `.docx` binaries without third-party dependencies.
 *
 * @example
 * ```ts
 * import { DocxEditor, downloadDocx } from '@biru/docx-viewer/editor'
 *
 * const editor = await DocxEditor.from(docxBuffer)
 * await editor.replaceText('{{name}}', 'Alice')
 * await editor.injectParagraph('Generated automatically', { bold: true })
 * downloadDocx(await editor.toBlob(), 'updated.docx')
 * ```
 *
 * @module
 */

export { DOCX_MIME_TYPE, DocxEditor } from './docx-editor.ts'
export type { InjectParagraphOptions, ReplaceTextResult } from './docx-editor.ts'
export { downloadDocx } from './download.ts'
export { escapeXmlAttr, escapeXmlText, serializeXml } from './xml-serializer.ts'
export type { SerializeXmlOptions } from './xml-serializer.ts'
