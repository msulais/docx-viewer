# Subpath Export: `docx-viewer/editor`

Round-trip DOCX editing, text injection, and repackaging live in `src/editor/` and are exported via the separate `docx-viewer/editor` subpath so the main viewer entrypoint stays lean.

## Exports

- `DocxEditor` (`src/editor/docx-editor.ts`) — Wraps a `.docx` buffer or `OpcPackage` with staged mutations:
  - `setPartText(path, text)` / `setPartBytes(path, bytes)` / `setPartXml(path, el)` / `deletePart(path)`
  - `appendParagraph(text, options?)` — Injects a formatted `<w:p>` paragraph at the start or end (before `<w:sectPr>`) of `<w:body>`.
  - `replaceText(search, replacement)` — Replaces text across the document body and tables, including tokens split across multiple `<w:r><w:t>` runs by Microsoft Word.
  - `toBytes()` / `toBlob()` — Rebuilds a valid `.docx` archive via `ZipWriter`, preserving untouched entries' compression methods.
- `serializeXml(element, options?)` (`src/editor/xml-serializer.ts`) — Serializes an `XmlElement` tree back to UTF-8 XML with preserved `xmlns` declarations and entity escaping.
- `downloadDocx(bytesOrBlob, fileName?)` (`src/editor/download.ts`) — Triggers a browser download for a generated `.docx`.

## Example

```ts
import { DocxEditor, downloadDocx } from 'docx-viewer/editor'

const editor = await DocxEditor.from(await file.arrayBuffer())
await editor.replaceText('{{name}}', 'Alice')
await editor.appendParagraph('Approved on 2026-12-28', { bold: true, fontSizePt: 11 })

downloadDocx(await editor.toBlob(), 'updated.docx')
```
