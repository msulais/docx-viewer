# Subpath Export: `docx-viewer/editor`

Round-trip DOCX editing, template mail-merge (placeholder extraction & batch replacement), text injection, and repackaging live in `src/editor/` and are exported via the separate `docx-viewer/editor` subpath so the main viewer entrypoint stays lean.

## Exports

- `DocxEditor` (`src/editor/docx-editor.ts`) — Wraps a `.docx` buffer or `OpcPackage` with staged mutations:
  - `setPartText(path, text)` / `setPartBytes(path, bytes)` / `setPartXml(path, el)` / `deletePart(path)`
  - `appendParagraph(text, options?)` — Injects a formatted `<w:p>` paragraph at the start or end (before `<w:sectPr>`) of `<w:body>`.
  - `replaceText(search, replacement, options?)` — Replaces literal text across the main document body, tables, textboxes, and linked story parts (`word/header*.xml`, `word/footer*.xml`, `word/footnotes.xml`, `word/endnotes.xml` by default), handling split `<w:r><w:t>` runs and converting `\n` / `\r\n` into WordprocessingML `<w:br/>` line breaks (`preserveLineBreaks: true` by default). Returns `{ replacements, byPart }`.
  - `replaceAll(replacements, options?)` — Single-pass batch replacement accepting a `Record<string, string>` or `ReadonlyMap<string, string>`. Parses each target XML part once, applies all matches in a single pass without recursive/chained re-replacement, and serializes each modified part once.
  - `findPlaceholders(options?)` — Extracts unique template placeholders in order of first appearance across the main document and included story parts using split-run-safe `<w:t>` concatenation. Defaults to `{{name}}` syntax (configurable via `delimiters`, `pattern`, and `trimKey`), returning `{ key, raw, rawTokens, count, parts, scopes }`.
  - `clone()` / `reset()` — Creates an independent editor sharing the underlying `OpcPackage` (preserving current staged edits) or resets all staged edits/deletions back to `basePackage` for fast multi-record mail merge without re-parsing the ZIP archive.
  - `toBytes()` / `toBlob()` — Rebuilds a valid `.docx` archive via `ZipWriter`, preserving untouched entries' compression methods.
- `extractPlaceholders(input, options?)` (`src/editor/docx-editor.ts`) — Standalone helper to extract placeholders from a `.docx` buffer, `OpcPackage`, or `DocxEditor`.
- `StoryScope` (`src/editor/docx-editor.ts`) — Story scope constants (`document`, `header`, `footer`, `footnotes`, `endnotes`).
- `serializeXml(element, options?)` (`src/editor/xml-serializer.ts`) — Serializes an `XmlElement` tree back to UTF-8 XML with preserved `xmlns` declarations and entity escaping.
- `downloadDocx(bytesOrBlob, fileName?)` (`src/editor/download.ts`) — Triggers a browser download for a generated `.docx`.

## Examples

### Single-Document Editing & Multiline Replacement

```ts
import { DocxEditor, downloadDocx } from '@biru/docx-viewer/editor'

const editor = await DocxEditor.from(await file.arrayBuffer())
const placeholders = await editor.findPlaceholders()
console.log(placeholders.map(p => `${p.key} (${p.count}x in ${p.scopes.join(', ')})`))

await editor.replaceAll({
	'{{name}}': 'Alice',
	'{{address}}': '123 Main St\nSuite 400\nSpringfield',
})
await editor.appendParagraph('Approved on 2026-12-28', { bold: true, fontSizePt: 11 })

downloadDocx(await editor.toBlob(), 'updated.docx')
```

### Multi-Record Mail Merge (`clone()` / `reset()`)

```ts
import { DocxEditor } from '@biru/docx-viewer/editor'

const template = await DocxEditor.from(templateBytes)

const generated = await Promise.all(
	records.map(async record => {
		const doc = template.clone()
		await doc.replaceAll(record)
		return doc.toBytes()
	}),
)
```
