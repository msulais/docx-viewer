# M1: ZIP & OPC Foundation

Milestone 1 implements the binary container and Open Packaging Conventions (ECMA-376 Part 2) layers with zero runtime dependencies.

## Modules

### `src/zip/`
- `inflateRaw(compressed)` / `deflateRaw(input)` (`src/zip/inflate.ts`) — Wraps native `DecompressionStream('deflate-raw')` and `CompressionStream('deflate-raw')`.
- `ZipArchive` (`src/zip/reader.ts`) — Reads ZIP archives from an `ArrayBuffer` or `Uint8Array`:
  - Scans backwards for the End of Central Directory (EOCD) record (handling optional archive comments).
  - Parses Central Directory headers (including ZIP64 EOCD / extra fields) so sizes and CRC-32 values stay accurate even when Local File Headers use data descriptors (bit 3).
  - Extracts `Stored` (method `0`) and `Deflate` (method `8`) entries, validating uncompressed length and IEEE 802.3 CRC-32.

### `src/opc/`
- `parseXml(xml)` (`src/opc/xml.ts`) — Lightweight, namespace-aware XML parser with full `xmlns` scope tracking, entity decoding, CDATA/comment handling, and exact whitespace preservation. Works in browsers, Web Workers, and `bun test`.
- `parseRelationships` / `resolveOpcTarget` / `getRelationshipsPartPath` (`src/opc/relationships.ts`) — Resolves internal and external OPC relationships and matches canonical kinds across both Transitional (`schemas.openxmlformats.org`) and Strict (`purl.oclc.org/ooxml`) OOXML namespaces.
- `OpcPackage` (`src/opc/package.ts`) — High-level package reader providing ASCII case-insensitive part lookup, `[Content_Types].xml` resolution (`Override` over `Default`), cached `.rels` loading, and `getMainDocumentPartPath()`.

## Quick Example

```ts
import { OpcPackage } from '../src/index.ts'

const bytes = await file.arrayBuffer()
const pkg = await OpcPackage.from(bytes)
const mainPath = await pkg.getMainDocumentPartPath()
const rels = await pkg.getRelationships(mainPath)
const docXml = await pkg.readPartXml(mainPath)
```
