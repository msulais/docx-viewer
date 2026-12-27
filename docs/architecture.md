# Architecture Overview

`docx-viewer` renders `.docx` files directly onto HTML5 Canvas with zero runtime third-party dependencies.

## Pipeline

1. **ZIP Reader (`src/zip/`)** — Parses EOCD, Central Directory, Local File Headers, and ZIP64 fields, decompressing raw DEFLATE entries with the native `DecompressionStream('deflate-raw')` API and verifying CRC-32 checksums.
2. **OPC Package (`src/opc/`)** — Implements ECMA-376 Part 2: case-insensitive part lookup, `[Content_Types].xml` MIME mapping, `.rels` relationship traversal (Transitional & Strict OOXML), and a lightweight namespace-aware XML parser that runs identically in browsers, Web Workers, and Bun.
3. **OOXML Parser & Style Engine (`src/ooxml/`, `src/model/`)** *(M2)* — Parses WordprocessingML/DrawingML into a resolved, unit-normalized (`pt`) intermediate representation.
4. **Layout & Pagination Engine (`src/layout/`)** *(M3–M6)* — Computes line wrapping, tables, margins, headers/footers, and multi-page geometry via an abstract `TextMeasurer`.
5. **Canvas 2D Renderer (`src/render/`, `src/viewer/`)** *(M3–M7)* — Paints HiDPI virtualized pages and supports interactive hit-testing.

## Subpath Exports

| Import Path | Folder | Purpose |
| :--- | :--- | :--- |
| `docx-viewer` | `src/index.ts` | Core Canvas DOCX viewer (zero dependencies) |
| `docx-viewer/editor` | `src/editor/` | Optional round-trip editing, text injection, XML serialization, `.docx` export |
| `docx-viewer/pdf` | `src/pdf/` | Optional zero-dependency DOCX-to-PDF exporter (`vector` and HiDPI `raster` modes) |
| `docx-viewer/opc` | `src/opc/` | OPC container (`[Content_Types].xml`, `.rels`) & lightweight XML parser |
| `docx-viewer/zip` | `src/zip/` | Zero-dependency `ZipArchive` & `ZipWriter` (`DecompressionStream` / `CompressionStream`) |

## Milestones

- [M1 — ZIP & OPC Foundation](./m1-zip-opc.md) *(Complete)*
- [Optional Subpath — Round-Trip Editor (`docx-viewer/editor`)](./editor.md) *(Complete)*
- [M2 — OOXML Parser & Style Engine](./m2-ooxml-styles.md) *(Complete)*
- [M3 — MVP Layout & HiDPI Canvas Renderer](./m3-layout-canvas.md) *(Complete)*
- [M4 — Rich Formatting, Lists & Inline Media](./m4-lists-media.md) *(Complete)*
- [M5 — Tables, Headers & Footers](./m5-tables-headers.md) *(Complete)*
- [M6 — Advanced Layout & Fidelity](./m6-advanced-layout.md) *(Complete)*
- [M7 — Polish, Interaction & Packaging](./m7-polish-packaging.md) *(Complete)*
- M3 — MVP Layout & HiDPI Canvas Renderer
- M4 — Rich Formatting, Lists & Inline Media
- M5 — Tables, Headers & Footers
- M6 — Advanced Layout & Fidelity
- M7 — Polish, Interaction & Packaging
