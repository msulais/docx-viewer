/**
 * Zero-dependency TypeScript `.docx` viewer rendered directly onto HTML5 Canvas
 * using native Web Platform APIs (`DecompressionStream`, `CanvasRenderingContext2D`,
 * `FontFace`, and `IntersectionObserver`).
 *
 * @example
 * ```ts
 * import { DocxViewer } from '@biru/docx-viewer'
 *
 * const viewer = new DocxViewer({ container: document.getElementById('viewer')! })
 * await viewer.load(docxArrayBuffer)
 * ```
 *
 * @module
 */

export * from './zip/index.ts'
export * from './opc/index.ts'
export * from './model/index.ts'
export * from './ooxml/index.ts'
export * from './layout/index.ts'
export * from './render/index.ts'
export * from './viewer/index.ts'
