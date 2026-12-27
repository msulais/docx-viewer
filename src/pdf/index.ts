/**
 * Zero-dependency DOCX-to-PDF exporter supporting pure vector PDF generation with
 * subsetted TrueType (`CIDFontType2` + `/ToUnicode`) embedding, Chromium Local Font
 * Access, smart image optimization, clickable links, and an optional HiDPI raster mode.
 *
 * @example
 * ```ts
 * import { downloadPdf, exportDocxToPdf, PdfExportMode } from '@biru/docx-viewer/pdf'
 *
 * const pdfBytes = await exportDocxToPdf(docxBuffer, {
 * 	mode: PdfExportMode.Vector,
 * 	useLocalFonts: true,
 * })
 * downloadPdf(pdfBytes, 'document.pdf')
 * ```
 *
 * @module
 */

export {
	downloadPdf,
	exportDocxToPdf,
	exportLayoutToPdf,
	PDF_MIME_TYPE,
	PdfExportMode,
} from './exporter.ts'
export type { ExportPdfOptions, PdfExportModeValue } from './exporter.ts'
export { makeFontKey, queryMatchingLocalFonts } from './local-fonts.ts'
export type { FontFaceRequest } from './local-fonts.ts'
export { exportRasterPdf } from './raster.ts'
export type { RasterizedPageJpeg, RasterPdfOptions } from './raster.ts'
export { estimateStandard14WidthPt } from './standard-fonts.ts'
export { PdfEmbeddedTrueTypeFont, TrueTypeFont } from './truetype.ts'
export {
	addLinkAnnotationsToPdf,
	applyPngPredictor,
	collectPageLinkAnnotations,
	exportVectorPdf,
} from './vector.ts'
export type { VectorPdfOptions } from './vector.ts'
export {
	deflateZlib,
	encodePdfAsciiString,
	encodePdfWinAnsiString,
	fmtPdfNum,
	hexToPdfRgb,
	parseJpegHeader,
	PdfWriter,
} from './writer.ts'
export type { JpegHeaderInfo } from './writer.ts'
