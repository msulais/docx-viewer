import { describe, expect, test } from 'bun:test'
import { createSampleDocxBytes } from '../src/demo/sample-docx.ts'
import { layoutDocument, MockTextMeasurer } from '../src/layout/index.ts'
import { parseDocx } from '../src/ooxml/index.ts'
import { searchLayout } from '../src/viewer/index.ts'

describe('searchLayout', () => {
	test('finds matches across headers, tables, split runs, body, and footers', async () => {
		const sampleBytes = await createSampleDocxBytes()
		const doc = await parseDocx(sampleBytes)
		const layout = layoutDocument(doc, new MockTextMeasurer(0.5))

		// Split-run token `{{role}}` inside the sample table cell
		const tokenMatches = searchLayout(layout, '{{role}}')
		expect(tokenMatches.length).toBe(1)
		expect(tokenMatches[0]!.pageNumber).toBe(1)
		expect(tokenMatches[0]!.rects.length).toBeGreaterThanOrEqual(2)

		// Header / footer text matches on both pages
		const pageWordMatches = searchLayout(layout, 'Page 2 of 2')
		expect(pageWordMatches.length).toBe(1)
		expect(pageWordMatches[0]!.pageNumber).toBe(2)

		// Case-sensitive vs case-insensitive
		expect(searchLayout(layout, 'canvas engine', { caseSensitive: true }).length).toBe(0)
		expect(searchLayout(layout, 'canvas engine', { caseSensitive: false }).length).toBeGreaterThanOrEqual(1)
		expect(searchLayout(layout, '')).toEqual([])
	})
})

describe('Package metadata parity', () => {
	test('keeps package.json and jsr.json versions and subpath exports synchronized', async () => {
		const pkgJson = (await Bun.file('package.json').json()) as {
			version: string
			exports: Record<string, string>
		}
		const jsrJson = (await Bun.file('jsr.json').json()) as {
			version: string
			exports: Record<string, string>
		}

		expect(pkgJson.version).toBe(jsrJson.version)
		expect(pkgJson.exports).toEqual(jsrJson.exports)
	})
})
