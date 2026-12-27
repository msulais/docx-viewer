import { ZipCompressionMethod, ZipWriter } from '../zip/index.ts'

interface SampleEntry {
	readonly name: string
	readonly content: string
	readonly method?: 0 | 8
}

const SAMPLE_BADGE_SVG = `<svg xmlns="http://www.w3.org/2000/svg" width="72" height="72" viewBox="0 0 72 72">
	<defs>
		<linearGradient id="g" x1="0" y1="0" x2="1" y2="1">
			<stop offset="0%" stop-color="#2563EB"/>
			<stop offset="100%" stop-color="#0891B2"/>
		</linearGradient>
	</defs>
	<rect x="4" y="4" width="64" height="64" rx="14" fill="url(#g)"/>
	<path d="M22 22 h20 l8 8 v20 H22 Z" fill="rgba(255,255,255,0.2)" stroke="#FFFFFF" stroke-width="2.5" stroke-linejoin="round"/>
	<path d="M27 36 h18 M27 42 h13" stroke="#FFFFFF" stroke-width="2.5" stroke-linecap="round"/>
</svg>`

const SAMPLE_ENTRIES: readonly SampleEntry[] = [
	{
		name: '[Content_Types].xml',
		content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
	<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
	<Default Extension="xml" ContentType="application/xml"/>
	<Default Extension="svg" ContentType="image/svg+xml"/>
	<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
	<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
	<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
	<Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
	<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
	<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
</Types>`,
	},
	{
		name: '_rels/.rels',
		content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
	<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`,
	},
	{
		name: 'word/_rels/document.xml.rels',
		content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
	<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
	<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
	<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://ecma-international.org/publications-and-standards/standards/ecma-376/" TargetMode="External"/>
	<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
	<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/badge.svg"/>
	<Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
	<Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
</Relationships>`,
	},
	{
		name: 'word/media/badge.svg',
		content: SAMPLE_BADGE_SVG,
		method: ZipCompressionMethod.Stored,
	},
	{
		name: 'word/header1.xml',
		content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
	<w:p>
		<w:pPr>
			<w:tabs><w:tab w:val="right" w:pos="9360"/></w:tabs>
			<w:pBdr><w:bottom w:val="single" w:sz="4" w:space="4" w:color="CBD5E1"/></w:pBdr>
		</w:pPr>
		<w:r><w:rPr><w:sz w:val="18"/><w:color w:val="64748B"/></w:rPr><w:t>docx-viewer · Zero-Dependency Canvas Engine</w:t><w:tab/><w:t>Milestone 5 Demo</w:t></w:r>
	</w:p>
</w:hdr>`,
	},
	{
		name: 'word/footer1.xml',
		content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
	<w:p>
		<w:pPr>
			<w:tabs><w:tab w:val="right" w:pos="9360"/></w:tabs>
			<w:pBdr><w:top w:val="single" w:sz="4" w:space="4" w:color="CBD5E1"/></w:pBdr>
		</w:pPr>
		<w:r><w:rPr><w:sz w:val="18"/><w:color w:val="64748B"/></w:rPr><w:t>Rendered with HTML5 Canvas 2D</w:t><w:tab/><w:t xml:space="preserve">Page </w:t></w:r>
		<w:fldSimple w:instr=" PAGE "><w:r><w:rPr><w:sz w:val="18"/><w:b/><w:color w:val="334155"/></w:rPr><w:t>1</w:t></w:r></w:fldSimple>
		<w:r><w:rPr><w:sz w:val="18"/><w:color w:val="64748B"/></w:rPr><w:t xml:space="preserve"> of </w:t></w:r>
		<w:fldSimple w:instr=" NUMPAGES "><w:r><w:rPr><w:sz w:val="18"/><w:b/><w:color w:val="334155"/></w:rPr><w:t>2</w:t></w:r></w:fldSimple>
	</w:p>
</w:ftr>`,
	},
	{
		name: 'word/theme/theme1.xml',
		content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="DocxViewer Sample">
	<a:themeElements>
		<a:clrScheme name="SampleColors">
			<a:dk1><a:srgbClr val="111827"/></a:dk1>
			<a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
			<a:dk2><a:srgbClr val="374151"/></a:dk2>
			<a:lt2><a:srgbClr val="F3F4F6"/></a:lt2>
			<a:accent1><a:srgbClr val="2563EB"/></a:accent1>
			<a:accent2><a:srgbClr val="EA580C"/></a:accent2>
			<a:accent3><a:srgbClr val="16A34A"/></a:accent3>
			<a:accent4><a:srgbClr val="9333EA"/></a:accent4>
			<a:accent5><a:srgbClr val="0891B2"/></a:accent5>
			<a:accent6><a:srgbClr val="D97706"/></a:accent6>
			<a:hlink><a:srgbClr val="1D4ED8"/></a:hlink>
			<a:folHlink><a:srgbClr val="7E22CE"/></a:folHlink>
		</a:clrScheme>
		<a:fontScheme name="SampleFonts">
			<a:majorFont><a:latin typeface="Segoe UI"/></a:majorFont>
			<a:minorFont><a:latin typeface="Calibri"/></a:minorFont>
		</a:fontScheme>
	</a:themeElements>
</a:theme>`,
	},
	{
		name: 'word/numbering.xml',
		content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
	<w:abstractNum w:abstractNumId="1">
		<w:lvl w:ilvl="0">
			<w:start w:val="1"/>
			<w:numFmt w:val="bullet"/>
			<w:lvlText w:val="&#xF0B7;"/>
			<w:rPr><w:rFonts w:ascii="Symbol"/><w:color w:themeColor="accent1"/></w:rPr>
			<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
		</w:lvl>
	</w:abstractNum>
	<w:abstractNum w:abstractNumId="2">
		<w:lvl w:ilvl="0">
			<w:start w:val="1"/>
			<w:numFmt w:val="decimal"/>
			<w:lvlText w:val="%1."/>
			<w:rPr><w:b/></w:rPr>
			<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
		</w:lvl>
		<w:lvl w:ilvl="1">
			<w:start w:val="1"/>
			<w:numFmt w:val="lowerLetter"/>
			<w:lvlText w:val="%1.%2)"/>
			<w:pPr><w:ind w:left="1440" w:hanging="420"/></w:pPr>
		</w:lvl>
	</w:abstractNum>
	<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
	<w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>
</w:numbering>`,
	},
	{
		name: 'word/styles.xml',
		content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
	<w:docDefaults>
		<w:rPrDefault>
			<w:rPr>
				<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"/>
				<w:sz w:val="22"/>
				<w:color w:themeColor="dk1"/>
			</w:rPr>
		</w:rPrDefault>
		<w:pPrDefault>
			<w:pPr>
				<w:spacing w:after="120" w:line="276" w:lineRule="auto"/>
			</w:pPr>
		</w:pPrDefault>
	</w:docDefaults>
	<w:style w:type="paragraph" w:default="1" w:styleId="Normal">
		<w:name w:val="Normal"/>
	</w:style>
	<w:style w:type="paragraph" w:styleId="Heading2">
		<w:name w:val="heading 2"/>
		<w:basedOn w:val="Normal"/>
		<w:pPr>
			<w:keepNext/>
			<w:spacing w:before="200" w:after="80"/>
			<w:outlineLvl w:val="1"/>
		</w:pPr>
		<w:rPr>
			<w:rFonts w:asciiTheme="majorHAnsi"/>
			<w:b/>
			<w:sz w:val="28"/>
			<w:color w:themeColor="accent1"/>
		</w:rPr>
	</w:style>
	<w:style w:type="character" w:styleId="Hyperlink">
		<w:name w:val="Hyperlink"/>
		<w:rPr>
			<w:color w:themeColor="hlink"/>
			<w:u w:val="single"/>
		</w:rPr>
	</w:style>
	<w:style w:type="table" w:styleId="TableGrid">
		<w:name w:val="Table Grid"/>
		<w:tblPr>
			<w:tblBorders>
				<w:top w:val="single" w:sz="4" w:color="CBD5E1"/>
				<w:bottom w:val="single" w:sz="4" w:color="CBD5E1"/>
				<w:left w:val="single" w:sz="4" w:color="CBD5E1"/>
				<w:right w:val="single" w:sz="4" w:color="CBD5E1"/>
				<w:insideH w:val="single" w:sz="4" w:color="E2E8F0"/>
				<w:insideV w:val="single" w:sz="4" w:color="E2E8F0"/>
			</w:tblBorders>
			<w:tblCellMar>
				<w:top w:w="80" w:type="dxa"/>
				<w:bottom w:w="80" w:type="dxa"/>
				<w:left w:w="120" w:type="dxa"/>
				<w:right w:w="120" w:type="dxa"/>
			</w:tblCellMar>
		</w:tblPr>
	</w:style>
</w:styles>`,
	},
	{
		name: 'word/document.xml',
		content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document
	xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
	xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
	xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
	xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
	xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
	<w:body>
		<w:tbl>
			<w:tblPr>
				<w:tblW w:w="5000" w:type="pct"/>
				<w:tblBorders>
					<w:bottom w:val="double" w:sz="12" w:color="1E293B"/>
				</w:tblBorders>
				<w:tblCellMar>
					<w:bottom w:w="140" w:type="dxa"/>
				</w:tblCellMar>
			</w:tblPr>
			<w:tblGrid>
				<w:gridCol w:w="1440"/>
				<w:gridCol w:w="7920"/>
			</w:tblGrid>
			<w:tr>
				<w:tc>
					<w:tcPr><w:vAlign w:val="center"/></w:tcPr>
					<w:p>
						<w:pPr><w:spacing w:after="0"/><w:jc w:val="center"/></w:pPr>
						<w:r>
							<w:drawing>
								<wp:inline>
									<wp:extent cx="685800" cy="685800"/>
									<wp:docPr id="1" name="Logo" descr="docx-viewer logo"/>
									<a:graphic>
										<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
											<pic:pic>
												<pic:blipFill><a:blip r:embed="rId5"/></pic:blipFill>
											</pic:pic>
										</a:graphicData>
									</a:graphic>
								</wp:inline>
							</w:drawing>
						</w:r>
					</w:p>
				</w:tc>
				<w:tc>
					<w:tcPr><w:vAlign w:val="center"/></w:tcPr>
					<w:p>
						<w:pPr><w:spacing w:after="40"/><w:jc w:val="center"/></w:pPr>
						<w:r><w:rPr><w:rFonts w:asciiTheme="majorHAnsi"/><w:b/><w:sz w:val="34"/><w:color w:themeColor="accent1"/></w:rPr><w:t>DOCX VIEWER CANVAS ENGINE</w:t></w:r>
					</w:p>
					<w:p>
						<w:pPr><w:spacing w:after="0"/><w:jc w:val="center"/></w:pPr>
						<w:r><w:rPr><w:sz w:val="19"/><w:color w:val="475569"/></w:rPr><w:t xml:space="preserve">Zero-Dependency OOXML Renderer · </w:t></w:r>
						<w:hyperlink r:id="rId3" w:tooltip="Open ECMA-376 Standard">
							<w:r><w:rPr><w:rStyle w:val="Hyperlink"/><w:sz w:val="19"/></w:rPr><w:t>ECMA-376 Specification</w:t></w:r>
						</w:hyperlink>
					</w:p>
				</w:tc>
			</w:tr>
		</w:tbl>
		<w:p>
			<w:pPr><w:pStyle w:val="Heading2"/></w:pPr>
			<w:r><w:t>Milestone Progress Table</w:t></w:r>
		</w:p>
		<w:tbl>
			<w:tblPr>
				<w:tblStyle w:val="TableGrid"/>
				<w:tblW w:w="5000" w:type="pct"/>
			</w:tblPr>
			<w:tblGrid>
				<w:gridCol w:w="1800"/>
				<w:gridCol w:w="5160"/>
				<w:gridCol w:w="2400"/>
			</w:tblGrid>
			<w:tr>
				<w:trPr><w:tblHeader/></w:trPr>
				<w:tc><w:tcPr><w:shd w:val="clear" w:fill="1E3A8A"/></w:tcPr><w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr><w:t>Milestone</w:t></w:r></w:p></w:tc>
				<w:tc><w:tcPr><w:shd w:val="clear" w:fill="1E3A8A"/></w:tcPr><w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr><w:t>Capabilities</w:t></w:r></w:p></w:tc>
				<w:tc><w:tcPr><w:shd w:val="clear" w:fill="1E3A8A"/></w:tcPr><w:p><w:pPr><w:spacing w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr><w:t>Status</w:t></w:r></w:p></w:tc>
			</w:tr>
			<w:tr>
				<w:tc><w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>M1 – M3</w:t></w:r></w:p></w:tc>
				<w:tc><w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:t>ZIP (DecompressionStream), OPC, Styles, Layout &amp; HiDPI Canvas</w:t></w:r></w:p></w:tc>
				<w:tc><w:tcPr><w:vAlign w:val="center"/><w:shd w:val="clear" w:fill="DCFCE7"/></w:tcPr><w:p><w:pPr><w:spacing w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val="166534"/></w:rPr><w:t>Complete</w:t></w:r></w:p></w:tc>
			</w:tr>
			<w:tr>
				<w:tc><w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>M4</w:t></w:r></w:p></w:tc>
				<w:tc><w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:t>Lists (numbering.xml), Inline Images &amp; Clickable Links</w:t></w:r></w:p></w:tc>
				<w:tc><w:tcPr><w:vAlign w:val="center"/><w:shd w:val="clear" w:fill="DCFCE7"/></w:tcPr><w:p><w:pPr><w:spacing w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val="166534"/></w:rPr><w:t>Complete</w:t></w:r></w:p></w:tc>
			</w:tr>
			<w:tr>
				<w:tc><w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>M5</w:t></w:r></w:p></w:tc>
				<w:tc><w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:t>Tables (gridSpan, vMerge, borders), Headers/Footers &amp; PAGE fields</w:t></w:r></w:p></w:tc>
				<w:tc><w:tcPr><w:vAlign w:val="center"/><w:shd w:val="clear" w:fill="DBEAFE"/></w:tcPr><w:p><w:pPr><w:spacing w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val="1D4ED8"/></w:rPr><w:t>Active</w:t></w:r></w:p></w:tc>
			</w:tr>
			<w:tr>
				<w:tc>
					<w:tcPr><w:gridSpan w:val="3"/><w:shd w:val="clear" w:fill="F8FAFC"/></w:tcPr>
					<w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:rPr><w:i/><w:color w:val="475569"/></w:rPr><w:t xml:space="preserve">Split-run token inside table cell: {{</w:t></w:r><w:r><w:rPr><w:b/><w:color w:themeColor="accent2"/></w:rPr><w:t>role</w:t></w:r><w:r><w:rPr><w:i/><w:color w:val="475569"/></w:rPr><w:t>}} — try Edit &amp; Export to replace it live.</w:t></w:r></w:p>
				</w:tc>
			</w:tr>
		</w:tbl>
		<w:p>
			<w:pPr><w:pStyle w:val="Heading2"/></w:pPr>
			<w:r><w:t>Multi-Level Lists</w:t></w:r>
		</w:p>
		<w:p>
			<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
			<w:r><w:t>Letterhead above is a borderless 2-column table with a double bottom border and inline SVG logo.</w:t></w:r>
		</w:p>
		<w:p>
			<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr>
			<w:r><w:t>Running header and footer render on every page with right-aligned tabs.</w:t></w:r>
		</w:p>
		<w:p>
			<w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="2"/></w:numPr></w:pPr>
			<w:r><w:t>Dynamic PAGE and NUMPAGES fields resolve automatically during pagination.</w:t></w:r>
		</w:p>
		<w:p>
			<w:pPr>
				<w:sectPr>
					<w:headerReference w:type="default" r:id="rId6"/>
					<w:footerReference w:type="default" r:id="rId7"/>
					<w:pgSz w:w="12240" w:h="15840"/>
					<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>
				</w:sectPr>
			</w:pPr>
		</w:p>
		<w:p>
			<w:pPr><w:pStyle w:val="Heading2"/></w:pPr>
			<w:r><w:t>Page 2 — Multi-Column &amp; Floating Wrap (M6)</w:t></w:r>
		</w:p>
		<w:p>
			<w:r>
				<w:drawing>
					<wp:anchor behindDoc="0" distT="0" distB="63500" distL="0" distR="127000">
						<wp:positionH relativeFrom="column"><wp:align>left</wp:align></wp:positionH>
						<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
						<wp:extent cx="635000" cy="635000"/>
						<wp:wrapSquare wrapText="bothSides"/>
						<wp:docPr id="2" name="Anchored Badge" descr="Floating square-wrapped logo"/>
						<a:graphic>
							<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
								<pic:pic><pic:blipFill><a:blip r:embed="rId5"/></pic:blipFill></pic:pic>
							</a:graphicData>
						</a:graphic>
					</wp:anchor>
				</w:drawing>
			</w:r>
			<w:r><w:t>This paragraph demonstrates square text wrapping around an anchored DrawingML image inside a two-column magazine section. Notice how lines overlapping the graphic narrow automatically and return to full column width underneath it.</w:t></w:r>
		</w:p>
		<w:p>
			<w:r><w:t>CJK punctuation stays attached cleanly: 「零依赖」DOCX 渲染引擎支持多栏排版、浮动图片与分页控制。</w:t><w:br w:type="column"/></w:r>
		</w:p>
		<w:p>
			<w:pPr><w:pStyle w:val="Heading2"/></w:pPr>
			<w:r><w:t>Column 2 — BiDi &amp; Pagination</w:t></w:r>
		</w:p>
		<w:p>
			<w:pPr><w:bidi/><w:jc w:val="right"/></w:pPr>
			<w:r><w:t>مرحبا بكم في عارض المستندات </w:t></w:r>
			<w:r><w:rPr><w:b/></w:rPr><w:t>DOCX 2026</w:t></w:r>
		</w:p>
		<w:p>
			<w:r><w:t>Explicit column breaks, keepNext heading protection, widowControl, and ODTTF embedded font loading are all active in Milestone 6.</w:t></w:r>
		</w:p>
		<w:sectPr>
			<w:headerReference w:type="default" r:id="rId6"/>
			<w:footerReference w:type="default" r:id="rId7"/>
			<w:pgSz w:w="12240" w:h="15840"/>
			<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>
			<w:cols w:num="2" w:space="540"/>
		</w:sectPr>
	</w:body>
</w:document>`,
	},
]

/** Generates a 2-page sample `.docx` featuring a letterhead table, data table, lists, and headers/footers. */
export async function createSampleDocxBytes(): Promise<Uint8Array> {
	const writer = new ZipWriter()
	for (const entry of SAMPLE_ENTRIES) {
		writer.set(entry.name, entry.content, entry.method ?? ZipCompressionMethod.Deflate)
	}
	return writer.build()
}
