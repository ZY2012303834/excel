package testfs

// 本文件构造一份结构贴近 Microsoft Excel 实际输出的 xlsx 包。
//
// 与 OPCXLSX（只够格式识别）不同，这套部件要能真正驱动解析：
// 覆盖共享字符串、内联字符串、布尔、错误、日期序列号、共享公式、
// 冻结窗格、合并、筛选、数据验证、条件格式、批注、超链接、
// 文档属性，以及阶段 2 刻意不解析的绘图 / 主题 / 计算链部件。
// 部件名与关系 URI 均按真实文件书写，任何一处拼错都会在解析测试里暴露。

// XLSXParts 返回上述包的部件名到内容的映射，调用方可按需改写再打包。
func XLSXParts() map[string]string {
	return map[string]string{
		"[Content_Types].xml":                 contentTypesXML,
		"_rels/.rels":                         rootRelsXML,
		"docProps/core.xml":                   coreXML,
		"docProps/app.xml":                    appXML,
		"xl/workbook.xml":                     workbookXML,
		"xl/_rels/workbook.xml.rels":          workbookRelsXML,
		"xl/styles.xml":                       stylesXML,
		"xl/sharedStrings.xml":                sstXML,
		"xl/theme/theme1.xml":                 themeXML,
		"xl/calcChain.xml":                    calcChainXML,
		"xl/worksheets/sheet1.xml":            sheet1XML,
		"xl/worksheets/_rels/sheet1.xml.rels": sheet1RelsXML,
		"xl/worksheets/sheet2.xml":            sheet2XML,
		"xl/comments1.xml":                    commentsXML,
		"xl/drawings/vmlDrawing1.vml":         vmlXML,
		"xl/drawings/drawing1.xml":            drawingXML,
	}
}

// XLSX 打包 XLSXParts。
func XLSX() []byte { return Zip(XLSXParts()) }

const contentTypesXML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
<Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>
<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>
<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>`

const rootRelsXML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" Target="docProps/core.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>`

const workbookXML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<workbookPr date1904="0"/>
<bookViews><workbookView activeTab="0"/></bookViews>
<sheets>
<sheet name="销售" sheetId="1" state="visible" r:id="rId1"/>
<sheet name="库存" sheetId="2" r:id="rId2"/>
</sheets>
<definedNames><definedName name="总额">销售!$B$2:$B$5</definedName></definedNames>
<calcPr calcId="191029" fullCalcOnLoad="1"/>
</workbook>`

const workbookRelsXML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
<Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/>
</Relationships>`

// sheet1 覆盖各类单元格取值：s（共享串）、inlineStr、b、e、str、
// 日期序列号（s="3" 挂 yyyy-mm-dd 数字格式）、共享公式主/从、隐藏行。
const sheet1XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<dimension ref="A1:D6"/>
<sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
<sheetFormatPr defaultRowHeight="14.5"/>
<cols>
<col min="1" max="1" width="14" customWidth="1"/>
<col min="2" max="3" width="10" hidden="1"/>
</cols>
<sheetData>
<row r="1" ht="20" customHeight="1"><c r="A1" s="1" t="s"><v>0</v></c><c r="B1" s="1" t="s"><v>1</v></c><c r="C1" s="1" t="s"><v>2</v></c><c r="D1" s="1" t="s"><v>3</v></c></row>
<row r="2"><c r="A2" s="3"><v>44197</v></c><c r="B2"><v>120.5</v></c><c r="C2" t="s"><v>4</v></c><c r="D2"><f t="shared" ref="D2:D3" si="0">C2*0.1</f><v>12.05</v></c></row>
<row r="3"><c r="A3" s="3"><v>44228</v></c><c r="B3"><v>80</v></c><c r="C3" t="inlineStr"><is><t>直写文本</t></is></c><c r="D3"><f t="shared" si="0"/><v>8</v></c></row>
<row r="4"><c r="A4" t="b"><v>1</v></c><c r="B4" t="e"><v>#DIV/0!</v></c><c r="C4"><v>3.5</v></c></row>
<row r="5" hidden="1"><c r="A5"><v>0</v></c><c r="B5"><v>7</v></c></row>
<row r="6"><c r="A6" t="str"><f>B4</f><v>#DIV/0!</v></c><c r="C6" s="2"><v></v></c></row>
</sheetData>
<mergeCells count="1"><mergeCell ref="A6:B6"/></mergeCells>
<autoFilter ref="A1:D4"/>
<dataValidations count="1">
<dataValidation type="whole" operator="between" allowBlank="1" sqref="C2 C3"><formula1>1</formula1><formula2>100</formula2></dataValidation>
</dataValidations>
<conditionalFormatting sqref="B2:B4"><cfRule type="cellIs" dxfId="0" priority="1"><formula>100</formula></cfRule></conditionalFormatting>
<hyperlinks><hyperlink ref="B5" r:id="rId1" tooltip="官网"/></hyperlinks>
<sheetProtection sheet="1" formatCells="0" objects="1"/>
<legacyDrawing r:id="rId2"/>
<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
</worksheet>`

const sheet1RelsXML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/report" TargetMode="External"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/>
</Relationships>`

const sheet2XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData>
<row r="1"><c r="A1" t="s"><v>0</v></c></row>
</sheetData>
</worksheet>`

const commentsXML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<authors><author>张三</author></authors>
<commentList>
<comment ref="B2" authorId="0" shapeId="0"><text><r><rPr><b/><sz val="9"/></rPr><t>张三</t></r><r><t>：注意含税</t></r></text></comment>
</commentList>
</comments>`

const stylesXML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy\-mm\-dd"/></numFmts>
<fonts count="2">
<font><sz val="11"/><color theme="1"/><name val="宋体"/><family val="2"/></font>
<font><b/><sz val="11"/><color rgb="FFFF0000"/><name val="Calibri"/></font>
</fonts>
<fills count="3">
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFFFCC00"/><bgColor indexed="64"/></patternFill></fill>
</fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="4">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0" applyFill="1"/>
<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
</cellXfs>
<cellStyles count="1"><cellStyle name="常规" xfId="0" builtinId="0"/></cellStyles>
<dxfs count="1"><dxf><font><color rgb="FF00B050"/></font></dxf></dxfs>
</styleSheet>`

const sstXML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="6" uniqueCount="5">
<si><t>产品</t></si>
<si><t>金额</t></si>
<si><t>备注</t></si>
<si><t>税额</t></si>
<si><r><rPr><b/></rPr><t>合</t></r><r><t>计</t></r></si>
</sst>`

const coreXML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<dc:title>季度报表</dc:title>
<dc:subject>销售与库存</dc:subject>
<dc:creator>张三</dc:creator>
<cp:keywords>测试 报表</cp:keywords>
<dc:description>阶段 2 夹具</dc:description>
<cp:lastModifiedBy>李四</cp:lastModifiedBy>
<cp:category>财务</cp:category>
<cp:contentStatus>定稿</cp:contentStatus>
<dcterms:created xsi:type="dcterms:W3CDTF">2026-01-02T03:04:05Z</dcterms:created>
<dcterms:modified xsi:type="dcterms:W3CDTF">2026-01-03T04:05:06Z</dcterms:modified>
</cp:coreProperties>`

const appXML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
<Application>Microsoft Excel</Application>
<DocSecurity>0</DocSecurity>
<Company>ACME</Company>
<AppVersion>16.0300</AppVersion>
<TitlesOfParts><vt:vector size="2" baseType="lpstr"><vt:lpstr>销售</vt:lpstr><vt:lpstr>库存</vt:lpstr></vt:vector></TitlesOfParts>
</Properties>`

const calcChainXML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="D2" i="1"/><c r="D3" i="1"/></calcChain>`

const themeXML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office 主题">
<a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1></a:clrScheme></a:themeElements>
</a:theme>`

const drawingXML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>`

const vmlXML = `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">
<v:shape id="1" type="#_x0000_t202"><v:textbox><t>张三：注意含税</t></v:textbox></v:shape>
</xml>`
