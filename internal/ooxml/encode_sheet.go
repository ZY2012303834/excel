package ooxml

import (
	"sort"
	"strconv"
	"strings"
	"time"

	"github.com/ZY2012303834/excel/internal/opc"
	"github.com/ZY2012303834/excel/model"
)

// 本文件重建 xl/worksheets/sheetN.xml。
//
// 与读侧严格对称：读侧从哪些属性取值、按什么默认值解释，写侧就按同一套
// 口径吐回来。任何一处不对称都会变成"打开后排版变了"，而文件各处都不报错。
//
// 关系不在这里生成：本层只说明"需要哪些关系"（RelRequest），由写出编排
// 分配 rId 后回灌进 relIDs。这样重建引擎仍是纯函数，能脱离 zip 单测。

// RelRequest 是重建一个部件时产生的关系需求。
type RelRequest struct {
	// Key 是回填给 XML 的槽位名，如 "hyperlink:0"、"legacyDrawing"。
	// 调用方分配 rId 后按同名键回灌 relIDs，两侧靠它对上。
	Key string
	// Type 是关系类型 URI（取自 opc 的常量，避免两处各拼一份）。
	Type string
	// Target 包内部件名（正斜杠、无前导斜杠）或外部 URL。
	Target string
	// External 为真时 Target 是包外地址，原样写出，不做路径换算。
	External bool
}

// SheetTargets 是写出一个 worksheet 时需要外部决定的部件名。
//
// 批注部件与它的 VML 载体名不能由本层拟定：未修改的表要沿用原名，
// 否则按原字节拷回的其它部件里的引用会失联。因此由编排层查好后传入，
// 留空表示该表这次没有对应的部件可指。
type SheetTargets struct {
	Comments string
	VML      string
}

// relIDs 里用的槽位名。
const (
	keyVML              = "legacyDrawing"
	keyComments         = "comments"
	keyPrinterSettings  = "printerSettings"
	keyHeaderImage      = "head"
	keyFooterImage      = "foot"
	hyperlinkKeyPrefix  = "hyperlink:"
	notesDrawingDropped = "rebuilt worksheet lost its drawing reference: images and charts " +
		"are carried verbatim but nothing points at them any more"
)

func hyperlinkKey(i int) string { return hyperlinkKeyPrefix + strconv.Itoa(i) }

// SheetRels 列出重建该 worksheet 需要的关系，顺序即建议的 rId 分配顺序。
// 与 Excel 的写法对齐：超链接在前，批注载体随后，因此常见文件的 rId 不变。
func (e *Encoder) SheetRels(sh *model.Sheet, tgt SheetTargets) []RelRequest {
	if sh == nil {
		return nil
	}
	var out []RelRequest
	for i, h := range sheetHyperlinks(sh) {
		if h == nil || h.Target == "" || h.Kind == model.LinkInternal {
			continue
		}
		out = append(out, RelRequest{
			Key:      hyperlinkKey(i),
			Type:     opc.RelHyperlink,
			Target:   h.Target,
			External: true,
		})
	}
	if tgt.VML != "" {
		out = append(out, RelRequest{Key: keyVML, Type: opc.RelVMLDrawing, Target: tgt.VML})
	}
	if tgt.Comments != "" {
		out = append(out, RelRequest{Key: keyComments, Type: opc.RelComments, Target: tgt.Comments})
	}
	if page := sh.Page; page != nil && page.Setup != nil {
		s := page.Setup
		if s.PrinterSettings != "" {
			out = append(out, RelRequest{Key: keyPrinterSettings, Type: opc.RelPrinterSettings, Target: s.PrinterSettings})
		}
		if s.HeadRef != "" {
			out = append(out, RelRequest{Key: keyHeaderImage, Type: opc.RelImage, Target: s.HeadRef})
		}
		if s.FootRef != "" {
			out = append(out, RelRequest{Key: keyFooterImage, Type: opc.RelImage, Target: s.FootRef})
		}
	}
	return out
}

// SheetXML 由模型重建一份 worksheet 部件。
// relIDs 是 SheetRels 的槽位到 rId 的映射，缺项会让对应结构整段不产出。
//
// 副作用两处，调用顺序因此固定：
//   - 文本单元格要登记进共享字符串表，故 SharedStringsXML 必须在此之后；
//   - 条件格式引用的样式要进 <dxfs>，故 StylesXML 也必须在此之后。
func (e *Encoder) SheetXML(sh *model.Sheet, relIDs map[string]string) []byte {
	o := &xmlOut{}
	// r 前缀只在 pageSetup 的 r:id 与 hyperlinks 上用，但声明必须一次到位，
	// 否则写到一半才发现前缀未定义就得回头重拼根标签。
	o.Start("worksheet",
		xmlAttr{Name: "xmlns", Value: NSMain},
		xmlAttr{Name: "xmlns:r", Value: opc.RelRefNS})

	e.writeSheetPr(o, sh)
	if sh.HasDimensions {
		o.Empty("dimension", xmlAttr{Name: "ref", Value: sh.Dimensions.String()})
	}
	e.writeSheetViews(o, sh)
	writeSheetFormatPr(o, sh.Format)
	writeCols(o, sh)
	e.writeSheetData(o, sh)
	writeSheetProtection(o, sh.Protection, e)
	writeAutoFilter(o, sh.AutoFilter)
	writeMergeCells(o, sh.Merged)
	e.writeConditionalFormatting(o, sh)
	writeDataValidations(o, sh.Validations)
	writeHyperlinks(o, sheetHyperlinks(sh), relIDs, e)
	writePrintOptions(o, sh.Page)
	writePageMargins(o, sh.Page)
	e.writePageSetup(o, sh.Page, relIDs)
	writeHeaderFooter(o, sh.Page)
	writeBreaks(o, "rowBreaks", pageBreaks(sh, true))
	writeBreaks(o, "colBreaks", pageBreaks(sh, false))
	if len(sh.Images) > 0 || len(sh.Charts) > 0 {
		e.note(notesDrawingDropped)
	}
	if id := relIDs[keyVML]; id != "" {
		o.Empty("legacyDrawing", xmlAttr{Name: "r:id", Value: id})
	}
	o.End("worksheet")
	return o.Bytes()
}

// sheetHyperlinks 汇总表级与格级超链接。
// 读侧两边挂的是同一个指针，因此按指针去重即可；只走表级会让
// 从零构造的工作簿（只设了 Cell.Hyperlink）静默少一批链接。
func sheetHyperlinks(sh *model.Sheet) []*model.Hyperlink {
	seen := make(map[*model.Hyperlink]bool, len(sh.Hyperlinks))
	out := make([]*model.Hyperlink, 0, len(sh.Hyperlinks))
	for _, h := range sh.Hyperlinks {
		if h == nil || seen[h] {
			continue
		}
		seen[h] = true
		out = append(out, h)
	}
	for row := range sh.IterRows() {
		for _, c := range row.Cells {
			if c == nil || c.Hyperlink == nil || seen[c.Hyperlink] {
				continue
			}
			seen[c.Hyperlink] = true
			out = append(out, c.Hyperlink)
		}
	}
	return out
}

func pageBreaks(sh *model.Sheet, rows bool) []model.PageBreak {
	if sh.Page == nil {
		return nil
	}
	if rows {
		return sh.Page.RowBreaks
	}
	return sh.Page.ColBreaks
}

func (e *Encoder) writeSheetPr(o *xmlOut, sh *model.Sheet) {
	pr := sheetPrOf(sh.Page)
	if pr == nil && !sh.TabColor.IsSet() {
		return
	}
	a := &attrList{}
	if pr != nil {
		a.addBool("filterMode", pr.FilterMode)
		// 默认 true：只有关掉才需要写出来，写了 1 是多余的往返差异。
		if !pr.EnableCFACalculation {
			a.add("enableFormatConditionsCalculation", "0")
		}
	}
	o.Start("sheetPr", a.list()...)
	if sh.TabColor.IsSet() {
		writeColorElem(o, "tabColor", sh.TabColor)
	}
	if pr != nil && (!pr.SummaryBelow || !pr.SummaryRight) {
		// outlinePr 的两项默认都是 true，只在关掉时写。
		b := &attrList{}
		if !pr.SummaryBelow {
			b.add("summaryBelow", "0")
		}
		if !pr.SummaryRight {
			b.add("summaryRight", "0")
		}
		o.Empty("outlinePr", b.list()...)
	}
	if pr != nil && pr.FitToPage {
		o.Empty("pageSetUpPr", xmlAttr{Name: "fitToPage", Value: "1"})
	}
	o.End("sheetPr")
}

// sheetPrOf 安全取出表的 sheetPr 开关，没建打印设置时返回 nil，
// 好让没建 model.Page 的表也能走同一段写出代码。
func sheetPrOf(p *model.Page) *model.SheetPr {
	if p == nil {
		return nil
	}
	return p.Sheet
}

func (e *Encoder) writeSheetViews(o *xmlOut, sh *model.Sheet) {
	v := sh.View
	o.Start("sheetViews")
	o.Start("sheetView", sheetViewAttrs(v, sh)...)
	if sh.FreezePane != nil {
		writePane(o, sh.FreezePane)
	}
	o.End("sheetView")
	o.End("sheetViews")
}

func sheetViewAttrs(v *model.View, sh *model.Sheet) []xmlAttr {
	a := &attrList{}
	if v == nil {
		if sh.State != model.SheetVisible {
			// 隐藏表不需要选中页签，补上这条是为了与 Excel 的写法一致。
			a.add("tabSelected", "0")
		}
		// workbookViewId 在 CT_WorksheetView 里是必填项，缺了 Excel 判为损坏。
		a.add("workbookViewId", "0")
		return a.list()
	}
	a.addBool("tabSelected", v.TabSelected)
	// 下面几项的 schema 默认值都是 true：省略等于打开显示，写 1 才是噪声。
	if !v.ShowGridLines {
		a.add("showGridLines", "0")
	}
	if !v.ShowRowColHeaders {
		a.add("showRowColHeaders", "0")
	}
	if !v.ShowZeros {
		a.add("showZeros", "0")
	}
	a.addBool("showFormulas", v.ShowFormulas)
	a.addBool("rightToLeft", v.RightToLeft)
	a.addInt("zoomScale", v.Zoom)
	a.addInt("zoomScaleNormal", v.ZoomNormal)
	a.add("workbookViewId", "0")
	return a.list()
}

var paneActiveNames = map[uint8]string{
	model.PaneBottomRight: "bottomRight",
	model.PaneTopRight:    "topRight",
	model.PaneBottomLeft:  "bottomLeft",
	model.PaneTopLeft:     "topLeft",
}

var paneStateNames = map[uint8]string{
	model.PaneFrozen: "frozen",
	model.PaneSplit:  "split",
}

func writePane(o *xmlOut, p *model.PaneInfo) {
	a := &attrList{}
	a.addInt("xSplit", p.XSplit)
	a.addInt("ySplit", p.YSplit)
	a.addText("topLeftCell", p.TopLeftCell)
	if name, ok := paneActiveNames[p.ActivePane]; ok && p.ActivePane != model.PaneBottomRight {
		a.addText("activePane", name)
	}
	if state, ok := paneStateNames[p.State]; ok {
		a.addText("state", state)
	} else {
		a.addText("state", "frozen")
	}
	o.Empty("pane", a.list()...)
}

func writeSheetFormatPr(o *xmlOut, f *model.SheetFormat) {
	if f == nil {
		return
	}
	a := &attrList{}
	a.addInt("baseColWidth", f.BaseColWidth)
	a.addFloat("defaultColWidth", f.DefaultColWidth)
	a.addFloat("defaultRowHeight", f.DefaultRowHeight)
	a.addBool("customHeight", f.CustomHeight)
	a.addFloat("dyDescent", f.DyDescent)
	a.addInt("outlineLevelCol", f.OutlineLevelCol)
	a.addInt("outlineLevelRow", f.OutlineLevelRow)
	a.addBool("thickBottom", f.ThickBottom)
	a.addBool("thickTop", f.ThickTop)
	a.addBool("zeroHeight", f.ZeroHeight)
	o.Empty("sheetFormatPr", a.list()...)
}

func writeCols(o *xmlOut, sh *model.Sheet) {
	if len(sh.Columns) == 0 {
		return
	}
	o.Start("cols")
	for _, c := range sh.Columns {
		a := &attrList{}
		// min/max 是 1-based 且含端点，读侧减过一，这里加回去。
		a.addIntIf(true, "min", c.Min+1)
		a.addIntIf(true, "max", max(c.Max+1, c.Min+1))
		a.addFloat("width", c.Width)
		a.addBool("customWidth", c.CustomWidth)
		a.addBool("hidden", c.Hidden)
		a.addInt("outlineLevel", c.OutlineLevel)
		a.addBool("bestFit", c.BestFit)
		a.addUint("style", c.StyleID)
		o.Empty("col", a.list()...)
	}
	o.End("cols")
}

func (e *Encoder) writeSheetData(o *xmlOut, sh *model.Sheet) {
	masters := sharedFormulaMasters(sh)
	o.Start("sheetData")
	for row := range sh.IterRows() {
		if row == nil {
			continue
		}
		a := &attrList{}
		a.addIntIf(true, "r", row.Index+1)
		a.addFloat("ht", row.Height)
		a.addBool("hidden", row.Hidden)
		a.addInt("outlineLevel", row.OutlineLevel)
		if row.StyleID != 0 {
			// 读侧只在文件写过 customFormat 时才记下行样式，
			// 反过来写回时要把这个开关一起补上，否则行样式会被忽略。
			a.addUint("s", row.StyleID)
			a.add("customFormat", "1")
		} else if row.CustomHeight {
			a.add("customHeight", "1")
		}
		o.Start("row", a.list()...)
		for col, c := range row.Cells {
			if c == nil {
				continue
			}
			e.writeCell(o, row.Index, col, c, masters)
		}
		o.End("row")
	}
	o.End("sheetData")
}

// sharedFormulaMasters 收集本表已写出表达式的共享公式主格 si。
//
// 从属格的 <f> 是空的，表达式由主格按偏移推导，因此 si 找不到主格时
// 只能退化成"只留缓存值"：写一个悬空的 si 会让 Excel 报文件需要修复。
func sharedFormulaMasters(sh *model.Sheet) map[int]bool {
	out := make(map[int]bool)
	for row := range sh.IterRows() {
		for _, c := range row.Cells {
			if c == nil || c.Formula == nil {
				continue
			}
			f := c.Formula
			if f.Kind == model.FormulaSharedMaster && f.SharedID >= 0 && f.Expression != "" {
				out[f.SharedID] = true
			}
		}
	}
	return out
}

func (e *Encoder) writeCell(o *xmlOut, row, col int, c *model.Cell, masters map[int]bool) {
	ref := model.Position{Row: row, Col: col}
	a := &attrList{}
	a.add("r", ref.String())
	a.addUint("s", c.StyleID)

	hasValue := false
	var value string
	switch c.Kind {
	case model.CellString:
		// 带公式的文本结果是计算值，按 t="str" 直写；
		// 静态文本走共享字符串，与 Excel 的写法一致。
		if c.Formula != nil {
			a.addText("t", "str")
			value, hasValue = c.Value.Text, c.Value.Text != ""
		} else {
			a.addText("t", "s")
			value, hasValue = strconv.Itoa(e.str.intern(c.Value.Text)), true
		}
	case model.CellNumber, model.CellDate:
		value, hasValue = cellNumericText(c.Value, e.dates), true
	case model.CellBoolean:
		a.addText("t", "b")
		value, hasValue = onOff(c.Value.Boolean), true
	case model.CellError:
		a.addText("t", "e")
		if text := strings.TrimSpace(c.Value.Text); text != "" {
			value = text
		} else {
			value = c.Value.Err.String()
		}
		hasValue = value != ""
	}

	if c.Formula == nil && !hasValue {
		o.Empty("c", a.list()...)
		return
	}
	o.Start("c", a.list()...)
	if c.Formula != nil {
		e.writeFormula(o, c, masters)
	}
	if hasValue {
		o.Start("v")
		o.Text(value)
		o.End("v")
	}
	o.End("c")
}

func (e *Encoder) writeFormula(o *xmlOut, c *model.Cell, masters map[int]bool) {
	f := c.Formula
	a := &attrList{}
	switch f.Kind {
	case model.FormulaSharedMaster:
		if f.Expression == "" || f.SharedID < 0 {
			break // 没表达式的主格按普通公式写，宁可退化也不要悬空 si。
		}
		a.addText("t", "shared")
		a.addIntIf(true, "si", f.SharedID)
		a.addText("ref", f.Ref)
	case model.FormulaSharedSlave:
		if f.Expression != "" {
			break // 有完整表达式就当普通公式写，比指向不存在的主公式稳妥。
		}
		if !masters[f.SharedID] {
			e.note("rebuilt worksheet lost a shared formula: no master cell carries si=" +
				strconv.Itoa(f.SharedID) + ", only its cached value is kept")
			return
		}
		a.addText("t", "shared")
		a.addIntIf(true, "si", f.SharedID)
	case model.FormulaArray:
		a.addText("t", "array")
		a.addText("ref", f.Ref)
	}
	o.Start("f", a.list()...)
	o.Text(f.Expression)
	o.End("f")
}

// cellNumericText 返回写进 <v> 的数值文本。
//
// 优先用文件原文：Excel 写 44197 而非 44197.0，也允许 1E+20 这类写法，
// 重新格式化会带来末位差异，往返比对就再也对不上了。
// 原文不是合法数字时（t="d" 存的是 ISO 文本）退回按序列号格式化。
func cellNumericText(v model.CellValue, ds model.DateSystem) string {
	if text := strings.TrimSpace(v.Text); text != "" && isNumericLiteral(text) {
		return text
	}
	num := v.Number
	if v.Kind == model.CellDate && num == 0 {
		if t, err := time.Parse(time.RFC3339, strings.TrimSpace(v.Text)); err == nil {
			num = model.TimeToSerial(t, ds)
		}
	}
	return fmtNumber(num)
}

// isNumericLiteral 报告文本是否只由数字写法构成。
// 带字母的除 e/E 指数外一律拒绝，NaN 与 Inf 因此不会混进 <v>。
func isNumericLiteral(s string) bool {
	for i := 0; i < len(s); i++ {
		c := s[i]
		isLetter := (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z')
		if isLetter && c != 'e' && c != 'E' {
			return false
		}
	}
	_, err := strconv.ParseFloat(s, 64)
	return err == nil
}

func writeSheetProtection(o *xmlOut, p *model.SheetProtection, e *Encoder) {
	if p == nil {
		return
	}
	a := &attrList{}
	a.add("sheet", "1")
	// 这八项的 schema 默认值是 true（即"禁止该操作"）。按"为真才写"的
	// 常规做法会让文件里显式的 0 变成省略，回来就反过来变成禁止，
	// 因此连着默认值一起写全，读写两侧才对称。
	a.add("formatCells", onOff(p.FormatCells))
	a.add("formatColumns", onOff(p.FormatColumns))
	a.add("formatRows", onOff(p.FormatRows))
	a.add("insertColumns", onOff(p.InsertColumns))
	a.add("insertRows", onOff(p.InsertRows))
	a.add("insertHyperlinks", onOff(p.InsertHyperlinks))
	a.add("deleteColumns", onOff(p.DeleteColumns))
	a.add("deleteRows", onOff(p.DeleteRows))
	a.add("scenarios", onOff(p.Scenario))
	a.add("objects", onOff(p.Object))
	a.add("selectLockedCells", onOff(p.SelectLocked))
	a.add("selectUnlockedCells", onOff(p.SelectUnlocked))
	a.add("sort", onOff(p.Sort))
	a.add("autoFilter", onOff(p.AutoFilter))
	a.add("pivotTables", onOff(p.PivotTables))
	if p.PasswordSet {
		if p.Hash != 0 {
			a.add("password", strconv.FormatUint(uint64(p.Hash), 16))
		} else {
			// 新版 Excel 用 algorithmName+salt 的 SHA 口令，模型只有一个 uint16。
			// 凭空写一个 0000 等于换了个口令，不如整个属性不写并如实报告。
			e.note("worksheet protection password was dropped: only the legacy 16-bit hash " +
				"can be written back")
		}
	}
	o.Empty("sheetProtection", a.list()...)
}

func writeAutoFilter(o *xmlOut, af *model.AutoFilter) {
	if af == nil {
		return
	}
	a := &attrList{}
	a.addText("ref", af.Ref)
	if len(af.Columns) == 0 {
		o.Empty("autoFilter", a.list()...)
		return
	}
	o.Start("autoFilter", a.list()...)
	for _, col := range af.Columns {
		b := &attrList{}
		b.addIntIf(true, "colId", col.ColID)
		if len(col.Filters) == 0 && len(col.CustomFilters) == 0 && col.DynamicFilter == "" && !col.VisibleDrops {
			o.Empty("filterColumn", b.list()...)
			continue
		}
		o.Start("filterColumn", b.list()...)
		if len(col.Filters) > 0 || col.VisibleDrops {
			c := &attrList{}
			c.addBool("blank", col.VisibleDrops)
			o.Start("filters", c.list()...)
			for _, v := range col.Filters {
				o.Empty("filter", xmlAttr{Name: "val", Value: v})
			}
			o.End("filters")
		}
		if len(col.CustomFilters) > 0 {
			o.Start("customFilters")
			for _, v := range col.CustomFilters {
				o.Empty("customFilter", xmlAttr{Name: "val", Value: v})
			}
			o.End("customFilters")
		}
		if col.DynamicFilter != "" {
			o.Empty("dynamicFilter", xmlAttr{Name: "type", Value: col.DynamicFilter})
		}
		o.End("filterColumn")
	}
	o.End("autoFilter")
}

func writeMergeCells(o *xmlOut, merged []model.Range) {
	if len(merged) == 0 {
		return
	}
	o.Start("mergeCells", xmlAttr{Name: "count", Value: strconv.Itoa(len(merged))})
	for _, r := range merged {
		o.Empty("mergeCell", xmlAttr{Name: "ref", Value: r.String()})
	}
	o.End("mergeCells")
}

// writeConditionalFormatting 按 sqref 分组重建条件格式块。
//
// 读侧把多个 <conditionalFormatting> 摊平成一条条规则，这里按引用范围
// 重新聚回一块，保持"同一块下若干规则"的原始形状。
// 只有 fullyMappable 里的类型能重建：colorScale/dataBar/iconSet 这些
// 需要专用子元素，凭空写一条 <cfRule> 会让 Excel 打开时报格式错乱。
func (e *Encoder) writeConditionalFormatting(o *xmlOut, sh *model.Sheet) {
	var order []string
	groups := make(map[string][]*model.ConditionalFormat, len(sh.ConditionalFormats))
	for _, cf := range sh.ConditionalFormats {
		if cf == nil {
			continue
		}
		if !fullyMappable[cf.Type] {
			name := "unnamed"
			if text, ok := condTypeNames[cf.Type]; ok {
				name = text
			}
			e.note("rebuilt worksheet lost conditional formatting of type " + name)
			continue
		}
		key := strings.Join(cf.Sqref, " ")
		if _, seen := groups[key]; !seen {
			order = append(order, key)
		}
		groups[key] = append(groups[key], cf)
	}
	if len(order) == 0 {
		return
	}

	next := 1
	for _, key := range order {
		o.Start("conditionalFormatting", xmlAttr{Name: "sqref", Value: key})
		for _, cf := range groups[key] {
			a := &attrList{}
			if text, ok := condTypeNames[cf.Type]; ok {
				a.addText("type", text)
			}
			if cf.StyleID != 0 {
				a.addIntIf(true, "dxfId", e.dxf.intern(cf.StyleID))
			}
			priority := cf.Priority
			if priority <= 0 {
				priority = next
			}
			if priority >= next {
				next = priority + 1
			}
			a.addIntIf(true, "priority", priority)
			if op, ok := validationOpNames[cf.Operator]; ok && cf.Type == model.CondCellIs {
				a.addText("operator", op)
			}
			if len(cf.Formula) == 0 {
				o.Empty("cfRule", a.list()...)
				continue
			}
			o.Start("cfRule", a.list()...)
			for _, f := range cf.Formula {
				o.Start("formula")
				o.Text(f)
				o.End("formula")
			}
			o.End("cfRule")
		}
		o.End("conditionalFormatting")
	}
}

func writeDataValidations(o *xmlOut, list []*model.DataValidation) {
	if len(list) == 0 {
		return
	}
	o.Start("dataValidations", xmlAttr{Name: "count", Value: strconv.Itoa(len(list))})
	for _, v := range list {
		if v == nil {
			continue
		}
		a := &attrList{}
		if name, ok := validationTypeNames[v.Type]; ok {
			a.addText("type", name)
		}
		// list 与 custom 不用 operator，写了会被 Excel 忽略，但会污染往返比对。
		if name, ok := validationOpNames[v.Operator]; ok &&
			v.Type != model.ValidationList && v.Type != model.ValidationCustom {
			a.addText("operator", name)
		}
		a.addText("sqref", strings.Join(v.Sqref, " "))
		a.addBool("allowBlank", v.AllowBlank)
		a.addBool("showInputMessage", v.ShowInput)
		a.addText("promptTitle", v.InputTitle)
		a.addText("prompt", v.InputMessage)
		a.addBool("showErrorMessage", v.ShowError)
		if name, ok := errorStyleNames[v.ErrorStyle]; ok && v.ShowError {
			a.addText("errorStyle", name)
		}
		a.addText("errorTitle", v.ErrorTitle)
		a.addText("error", v.ErrorMessage)

		if v.Formula1 == "" && v.Formula2 == "" {
			o.Empty("dataValidation", a.list()...)
			continue
		}
		o.Start("dataValidation", a.list()...)
		// formula1/formula2 在 schema 里是 sequence，顺序不能颠倒。
		if v.Formula1 != "" {
			o.Start("formula1")
			o.Text(v.Formula1)
			o.End("formula1")
		}
		if v.Formula2 != "" {
			o.Start("formula2")
			o.Text(v.Formula2)
			o.End("formula2")
		}
		o.End("dataValidation")
	}
	o.End("dataValidations")
}

func writeHyperlinks(o *xmlOut, list []*model.Hyperlink, relIDs map[string]string, e *Encoder) {
	if len(list) == 0 {
		return
	}
	o.Start("hyperlinks")
	for i, h := range list {
		if h == nil {
			continue
		}
		a := &attrList{}
		a.addText("ref", h.Range)
		if h.Kind != model.LinkInternal && h.Target != "" {
			id := relIDs[hyperlinkKey(i)]
			if id == "" {
				e.note("hyperlink " + h.Range + " was dropped: its relationship was not registered")
				continue
			}
			a.add("r:id", id)
		}
		a.addText("location", h.Location)
		a.addText("tooltip", h.Tooltip)
		o.Empty("hyperlink", a.list()...)
	}
	o.End("hyperlinks")
}

func writePrintOptions(o *xmlOut, page *model.Page) {
	if page == nil || page.Options == nil {
		return
	}
	p := page.Options
	a := &attrList{}
	a.addBool("horizontalCentered", p.HorizontalCentered)
	a.addBool("verticalCentered", p.VerticalCentered)
	a.addBool("gridLines", p.GridLines)
	a.addBool("headings", p.Headings)
	if !p.GridLinesSet {
		a.add("gridLinesSet", "0")
	}
	o.Empty("printOptions", a.list()...)
}

func writePageMargins(o *xmlOut, page *model.Page) {
	if page == nil || page.Margins == nil {
		return
	}
	m := page.Margins
	// 六项一律写全：Excel 也是每次都写全，省略会让零边距被当成未设置。
	a := &attrList{}
	a.add("left", fmtFloat(m.Left))
	a.add("right", fmtFloat(m.Right))
	a.add("top", fmtFloat(m.Top))
	a.add("bottom", fmtFloat(m.Bottom))
	a.add("header", fmtFloat(m.Header))
	a.add("footer", fmtFloat(m.Footer))
	o.Empty("pageMargins", a.list()...)
}

func (e *Encoder) writePageSetup(o *xmlOut, page *model.Page, relIDs map[string]string) {
	if page == nil || page.Setup == nil {
		return
	}
	s := page.Setup
	a := &attrList{}
	a.addInt("paperSize", s.PaperSize)
	a.addText("orientation", s.Orientation)
	a.addInt("scale", s.Scale)
	a.addText("spacing", s.Spacing)
	a.addInt("firstPageNumber", s.FirstPageNumber)
	a.addText("pageOrder", s.PageOrder)
	a.addBool("blackAndWhite", s.BlackAndWhite)
	a.addBool("draft", s.Draft)
	a.addText("cellComments", s.CellComments)
	a.addText("errors", s.Errors)
	a.addInt("horizontalDpi", s.HorizontalDPI)
	a.addInt("verticalDpi", s.VerticalDPI)
	a.addBool("usePrinterDefaults", s.UsePrinterDefaults)
	if s.HasFit {
		// 0 在这里有含义（不限页数），连零一起写。
		a.addIntIf(true, "fitToWidth", s.FitToWidth)
		a.addIntIf(true, "fitToHeight", s.FitToHeight)
	}
	// 未建模的属性原样带回：不认识不等于不存在，丢掉就是静默改排版。
	for _, k := range sortedKeys(s.Extra) {
		a.add(k, s.Extra[k])
	}
	if id := relIDs[keyPrinterSettings]; id != "" && s.PrinterSettings != "" {
		a.add("r:id", id)
	} else if s.PrinterSettings != "" {
		e.note("pageSetup lost its printer settings reference: the part was not carried over")
	}
	if id := relIDs[keyHeaderImage]; id != "" {
		a.add("r:head", id)
	}
	if id := relIDs[keyFooterImage]; id != "" {
		a.add("r:foot", id)
	}
	o.Empty("pageSetup", a.list()...)
}

// headerFooterChildren 是六段文本的写出顺序，照 CT_OddFooter 一类元素的
// 文档惯例排布（Excel 即按 odd/even/first 成对写）。
var headerFooterChildren = []struct {
	tag  string
	get  func(*model.HeaderFooter) string
	need func(*model.HeaderFooter) bool
}{
	{"oddHeader", func(h *model.HeaderFooter) string { return h.OddHeader }, always},
	{"oddFooter", func(h *model.HeaderFooter) string { return h.OddFooter }, always},
	{"evenHeader", func(h *model.HeaderFooter) string { return h.EvenHeader }, func(h *model.HeaderFooter) bool { return h.DifferentOddEven }},
	{"evenFooter", func(h *model.HeaderFooter) string { return h.EvenFooter }, func(h *model.HeaderFooter) bool { return h.DifferentOddEven }},
	{"firstHeader", func(h *model.HeaderFooter) string { return h.FirstHeader }, func(h *model.HeaderFooter) bool { return h.DifferentFirst }},
	{"firstFooter", func(h *model.HeaderFooter) string { return h.FirstFooter }, func(h *model.HeaderFooter) bool { return h.DifferentFirst }},
}

func always(*model.HeaderFooter) bool { return true }

func writeHeaderFooter(o *xmlOut, page *model.Page) {
	if page == nil || page.Footer == nil {
		return
	}
	h := page.Footer
	body := 0
	for _, item := range headerFooterChildren {
		if item.get(h) != "" && item.need(h) {
			body++
		}
	}
	a := &attrList{}
	a.addBool("differentOddEven", h.DifferentOddEven)
	a.addBool("differentFirst", h.DifferentFirst)
	if !h.ScaleWithDoc {
		a.add("scaleWithDoc", "0")
	}
	if !h.AlignWithMargins {
		a.add("alignWithMargins", "0")
	}
	if body == 0 {
		// 一段文本都没有：写空容器不如整段省略，让 Excel 用自己的默认页眉。
		if len(a.list()) == 0 {
			return
		}
		o.Empty("headerFooter", a.list()...)
		return
	}
	o.Start("headerFooter", a.list()...)
	for _, item := range headerFooterChildren {
		text := item.get(h)
		if text == "" || !item.need(h) {
			continue
		}
		o.Start(item.tag)
		o.Text(text)
		o.End(item.tag)
	}
	o.End("headerFooter")
}

func writeBreaks(o *xmlOut, container string, list []model.PageBreak) {
	if len(list) == 0 {
		return
	}
	// 两个计数都是派生值，按实际条目算，避免照抄原文件里对不上的数字。
	manual := 0
	for _, b := range list {
		if b.Manual {
			manual++
		}
	}
	o.Start(container,
		xmlAttr{Name: "count", Value: strconv.Itoa(len(list))},
		xmlAttr{Name: "manualBreakCount", Value: strconv.Itoa(manual)})
	for _, b := range list {
		a := &attrList{}
		a.addIntIf(true, "id", b.ID)
		a.addInt("min", b.Min)
		a.addInt("max", b.Max)
		if b.Manual {
			a.add("man", "1")
		}
		// noEndCase 与 standard 的默认值是 true，只在关掉时写。
		if !b.NoEndCase {
			a.add("noEndCase", "0")
		}
		if !b.Standard {
			a.add("standard", "0")
		}
		o.Empty("brk", a.list()...)
	}
	o.End(container)
}

// 常量到 OOXML 字面量的反向表。正向表在读侧，两处必须同步。
var (
	validationTypeNames = invert(validationTypes)
	validationOpNames   = invert(validationOps)
	errorStyleNames     = invert(errorStyles)
	condTypeNames       = invert(condTypes)
)

func init() {
	// validationTypes 的 "none" 是缺省占位，反向表里去掉它，
	// 否则 invert 会让 ValidationNone 也吐出一个 type="none"。
	delete(validationTypeNames, model.ValidationNone)
	// condTypes 里 CondNone 没有对应字面量，防呆删一次。
	delete(condTypeNames, model.CondNone)
}

// sortedKeys 返回 map 键的升序，保证同一模型两次写出字节一致。
func sortedKeys(m map[string]string) []string {
	if len(m) == 0 {
		return nil
	}
	out := make([]string, 0, len(m))
	for k := range m {
		out = append(out, k)
	}
	sort.Strings(out)
	return out
}
