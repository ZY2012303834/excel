package ooxml

import (
	"bytes"
	"sort"
	"strconv"
	"strings"

	"github.com/ZY2012303834/excel/model"
)

// 本文件是写侧的重建引擎：把统一模型变回 SpreadsheetML 部件字节。
//
// 分流策略（见 preserve.Plan）说"未修改的部件按原字节回写、改过的重建"，
// 这里就是"重建"那条腿的全部实现。它只认识 model 与 XML，不认识 zip、
// 内容类型表与关系表 —— 那些容器事务归 internal/opc 与驱动编排，
// 分开的收益是这一层能纯函数式单测，也能被 xls/xlsm/csv 复用。

// Encoder 从统一模型重建 OOXML 部件。非并发安全。
type Encoder struct {
	wb    *model.Workbook
	table *model.StyleTable
	dates model.DateSystem

	// str 是本次写出使用的共享字符串表。
	str stringIndex
	// dxf 收集条件格式引用的样式，它们在 styles.xml 里另成一个索引空间。
	dxf dxfIndex

	// notes 记录重建造成的信息损失，驱动要把它并入转换报告的 Lost。
	notes []string
}

// NewEncoder 以工作簿的样式表与日期系统建重建器。wb 为 nil 时按默认值建。
func NewEncoder(wb *model.Workbook) *Encoder {
	e := &Encoder{wb: wb, dates: model.Date1900}
	if wb != nil {
		e.table = wb.Styles
		e.dates = wb.DateSystem
	}
	if e.table == nil {
		e.table = model.NewStyleTable()
	}
	return e
}

// Notes 返回重建过程中的信息损失说明。
func (e *Encoder) Notes() []string { return e.notes }

// Styles 返回引擎使用的样式表。
func (e *Encoder) Styles() *model.StyleTable { return e.table }

// HasSharedStrings 报告是否确实有文本要进共享字符串表。
// 没有就不该产出该部件，也不该在 workbook.xml 里给它留一条关系。
func (e *Encoder) HasSharedStrings() bool { return len(e.str.items) > 0 }

func (e *Encoder) note(msg string) {
	for _, exist := range e.notes {
		if exist == msg {
			return
		}
	}
	e.notes = append(e.notes, msg)
}

// stringIndex 是写出用的共享字符串表。
//
// 它按"首次出现"分配下标，并且支持用原文件的条目顺序预填：
// 按原字节拷回来的 worksheet 里 t="s" 写下标指向的正是原文件的顺序，
// 不预填就会让那些下标整体错位成别的格子的文本 —— 而且不会报任何错。
type stringIndex struct {
	items []string
	index map[string]int
	uses  int
}

// SeedSharedStrings 用原 sharedStrings.xml 的条目预填下标表。
// 重复文本保留首个下标：两处 si 内容相同，指回第一个不会改变读到的文本。
func (e *Encoder) SeedSharedStrings(items []string) { e.str.seed(items) }

// LoadSharedStrings 解析原部件字节后预填。data 为空时什么也不做，
// 调用方据此可以无条件把手上的字节交给它。
func (e *Encoder) LoadSharedStrings(data []byte) error {
	if len(data) == 0 {
		return nil
	}
	tbl, err := ParseSharedStrings(bytes.NewReader(data))
	if err != nil {
		return err
	}
	e.str.seed(tbl.Items())
	return nil
}

func (s *stringIndex) seed(items []string) {
	if s.index == nil {
		s.index = make(map[string]int, len(items))
	}
	for _, item := range items {
		if _, ok := s.index[item]; ok {
			continue
		}
		s.index[item] = len(s.items)
		s.items = append(s.items, item)
	}
}

// intern 返回文本的下标，必要时追加。
func (s *stringIndex) intern(text string) int {
	if i, ok := s.index[text]; ok {
		s.uses++
		return i
	}
	if s.index == nil {
		s.index = make(map[string]int, 16)
	}
	i := len(s.items)
	s.items = append(s.items, text)
	s.index[text] = i
	s.uses++
	return i
}

// dxfIndex 把模型 styleID 映射到 <dxfs> 的下标。
//
// 读侧的 dxf 与 cellXfs 共用一个 XFs 数组（两者都追加在尾部），
// 因此 cellXfs 的下标对齐不受影响，写侧只需按首次出现顺序重新分组。
type dxfIndex struct {
	ids   []uint32
	index map[uint32]int
}

func (d *dxfIndex) intern(styleID uint32) int {
	if i, ok := d.index[styleID]; ok {
		return i
	}
	if d.index == nil {
		d.index = make(map[uint32]int, 4)
	}
	i := len(d.ids)
	d.ids = append(d.ids, styleID)
	d.index[styleID] = i
	return i
}

// SharedStringsXML 产出 xl/sharedStrings.xml。
//
// 必须在全部 SheetXML 之后调用：表是写单元格时才登记的。
func (e *Encoder) SharedStringsXML() []byte {
	o := &xmlOut{}
	o.Start("sst",
		xmlAttr{Name: "xmlns", Value: NSMain},
		xmlAttr{Name: "count", Value: strconv.Itoa(e.str.uses)},
		xmlAttr{Name: "uniqueCount", Value: strconv.Itoa(len(e.str.items))})
	for _, text := range e.str.items {
		o.Start("si")
		// xml:space="preserve" 不能省：没有它，解析器会吃掉首尾空白，
		// " 备注 " 这类单元格回来就变成"备注"。
		a := &attrList{}
		if needsSpacePreserve(text) {
			a.add("xml:space", "preserve")
		}
		o.Start("t", a.list()...)
		o.Text(text)
		o.End("t")
		o.End("si")
	}
	o.End("sst")
	return o.Bytes()
}

// needsSpacePreserve 报告文本是否需要显式保留空白。
func needsSpacePreserve(s string) bool {
	return strings.TrimSpace(s) != s || strings.ContainsAny(s, "\n\r")
}

// StylesXML 产出 xl/styles.xml。
//
// 元素顺序照 CT_StyleSheet 的 sequence：numFmts、fonts、fills、borders、
// cellStyleXfs、cellXfs、dxfs。顺序错了 Excel 直接判为文件损坏，
// 而 cellXfs 的条目数必须等于模型 XFs 的长度 —— 拷回的 worksheet 里的
// s= 属性写的就是这个下标（见 model.StyleTable.Append）。
func (e *Encoder) StylesXML() []byte {
	t := e.table
	o := &xmlOut{}
	o.Start("styleSheet", xmlAttr{Name: "xmlns", Value: NSMain})

	fmts, xfFmtIDs := numberFormats(t)
	if len(fmts) > 0 {
		o.Start("numFmts", xmlAttr{Name: "count", Value: strconv.Itoa(len(fmts))})
		for _, nf := range fmts {
			o.Empty("numFmt",
				xmlAttr{Name: "numFmtId", Value: strconv.FormatUint(uint64(nf.ID), 10)},
				xmlAttr{Name: "formatCode", Value: nf.Code})
		}
		o.End("numFmts")
	}

	o.Start("fonts", xmlAttr{Name: "count", Value: strconv.Itoa(len(t.Fonts))})
	for _, f := range t.Fonts {
		writeFont(o, f)
	}
	o.End("fonts")

	o.Start("fills", xmlAttr{Name: "count", Value: strconv.Itoa(len(t.Fills))})
	for _, f := range t.Fills {
		o.Start("fill")
		writeFill(o, f)
		o.End("fill")
	}
	o.End("fills")

	o.Start("borders", xmlAttr{Name: "count", Value: strconv.Itoa(len(t.Borders))})
	for _, b := range t.Borders {
		writeBorder(o, b)
	}
	o.End("borders")

	// 模型没有"样式基准"的概念，但 xfId 是必填属性，给一条空基准最省。
	o.Start("cellStyleXfs", xmlAttr{Name: "count", Value: "1"})
	o.Empty("xf",
		xmlAttr{Name: "numFmtId", Value: "0"},
		xmlAttr{Name: "fontId", Value: "0"},
		xmlAttr{Name: "fillId", Value: "0"},
		xmlAttr{Name: "borderId", Value: "0"})
	o.End("cellStyleXfs")

	o.Start("cellXfs", xmlAttr{Name: "count", Value: strconv.Itoa(len(t.XFs))})
	for i, st := range t.XFs {
		writeXF(o, st, xfFmtIDs[i])
	}
	o.End("cellXfs")

	if n := len(e.dxf.ids); n > 0 {
		o.Start("dxfs", xmlAttr{Name: "count", Value: strconv.Itoa(n)})
		for _, id := range e.dxf.ids {
			st, ok := t.Style(id)
			if !ok {
				st = model.Style{}
			}
			e.writeDXF(o, st)
		}
		o.End("dxfs")
	}

	o.End("styleSheet")
	return o.Bytes()
}

// numberFormats 算出每个 XF 最终写入的 numFmtId，以及需要声明的自定义格式。
//
// 两条规则：内置区已有的代码不再声明（免得占掉一个自定义槽位却没人用）；
// 原文件带来的编号一律保留，避免同一个格式在两次往返之间漂移。
func numberFormats(t *model.StyleTable) ([]model.NumberFormat, []uint32) {
	declared := make(map[string]uint32, len(t.NumFmts))
	claimed := make(map[uint32]bool, len(t.NumFmts))
	next := uint32(model.NumFmtCustomFrom)
	for _, nf := range t.NumFmts {
		if nf.Code == "" || nf.ID < model.NumFmtCustomFrom || nf.ID == 0 {
			continue
		}
		if _, ok := declared[nf.Code]; ok {
			continue
		}
		declared[nf.Code] = nf.ID
		claimed[nf.ID] = true
		if nf.ID >= next {
			next = nf.ID + 1
		}
	}

	ids := make([]uint32, len(t.XFs))
	for i, st := range t.XFs {
		ids[i] = st.NumFmtID
		if st.NumFmt == "" {
			continue
		}
		// 代码与 ID 指向的内置格式一致：无需声明。
		if code, ok := model.BuiltinNumFmt(st.NumFmtID); ok && code == st.NumFmt {
			continue
		}
		// 代码本身就是某个内置格式：改用它，别浪费自定义槽位。
		if id, ok := model.BuiltinIDForCode(st.NumFmt); ok {
			ids[i] = id
			continue
		}
		if id, ok := declared[st.NumFmt]; ok {
			ids[i] = id
			continue
		}
		for claimed[next] {
			next++
		}
		declared[st.NumFmt] = next
		claimed[next] = true
		ids[i] = next
		next++
	}

	out := make([]model.NumberFormat, 0, len(declared))
	for code, id := range declared {
		out = append(out, model.NumberFormat{ID: id, Code: code})
	}
	sort.Slice(out, func(i, j int) bool { return out[i].ID < out[j].ID })
	return out, ids
}

func writeFont(o *xmlOut, f model.Font) {
	// CT_Font 是 sequence，顺序：b, i, strike, condense, extend, outline,
	// shadow, u, vertAlign, sz, color, name, family, charset, scheme。
	o.Start("font")
	if f.Bold {
		o.Empty("b")
	}
	if f.Italic {
		o.Empty("i")
	}
	if f.Strike {
		o.Empty("strike")
	}
	if name, ok := underlineNames[f.Underline]; ok {
		o.Empty("u", xmlAttr{Name: "val", Value: name})
	}
	if va, ok := vertAlignNames[f.VerticalAlign]; ok {
		o.Empty("vertAlign", xmlAttr{Name: "val", Value: va})
	}
	if f.Size != 0 {
		o.Empty("sz", xmlAttr{Name: "val", Value: fmtFloat(f.Size)})
	}
	if f.Color.IsSet() {
		writeColorElem(o, "color", f.Color)
	}
	if f.Name != "" {
		o.Empty("name", xmlAttr{Name: "val", Value: f.Name})
	}
	if f.Family != 0 {
		o.Empty("family", xmlAttr{Name: "val", Value: strconv.Itoa(int(f.Family))})
	}
	if f.Charset != 0 {
		o.Empty("charset", xmlAttr{Name: "val", Value: strconv.Itoa(int(f.Charset))})
	}
	o.End("font")
}

func writeFill(o *xmlOut, f model.Fill) {
	pattern, ok := patternNames[f.Pattern]
	if !ok {
		pattern = "none"
	}
	a := &attrList{}
	a.addText("patternType", pattern)
	if f.Foreground.IsSet() || f.Background.IsSet() {
		o.Start("patternFill", a.list()...)
		if f.Foreground.IsSet() {
			writeColorElem(o, "fgColor", f.Foreground)
		}
		if f.Background.IsSet() {
			writeColorElem(o, "bgColor", f.Background)
		}
		o.End("patternFill")
		return
	}
	o.Empty("patternFill", a.list()...)
}

// writeColorElem 写 <xxxColor .../>。四种表达方式按 ARGB > indexed > theme > auto 择一，
// 与读侧 model.Color 的优先级说明一致；同时写多种会让 Excel 自行挑选，往返就不稳了。
func writeColorElem(o *xmlOut, name string, c model.Color) {
	a := &attrList{}
	switch {
	case c.ARGB != 0:
		a.add("rgb", fmtARGB(c.ARGB))
	case c.Indexed >= 0:
		// 0 是合法调色板索引，不能走"零值就省略"的 addInt。
		a.add("indexed", strconv.Itoa(int(c.Indexed)))
	case c.Theme >= 0:
		a.add("theme", strconv.Itoa(int(c.Theme)))
	default:
		a.add("auto", "1")
	}
	a.addFloat("tint", c.Tint)
	o.Empty(name, a.list()...)
}

func writeBorder(o *xmlOut, b model.Border) {
	a := &attrList{}
	a.addBool("diagonalUp", b.DiagonalUp)
	a.addBool("diagonalDown", b.DiagonalDown)
	o.Start("border", a.list()...)
	// CT Border 的四条边必须按 left/right/top/bottom/diagonal 顺序，
	// 且 CT 允许空元素，所以没设线型也要写出来占位（Excel 就是这么写的）。
	writeBorderLine(o, "left", b.Left)
	writeBorderLine(o, "right", b.Right)
	writeBorderLine(o, "top", b.Top)
	writeBorderLine(o, "bottom", b.Bottom)
	writeBorderLine(o, "diagonal", b.Diagonal)
	o.End("border")
}

func writeBorderLine(o *xmlOut, name string, l model.BorderLine) {
	style, ok := borderNames[l.Style]
	if !ok || style == "" {
		o.Empty(name)
		return
	}
	o.Start(name, xmlAttr{Name: "style", Value: style})
	if l.Color.IsSet() {
		writeColorElem(o, "color", l.Color)
	}
	o.End(name)
}

func writeXF(o *xmlOut, st model.Style, numFmtID uint32) {
	a := &attrList{}
	a.addUint("numFmtId", numFmtID)
	a.addUint("fontId", st.FontID)
	a.addUint("fillId", st.FillID)
	a.addUint("borderId", st.BorderID)
	a.add("xfId", "0")
	// apply* 只是 Excel 的重算提示，但部分产出器会忽略没置位的分项，
	// 因此按"引用了非零分项就置位"补齐，与 Excel 的写法一致。
	a.addBoolIf(numFmtID != 0, "applyNumberFormat")
	a.addBoolIf(st.FontID != 0, "applyFont")
	a.addBoolIf(st.FillID != 0, "applyFill")
	a.addBoolIf(st.BorderID != 0, "applyBorder")
	a.addBoolIf(st.Alignment != (model.Alignment{}), "applyAlignment")
	a.addBoolIf(st.HasProtection, "applyProtection")
	a.addBool("quotePrefix", st.QuotePrefix)

	hasBody := st.Alignment != (model.Alignment{}) || st.HasProtection
	if !hasBody {
		o.Empty("xf", a.list()...)
		return
	}
	o.Start("xf", a.list()...)
	// CT_Xf 的 sequence 是 alignment 在前、protection 在后。
	writeAlignment(o, st.Alignment)
	if st.HasProtection {
		writeProtection(o, st.Protection)
	}
	o.End("xf")
}

func writeAlignment(o *xmlOut, al model.Alignment) {
	a := &attrList{}
	if name, ok := hAlignNames[al.Horizontal]; ok && al.Horizontal != model.HAlignGeneral {
		a.addText("horizontal", name)
	}
	// VAlignUnset 必须整个省略：写了 vertical="top" 就把底对齐的格子挪到了顶上。
	if name, ok := vAlignNames[al.Vertical]; ok && al.Vertical != model.VAlignUnset {
		a.addText("vertical", name)
	}
	a.addInt("indent", int(al.Indent))
	a.addBool("shrinkToFit", al.ShrinkToFit)
	a.addBool("wrapText", al.WrapText)
	a.addInt("readingOrder", int(al.ReadingOrder))
	switch al.TextRotation {
	case 0:
	case 255:
		// 255 不是角度而是竖排关键字，读侧也按这个值往返。
		a.add("textRotation", "vertical")
	default:
		a.addInt("textRotation", int(al.TextRotation))
	}
	a.addBool("justifyLastLine", al.JustifyLastLine)
	o.Empty("alignment", a.list()...)
}

func writeProtection(o *xmlOut, p model.CellProtection) {
	a := &attrList{}
	// locked 的 schema 默认值是 1，但元素在场就意味着用户显式设置过，
	// 因此两位都按实际值写：省略 locked 会把解锁的格子重新锁上。
	a.add("locked", onOff(p.Locked))
	a.add("hidden", onOff(p.Hidden))
	o.Empty("protection", a.list()...)
}

// writeDXF 写一条条件格式差量样式。dxf 不引用 fonts/fills/borders 数组，
// 而是自带一份同名结构：这里省略的子项表示"不改动"，而不是"改成默认"。
// 唯一的差别是 fill —— 差量样式带的是完整的 CT_Fill，因此图案要包一层，
// 直接吐 <patternFill> 会让 Excel 判为部件结构非法。
func (e *Encoder) writeDXF(o *xmlOut, st model.Style) {
	o.Start("dxf")
	if st.FontID != 0 {
		if f, ok := e.table.Font(st.FontID); ok && f != (model.Font{}) {
			writeFont(o, f)
		}
	}
	if st.FillID != 0 {
		if f, ok := e.table.Fill(st.FillID); ok {
			o.Start("fill")
			writeFill(o, f)
			o.End("fill")
		}
	}
	if st.BorderID != 0 {
		if b, ok := e.table.Border(st.BorderID); ok {
			writeBorder(o, b)
		}
	}
	if st.Alignment != (model.Alignment{}) {
		writeAlignment(o, st.Alignment)
	}
	if st.HasProtection {
		writeProtection(o, st.Protection)
	}
	o.End("dxf")
}

// 常量到 OOXML 字面量的反向表。正向表在 styles.go 里，两处必须同步。
var (
	patternNames = invert(patternTypes)
	borderNames  = invert(borderStyles)
	hAlignNames  = invert(hAligns)
	vAlignNames  = invert(vAligns)
)

var underlineNames = map[uint8]string{
	model.UnderlineSingle:           "single",
	model.UnderlineDouble:           "double",
	model.UnderlineSingleAccounting: "singleAccounting",
	model.UnderlineDoubleAccounting: "doubleAccounting",
}

var vertAlignNames = map[uint8]string{
	1: "superscript",
	2: "subscript",
}

// invert 反转"字面量 -> 常量"的映射。
// 同一常量对应多个字面量时保留字典序第一个，保证输出可预测。
func invert(m map[string]uint8) map[uint8]string {
	out := make(map[uint8]string, len(m))
	names := make([]string, 0, len(m))
	for name := range m {
		names = append(names, name)
	}
	sort.Strings(names)
	for _, name := range names {
		if _, taken := out[m[name]]; !taken {
			out[m[name]] = name
		}
	}
	return out
}
