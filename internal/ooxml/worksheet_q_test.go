// 本文件锁死 worksheet 切到 quickxml 后的读取语义：值/类型/样式/坐标、
// 空行锚定、富文本、公式 shared 主从、dimension 预分配、越界与截断错误，
// 以及对齐立项前三处旧病灶的口径。用 in-package 测试直接构造 StringTable /
// Styles（恒等 styleID），避开整簿往返。
package ooxml

import (
	"strings"
	"testing"

	excelerr "github.com/ZY2012303834/excel/errors"
	"github.com/ZY2012303834/excel/model"
)

func qOpt() *SheetOptions {
	return &SheetOptions{
		Name:    "Sheet1",
		Index:   0,
		Strings: &StringTable{items: []string{"零", "一", "二"}},
		Styles:  &Styles{xfIDs: []uint32{0, 1, 2}, Table: model.NewStyleTable()},
		Notes:   &Notes{},
	}
}

func parseQ(t *testing.T, xmlStr string, opt *SheetOptions) *SheetResult {
	t.Helper()
	if opt == nil {
		opt = qOpt()
	}
	res, err := ParseWorksheet(strings.NewReader(xmlStr), opt)
	if err != nil {
		t.Fatalf("ParseWorksheet: %v", err)
	}
	return res
}

func notesText(n *Notes) string { return strings.Join(n.All(), " | ") }

// mustCell 取格，不存在即失败（避免后续断言解引用 nil）。
func mustCell(t *testing.T, sh *model.Sheet, row, col int) *model.Cell {
	t.Helper()
	c := sh.Cell(row, col)
	if c == nil {
		t.Fatalf("cell (%d,%d) missing", row, col)
	}
	return c
}

// TestParseWorksheetValues 覆盖各类值、样式、坐标与公式的主干读取。
func TestParseWorksheetValues(t *testing.T) {
	const doc = `<worksheet>` +
		`<dimension ref="A1:F5"/>` +
		`<sheetData>` +
		`<row r="1">` +
		`<c r="A1" s="2"><v>3.5</v></c>` +
		`<c r="B1" t="s"><v>1</v></c>` +
		`<c r="C1" t="b"><v>1</v></c>` +
		`<c r="D1" t="e"><v>#DIV/0!</v></c>` +
		`<c r="E1" t="inlineStr"><is><t>inline &amp; text</t></is></c>` +
		`<c r="F1" t="str"><f>A1&amp;""</f><v>concat</v></c>` +
		`</row>` +
		`<row r="2"><c r="A2"><v>42</v></c></row>` +
		`<row r="3"><c r="A3" t="d"><v>2020-01-02T03:04:05Z</v></c></row>` +
		`<row r="4">` +
		`<c r="A4"><f t="shared" ref="A4:A6" si="0">SUM(B4:B6)</f><v>6</v></c>` +
		`<c r="B4"><f t="shared" si="0"/><v>1</v></c>` +
		`</row>` +
		`<row r="5"><c r="A5"><v/></c></row>` +
		`</sheetData>` +
		`</worksheet>`

	opt := qOpt()
	res := parseQ(t, doc, opt)
	sh := res.Sheet

	if !sh.HasDimensions {
		t.Fatal("dimension not recorded")
	}
	if sh.Dimensions.To.Row != 4 || sh.Dimensions.To.Col != 5 {
		t.Fatalf("dimension end = %+v, want row 4 col 5", sh.Dimensions.To)
	}

	// A1: 数字 + 样式恒等映射 s=2 -> styleID 2，且保留原文 Text。
	a1 := sh.Cell(0, 0)
	if a1 == nil || a1.Kind != model.CellNumber || a1.Value.Number != 3.5 {
		t.Fatalf("A1 = %+v", a1)
	}
	if a1.StyleID != 2 {
		t.Fatalf("A1 StyleID = %d, want 2", a1.StyleID)
	}
	if a1.Value.Text != "3.5" {
		t.Fatalf("A1 Text = %q, want 3.5 preserved", a1.Value.Text)
	}

	// B1: 共享字符串索引 1 -> "一"。
	if b1 := mustCell(t, sh, 0, 1); b1.Kind != model.CellString || b1.Value.Text != "一" {
		t.Fatalf("B1 = %+v", b1)
	}

	// C1: 布尔 true。
	if c1 := mustCell(t, sh, 0, 2); c1.Kind != model.CellBoolean || !c1.Value.Boolean {
		t.Fatalf("C1 = %+v", c1)
	}

	// D1: 错误值，Text 保留原样写法。
	if d1 := mustCell(t, sh, 0, 3); d1.Kind != model.CellError || d1.Value.Text != "#DIV/0!" {
		t.Fatalf("D1 = %+v", d1)
	}

	// E1: 内联字符串，实体已解码。
	if e1 := mustCell(t, sh, 0, 4); e1.Kind != model.CellString || e1.Value.Text != "inline & text" {
		t.Fatalf("E1 = %+v", e1)
	}

	// F1: t="str" 公式字符串结果。
	f1 := mustCell(t, sh, 0, 5)
	if f1 == nil || f1.Kind != model.CellString || f1.Value.Text != "concat" {
		t.Fatalf("F1 = %+v", sh.Cell(0, 5))
	}
	if f1.Formula == nil || f1.Formula.Kind != model.FormulaNormal {
		t.Fatalf("F1 formula = %+v", f1.Formula)
	}

	// A2: 无 t 属性，缺省数字。
	if a2 := sh.Cell(1, 0); a2 == nil || a2.Kind != model.CellNumber || a2.Value.Number != 42 {
		t.Fatalf("A2 = %+v", sh.Cell(1, 0))
	}

	// A3: t="d" 存成序列号，Text 保留原始 ISO 串。
	a3 := sh.Cell(2, 0)
	if a3 == nil || a3.Kind != model.CellNumber || a3.Value.Text != "2020-01-02T03:04:05Z" || a3.Value.Number == 0 {
		t.Fatalf("A3 = %+v", a3)
	}

	// A4: 共享公式主格。
	a4 := sh.Cell(3, 0)
	if a4 == nil || a4.Formula == nil || a4.Formula.Kind != model.FormulaSharedMaster {
		t.Fatalf("A4 formula = %+v", a4.Formula)
	}
	if a4.Formula.SharedID != 0 || a4.Formula.Ref != "A4:A6" || a4.Formula.Expression != "SUM(B4:B6)" {
		t.Fatalf("A4 formula fields = %+v", a4.Formula)
	}
	if !a4.Formula.HasCache || a4.Value.Number != 6 {
		t.Fatalf("A4 cache = %+v value = %+v", a4.Formula.HasCache, a4.Value)
	}

	// B4: 共享公式从属格，只保留缓存值。
	b4 := sh.Cell(3, 1)
	if b4 == nil || b4.Formula == nil || b4.Formula.Kind != model.FormulaSharedSlave {
		t.Fatalf("B4 formula = %+v", b4.Formula)
	}
	if b4.Formula.SharedID != 0 || b4.Value.Number != 1 {
		t.Fatalf("B4 formula/value = %+v / %+v", b4.Formula, b4.Value)
	}
	if !strings.Contains(notesText(opt.Notes), "shared formula slave") {
		t.Fatalf("missing slave note: %s", notesText(opt.Notes))
	}

	// A5: 空 <v/> 数字格 → 空白且无格式 → 不登记。
	if a5 := sh.Cell(4, 0); a5 != nil {
		t.Fatalf("A5 should be dropped (empty default cell), got %+v", a5)
	}
}

// TestParseWorksheetEmptyRowAnchored 锁死空行不跳：仅带 customHeight 的行
// 无单元格也必须登记，且行号以 r 属性为准（Row.Index）。
func TestParseWorksheetEmptyRowAnchored(t *testing.T) {
	const doc = `<worksheet><sheetData>` +
		`<row r="1"><c r="A1"><v>1</v></c></row>` +
		`<row r="5" ht="30" customHeight="1"/>` +
		`<row r="9" hidden="1"/>` +
		`</sheetData></worksheet>`
	sh := parseQ(t, doc, nil).Sheet

	r5, ok := sh.Rows.Row(4)
	if !ok || r5 == nil {
		t.Fatal("empty row 5 (customHeight) was skipped")
	}
	if r5.Index != 4 {
		t.Fatalf("row5.Index = %d, want 4 (r attr anchors it)", r5.Index)
	}
	if !r5.CustomHeight || r5.Height != 30 {
		t.Fatalf("row5 height attrs lost: %+v", r5)
	}
	r9, ok := sh.Rows.Row(8)
	if !ok || r9 == nil || !r9.Hidden {
		t.Fatalf("empty row 9 (hidden) not registered: %v %+v", ok, r9)
	}
	// 第 6 行既无格又无属性 → 不落库。
	if _, ok := sh.Rows.Row(5); ok {
		t.Fatal("truly empty row 6 should not be registered")
	}
}

// TestParseWorksheetLegacyPitfalls 对齐立项前三处旧病灶。
func TestParseWorksheetLegacyPitfalls(t *testing.T) {
	// (1) t="s" 索引越界：回落成原文本 + 警告。
	opt := qOpt()
	doc := `<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>99</v></c></row></sheetData></worksheet>`
	sh := parseQ(t, doc, opt).Sheet
	a1 := sh.Cell(0, 0)
	if a1 == nil || a1.Kind != model.CellString || a1.Value.Text != "99" {
		t.Fatalf("out-of-range shared index should fall back to raw text, got %+v", a1)
	}
	if !strings.Contains(notesText(opt.Notes), "out of range") {
		t.Fatalf("missing out-of-range note: %s", notesText(opt.Notes))
	}

	// (2) t="n" 装文本：按文本保留而非报错。
	opt2 := qOpt()
	doc2 := `<worksheet><sheetData><row r="1"><c r="A1" t="n"><v>hello</v></c></row></sheetData></worksheet>`
	sh2 := parseQ(t, doc2, opt2).Sheet
	if c := sh2.Cell(0, 0); c == nil || c.Kind != model.CellString || c.Value.Text != "hello" {
		t.Fatalf("non-numeric t=n should keep text, got %+v", sh2.Cell(0, 0))
	}
	if !strings.Contains(notesText(opt2.Notes), "non-numeric text") {
		t.Fatalf("missing non-numeric note: %s", notesText(opt2.Notes))
	}

	// (3) customFormat 缺省时行样式不生效。
	doc3 := `<worksheet><sheetData><row r="1" s="2"><c r="A1"><v>1</v></c></row></sheetData></worksheet>`
	sh3 := parseQ(t, doc3, nil).Sheet
	r1, ok := sh3.Rows.Row(0)
	if !ok || r1.StyleID != 0 {
		t.Fatalf("row style must stay 0 without customFormat, got %+v", r1)
	}

	// 对照：有 customFormat 时行样式生效。
	doc4 := `<worksheet><sheetData><row r="1" s="2" customFormat="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>`
	sh4 := parseQ(t, doc4, nil).Sheet
	if r1, _ := sh4.Rows.Row(0); r1.StyleID != 2 {
		t.Fatalf("row style should apply with customFormat, got %d", r1.StyleID)
	}
}

// TestParseWorksheetStyleOutOfRange 越界样式下标回落默认并告警。
func TestParseWorksheetStyleOutOfRange(t *testing.T) {
	opt := qOpt()
	doc := `<worksheet><sheetData><row r="1"><c r="A1" s="9"><v>1</v></c></row></sheetData></worksheet>`
	sh := parseQ(t, doc, opt).Sheet
	if c := sh.Cell(0, 0); c == nil || c.StyleID != 0 {
		t.Fatalf("unknown style index should fall back to 0, got %+v", sh.Cell(0, 0))
	}
	if !strings.Contains(notesText(opt.Notes), "not defined in styles.xml") {
		t.Fatalf("missing style note: %s", notesText(opt.Notes))
	}
}

// TestParseWorksheetRichInlineMarksRaw 富文本内联字符串须标记保留原字节。
func TestParseWorksheetRichInlineMarksRaw(t *testing.T) {
	doc := `<worksheet><sheetData><row r="1"><c r="A1" t="inlineStr"><is>` +
		`<r><rPr><b/></rPr><t>bold</t></r><r><t>plain</t></r>` +
		`</is></c></row></sheetData></worksheet>`
	res := parseQ(t, doc, nil)
	if !res.NeedsRawPart {
		t.Fatal("rich inline string should set NeedsRawPart")
	}
	if c := res.Sheet.Cell(0, 0); c == nil || c.Value.Text != "boldplain" {
		t.Fatalf("rich inline concat = %+v", res.Sheet.Cell(0, 0))
	}
}

// TestParseWorksheetInvalidRef 非法列引用被跳过但不影响同排其它格。
func TestParseWorksheetInvalidRef(t *testing.T) {
	opt := qOpt()
	doc := `<worksheet><sheetData><row r="1">` +
		`<c r="123"><v>1</v></c>` + // 无列字母
		`<c r="B1"><v>2</v></c>` +
		`</row></sheetData></worksheet>`
	sh := parseQ(t, doc, opt).Sheet
	if sh.Cell(0, 1) == nil || sh.Cell(0, 1).Value.Number != 2 {
		t.Fatalf("valid cell after bad ref lost: %+v", sh.Cell(0, 1))
	}
	if !strings.Contains(notesText(opt.Notes), "invalid reference") {
		t.Fatalf("missing invalid ref note: %s", notesText(opt.Notes))
	}
}

// TestParseWorksheetTruncated 缺 </worksheet> 一律按截断处理。
func TestParseWorksheetTruncated(t *testing.T) {
	doc := `<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c></row>`
	_, err := ParseWorksheet(strings.NewReader(doc), qOpt())
	if err == nil {
		t.Fatal("expected truncated error")
	}
	var e *excelerr.Error
	if !asExcelError(err, &e) || e.Code != excelerr.CodeCorruptedFile {
		t.Fatalf("want corrupted, got %v (%T)", err, err)
	}
}

// TestParseWorksheetMaxCells 超过 MaxCells 返回 TooLarge。
func TestParseWorksheetMaxCells(t *testing.T) {
	opt := qOpt()
	opt.MaxCells = 2
	doc := `<worksheet><sheetData><row r="1">` +
		`<c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c>` +
		`</row></sheetData></worksheet>`
	_, err := ParseWorksheet(strings.NewReader(doc), opt)
	if err == nil {
		t.Fatal("expected TooLarge")
	}
	var e *excelerr.Error
	if !asExcelError(err, &e) || e.Code != excelerr.CodeTooLarge {
		t.Fatalf("want TooLarge, got %v (%T)", err, err)
	}
}

// TestParseWorksheetBadEndTag 结束标签与栈不符判为损坏（严格度对齐现状）。
func TestParseWorksheetBadEndTag(t *testing.T) {
	doc := `<worksheet><sheetData></wrong></sheetData></worksheet>`
	if _, err := ParseWorksheet(strings.NewReader(doc), qOpt()); err == nil {
		t.Fatal("expected mismatched closing tag error")
	}
}

// TestDimensionPreallocCapped 谎报大维度不得把内存行数撑到该高度。
func TestDimensionPreallocCapped(t *testing.T) {
	doc := `<worksheet><dimension ref="A1:AMJ1048576"/><sheetData>` +
		`<row r="1"><c r="A1"><v>1</v></c></row>` +
		`</sheetData></worksheet>`
	sh := parseQ(t, doc, nil).Sheet
	if !sh.HasDimensions {
		t.Fatal("dimension should still be recorded")
	}
	if got := sh.Rows.RowCount(); got > 8 {
		t.Fatalf("RowCount = %d, lying dimension inflated stored rows", got)
	}
}

// TestParseCellRefQ 直接验证热路径手解器与 model.ParseCellRef 一致。
func TestParseCellRefQ(t *testing.T) {
	good := []struct {
		ref      string
		row, col int
	}{
		{"A1", 0, 0}, {"B123", 122, 1}, {"Z1", 0, 25}, {"AA1", 0, 26},
		{"AZ1048576", 1048575, 51}, {"$B$2", 1, 1}, {"b2", 1, 1}, {"$AB$12", 11, 27},
	}
	for _, g := range good {
		r, c, ok := parseCellRefQ([]byte(g.ref))
		if !ok || r != g.row || c != g.col {
			t.Errorf("parseCellRefQ(%q) = (%d,%d,%v), want (%d,%d,true)", g.ref, r, c, ok, g.row, g.col)
		}
		// 与 stdlib 版交叉核对。
		pos, err := model.ParseCellRef(g.ref)
		if err != nil || pos.Row != g.row || pos.Col != g.col {
			t.Errorf("model.ParseCellRef(%q) mismatch: %+v err=%v", g.ref, pos, err)
		}
	}
	bad := []string{"", "   ", "123", "A", "$", "ABC", "A0", "A-1", "1A", strings.Repeat("Z", 5) + "1"}
	for _, b := range bad {
		if _, _, ok := parseCellRefQ([]byte(b)); ok {
			t.Errorf("parseCellRefQ(%q) should be rejected", b)
		}
	}
}

// TestCellTypeFromAttr 验证 t 属性首字节分派。
func TestCellTypeFromAttr(t *testing.T) {
	cases := map[string]uint8{
		"": cellNumber, "n": cellNumber, "s": cellSharedStr, "b": cellBool,
		"e": cellError, "d": cellDate, "str": cellStr, "inlineStr": cellInlineStr,
		"x": cellNumber, "st": cellNumber, "string": cellNumber,
	}
	for in, want := range cases {
		if got := cellTypeFromAttr([]byte(in)); got != want {
			t.Errorf("cellTypeFromAttr(%q) = %d, want %d", in, got, want)
		}
	}
	// nil（属性缺失）必须按数字。
	if got := cellTypeFromAttr(nil); got != cellNumber {
		t.Errorf("cellTypeFromAttr(nil) = %d, want %d", got, cellNumber)
	}
}

func asExcelError(err error, target **excelerr.Error) bool {
	e, ok := err.(*excelerr.Error)
	if ok {
		*target = e
	}
	return ok
}
