package biff

// 本文件固化 2026-12 支付宝账单实测暴露的 BIFF8 缺陷回归。
// 记录字节全部按 MS-XLS 权威布局手写（不复用任何与解析器同源的夹具），
// 专门盯防"夹具与解析器同时错却互相通过"的老病灶。

import (
	"encoding/binary"
	"math"
	"strings"
	"testing"

	"github.com/ZY2012303834/excel/model"
)

// rec 拼一条 BIFF8 记录：typ(u16) + len(u16) + body。
func rec(typ uint16, body []byte) []byte {
	h := []byte{byte(typ), byte(typ >> 8), byte(len(body)), byte(len(body) >> 8)}
	return append(h, body...)
}

func le16(v uint16) []byte { return []byte{byte(v), byte(v >> 8)} }
func le32(v uint32) []byte {
	return []byte{byte(v), byte(v >> 8), byte(v >> 16), byte(v >> 24)}
}
func leF64(v float64) []byte {
	bits := math.Float64bits(v)
	out := make([]byte, 8)
	for i := range out {
		out[i] = byte(bits >> (8 * i))
	}
	return out
}

// utf16LEBytes 手写 UTF-16LE（有意不调用 decodeUTF16LE 的逆向 helper，保持基线独立）。
func utf16LEBytes(s string) []byte {
	var out []byte
	for _, r := range []rune(s) {
		out = append(out, byte(r), byte(r>>8))
	}
	return out
}

// sstRecord 构造 SST：total/unique 计数 + 若干 (cch u16, grbit u8, 字符字节) 项。
func sstRecord(entries ...[]byte) []byte {
	body := append(le32(uint32(len(entries))), le32(uint32(len(entries)))...)
	for _, e := range entries {
		body = append(body, e...)
	}
	return rec(rtSST, body)
}

// sstEntry 一条共享串：文本按 UTF-16 编码（grbit=1）。
func sstEntry(text string) []byte {
	buf := append(le16(uint16(len([]rune(text)))), 0x01)
	return append(buf, utf16LEBytes(text)...)
}

// cellBody 单元格记录公共头：rw(u16) col(u16) ixfe(u16) + 载荷。
func cellBody(row, col, ixfe uint16, payload []byte) []byte {
	b := append(le16(row), le16(col)...)
	b = append(b, le16(ixfe)...)
	return append(b, payload...)
}

// biffSpec 描述一份手写工作流：表名（原始记录体字节）+ 每张表的记录。
type biffSpec struct {
	sheetBodies [][]byte // BoundSheet8 记录体（lbPlyPos 4 字节占位，由 build 回填）
	sheetRecs   [][]byte // 与 sheetBodies 一一对应的表流记录拼接
	globals     []byte   // BOF 之后、BoundSheet 之前的全局记录
}

// build 组装 Workbook 流并回填 lbPlyPos。占位位置固定在每条 BoundSheet8 记录体前 4 字节。
func (sp *biffSpec) build() []byte {
	var g []byte
	g = append(g, rec(rtBOF, le32(0x0600))...)
	g = append(g, sp.globals...)

	type patch struct{ at int }
	var patches []patch
	for _, bs := range sp.sheetBodies {
		patches = append(patches, patch{len(g) + recHeaderSize}) // 载荷起点 = 头后
		g = append(g, rec(rtBoundSheet, bs)...)
	}
	g = append(g, rec(rtEOF, nil)...)

	stream := append([]byte{}, g...)
	for i, recs := range sp.sheetRecs {
		at := patches[i].at
		// 仅回填占位（0）；手写非零偏移的用例（坏偏移告警）保持原值。
		if binary.LittleEndian.Uint32(stream[at:]) == 0 {
			binary.LittleEndian.PutUint32(stream[at:], uint32(len(stream)))
		}
		stream = append(stream, recs...)
	}
	return stream
}

// boundSheetBody 按权威布局拼一条 BoundSheet8：lbPlyPos(4) + hsState(2) + cch(1) + grbit(1) + 名称。
func boundSheetBody(name string, hidden uint16, forceCompressed bool) []byte {
	r := []rune(name)
	b := le32(0) // 占位，build 回填
	b = append(b, le16(hidden)...)
	if forceCompressed || allASCII(name) {
		b = append(b, byte(len(r)), 0x00)
		return append(b, []byte(name)...)
	}
	b = append(b, byte(len(r)), 0x01)
	return append(b, utf16LEBytes(name)...)
}

func allASCII(s string) bool {
	for i := 0; i < len(s); i++ {
		if s[i] >= 0x80 {
			return false
		}
	}
	return true
}

func xfRecord(ifmt uint16) []byte {
	return rec(rtXF, append(le16(0), le16(ifmt)...))
}

func labelsst(row, col, ixfe uint16, isst uint32) []byte {
	return rec(rtLabelSST, cellBody(row, col, ixfe, le32(isst)))
}

func number(row, col, ixfe uint16, v float64) []byte {
	return rec(rtNumber, cellBody(row, col, ixfe, leF64(v)))
}

func sheetOf(recs ...[]byte) []byte {
	var out []byte
	out = append(out, rec(rtBOF, le32(0x0010))...)
	for _, r := range recs {
		out = append(out, r...)
	}
	return append(out, rec(rtEOF, nil)...)
}

func warnContains(wb *model.Workbook, sub string) bool {
	for _, w := range wb.Warnings {
		if strings.Contains(w, sub) {
			return true
		}
	}
	return false
}

// TestBoundSheet8NameLayout 盯防硬伤①：名称记录体与支付宝样本逐字节一致——
// 8b0c0600 | 0000 | 07 | 01 | 2f65 d84e 9d5b 268d 5553 0e66 c67e。
// 旧实现读 cch@d[4]（恒 0）导致真实文件 Sheet 名全丢、回退 SheetN。
func TestBoundSheet8NameLayout(t *testing.T) {
	// d[4:6]=hsState(可见=0)，d[6]=cch=7，d[7]=grbit=1(UTF-16)，d[8:] 起名称。
	sp := &biffSpec{
		globals:     sstRecord(sstEntry("ok")),
		sheetBodies: [][]byte{boundSheetBody("支付宝账单明细", 0, false), boundSheetBody("Summary", 0, true)},
		sheetRecs: [][]byte{
			sheetOf(labelsst(0, 0, 0, 0)),
			sheetOf(),
		},
	}
	wb, err := Decode(sp.build())
	if err != nil {
		t.Fatalf("Decode: %v", err)
	}
	if len(wb.Sheets) != 2 {
		t.Fatalf("sheets = %d, want 2", len(wb.Sheets))
	}
	if wb.Sheets[0].Name != "支付宝账单明细" {
		t.Errorf("sheet0 name = %q, want 支付宝账单明细", wb.Sheets[0].Name)
	}
	if wb.Sheets[1].Name != "Summary" { // 纯 ASCII 走压缩单字节分支
		t.Errorf("sheet1 name = %q, want Summary", wb.Sheets[1].Name)
	}
	if got := wb.Sheets[0].Value(0, 0).String(); got != "ok" {
		t.Errorf("cell(0,0) = %q, want ok", got)
	}
}

// TestDate1904MustReadValue 盯防硬伤②：xlwt 总是写 DATE1904 且值=0，
// 只看记录存在会让全部日期列偏移 1462 天。
func TestDate1904MustReadValue(t *testing.T) {
	build := func(flag uint16) *model.Workbook {
		sp := &biffSpec{
			globals: append(
				rec(rtDate1904, le16(flag)),
				sstRecord(sstEntry("x"))...,
			),
			sheetBodies: [][]byte{boundSheetBody("S", 0, true)},
			sheetRecs:   [][]byte{sheetOf()},
		}
		wb, err := Decode(sp.build())
		if err != nil {
			t.Fatalf("Decode(flag=%d): %v", flag, err)
		}
		return wb
	}
	if wb := build(0); wb.DateSystem != model.Date1900 {
		t.Errorf("DATE1904 value=0 must stay 1900, got %v", wb.DateSystem)
	}
	if wb := build(1); wb.DateSystem != model.Date1904 {
		t.Errorf("DATE1904 value=1 must switch to 1904, got %v", wb.DateSystem)
	}
}

// TestLabelsstOutOfRangeWarns：越界索引丢格必须可观察（汇总 warning），不得静默。
func TestLabelsstOutOfRangeWarns(t *testing.T) {
	sp := &biffSpec{
		globals:     sstRecord(sstEntry("only")),
		sheetBodies: [][]byte{boundSheetBody("S", 0, true)},
		sheetRecs: [][]byte{sheetOf(
			labelsst(0, 0, 0, 0),    // 合法
			labelsst(1, 0, 0, 999),  // 越界
			labelsst(2, 0, 0, 1000), // 越界
		)},
	}
	wb, err := Decode(sp.build())
	if err != nil {
		t.Fatalf("Decode: %v", err)
	}
	if !warnContains(wb, "missing shared string") {
		t.Errorf("expected lost-SST warning, got %v", wb.Warnings)
	}
	counted := false
	for _, w := range wb.Warnings {
		if strings.Contains(w, "missing shared string") && strings.Contains(w, "2") {
			counted = true
		}
	}
	if !counted {
		t.Errorf("warning should count 2 lost cells, got %v", wb.Warnings)
	}
	if wb.Sheets[0].Cell(1, 0) != nil {
		t.Error("lost cell should not be materialized")
	}
}

// TestInvalidBoundSheetOffset：坏偏移不得取模回卷到随机位置，应告警并跳过内容。
func TestInvalidBoundSheetOffset(t *testing.T) {
	bad := append(le32(0x0FFFFFF0), le16(0)...)
	bad = append(bad, 4, 0x00)
	bad = append(bad, []byte("Fake")...)

	sp := &biffSpec{
		globals:     sstRecord(sstEntry("x")),
		sheetBodies: [][]byte{bad},
		sheetRecs:   [][]byte{sheetOf(labelsst(0, 0, 0, 0))}, // 不会被读到
	}
	wb, err := Decode(sp.build())
	if err != nil {
		t.Fatalf("Decode: %v", err)
	}
	if !warnContains(wb, "invalid stream offset") {
		t.Errorf("expected invalid-offset warning, got %v", wb.Warnings)
	}
	if len(wb.Sheets) != 1 || wb.Sheets[0].CellCount() != 0 {
		t.Errorf("bad sheet must be skipped empty, sheets=%d cells=%d", len(wb.Sheets), wb.Sheets[0].CellCount())
	}
}

// TestReadUnicodeHighOddTailNoHang 盯防活锁：UTF-16 项段尾剩 1 个零头字节时，
// 旧实现 n=0 不进反退死循环。修复后丢弃零头、正常返回。
func TestReadUnicodeHighOddTailNoHang(t *testing.T) {
	entry := append(le16(2), 0x01)   // cch=2, grbit=high
	entry = append(entry, 'A', 0x00) // 第 1 个字符
	entry = append(entry, 0x41)      // 零头半字符：凑不成 UTF-16
	sp := &biffSpec{
		globals:     sstRecord(entry),
		sheetBodies: [][]byte{boundSheetBody("S", 0, true)},
		sheetRecs:   [][]byte{sheetOf(labelsst(0, 0, 0, 0))},
	}
	wb, err := Decode(sp.build())
	if err != nil {
		t.Fatalf("Decode: %v", err)
	}
	if got := wb.Sheets[0].Value(0, 0).String(); got != "A" {
		t.Errorf("text = %q, want \"A\"（零头应被丢弃而不是挂死）", got)
	}
}

// TestDateCellViaXFIfmt 端到端底线：XF ifmt=14 的 NUMBER 单元格应识别为日期，
// 且落在正确年份（1899-12-30 基准，非 1462 天前的错位）。
func TestDateCellViaXFIfmt(t *testing.T) {
	sp := &biffSpec{
		globals: append(
			xfRecord(0),     // ixfe0：General
			xfRecord(14)..., // ixfe1：日期内置格式
		),
		sheetBodies: [][]byte{boundSheetBody("S", 0, true)},
		sheetRecs:   [][]byte{sheetOf(number(0, 0, 1, 45956))},
	}
	wb, err := Decode(sp.build())
	if err != nil {
		t.Fatalf("Decode: %v", err)
	}
	c := wb.Sheets[0].Cell(0, 0)
	if c == nil || !c.IsDate(wb) {
		t.Fatalf("cell should be date: %+v", c)
	}
	tm, ok := c.Time(wb)
	if !ok || tm.Year() != 2025 {
		t.Errorf("date = %v ok=%v, want 2025", tm, ok)
	}
}
