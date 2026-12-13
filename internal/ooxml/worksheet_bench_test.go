// 性能留档：在合成 worksheet 上基准 quickxml 读路径。立项目标是把
// 100 万行×6 列的打开时间从 9.6s 压到 ≤3s 档，这里用可复现的合成语料
// 记录 ns/op 与 B/op 基线，后续回归一眼可见。
package ooxml

import (
	"strconv"
	"strings"
	"testing"

	"github.com/ZY2012303834/excel/model"
)

// benchSheet 造 rows 行 × 6 列的 worksheet.xml：首列数字、次列共享字符串、
// 其余数字，贴近账单类表的形态。
func benchSheet(rows int) string {
	var b strings.Builder
	b.WriteString(`<worksheet><sheetData>`)
	for r := 1; r <= rows; r++ {
		b.WriteString(`<row r="`)
		b.WriteString(strconv.Itoa(r))
		b.WriteString(`">`)
		b.WriteString(`<c r="A` + strconv.Itoa(r) + `"><v>` + strconv.Itoa(r*3) + `</v></c>`)
		b.WriteString(`<c r="B` + strconv.Itoa(r) + `" t="s"><v>1</v></c>`)
		for _, col := range []string{"C", "D", "E", "F"} {
			b.WriteString(`<c r="` + col + strconv.Itoa(r) + `"><v>` + strconv.FormatFloat(float64(r)+0.5, 'g', -1, 64) + `</v></c>`)
		}
		b.WriteString(`</row>`)
	}
	b.WriteString(`</sheetData></worksheet>`)
	return b.String()
}

func benchOpt() *SheetOptions {
	return &SheetOptions{
		Name:    "Sheet1",
		Strings: &StringTable{items: []string{"零", "一", "二"}},
		Styles:  &Styles{xfIDs: []uint32{0, 1, 2}, Table: model.NewStyleTable()},
		Notes:   &Notes{},
	}
}

func BenchmarkParseWorksheet100k(b *testing.B) {
	doc := benchSheet(100000)
	b.ReportAllocs()
	b.ResetTimer()
	for i := 0; i < b.N; i++ {
		if _, err := ParseWorksheet(strings.NewReader(doc), benchOpt()); err != nil {
			b.Fatal(err)
		}
	}
}

func BenchmarkParseWorksheet1M(b *testing.B) {
	doc := benchSheet(1000000)
	b.ReportAllocs()
	b.ResetTimer()
	for i := 0; i < b.N; i++ {
		if _, err := ParseWorksheet(strings.NewReader(doc), benchOpt()); err != nil {
			b.Fatal(err)
		}
	}
}
