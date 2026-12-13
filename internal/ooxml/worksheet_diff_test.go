// 外部测试包：要 import 根包写侧造真实 worksheet 语料，而根包间接依赖
// quickxml/ooxml，内部测试包（package ooxml）里写会成 import 环。
package ooxml_test

import (
	"archive/zip"
	"bytes"
	"fmt"
	"io"
	"path/filepath"
	"testing"

	"github.com/ZY2012303834/excel"
	"github.com/ZY2012303834/excel/internal/quickxml"
	"github.com/ZY2012303834/excel/model"
)

// TestDifferentialRealWorksheet 用写侧产出的真实 worksheet.xml 做差分：
// 语料是"对抗性独立来源"（写编码器产物，含命名空间、&#10; 之类实体），
// quickxml 与 encoding/xml 的归一事件序列必须逐 token 一致。
func TestDifferentialRealWorksheet(t *testing.T) {
	wb := model.NewWorkbook()
	sh, err := wb.AddSheet("Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	for r := 0; r < 300; r++ {
		if err := sh.SetNumber(r, 0, float64(r)); err != nil {
			t.Fatal(err)
		}
		if err := sh.SetString(r, 1, "文本 & <x"+fmt.Sprint(r%7)+">\r\n尾"); err != nil {
			t.Fatal(err)
		}
		if err := sh.SetCell(model.NewCell(r, 2, model.BoolVal(r%2 == 0))); err != nil {
			t.Fatal(err)
		}
	}
	raw := marshalSheet1(t, wb)
	if len(raw) < 1000 {
		t.Fatalf("worksheet suspiciously small: %d bytes", len(raw))
	}

	want, err := quickxml.StdEvents(t, raw)
	if err != nil {
		t.Fatalf("stdlib on real worksheet: %v", err)
	}
	for _, size := range []int{128 << 10, 5} {
		got, err := quickxml.Events(t, bytes.NewReader(raw), size)
		if err != nil {
			t.Fatalf("quickxml bufSize %d: %v", size, err)
		}
		if fmt.Sprint(got) != fmt.Sprint(want) {
			t.Fatalf("real worksheet bufSize %d mismatch\n got %q\nwant %q", size, trim(got), trim(want))
		}
	}
}

// marshalSheet1 把 wb 写成 xlsx 并抽回 xl/worksheets/sheet1.xml 的原始字节。
func marshalSheet1(t *testing.T, wb *model.Workbook) []byte {
	t.Helper()
	path := filepath.Join(t.TempDir(), "corpus.xlsx")
	if err := excel.SaveAs(wb, path, excel.FormatXLSX); err != nil {
		t.Fatal(err)
	}
	zr, err := zip.OpenReader(path)
	if err != nil {
		t.Fatal(err)
	}
	defer zr.Close()
	for _, zf := range zr.File {
		if zf.Name != "xl/worksheets/sheet1.xml" {
			continue
		}
		rc, err := zf.Open()
		if err != nil {
			t.Fatal(err)
		}
		raw, err := io.ReadAll(rc)
		rc.Close()
		if err != nil {
			t.Fatal(err)
		}
		return raw
	}
	t.Fatal("worksheet part not found in xlsx")
	return nil
}

func trim(s []string) []string {
	if len(s) > 40 {
		return append(s[:40:40], "...")
	}
	return s
}
