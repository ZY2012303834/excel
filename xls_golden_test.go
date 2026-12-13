package excel

// 真实样本黄金回归。把 2026-12 支付宝账单实测用的 xlwt 样本与 xlrd TSV 基线
// 放进 testdata/ 后即自动激活；缺文件跳过，不阻塞无样本环境（如 CI 冷启动）。
//
// 基线约定：每行 SHEET <TAB> ROW <TAB> COL <TAB> TYPE <TAB> VALUE，
// TYPE ∈ s(文本) n(数值) d(日期) b(布尔) e(错误)；空/BLANK 单元格不导出。
// 文本内换行导出为 \n、\r，反斜杠为 \\。ROW/COL 为 0 基。
//
// 用 xlrd 生成基线（与本项目解码结果互为独立实现，规避"夹具同源"陷阱）：
//
//	import xlrd
//	wb = xlrd.open_workbook("xlwt_sample.xls")
//	E = {0x00: "#NULL!", 0x07: "#DIV/0!", 0x08: "#VALUE!", 0x09: "#REF!",
//	     0x0A: "#NAME?", 0x0B: "#NUM!", 0x0C: "#N/A", 0x0D: "#GET_DATA!"}
//	with open("xlrd_baseline.tsv", "w", encoding="utf-8") as f:
//	    for sh in wb.sheets():
//	        for r in range(sh.nrows):
//	            for c in range(sh.ncols):
//	                cell = sh.cell(r, c)
//	                t = cell.ctype
//	                if t in (0, 6):            # EMPTY / BLANK
//	                    continue
//	                if t == 1:
//	                    typ = "s"
//	                    val = (cell.value.replace("\\", "\\\\").replace("\n", "\\n")
//	                           .replace("\r", "\\r"))
//	                elif t == 2:
//	                    typ, val = "n", repr(cell.value)
//	                elif t == 3:
//	                    typ = "d"
//	                    val = xlrd.xldate.xldate_as_datetime(
//	                        cell.value, wb.datemode).strftime("%Y-%m-%d %H:%M:%S")
//	                elif t == 4:
//	                    typ, val = "b", str(int(cell.value))
//	                elif t == 5:
//	                    typ, val = "e", E.get(cell.value, "#ERROR!")
//	                else:
//	                    continue
//	                f.write(f"{sh.name}\t{r}\t{c}\t{typ}\t{val}\n")

import (
	"bufio"
	"os"
	"path/filepath"
	"strconv"
	"strings"
	"testing"

	"github.com/ZY2012303834/excel/model"
)

const (
	goldenSampleXLS  = "testdata/xlwt_sample.xls"
	goldenBaseline   = "testdata/xlrd_baseline.tsv"
	goldenSampleXLSB = "testdata/xlsb_sample.xlsb"
)

// TestXLWtGoldenRegression 逐格对照 xlrd 基线。历史上这里崩过两次：
// BoundSheet8 偏移错位（Sheet 名全丢）与 DATE1904 只看存在性（日期 +1462 天）。
func TestXLWtGoldenRegression(t *testing.T) {
	if _, err := os.Stat(goldenSampleXLS); err != nil {
		t.Skipf("golden sample %s not placed yet", goldenSampleXLS)
	}
	if _, err := os.Stat(goldenBaseline); err != nil {
		t.Skipf("xlrd baseline %s not placed yet", goldenBaseline)
	}

	wb, err := Open(goldenSampleXLS)
	if err != nil {
		t.Fatalf("open %s: %v", goldenSampleXLS, err)
	}
	defer wb.Close()

	// 硬门槛一：Sheet 名不得回退成合成名（历史缺陷的直接哨兵）。
	for _, w := range wb.Warnings {
		if strings.Contains(w, "invalid stream offset") {
			t.Errorf("golden sample should have clean BoundSheet offsets, got: %v", wb.Warnings)
			break
		}
	}

	f, err := os.Open(goldenBaseline)
	if err != nil {
		t.Fatalf("open baseline: %v", err)
	}
	defer f.Close()

	const maxReport = 20 // 大账单文件全错时避免刷屏，够定位即可
	sc := bufio.NewScanner(f)
	sc.Buffer(make([]byte, 0, 64*1024), 4*1024*1024)
	checked, bad := 0, 0
	for line := 1; sc.Scan(); line++ {
		lineStr := sc.Text()
		if lineStr == "" || strings.HasPrefix(lineStr, "#") {
			continue
		}
		cols := strings.SplitN(lineStr, "\t", 5)
		if len(cols) != 5 {
			t.Fatalf("baseline line %d: want 5 tab-separated fields, got %d", line, len(cols))
		}
		sheetName, typ, want := cols[0], cols[3], cols[4]
		row, err1 := strconv.Atoi(cols[1])
		col, err2 := strconv.Atoi(cols[2])
		if err1 != nil || err2 != nil {
			t.Fatalf("baseline line %d: bad coordinates %q", line, lineStr)
		}
		sh, err := wb.SheetByName(sheetName)
		if err != nil {
			t.Fatalf("baseline line %d: sheet %q not found (names lost again?)", line, sheetName)
		}
		c := sh.Cell(row, col)
		checked++

		ok := false
		switch typ {
		case "s":
			ok = c != nil && c.Value.String() == unescapeBaseline(want)
		case "n":
			wantF, e := strconv.ParseFloat(want, 64)
			if e != nil {
				t.Fatalf("baseline line %d: bad number %q", line, want)
			}
			ok = c != nil && c.Value.Kind == model.CellNumber && c.Value.Number == wantF
		case "d":
			if c == nil {
				break
			}
			tm, isOK := c.Time(wb)
			ok = isOK && tm.Format("2006-01-02 15:04:05") == want
		case "b":
			ok = c != nil && c.Value.Boolean == (want == "1")
		case "e":
			ok = c != nil && c.Value.Err.String() == want
		default:
			t.Fatalf("baseline line %d: unknown type %q", line, typ)
		}
		if !ok && bad < maxReport {
			got := "<nil>"
			if c != nil {
				got = c.Value.String()
			}
			t.Errorf("baseline line %d: %s!R%dC%d type=%s want=%q got=%q", line, sheetName, row, col, typ, want, got)
		}
		if !ok {
			bad++
		}
	}
	if err := sc.Err(); err != nil {
		t.Fatalf("read baseline: %v", err)
	}
	if checked == 0 {
		t.Fatal("baseline is empty")
	}
	if bad > maxReport {
		t.Errorf("... and %d more mismatches", bad-maxReport)
	}
	t.Logf("golden xls: %d cells compared against xlrd baseline, %d mismatches", checked, bad)
}

// TestXLSBGoldenSample 盯防"xlsb 驱动无样本实证"：放入真实 Excel 产出的
// .xlsb 即验证 BIFF12 变长记录框、SST/样式部件与关系解析；未放入则跳过。
func TestXLSBGoldenSample(t *testing.T) {
	path := filepath.Clean(goldenSampleXLSB)
	if _, err := os.Stat(path); err != nil {
		t.Skipf("golden sample %s not placed yet", path)
	}
	wb, err := Open(path)
	if err != nil {
		t.Fatalf("open %s: %v", path, err)
	}
	defer wb.Close()

	if wb.SheetCount() == 0 {
		t.Fatal("xlsb sample decoded zero sheets")
	}
	if wb.CellCount() == 0 {
		t.Error("xlsb sample decoded zero cells")
	}
	for _, w := range wb.Warnings {
		if strings.Contains(w, "invalid stream offset") || strings.Contains(w, "missing shared string") {
			t.Errorf("unexpected decode warning on real sample: %v", wb.Warnings)
			break
		}
	}
	t.Logf("golden xlsb: %d sheets, %d cells, warnings=%v", wb.SheetCount(), wb.CellCount(), wb.Warnings)
}

// unescapeBaseline 还原 \\、\n、\r 三个转义（与上方导出脚本对偶）。
func unescapeBaseline(s string) string {
	if !strings.Contains(s, "\\") {
		return s
	}
	var b strings.Builder
	for i := 0; i < len(s); i++ {
		if s[i] == '\\' && i+1 < len(s) {
			switch s[i+1] {
			case 'n':
				b.WriteByte('\n')
				i++
				continue
			case 'r':
				b.WriteByte('\r')
				i++
				continue
			case '\\':
				b.WriteByte('\\')
				i++
				continue
			}
		}
		b.WriteByte(s[i])
	}
	return b.String()
}
