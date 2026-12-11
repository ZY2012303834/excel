package driver

import (
	"archive/zip"
	"fmt"
	"io"
	"strings"

	"github.com/ZY2012303834/excel/internal/cfb"
	"github.com/ZY2012303834/excel/model"
)

// HeadSize 是嗅探建议预读的字节数。
// 取 8 KiB 足以覆盖容器头、首批部件名与文本表头。
const HeadSize = 8192

var (
	zipMagic     = []byte("PK\x03\x04")
	zipMagic6    = []byte("PK\x05\x06") // 空归档
	zipMagicSpan = []byte("PK\x07\x08") // 跨卷
)

// HasZipMagic 报告头部是否为 ZIP/OPC 容器。
func HasZipMagic(head []byte) bool {
	return hasPrefixAny(head, zipMagic, zipMagic6, zipMagicSpan)
}

// HasCFBMagic 报告头部是否为 OLE CFB 容器。
func HasCFBMagic(head []byte) bool { return cfb.HasSignature(head) }

// IsEncrypted 报告文件是否为 OOXML 加密包。
//
// 加密 XLSX/XLSM 整体被包进一个 CFB 容器，顶层流名为
// EncryptedPackage / EncryptionInfo。这类文件必须报
// ErrPasswordProtected，而不是笼统的"文件损坏"（见 docs §14）。
func IsEncrypted(r io.ReaderAt, size int64) bool {
	if r == nil || size < 512 {
		return false
	}
	head := make([]byte, 512)
	if _, err := r.ReadAt(head, 0); err != nil && err != io.EOF {
		return false
	}
	if !cfb.HasSignature(head) {
		return false
	}
	names, err := cfb.EntryNames(r, size)
	if err != nil {
		return false
	}
	return cfb.HasEntry(names, "EncryptedPackage") || cfb.HasEntry(names, "EncryptionInfo")
}

// Sniff 依据容器结构与内容给出格式候选，不依赖文件名与扩展名。
//
// 判定分三级（见 docs/architecture.md §8）：
//  1. 容器魔数：ZIP/OPC、OLE CFB、文本
//  2. 容器内部件清单：workbook.xml / workbook.bin / vbaProject.bin
//  3. 内容特征：SpreadsheetML 处理指令、HTML 表格、CSV 分隔符
func Sniff(head []byte, r io.ReaderAt, size int64) []Candidate {
	var out []Candidate
	add := func(f model.Format, c float64) {
		if c > 0 {
			out = append(out, Candidate{Format: f, Confidence: c})
		}
	}

	switch {
	case HasZipMagic(head):
		sniffZip(r, size, add)
	case HasCFBMagic(head):
		sniffCFB(r, size, add)
	default:
		sniffText(head, add)
	}
	return out
}

// ContainerError 报告容器本身能否打开。
//
// 它用来区分两件容易被混为一谈的事：
//   - 容器打得开但没有电子表格部件（如 docx、ods）——识别问题；
//   - 魔数在、目录却读不出来（zip 中央目录位于文件尾部）——文件损坏。
//
// 后者最常见的原因是下载或邮件传输截断。此时报"无法识别文件类型"
// 会把用户推向格式排查，而真正的问题是这个文件根本不完整（见 docs §14）。
// 魔数不命中时返回 nil：那确实是不认识，不是损坏。
func ContainerError(head []byte, r io.ReaderAt, size int64) error {
	if r == nil || size <= 0 {
		return nil
	}
	switch {
	case HasZipMagic(head):
		if _, err := zipNames(r, size); err != nil {
			return fmt.Errorf("zip directory unreadable: %w", err)
		}
	case HasCFBMagic(head):
		if _, err := cfb.EntryNames(r, size); err != nil {
			return fmt.Errorf("ole directory unreadable: %w", err)
		}
	}
	return nil
}

func sniffZip(r io.ReaderAt, size int64, add func(model.Format, float64)) {
	names, err := zipNames(r, size)
	if err != nil {
		return
	}
	set := make(map[string]bool, len(names))
	for _, n := range names {
		set[n] = true
	}

	if set["[Content_Types].xml"] {
		switch {
		case set["xl/workbook.bin"]:
			// OPC 容器 + BIFF12 二进制工作簿。
			add(model.FormatXLSB, 0.99)
		case set["xl/vbaProject.bin"], set["xl/vbaData.xml"], set["xl/customUI/customUI14.xml"]:
			if set["xl/workbook.xml"] {
				add(model.FormatXLSM, 0.99)
			}
		case set["xl/workbook.xml"]:
			add(model.FormatXLSX, 0.98)
		}
	}

	// OpenDocument 电子表格同样是 ZIP。
	if set["mimetype"] && set["content.xml"] {
		if mt, err := zipRead(r, size, "mimetype"); err == nil {
			if strings.Contains(string(mt), "opendocument.spreadsheet") {
				add(model.FormatODS, 0.97)
			}
		}
	}
}

func sniffCFB(r io.ReaderAt, size int64, add func(model.Format, float64)) {
	names, err := cfb.EntryNames(r, size)
	if err != nil {
		return
	}
	if cfb.HasEntry(names, "EncryptedPackage") || cfb.HasEntry(names, "EncryptionInfo") {
		// 加密包交给 IsEncrypted 处理，这里不产出候选。
		return
	}
	// BIFF8 用 Workbook，BIFF5 及更早版本用 Book。
	if cfb.HasEntry(names, "Workbook") || cfb.HasEntry(names, "Book") {
		add(model.FormatXLS, 0.98)
		return
	}
	// 含 Word/PowerPoint 流的 OLE 文件不是电子表格。
	if cfb.HasEntry(names, "WordDocument") || cfb.HasEntry(names, "PowerPoint Document") {
		return
	}
	// 未知 OLE 内容，给低置信度让上层报"不支持"而非"损坏"。
	add(model.FormatXLS, 0.45)
}

func sniffText(head []byte, add func(model.Format, float64)) {
	body := stripBOM(head)
	if len(body) == 0 || isMostlyBinary(body) {
		return
	}

	lower := strings.ToLower(string(body))
	trimmed := strings.TrimLeft(lower, " \t\r\n")

	// Excel 2003 SpreadsheetML：常见于被改名为 .xls 的场景。
	if strings.Contains(trimmed, "mso-application") && strings.Contains(trimmed, "excel.sheet") {
		add(model.FormatSpreadsheetML, 0.99)
		return
	}

	// HTML 表格：浏览器另存或系统导出成 .xls 的典型形态。
	if strings.HasPrefix(trimmed, "<html") || strings.HasPrefix(trimmed, "<table") ||
		strings.Contains(trimmed, "<table") || strings.Contains(trimmed, "<!doctype html") {
		add(model.FormatHTML, 0.9)
		return
	}

	// 分隔符嗅探：制表符为主判为 TSV，其余判为 CSV。
	switch dominantDelimiter(body) {
	case '\t':
		add(model.FormatTSV, 0.9)
	case 0:
		add(model.FormatCSV, 0.6) // 单列文本仍按 CSV 处理
	default:
		add(model.FormatCSV, 0.9)
	}
}

// delimiterCandidates 是需要嗅探的分隔符。
var delimiterCandidates = []rune{',', '\t', ';', '|'}

func dominantDelimiter(head []byte) rune {
	sample := headLines(string(head), 10)
	if sample == "" {
		return 0
	}
	best := rune(0)
	bestCount := 0
	for _, d := range delimiterCandidates {
		n := countOutsideQuotes(sample, d)
		if n > bestCount {
			best, bestCount = d, n
		}
	}
	if bestCount == 0 {
		return 0
	}
	return best
}

// countOutsideQuotes 统计引号外出现的分隔符次数，
// 避免把字段内的逗号算成列分隔符。
func countOutsideQuotes(s string, delim rune) int {
	count := 0
	inQuotes := false
	for _, r := range s {
		switch {
		case r == '"':
			inQuotes = !inQuotes
		case r == delim && !inQuotes:
			count++
		}
	}
	return count
}

func headLines(s string, n int) string {
	var b strings.Builder
	lines := 0
	for i := 0; i < len(s); i++ {
		b.WriteByte(s[i])
		if s[i] == '\n' {
			lines++
			if lines >= n {
				break
			}
		}
	}
	return b.String()
}

func stripBOM(head []byte) []byte {
	switch {
	case len(head) >= 3 && head[0] == 0xEF && head[1] == 0xBB && head[2] == 0xBF:
		return head[3:]
	case len(head) >= 2 && head[0] == 0xFF && head[1] == 0xFE:
		return head[2:]
	case len(head) >= 2 && head[0] == 0xFE && head[1] == 0xFF:
		return head[2:]
	case len(head) >= 4 && head[0] == 0xFF && head[1] == 0xFE && head[2] == 0x00 && head[3] == 0x00:
		return head[4:]
	default:
		return head
	}
}

// isMostlyBinary 报告样本是否更像二进制而非文本。
func isMostlyBinary(b []byte) bool {
	if len(b) == 0 {
		return false
	}
	bad := 0
	for _, c := range b {
		if c == 0 {
			return true // 文本文件不应出现 NUL
		}
		if c < 0x09 || (c > 0x0D && c < 0x20) {
			bad++
		}
	}
	return bad*100/len(b) > 5
}

func zipNames(r io.ReaderAt, size int64) ([]string, error) {
	zr, err := zip.NewReader(r, size)
	if err != nil {
		return nil, err
	}
	names := make([]string, 0, len(zr.File))
	for _, f := range zr.File {
		names = append(names, f.Name)
	}
	return names, nil
}

func zipRead(r io.ReaderAt, size int64, name string) ([]byte, error) {
	zr, err := zip.NewReader(r, size)
	if err != nil {
		return nil, err
	}
	for _, f := range zr.File {
		if f.Name != name {
			continue
		}
		rc, err := f.Open()
		if err != nil {
			return nil, err
		}
		defer rc.Close()
		// mimetype 很短，限制读取量以防被超大部件拖垮。
		return io.ReadAll(io.LimitReader(rc, 4096))
	}
	return nil, io.EOF
}

func hasPrefixAny(b []byte, prefixes ...[]byte) bool {
	for _, p := range prefixes {
		if len(b) >= len(p) && string(b[:len(p)]) == string(p) {
			return true
		}
	}
	return false
}
