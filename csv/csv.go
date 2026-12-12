// Package csv 提供 CSV 与 TSV 的格式驱动。
//
// 文本格式没有容器、没有样式，也承载不了多表：它的价值在于把统一模型
// 与逐行文本之间那条最窄的通道打通，让 Open / Save / Convert 对 csv 一视同仁。
//
// 与其它格式包一样，本包只做三件事：注册驱动、判定归属、在模型与文本之间往返。
// 分隔符、引号转义交给标准库 encoding/csv，本包不再自己解析逗号。
package csv

import (
	"bytes"
	"encoding/csv"
	"fmt"
	"io"
	"strings"

	"github.com/ZY2012303834/excel/driver"
	excelerr "github.com/ZY2012303834/excel/errors"
	"github.com/ZY2012303834/excel/model"
)

func init() {
	driver.Register(New(model.FormatCSV))
	driver.Register(New(model.FormatTSV))
}

// Driver 是 CSV / TSV 的格式驱动。
type Driver struct {
	format model.Format
}

// New 返回绑定到指定格式的驱动，供调用方替换默认注册项。
//
// 非文本格式返回 nil：把一个不属于本包的 Format 塞进注册表，
// 只会在运行期换来一句 SafeRegister 报错，不如在构造时就拒绝。
func New(f model.Format) *Driver {
	switch f {
	case model.FormatCSV, model.FormatTSV:
		return &Driver{format: f}
	default:
		return nil
	}
}

// Format 返回该驱动负责的格式。
func (d *Driver) Format() model.Format { return d.format }

// Probe 一律返回 0，把归属判定交给内置嗅探（driver/probe.go 已按分隔符
// 区分 CSV / TSV）。文本内容歧义太大——一段散文、一份 SQL、一条日志都会
// 被逗号切碎——驱动没有比内置嗅探更强的证据，硬报高置信度只会抢错。
func (d *Driver) Probe(head []byte, r io.ReaderAt, size int64) float64 { return 0 }

// delimiter 返回本格式的规范分隔符。
func (d *Driver) delimiter() rune {
	if d.format == model.FormatTSV {
		return '\t'
	}
	return ','
}

// Open 把分隔符文本解析为单表工作簿。
//
// 单元格一律按文本入库（CSV 没有类型信息，猜数字会毁掉前导零与长整型 ID）。
// 每一行文本对应一个行号，行内空字段留成稀疏空洞，与 xlsx 的坐标锚定一致。
func (d *Driver) Open(r io.ReaderAt, size int64, opt *model.ReadOptions) (*model.Workbook, error) {
	if opt == nil {
		opt = model.NewReadOptions()
	}
	if size < 0 {
		return nil, excelerr.New(excelerr.CodeReadFailed, "csv source has unknown length").WithOp("open")
	}

	raw, err := io.ReadAll(io.NewSectionReader(r, 0, size))
	if err != nil {
		return nil, err
	}
	// 标准库不含 GBK/Big5 等编解码器：非 UTF-8 只能按原字节读入，由调用方先行转码。
	// 这里剥掉 UTF-8 BOM，避免首列名带上 \ufeff。
	raw = bytes.TrimPrefix(raw, utf8BOM)
	nonUTF8 := opt.Encoding != "" && !strings.HasPrefix(strings.ToLower(opt.Encoding), "utf-8")

	cr := csv.NewReader(bytes.NewReader(raw))
	cr.Comma = d.delimiter()
	cr.FieldsPerRecord = -1 // CSV 常见每行列数不一，不强求整齐
	cr.TrimLeadingSpace = opt.TrimSpace
	records, err := cr.ReadAll()
	if err != nil {
		return nil, err
	}

	wb := model.NewWorkbook()
	wb.SourceFormat = d.format
	if nonUTF8 {
		// 指定了非 UTF-8 却没真正转码，不能默默产出乱码让调用方误信。
		wb.AddWarning("csv driver only decodes UTF-8; the requested encoding " + opt.Encoding +
			" was not applied, bytes were read as-is")
	}
	sh, err := wb.AddSheet(defaultSheetName)
	if err != nil {
		return nil, err
	}

	cells := 0
	for row, rec := range records {
		for col, field := range rec {
			if opt.TrimSpace {
				field = strings.TrimSpace(field)
			}
			if field == "" {
				continue // 空字段留成空洞，取值时按空串回读
			}
			if opt.MaxCells > 0 && cells >= opt.MaxCells {
				return nil, excelerr.Errorf(excelerr.CodeReadFailed,
					"cell limit exceeded (%d); set MaxCells to Unlimited to lift it", opt.MaxCells).WithOp("open")
			}
			cells++
			if err := sh.SetCell(model.NewCell(row, col, model.StringVal(field))); err != nil {
				return nil, err
			}
		}
	}
	return wb, nil
}

// Write 把模型序列化为分隔符文本。
//
// 文本格式只承载一张表：取第一个工作表，按维度盒逐行逐列输出，缺失的行列
// 补成空字段，使列数恒定、行号与源表对齐（这与本项目「按真实坐标取值」的
// 立场一致，避免下游按固定行取数时串位）。
func (d *Driver) Write(w io.Writer, wb *model.Workbook, opt *model.WriteOptions) error {
	if wb == nil {
		return excelerr.New(excelerr.CodeWriteFailed, "no workbook to write").WithOp("write")
	}
	if opt == nil {
		opt = model.NewWriteOptions()
	}
	if len(wb.Sheets) == 0 {
		return nil
	}
	if len(wb.Sheets) > 1 {
		wb.AddWarning(fmt.Sprintf("csv can only hold one sheet; only the first sheet was written, the remaining %d sheet(s) were dropped", len(wb.Sheets)-1))
	}
	sh := wb.Sheets[0]

	delim := d.delimiter()
	if opt.Delimiter != 0 && opt.Delimiter != ',' {
		// 调用方显式指定了非默认分隔符（如分号）时尊重它；
		// 默认的逗号不覆盖 TSV 的制表符。
		delim = opt.Delimiter
	}

	cw := csv.NewWriter(w)
	cw.Comma = delim
	cw.UseCRLF = false

	if opt.UseBOM {
		if _, err := w.Write(utf8BOM); err != nil {
			return err
		}
	}

	rows, cols := sh.MaxRow(), sh.MaxCol()
	if rows < 0 || cols < 0 {
		// 空表：写不写取决于有没有内容，这里保持零字节输出。
		cw.Flush()
		return cw.Error()
	}
	width := cols + 1
	record := make([]string, width)
	for row := 0; row <= rows; row++ {
		for col := 0; col < width; col++ {
			record[col] = d.cellText(sh, row, col, opt.CSVInsecureEscape)
		}
		if err := cw.Write(record); err != nil {
			return err
		}
	}
	cw.Flush()
	return cw.Error()
}

// cellText 取指定坐标的文本，并按需做公式注入防护。
func (d *Driver) cellText(sh *model.Sheet, row, col int, escape bool) string {
	c := sh.Cell(row, col)
	if c == nil {
		return ""
	}
	text := c.Value.String()
	if escape && isInsecure(text) {
		return "'" + text
	}
	return text
}

// isInsecure 报告文本是否以电子表格会当作公式的字符开头。
// 以 = + - @ 或制表符、回车起始的字段，导入 Excel 后可能被解析为公式执行。
func isInsecure(s string) bool {
	if s == "" {
		return false
	}
	switch s[0] {
	case '=', '+', '-', '@', '\t', '\r':
		return true
	}
	return false
}

const defaultSheetName = "Sheet1"

var utf8BOM = []byte{0xEF, 0xBB, 0xBF}

// 编译期确认接口实现，避免签名漂移要等到注册时才炸。
var _ driver.Driver = (*Driver)(nil)
