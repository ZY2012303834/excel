// Package xlsb 提供 XLSB（BIFF12 二进制 + OPC 容器）的格式驱动。
//
// 与 xls 一样按「二进制以读为主」的口径实现：只读不写。写出 BIFF12 需要重建
// 整套变长记录流、SST/样式部件与 Ptg 公式，工程量与风险都远超读取，业界普遍不做。
// 因此 Save 到 xlsb 会明确报错并引导改用 xlsx。
//
// XLSB 的容器与 xlsx 相同（ZIP/OPC），故复用 internal/opc 打开包、按关系定位
// 部件；BIFF12 记录的字节细节全部落在 internal/biff，本包不触碰。
package xlsb

import (
	"io"

	"github.com/ZY2012303834/excel/driver"
	excelerr "github.com/ZY2012303834/excel/errors"
	"github.com/ZY2012303834/excel/internal/biff"
	"github.com/ZY2012303834/excel/internal/opc"
	"github.com/ZY2012303834/excel/model"
)

// 关键部件名。workbook.bin 是 BIFF12 工作簿全局，其余按存在与否读取。
const (
	partWorkbook = "xl/workbook.bin"
	partStrings  = "xl/sharedStrings.bin"
	partStyles   = "xl/styles.bin"
)

func init() {
	driver.Register(New(model.FormatXLSB))
}

// Driver 是 XLSB 的格式驱动。
type Driver struct {
	format model.Format
}

// New 返回绑定到 XLSB 的驱动；其它格式返回 nil，避免注册不相干的驱动。
func New(f model.Format) *Driver {
	if f != model.FormatXLSB {
		return nil
	}
	return &Driver{format: f}
}

// Format 返回该驱动负责的格式。
func (d *Driver) Format() model.Format { return d.format }

// Probe 返回 0：归属判定交给内置嗅探（driver/probe.go 已用 ZIP 魔数 +
// [Content_Types].xml + xl/workbook.bin 组合确认 XLSB，置信度 0.99）。
func (d *Driver) Probe(head []byte, r io.ReaderAt, size int64) float64 { return 0 }

// Open 打开 OPC 包，取出 BIFF12 各部件并解码为统一模型。
func (d *Driver) Open(r io.ReaderAt, size int64, opt *model.ReadOptions) (*model.Workbook, error) {
	if opt == nil {
		opt = model.NewReadOptions()
	}
	if opt.Password != "" {
		return nil, excelerr.New(excelerr.CodeUnsupportedFormat,
			"password-protected xlsb is not supported").WithOp("open")
	}

	pkg, err := opc.Open(r, size, opc.LimitsOf(opt))
	if err != nil {
		return nil, err
	}
	defer pkg.Close()

	if !pkg.Has(partWorkbook) {
		return nil, excelerr.New(excelerr.CodeUnsupportedFormat,
			"opc package has no xl/workbook.bin (not an xlsb workbook)").WithOp("open")
	}
	wbData, err := pkg.Read(partWorkbook)
	if err != nil {
		return nil, err
	}

	var sstData, stylesData []byte
	if pkg.Has(partStrings) {
		if sstData, err = pkg.Read(partStrings); err != nil {
			return nil, err
		}
	}
	if pkg.Has(partStyles) {
		if stylesData, err = pkg.Read(partStyles); err != nil {
			return nil, err
		}
	}

	// sheetData 按需把 BundleSh 的 relId 解析成工作表部件字节。
	// pkg 在本函数返回前一直有效（defer Close），闭包可安全引用它。
	sheetData := func(relID string) ([]byte, bool) {
		if relID == "" {
			return nil, false
		}
		part, _, err := pkg.Resolve(partWorkbook, relID)
		if err != nil || part == "" {
			return nil, false
		}
		data, err := pkg.Read(part)
		if err != nil {
			return nil, false
		}
		return data, true
	}

	return biff.Decode12(wbData, sstData, stylesData, sheetData)
}

// Write 不支持：xlsb 为只读驱动，引导改用 xlsx 落盘。
func (d *Driver) Write(w io.Writer, wb *model.Workbook, opt *model.WriteOptions) error {
	return excelerr.Errorf(excelerr.CodeUnsupportedFormat,
		"writing %s (BIFF12) is not supported; save or convert to xlsx instead", d.format).WithOp("write")
}

// 编译期确认接口实现，避免签名漂移要等到注册时才炸。
var _ driver.Driver = (*Driver)(nil)
