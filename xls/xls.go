// Package xls 提供 XLS（BIFF8 / 旧版 BIFF5）的格式驱动。
//
// 与其它格式包同构：本包只做三件事——注册驱动、判定归属、把 OLE 容器里的
// Workbook 流交给 internal/biff 解码。BIFF 记录的字节细节一律不在这里出现。
//
// 写入：BIFF8 写出需要重建整套记录流、SST、样式表与 Ptg 公式，工程量与风险
// 都远超读取，且业界普遍不做。因此本驱动只读不写，Save 到 xls 会明确报错并
// 引导改用 xlsx，而不是产出一份打不开或内容错乱的二进制。
package xls

import (
	"io"

	"github.com/ZY2012303834/excel/driver"
	excelerr "github.com/ZY2012303834/excel/errors"
	"github.com/ZY2012303834/excel/internal/biff"
	"github.com/ZY2012303834/excel/internal/cfb"
	"github.com/ZY2012303834/excel/model"
)

// 工作簿流名：BIFF8 用 "Workbook"，BIFF5 及更早用 "Book"。
const (
	streamWorkbook = "Workbook"
	streamBook     = "Book"
)

func init() {
	driver.Register(New(model.FormatXLS))
}

// Driver 是 XLS 的格式驱动。
type Driver struct {
	format model.Format
}

// New 返回绑定到 XLS 的驱动；其它格式返回 nil，避免注册出不相干的驱动。
func New(f model.Format) *Driver {
	if f != model.FormatXLS {
		return nil
	}
	return &Driver{format: f}
}

// Format 返回该驱动负责的格式。
func (d *Driver) Format() model.Format { return d.format }

// Probe 返回 0，把归属判定交给内置嗅探（driver/probe.go 已用 CFB 魔数 +
// Workbook/Book 流确认，并在同分时以 0.45 兜底旧变体）。
//
// 本驱动再解一遍 CFB 只会重复开销，且对"CFB 但不是工作簿"（Word/PowerPoint
// 的 .doc/.ppt）反而可能抢判——那类文件交给内置的低兜底即可。
func (d *Driver) Probe(head []byte, r io.ReaderAt, size int64) float64 { return 0 }

// Open 从 OLE 容器取出工作簿流并解码为统一模型。
func (d *Driver) Open(r io.ReaderAt, size int64, opt *model.ReadOptions) (*model.Workbook, error) {
	if opt == nil {
		opt = model.NewReadOptions()
	}
	if opt.Password != "" {
		return nil, excelerr.New(excelerr.CodeUnsupportedFormat,
			"password-protected xls is not supported").WithOp("open")
	}

	data, found, err := cfb.ReadStream(r, size, streamWorkbook)
	if err != nil {
		return nil, err
	}
	if !found {
		// 回退旧版流名。BIFF5 的 Book 流同样是 BIFF 记录流，解码器一并处理。
		data, found, err = cfb.ReadStream(r, size, streamBook)
		if err != nil {
			return nil, err
		}
	}
	if !found {
		return nil, excelerr.New(excelerr.CodeUnsupportedFormat,
			"compound file has no Workbook/Book stream").WithOp("open")
	}

	wb, err := biff.Decode(data)
	if err != nil {
		return nil, err
	}
	return wb, nil
}

// Write 不支持：xls 为只读驱动，引导改用 xlsx 落盘。
func (d *Driver) Write(w io.Writer, wb *model.Workbook, opt *model.WriteOptions) error {
	return excelerr.Errorf(excelerr.CodeUnsupportedFormat,
		"writing %s (BIFF) is not supported; save or convert to xlsx instead", d.format).WithOp("write")
}

// 编译期确认接口实现，避免签名漂移要等到注册时才炸。
var _ driver.Driver = (*Driver)(nil)
