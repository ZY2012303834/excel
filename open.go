package excel

import (
	"bytes"
	"io"
	"path"

	"github.com/ZY2012303834/excel/driver"
	excelerr "github.com/ZY2012303834/excel/errors"
	"github.com/ZY2012303834/excel/model"
	"github.com/ZY2012303834/excel/preserve"
)

// Open 打开磁盘文件并解析为统一模型。
//
// 格式按内容识别，不信任扩展名（见 §8）：改名为 .xls 的 xlsx、
// HTML 表格、Excel 2003 SpreadsheetML 都会被正确区分。
//
// 返回的 Workbook 持有文件句柄，必须 Close。即使数据看起来已经
// 全在内存里，RawParts 仍可能挂着按需读取的部件。
func Open(filename string, opts ...ReadOption) (*Workbook, error) {
	return openFile(filename, model.NewReadOptions(opts...))
}

// OpenBytes 解析内存中的文件内容。
//
// 空数据一律报 ErrInvalidFile，不当成"空的 CSV"：CSV 的空文件仍然有
// 语义（零行），而长度为零的输入更可能是上游读失败。
func OpenBytes(data []byte, opts ...ReadOption) (*Workbook, error) {
	if len(data) == 0 {
		return nil, excelerr.New(excelerr.CodeInvalidFile, "empty input").WithOp("open")
	}
	return open(bytes.NewReader(data), int64(len(data)), "", model.NewReadOptions(opts...))
}

// OpenReader 解析随机读取源。
//
// size 必须为可读总长度：zip 的中央目录在文件尾部，只给头部字节无法定位部件。
// 数据源若同时是 io.Closer，调用方负责关闭它（长度未知的流请先 ReadAll）。
func OpenReader(r io.ReaderAt, size int64, opts ...ReadOption) (*Workbook, error) {
	return open(r, size, "", model.NewReadOptions(opts...))
}

// Report 返回读取阶段的部件保真报告。
//
// 不是经本框架打开的工作簿、或该格式的读取器尚未产出报告时返回 nil。
// 转换（§16）之前应当先看它：Preserved 说明哪些内容只能原样带回，
// LostFeatures 说明哪些用户可见特性确实没了。
func Report(wb *Workbook) *preserve.Report { return preserve.ReportOf(wb) }

// open 是三个入口的共同链路：定格式、选驱动、交给驱动解析。
//
// name 是原始文件名，只用于模板判定与可选的同分裁决，可为空串。
func open(r io.ReaderAt, size int64, name string, opt *model.ReadOptions) (*Workbook, error) {
	if r == nil {
		return nil, excelerr.New(excelerr.CodeInvalidFile, "nil reader").WithOp("open")
	}
	if size <= 0 {
		return nil, excelerr.New(excelerr.CodeInvalidFile, "empty input").WithOp("open")
	}

	if opt.Format == FormatUnknown {
		// 模板与加载项的容器和普通工作簿一模一样，但语义不同：
		// 按工作簿硬解再写回会产出半截文件，§8 要求在这里就拒绝。
		// 这一步刻意不受 AllowExtensionHint 影响——它不是选格式，是设门槛。
		if suggest, ok := preserve.IsTemplateFileName(name); ok {
			return nil, excelerr.Errorf(excelerr.CodeUnsupportedFormat,
				"%s is a template or add-in, not a workbook; its data can be read as %q",
				path.Ext(name), suggest).WithOp("open")
		}
		// 扩展名默认不参与格式选择，只在嗅探置信度相同时打破平局。
		hint := ""
		if opt.AllowExtensionHint {
			hint = name
		}
		f, err := detect(r, size, hint)
		if err != nil {
			return nil, err
		}
		opt.Format = f
	}

	d, ok := driver.ByFormat(opt.Format)
	if !ok {
		return nil, excelerr.UnsupportedFormat(opt.Format.String()).WithOp("open")
	}
	wb, err := d.Open(r, size, opt)
	if err != nil {
		return nil, err
	}
	if wb == nil {
		return nil, excelerr.New(excelerr.CodeReadFailed,
			"driver for "+opt.Format.String()+" returned no workbook").WithOp("open")
	}
	if wb.SourceFormat == FormatUnknown {
		wb.SourceFormat = opt.Format
	}
	return wb, nil
}
