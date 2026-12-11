package excel

import (
	"io"
	"os"
	"sort"
	"strconv"

	excelerr "github.com/ZY2012303834/excel/errors"
	"github.com/ZY2012303834/excel/model"
	"github.com/ZY2012303834/excel/preserve"
)

// 转换报告（docs/architecture.md §16）。
//
// 有损转换必须可观测：§20 第 5 条不允许静默丢失，所以"丢了什么"要有
// 一个能被调用方打印出来的地方，而不只是散落在 error 里。

// ConvertReport 是一次写出或转换的可观测结果。
//
// 它同时看两个阶段：读取阶段的报告记"文件里有什么、哪些没进模型"，
// 写出阶段的分流计划记"每个部件怎么落回包、重建丢了什么"。
// 只看其中一边都会把话说圆 —— 前者不知道 calcChain 被有意删掉，
// 后者不知道批注在打开时就已经只剩文字。
type ConvertReport struct {
	SourceFormat Format
	TargetFormat Format

	// Copied / Rebuilt / Omitted 是按原字节回写、由模型重建、不写出的源部件名。
	Copied  []string
	Rebuilt []string
	Omitted []string

	// LostFeatures 是确实消失的用户可见内容。非空就必须转述给用户。
	LostFeatures []string

	// Warnings 是不构成丢失但需要让调用方知道的信息。
	Warnings []string
}

// Lossy 报告这次转换是否有内容没保住。
func (r *ConvertReport) Lossy() bool {
	return r != nil && len(r.LostFeatures) > 0
}

// Summary 给人读的一行概览。
func (r *ConvertReport) Summary() string {
	if r == nil {
		return "no report"
	}
	return r.SourceFormat.String() + "->" + r.TargetFormat.String() +
		" copied=" + strconv.Itoa(len(r.Copied)) +
		" rebuilt=" + strconv.Itoa(len(r.Rebuilt)) +
		" omitted=" + strconv.Itoa(len(r.Omitted)) +
		" lost=" + strconv.Itoa(len(r.LostFeatures))
}

// ConversionReport 汇总当前工作簿上已发生的读取与写出结论。
//
// 尚未写出时只有读取阶段的部分：分流计划要等 Write 跑完才存在。
func ConversionReport(wb *Workbook, target Format) *ConvertReport {
	r := &ConvertReport{}
	if wb == nil {
		return r
	}
	r.SourceFormat = wb.SourceFormat
	r.TargetFormat = target

	lost := make(map[string]bool)
	add := func(items []string) {
		for _, item := range items {
			if item != "" && !lost[item] {
				lost[item] = true
				r.LostFeatures = append(r.LostFeatures, item)
			}
		}
	}
	if rep := preserve.ReportOf(wb); rep != nil {
		add(rep.LostFeatures())
		r.Warnings = append(r.Warnings, rep.Warnings()...)
	}
	if pl := preserve.TransferOf(wb); pl != nil {
		r.Copied = pl.Copied()
		r.Rebuilt = pl.Rebuilt()
		r.Omitted = pl.Omitted()
		add(pl.LostContent())
	}
	// wb.Warnings 里既有读取阶段的告警，也并进过分流计划的损失说明
	// （写出时逐条追加过）：已经被算作丢失的原文不再重复出现在 Warnings 里。
	for _, msg := range wb.Warnings {
		if !lost[msg] {
			r.Warnings = append(r.Warnings, msg)
		}
	}
	sort.Strings(r.LostFeatures)
	return r
}

// ConvertOption 修改转换链路的读写配置。
type ConvertOption = func(*model.ConvertOptions)

// WithReadOptions 批量设置读取侧配置。
func WithReadOptions(opts ...ReadOption) ConvertOption {
	return func(c *ConvertOptions) {
		for _, fn := range opts {
			if fn != nil {
				fn(&c.Read)
			}
		}
	}
}

// WithWriteOptions 批量设置写出侧配置。
func WithWriteOptions(opts ...WriteOption) ConvertOption {
	return func(c *ConvertOptions) {
		for _, fn := range opts {
			if fn != nil {
				fn(&c.Write)
			}
		}
	}
}

// newConvertOptions 组装带默认值的转换配置。
func newConvertOptions(opts ...ConvertOption) *model.ConvertOptions {
	c := &model.ConvertOptions{
		Read:  *model.NewReadOptions(),
		Write: *model.NewWriteOptions(),
	}
	for _, fn := range opts {
		if fn != nil {
			fn(c)
		}
	}
	return c
}

// Convert 读一个文件并按目标文件名的扩展名写出。
//
// 目标格式与来源无关地按文件名判定；扩展名无法判定时退回来源格式。
// 返回的报告即使转换成功也可能非空 —— 成功不等于无损。
func Convert(src, dst string, opts ...ConvertOption) (*ConvertReport, error) {
	if src == "" || dst == "" {
		return nil, excelerr.New(excelerr.CodeConvertFailed, "convert needs both a source and a destination").WithOp("convert")
	}
	opt := newConvertOptions(opts...)
	wb, err := openFile(src, &opt.Read)
	if err != nil {
		return nil, err
	}
	defer wb.Close()
	if sameFile(src, dst) {
		// 转换不是保存：产物与来源无关，把转换结果盖回来源只会让"换格式"变成"改原件"。
		// 真要存回去用 Save，那一条路知道怎么在字节落盘之后释放来源句柄。
		return nil, excelerr.Errorf(excelerr.CodeConvertFailed,
			"%s is both the source and the destination; pick another name, or use Save to write back", dst).WithOp("convert")
	}
	target, ok := model.FormatByExtension(dst)
	if !ok {
		target = wb.SourceFormat
	}
	if err := SaveAs(wb, dst, target, writeOptionsOf(opt)); err != nil {
		return nil, err
	}
	return ConversionReport(wb, target), nil
}

// ConvertReader 从随机读取源转换到写出流。
//
// 目标格式必须显式给出：这里没有文件名可以推断。
func ConvertReader(src io.ReaderAt, size int64, dst io.Writer, target Format, opts ...ConvertOption) (*ConvertReport, error) {
	if src == nil || dst == nil {
		return nil, excelerr.New(excelerr.CodeConvertFailed, "convert needs both a source and a destination").WithOp("convert")
	}
	opt := newConvertOptions(opts...)
	wb, err := open(src, size, "", &opt.Read)
	if err != nil {
		return nil, err
	}
	defer wb.Close()
	if target == FormatUnknown {
		target = wb.SourceFormat
	}
	if err := Write(wb, dst, target, writeOptionsOf(opt)); err != nil {
		return nil, err
	}
	return ConversionReport(wb, target), nil
}

// writeOptionsOf 把组装好的写出配置整体交给写入入口，
// 避免 Convert 里再采一遍默认值。
func writeOptionsOf(c *model.ConvertOptions) WriteOption {
	return func(o *WriteOptions) { *o = c.Write }
}

// openFile 是 Open 与 Convert 共用的落盘打开链路。
// 调用方负责 Close —— 写出期间原句柄必须一直开着。
func openFile(filename string, opt *model.ReadOptions) (*Workbook, error) {
	f, err := os.Open(filename)
	if err != nil {
		return nil, excelerr.Wrap(excelerr.CodeReadFailed, err).WithOp("open")
	}
	info, err := f.Stat()
	if err != nil {
		_ = f.Close()
		return nil, excelerr.Wrap(excelerr.CodeReadFailed, err).WithOp("open")
	}
	wb, err := open(f, info.Size(), filename, opt)
	if err != nil {
		_ = f.Close()
		return nil, err
	}
	wb.SetCloser(f)
	attachSourceFile(wb, filename)
	return wb, nil
}
