// Package driver 定义格式驱动的契约与注册表。
//
// 它是"根包只做调度"得以成立的前提：没有统一的 Driver 接口，
// excel.Open 就会退化成硬编码 switch，新增格式必须改动根包
// （见 docs/architecture.md §5）。
package driver

import (
	"io"

	"github.com/ZY2012303834/excel/model"
)

// Driver 表示一种文件格式的完整读写能力。
//
// 实现方应在包 init() 中调用 Register 完成自注册。
type Driver interface {
	// Format 返回该驱动负责的格式。
	Format() model.Format

	// Probe 依据文件头部字节与随机读取源判断归属，返回 0~1 的置信度。
	// 内置嗅探已覆盖五种主格式，驱动可返回更高置信度以接管判定。
	Probe(head []byte, r io.ReaderAt, size int64) float64

	// Open 把数据源解析为统一模型。
	Open(r io.ReaderAt, size int64, opt *model.ReadOptions) (*model.Workbook, error)

	// Write 把统一模型序列化为该格式。
	Write(w io.Writer, wb *model.Workbook, opt *model.WriteOptions) error
}

// Candidate 是一次格式识别的候选结果。
type Candidate struct {
	Format model.Format
	// Confidence 是置信度，取值 0~1；>= MinConfidence 才会被采纳。
	Confidence float64
	// Driver 为 nil 表示仅由内置嗅探命中，尚未有驱动注册。
	Driver Driver
}

// MinConfidence 是采纳候选结果所需的最低置信度。
const MinConfidence = 0.4
