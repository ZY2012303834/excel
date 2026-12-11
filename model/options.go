package model

import "fmt"

// FormulaMode 决定读取时如何处理公式。
type FormulaMode uint8

const (
	// FormulaPreserve 同时保留表达式、原始编译态字节与缓存值（默认）。
	FormulaPreserve FormulaMode = iota
	// FormulaTextOnly 只保留表达式文本，丢弃 Raw，内存占用更低。
	FormulaTextOnly
	// FormulaCacheOnly 丢弃公式结构，把缓存值当作普通值读取。
	FormulaCacheOnly
)

// String 返回模式名。
func (m FormulaMode) String() string {
	switch m {
	case FormulaTextOnly:
		return "text-only"
	case FormulaCacheOnly:
		return "cache-only"
	default:
		return "preserve"
	}
}

// PreservePolicy 是未知部件的保留策略。
type PreservePolicy uint8

const (
	// PreserveBestEffort 能映射的进模型，不能映射的收进 RawParts（默认）。
	PreserveBestEffort PreservePolicy = iota
	// PreserveRaw 未修改部件一律按原字节回写，保真度最高。
	PreserveRaw
	// PreserveSkip 丢弃无法映射的部件，最快，但必须写进 ConvertReport。
	PreserveSkip
)

// String 返回策略名。
func (p PreservePolicy) String() string {
	switch p {
	case PreserveSkip:
		return "skip"
	case PreserveRaw:
		return "raw"
	default:
		return "best-effort"
	}
}

// 资源上限默认值。设为 0 或负数表示不限制（见 docs/architecture.md §14）。
const (
	DefaultMaxCells         = 5_000_000
	DefaultMaxDecompressed  = int64(2) << 30 // 2 GiB
	DefaultMaxRatio         = 500            // 解压后/压缩前，防 zip bomb
	Unlimited               = -1
	MinCompressionThreshold = 1 << 10 // 小于此解压量不做比例检查
)

// ReadOptions 是读取侧配置。定义在 model 而非根包，
// 否则 driver 与格式包引用配置会反向依赖根包形成 import cycle。
type ReadOptions struct {
	// Format 非 FormatUnknown 时跳过自动识别。
	Format   Format
	Password string

	MaxCells        int
	MaxDecompressed int64
	MaxRatio        int

	LazyRows     bool
	SkipStyles   bool
	SkipDrawings bool
	FormulaMode  FormulaMode
	Preserve     PreservePolicy

	Encoding        string // CSV/TSV
	CharsetFallback bool   // 无法判定编码时回退
	TrimSpace       bool   // CSV

	// DetectExtensions 允许在嗅探同分时参考扩展名。
	AllowExtensionHint bool
}

// WriteOptions 是写入侧配置。
type WriteOptions struct {
	Preserve           PreservePolicy
	CompressionLevel   int
	Date1904           bool
	WriteFormulaCache  bool
	AutoFormulaRefresh bool
	Encoding           string // CSV
	Delimiter          rune   // CSV
	UseBOM             bool   // CSV
	CSVInsecureEscape  bool   // 公式注入防护，默认开启
	SplitCSVSheets     bool
}

// ConvertOptions 是转换链路配置。
type ConvertOptions struct {
	Read  ReadOptions
	Write WriteOptions
}

// NewReadOptions 返回带默认值的读取配置。
func NewReadOptions(opts ...func(*ReadOptions)) *ReadOptions {
	o := &ReadOptions{
		MaxCells:        DefaultMaxCells,
		MaxDecompressed: DefaultMaxDecompressed,
		MaxRatio:        DefaultMaxRatio,
		FormulaMode:     FormulaPreserve,
		Preserve:        PreserveBestEffort,
	}
	for _, fn := range opts {
		if fn != nil {
			fn(o)
		}
	}
	return o
}

// NewWriteOptions 返回带默认值的写入配置。
func NewWriteOptions(opts ...func(*WriteOptions)) *WriteOptions {
	o := &WriteOptions{
		Preserve:          PreserveBestEffort,
		CompressionLevel:  -1, // -1 交给 archive/zip 的 DefaultCompression
		CSVInsecureEscape: true,
		Delimiter:         ',',
	}
	for _, fn := range opts {
		if fn != nil {
			fn(o)
		}
	}
	return o
}

// Unlimited 报告是否取消了某项资源限制。
func (o *ReadOptions) Unlimited() bool {
	return o.MaxCells == Unlimited && o.MaxDecompressed == Unlimited
}

func formatAny(v any) string {
	if s, ok := v.(fmt.Stringer); ok {
		return s.String()
	}
	return fmt.Sprintf("%v", v)
}
