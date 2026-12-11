package excel

import (
	"github.com/ZY2012303834/excel/model"
)

// ReadOption 修改读取配置。
type ReadOption = func(*model.ReadOptions)

// WriteOption 修改写入配置。
type WriteOption = func(*model.WriteOptions)

// ---- 读取侧选项 ----

// WithFormat 跳过自动识别，强制按指定格式解析。
func WithFormat(f Format) ReadOption {
	return func(o *ReadOptions) { o.Format = f }
}

// WithPassword 提供解密或打开受保护文件所需的口令。
func WithPassword(password string) ReadOption {
	return func(o *ReadOptions) { o.Password = password }
}

// WithMaxCells 设置单元格数量上限，Unlimited 表示不限制。
func WithMaxCells(n int) ReadOption {
	return func(o *ReadOptions) { o.MaxCells = n }
}

// WithMaxDecompressed 设置解压后总字节上限，用于抵御 zip bomb。
func WithMaxDecompressed(n int64) ReadOption {
	return func(o *ReadOptions) { o.MaxDecompressed = n }
}

// WithNoLimits 关闭全部资源上限检查。仅在处理完全可信的本地文件时使用。
func WithNoLimits() ReadOption {
	return func(o *ReadOptions) {
		o.MaxCells = model.Unlimited
		o.MaxDecompressed = model.Unlimited
		o.MaxRatio = model.Unlimited
	}
}

// WithLazyRows 启用按需解析行，降低大文件内存峰值。
// 行存储目前只有内存这一种实现：开关还不生效，读取会留下一句告警说明实际行为。
// 开关先行就位是为了调用方的配置不必等到真正实现时再改一遍。
func WithLazyRows(enabled bool) ReadOption {
	return func(o *ReadOptions) { o.LazyRows = enabled }
}

// WithSkipStyles 跳过样式解析，只取数据，速度最快。
func WithSkipStyles(skip bool) ReadOption {
	return func(o *ReadOptions) { o.SkipStyles = skip }
}

// WithSkipDrawings 跳过图片、图表等绘图对象。
func WithSkipDrawings(skip bool) ReadOption {
	return func(o *ReadOptions) { o.SkipDrawings = skip }
}

// WithFormulaMode 设置公式处理策略。
func WithFormulaMode(m FormulaMode) ReadOption {
	return func(o *ReadOptions) { o.FormulaMode = m }
}

// WithPreserve 设置读取阶段无法映射部件的保留策略。
func WithPreserve(p PreservePolicy) ReadOption {
	return func(o *ReadOptions) { o.Preserve = p }
}

// WithEncoding 指定文本编码，主要用于 CSV。
func WithEncoding(enc string) ReadOption {
	return func(o *ReadOptions) { o.Encoding = enc }
}

// WithCharsetFallback 允许在编码判定失败时回退到猜测字符集。
func WithCharsetFallback(enabled bool) ReadOption {
	return func(o *ReadOptions) { o.CharsetFallback = enabled }
}

// WithTrimSpace 让 CSV 读取去掉字段首尾空白。
func WithTrimSpace(enabled bool) ReadOption {
	return func(o *ReadOptions) { o.TrimSpace = enabled }
}

// WithExtensionHint 允许在嗅探置信度相同时参考扩展名定胜负。
func WithExtensionHint(enabled bool) ReadOption {
	return func(o *ReadOptions) { o.AllowExtensionHint = enabled }
}

// ---- 写入侧选项 ----

// WithWritePreserve 设置写入阶段的部件保留策略。
// 默认 PreserveBestEffort；PreserveRaw 是往返保真度最高的选择。
func WithWritePreserve(p PreservePolicy) WriteOption {
	return func(o *WriteOptions) { o.Preserve = p }
}

// WithCompressionLevel 设置 ZIP 压缩级别，-1 为默认级别。
func WithCompressionLevel(level int) WriteOption {
	return func(o *WriteOptions) { o.CompressionLevel = level }
}

// WithDate1904 切换工作簿日期纪元。
func WithDate1904(enabled bool) WriteOption {
	return func(o *WriteOptions) { o.Date1904 = enabled }
}

// WithFormulaCache 控制是否写出公式的缓存计算结果。
func WithFormulaCache(enabled bool) WriteOption {
	return func(o *WriteOptions) { o.WriteFormulaCache = enabled }
}

// WithDelimiter 设置 CSV 分隔符。
func WithDelimiter(r rune) WriteOption {
	return func(o *WriteOptions) { o.Delimiter = r }
}

// WithBOM 控制 CSV 是否写出 UTF-8 BOM（Excel 中文环境识别需要）。
func WithBOM(enabled bool) WriteOption {
	return func(o *WriteOptions) { o.UseBOM = enabled }
}

// WithCSVInjectionGuard 控制是否对以 = + - @ 等开头的 CSV 字段加转义前缀。
// 默认开启；关闭后导出的 CSV 在 Excel 中打开可能直接执行公式。
func WithCSVInjectionGuard(enabled bool) WriteOption {
	return func(o *WriteOptions) { o.CSVInsecureEscape = enabled }
}

// WithCSVSplitSheets 让多表工作簿导出为多个 CSV 文件而非仅首表。
func WithCSVSplitSheets(enabled bool) WriteOption {
	return func(o *WriteOptions) { o.SplitCSVSheets = enabled }
}
