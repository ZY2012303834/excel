package model

// 本文件汇集工作表的附属对象。字段导出以便各格式驱动直接填充。
// 结构刻意保持"够用即可"：无法映射的细节留在 RawParts 中原样保留。

// 超链接目标类型。
const (
	LinkExternal uint8 = iota // 外部 URL
	LinkInternal              // 工作簿内引用，如 Sheet2!A1
	LinkEmail                 // mailto:
	LinkFile                  // 相对/绝对文件路径
)

// Hyperlink 是单元格或区域的超链接。
type Hyperlink struct {
	Range    string // 单格时为 "A1"
	Target   string
	Tooltip  string
	Kind     uint8
	Location string // 内部引用目标
}

// Comment 是单元格批注。
type Comment struct {
	Author   string
	Text     string
	CellRef  string
	Visible  bool
	Width    float64
	Height   float64
	RawParts map[string][]byte // 批注形状 XML 等未映射内容
}

// 数据验证类型。
const (
	ValidationNone uint8 = iota
	ValidationWhole
	ValidationDecimal
	ValidationList
	ValidationDate
	ValidationTime
	ValidationTextLength
	ValidationCustom
)

// 运算符。
const (
	OpBetween uint8 = iota
	OpNotBetween
	OpEqual
	OpNotEqual
	OpGreater
	OpLess
	OpGreaterEqual
	OpLessEqual
)

// DataValidation 是一条数据验证规则。
type DataValidation struct {
	Type         uint8
	Operator     uint8
	Formula1     string
	Formula2     string
	AllowBlank   bool
	ShowInput    bool
	InputTitle   string
	InputMessage string
	ShowError    bool
	ErrorStyle   uint8 // 0 stop, 1 warning, 2 information
	ErrorTitle   string
	ErrorMessage string
	Sqref        []string
	RawParts     map[string][]byte
}

// 条件格式类型。
const (
	CondNone uint8 = iota
	CondCellIs
	CondExpression
	CondColorScale
	CondDataBar
	CondIconSet
	CondTop10
	CondUniqueValues
	CondDuplicateValues
	CondContainsText
	CondTimePeriod
	CondBlank
	CondNotBlank
	CondError
	CondNotError
)

// ConditionalFormat 是一条条件格式规则。
// 未能完整解析的规则必须把原始部件放进 RawParts，不得静默丢弃。
type ConditionalFormat struct {
	Type uint8
	// Operator 复用数据验证的 Op* 常量：cfRule 的 operator 取值与
	// dataValidation 完全一致（between/equal/greaterThan...）。
	// 没有它，cellIs 规则就只剩类型而失去比较方向。
	Operator uint8
	Priority int
	Sqref    []string
	Formula  []string
	StyleID  uint32
	RawParts map[string][]byte
}

// Image 是嵌入图片。Data 可为 nil，此时依赖 Ref 从 RawParts 取原始字节。
type Image struct {
	Ref     string // 部件名，如 "xl/media/image1.png"
	Name    string
	Format  string
	Data    []byte
	FromRow int
	FromCol int
	ToRow   int
	ToCol   int
	Ext     string // 扩展名，如 ".png"
	Width   float64
	Height  float64
	OffsetX int64
	OffsetY int64
}

// Chart 是图表的轻量表示。v1 只做原样保留，不重建图表模型。
type Chart struct {
	Ref     string // 部件名，如 "xl/charts/chart1.xml"
	Type    string
	Title   string
	RawPart []byte
	FromRow int
	FromCol int
	ToRow   int
	ToCol   int
}

// DefinedName 是名称管理器中的一项。
type DefinedName struct {
	Name       string
	RefersTo   string // 如 "Sheet1!$A$1:$B$2" 或 "=SUM(...)"
	ScopeSheet int    // -1 表示工作簿作用域
	Comment    string
	Hidden     bool
}

// AutoFilter 是自动筛选设置。
type AutoFilter struct {
	Ref     string
	Columns []FilterColumn
}

// FilterColumn 是单列筛选条件。
type FilterColumn struct {
	ColID         int
	VisibleDrops  bool
	Filters       []string
	CustomFilters []string
	DynamicFilter string
}
