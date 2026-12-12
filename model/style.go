package model

// 本文件定义样式相关结构。所有样式结构都必须保持 comparable
// （不含切片、map、指针字段），因为 StyleTable 直接用结构体本身做去重键。

// Color 表示一个颜色。四种表达方式互斥，按 ARGB > Indexed > Theme > Auto 优先。
type Color struct {
	ARGB    uint32 // 0xAARRGGBB；为 0 表示未设置
	Indexed int16  // 调色板索引；-1 表示未使用
	Theme   int16  // 主题色索引；-1 表示未使用
	Tint    float64
}

// RGB 构造一个不透明 RGB 颜色。
func RGB(r, g, b uint8) Color {
	return Color{ARGB: 0xFF000000 | uint32(r)<<16 | uint32(g)<<8 | uint32(b), Indexed: -1, Theme: -1}
}

// RGBA 构造带 Alpha 的颜色。
func RGBA(r, g, b, a uint8) Color {
	return Color{ARGB: uint32(a)<<24 | uint32(r)<<16 | uint32(g)<<8 | uint32(b), Indexed: -1, Theme: -1}
}

// ThemeColor 构造主题色引用。
func ThemeColor(theme int16, tint float64) Color {
	return Color{Indexed: -1, Theme: theme, Tint: tint}
}

// AutoColor 表示由 Excel 自行决定颜色。
func AutoColor() Color { return Color{Indexed: -1, Theme: -1} }

// IsSet 报告是否指定了具体颜色。
//
// 全零的结构体算"没设"：各构造器都把 Indexed/Theme 初始化成 -1 哨兵，
// 真正的调色板 0 号必然带着 Theme:-1 出现，因而与零值可区分。
// 不做这层判定的话，一个从没碰过 TabColor 的表会被写成 indexed="0"（黑色）。
// AutoColor() 同样返回 false：它的含义是"由 Excel 决定"，不是一种具体颜色。
func (c Color) IsSet() bool {
	if c == (Color{}) {
		return false
	}
	return c.ARGB != 0 || c.Indexed >= 0 || c.Theme >= 0
}

// 水平对齐方式。
const (
	HAlignGeneral uint8 = iota
	HAlignLeft
	HAlignCenter
	HAlignRight
	HAlignFill
	HAlignJustify
	HAlignCenterContinuous
	HAlignDistributed
)

// 垂直对齐方式。
//
// VAlignUnset 单独占一个取值，因为"文件没写这个属性"与"写成 top"不等价：
// 省略时 Excel 按底对齐，用 0 兼任 top 会让往返把未设置当成顶对齐。
// 水平对齐不需要这一项：schema 默认值就是 general，与 HAlignGeneral 一致。
const (
	VAlignUnset uint8 = iota
	VAlignTop
	VAlignCenter
	VAlignBottom
	VAlignJustify
	VAlignDistributed
)

// Alignment 是单元格对齐设置。
type Alignment struct {
	Horizontal      uint8
	Vertical        uint8
	Indent          int32
	ShrinkToFit     bool
	WrapText        bool
	ReadingOrder    int8
	TextRotation    int16
	JustifyLastLine bool
}

// 边框线型（与 OOXML 的 thin/medium/... 及 BIFF 的 ixfe 线型编号统一为一套）。
const (
	BorderNone uint8 = iota
	BorderThin
	BorderMedium
	BorderDashed
	BorderDotted
	BorderThick
	BorderDouble
	BorderHair
	BorderMediumDashed
	BorderDashDot
	BorderMediumDashDot
	BorderDashDotDot
	BorderMediumDashDotDot
	BorderSlantDashDot
)

// BorderLine 是单条边框线。
type BorderLine struct {
	Style uint8
	Color Color
}

// Border 描述单元格四周的边框。
type Border struct {
	Left         BorderLine
	Right        BorderLine
	Top          BorderLine
	Bottom       BorderLine
	Diagonal     BorderLine
	DiagonalUp   bool
	DiagonalDown bool
}

// 填充图案类型。
const (
	PatternNone uint8 = iota
	PatternSolid
	PatternMediumGray
	PatternDarkGray
	PatternLightGray
	PatternDarkHorizontal
	PatternDarkVertical
	PatternDarkDown
	PatternDarkUp
	PatternDarkGrid
	PatternDarkTrellis
	PatternLightHorizontal
	PatternLightVertical
	PatternLightDown
	PatternLightUp
	PatternLightGrid
	PatternLightTrellis
	// gray125 与 gray0625 追加在末尾，不改动前面已有取值的编号。
	// 它们必须单独建模：Excel 每个文件的 fills[1] 都是 gray125，
	// 归到 PatternNone 会让它与真正的无填充在去重表里撞成同一个 ID，
	// 往返时便无法还原成原本写的 patternType。
	PatternGray125
	PatternGray0625
)

// Fill 是单元格填充设置。
type Fill struct {
	Pattern    uint8
	Foreground Color
	Background Color
}

// 下划线样式。
const (
	UnderlineNone uint8 = iota
	UnderlineSingle
	UnderlineDouble
	UnderlineSingleAccounting
	UnderlineDoubleAccounting
)

// Font 是字体设置。
type Font struct {
	Name          string
	Size          float64
	Bold          bool
	Italic        bool
	Underline     uint8
	Strike        bool
	Color         Color
	Family        int8
	Charset       int16
	VerticalAlign uint8 // 0 正常，1 上标，2 下标
}

// CellProtection 是单元格级的编辑保护标记。
type CellProtection struct {
	Locked bool
	Hidden bool
}

// Style 是一个单元格样式的完整描述，对应 XLS 的 XF 记录与 XLSX 的 cellXfs 项。
//
// StyleID=0 永远是默认样式，任何 StyleTable 都必须保证它有效。
type Style struct {
	FontID     uint32
	FillID     uint32
	BorderID   uint32
	NumFmtID   uint32
	NumFmt     string // 自定义格式代码；为空表示使用 NumFmtID 对应的内置格式
	Alignment  Alignment
	Protection CellProtection
	// HasProtection 区分"文件没写 protection"与"写了但两位都是 0"。
	// locked="0" 的含义是解锁该格，与省略该元素的默认值 locked="1" 相反，
	// 只用两个 bool 无法表达。不能用 *CellProtection：Style 要整体做去重键，
	// 指针字段会让内容相同的样式判成不同项（见本文件顶部）。
	HasProtection bool
	QuotePrefix   bool
	Applied       bool
}

// StyleTable 保存去重后的样式表，并负责把 Style 映射为稳定的 styleID。
//
// 跨格式转换的本质就是"样式表重建 + styleID 重映射"，
// 因此 Intern 必须做到内容相同的样式返回同一个 ID（见 docs/architecture.md §11）。
type StyleTable struct {
	Fonts   []Font
	Fills   []Fill
	Borders []Border
	NumFmts []NumberFormat
	XFs     []Style

	// Dirty 表示样式表被新增或改写过。它直接决定 xl/styles.xml 能否按原字节
	// 回写：Intern 只在末尾追加、不会重排已有 ID，但 cellXfs 去重会让重建结果
	// 与原文件的下标不一，所以一旦脏了，引用 s= 下标的 worksheet 部件
	// 也必须跟着重建，不能只重建其中一半。
	Dirty bool

	fontIDs   map[Font]uint32
	fillIDs   map[Fill]uint32
	borderIDs map[Border]uint32
	numFmtIDs map[NumberFormat]uint32
	xfIDs     map[Style]uint32
}

// NewStyleTable 创建含默认项（ID 0）的样式表。
func NewStyleTable() *StyleTable {
	t := &StyleTable{
		fontIDs:   make(map[Font]uint32, 8),
		fillIDs:   make(map[Fill]uint32, 8),
		borderIDs: make(map[Border]uint32, 8),
		numFmtIDs: make(map[NumberFormat]uint32, 8),
		xfIDs:     make(map[Style]uint32, 16),
	}
	t.Fonts = append(t.Fonts, Font{})
	t.Fills = append(t.Fills, Fill{Pattern: PatternNone})
	t.Borders = append(t.Borders, Border{})
	t.NumFmts = append(t.NumFmts, NumberFormat{ID: 0})
	t.XFs = append(t.XFs, Style{})
	t.fontIDs[Font{}] = 0
	t.fillIDs[Fill{Pattern: PatternNone}] = 0
	t.borderIDs[Border{}] = 0
	t.numFmtIDs[NumberFormat{ID: 0}] = 0
	t.xfIDs[Style{}] = 0
	return t
}

// InternFont 去重登记字体，返回 fontID。
func (t *StyleTable) InternFont(f Font) uint32 {
	t.Dirty = true
	if id, ok := t.fontIDs[f]; ok {
		return id
	}
	id := uint32(len(t.Fonts))
	t.Fonts = append(t.Fonts, f)
	t.fontIDs[f] = id
	return id
}

// InternFill 去重登记填充，返回 fillID。
func (t *StyleTable) InternFill(f Fill) uint32 {
	t.Dirty = true
	if id, ok := t.fillIDs[f]; ok {
		return id
	}
	id := uint32(len(t.Fills))
	t.Fills = append(t.Fills, f)
	t.fillIDs[f] = id
	return id
}

// InternBorder 去重登记边框，返回 borderID。
func (t *StyleTable) InternBorder(b Border) uint32 {
	t.Dirty = true
	if id, ok := t.borderIDs[b]; ok {
		return id
	}
	id := uint32(len(t.Borders))
	t.Borders = append(t.Borders, b)
	t.borderIDs[b] = id
	return id
}

// InternNumFmt 去重登记数字格式，返回 numFmtID。
// 内置格式（ID <= 163 且 Code 与内置表一致）不占用自定义槽位。
func (t *StyleTable) InternNumFmt(nf NumberFormat) uint32 {
	t.Dirty = true
	if nf.ID != 0 && nf.Code == "" {
		if code, ok := BuiltinNumFmt(nf.ID); ok && code != "" {
			return nf.ID
		}
	}
	if nf.ID == 0 && nf.Code != "" {
		// 代码恰好等于某个内置格式时复用其 ID，不浪费自定义槽位。
		if id, ok := builtinIDForCode(nf.Code); ok {
			return id
		}
	}
	if id, ok := t.numFmtIDs[nf]; ok {
		return id
	}
	id := uint32(len(t.NumFmts))
	if nf.ID != 0 {
		id = nf.ID // 保留驱动带来的原始 ID，避免往返漂移
	}
	t.NumFmts = append(t.NumFmts, nf)
	t.numFmtIDs[nf] = id
	return id
}

// Intern 去重登记样式，返回稳定的 styleID。
func (t *StyleTable) Intern(s Style) uint32 {
	t.Dirty = true
	if id, ok := t.xfIDs[s]; ok {
		return id
	}
	id := uint32(len(t.XFs))
	t.XFs = append(t.XFs, s)
	t.xfIDs[s] = id
	return id
}

// Append 按调用顺序登记样式并返回其下标，不去重。
//
// 与 Intern 的分工要看清：Intern 面向从零构造工作簿，去重能压小样式表；
// Append 面向从文件读回来的那一批，它保证模型 styleID 与 OOXML 的
// cellXfs 下标一一对应。
//
// 这一条是往返保真的前提：写侧一旦重建 xl/styles.xml，而下标发生过偏移，
// 那些按原字节拷回去的 worksheet 里的 s= 属性会整体指向错误的样式，
// 且文件各处都不会报错 —— 只会看见一张颜色全乱的表。
func (t *StyleTable) Append(s Style) uint32 {
	t.Dirty = true
	id := uint32(len(t.XFs))
	t.XFs = append(t.XFs, s)
	// 只记首次出现：后续的 Intern 命中同一内容时应拿到这个已有下标，
	// 而不是再开一份重复项。
	if _, ok := t.xfIDs[s]; !ok {
		t.xfIDs[s] = id
	}
	return id
}

// Style 按 ID 取样式；ID 越界返回 ok=false。
func (t *StyleTable) Style(id uint32) (Style, bool) {
	if t == nil || id >= uint32(len(t.XFs)) {
		return Style{}, false
	}
	return t.XFs[id], true
}

// Font 按 ID 取字体。
func (t *StyleTable) Font(id uint32) (Font, bool) {
	if t == nil || id >= uint32(len(t.Fonts)) {
		return Font{}, false
	}
	return t.Fonts[id], true
}

// Fill 按 ID 取填充。
func (t *StyleTable) Fill(id uint32) (Fill, bool) {
	if t == nil || id >= uint32(len(t.Fills)) {
		return Fill{}, false
	}
	return t.Fills[id], true
}

// Border 按 ID 取边框。
func (t *StyleTable) Border(id uint32) (Border, bool) {
	if t == nil || id >= uint32(len(t.Borders)) {
		return Border{}, false
	}
	return t.Borders[id], true
}

// NumberFormat 按 ID 取数字格式定义。
func (t *StyleTable) NumberFormat(id uint32) (NumberFormat, bool) {
	if t == nil {
		return NumberFormat{}, false
	}
	for _, nf := range t.NumFmts {
		if nf.ID == id {
			return nf, true
		}
	}
	return NumberFormat{}, false
}

// FormatCode 解析某个 styleID 最终生效的格式代码。
func (t *StyleTable) FormatCode(styleID uint32) string {
	st, ok := t.Style(styleID)
	if !ok {
		return ""
	}
	if st.NumFmt != "" {
		return st.NumFmt
	}
	code, _ := BuiltinNumFmt(st.NumFmtID)
	return code
}

// IsDateFormat 报告某样式是否为日期/时间格式：先看已解析出的格式代码，
// 代码为空（内置号表未收录）时回落到内置 ID 区间判定。
//
// 这一步专防 locale 日期（如 27–36、50–69）因号表未收录而被误判为
// 普通数字、日期退化为序列号。
func (t *StyleTable) IsDateFormat(styleID uint32) bool {
	if t == nil {
		return false
	}
	st, ok := t.Style(styleID)
	if !ok {
		return false
	}
	if st.NumFmt != "" {
		return IsDateFormat(st.NumFmt)
	}
	if code, known := BuiltinNumFmt(st.NumFmtID); known {
		return IsDateFormat(code)
	}
	return isBuiltinDateOrTimeID(st.NumFmtID)
}

// Len 返回样式条目总数，用于 XLS 的 XF 上限检查。
func (t *StyleTable) Len() int {
	if t == nil {
		return 0
	}
	return len(t.XFs)
}
