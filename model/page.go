package model

// 本文件建模工作表的显示与打印设置。
//
// 这些内容过去只 skipped 掉：读侧认得元素名，但无处存放，写侧一旦重建
// worksheet 就会静默改掉整表的打印排版。之所以不能靠"原字节回写"兜住：
// 用户改一个格子就得重建整份 worksheet.xml（见 preserve 的 CovPartial 判定），
// 而"改数据"与"改边距"在模型里是两个互不相干的动词。
// 丢掉边距、页眉、分页符属于不会报错的数据丢失，只能建模解决。

// 打印方向的 OOXML 取值。
//
// 方向、页序这类闭集属性直接沿用文件词法存成字符串，不在本包再造枚举：
// 一是写回时能逐字还原，二是新版 Excel 增加取值时不认识也能原样带回，
// 不必先改库再升级。
const (
	PagePortrait  = "portrait"
	PageLandscape = "landscape"
)

// View 是工作表首个窗口的显示设置，对应 OOXML 的 sheetView。
//
// 一个表可以有多个 sheetView（同一张表开在几个窗口里），统一模型只留
// Excel 重新打开时实际生效的那一份，取法与 Sheet.FreezePane 一致。
type View struct {
	// Zoom 是显示比例百分比，0 表示文件未写，按 100 处理。
	Zoom int
	// ZoomNormal 是点击"重置缩放"后恢复的比例（zoomScaleNormal）。
	ZoomNormal int

	ShowGridLines     bool
	ShowRowColHeaders bool
	ShowRuler         bool
	ShowFormulas      bool
	ShowZeros         bool

	// TabSelected 对应底部页签是否处于选中态。一簿多表同时为 true 时
	// Excel 仍会显示，因此原样保留而不是归一。
	TabSelected bool
	// RightToLeft 是阿拉伯语、希伯来语表的反向布局。
	RightToLeft bool
}

// NewView 返回带 OOXML 默认值的窗口设置。
func NewView() *View {
	return &View{
		ShowGridLines:     true,
		ShowRowColHeaders: true,
		ShowRuler:         true,
		ShowZeros:         true,
	}
}

// SheetFormat 对应 sheetFormatPr：未被行、列定义覆盖的部分所用的默认尺寸。
//
// 它决定没有 ht 属性的那些行有多高。丢掉它，整表会在 Excel 重新打开时
// 按主题字号换一次行高，肉眼可见。
type SheetFormat struct {
	// DefaultRowHeight 与 DefaultColWidth 单位分别是磅与字符宽，0 表示未写。
	DefaultRowHeight float64
	DefaultColWidth  float64
	// DyDescent 是默认字体的下伸部高度，Excel 用它算未显式给高行的行高。
	DyDescent float64
	// BaseColWidth 是列宽字符数基准，0 表示未写（此时由 Excel 取默认 8）。
	BaseColWidth int
	// OutlineLevelRow/Col 记录全表最大的分级显示层数。
	OutlineLevelRow int
	OutlineLevelCol int
	CustomHeight    bool
	ZeroHeight      bool
	ThickTop        bool
	ThickBottom     bool
}

// PageMargins 对应 pageMargins，六项单位均为英寸。
//
// 用指针挂在 Page 上是为了区分"文件没写"与"写成了 0"：
// 边距为 0 是合法设置，当成未写会让用户的零边距排版变成默认边距。
type PageMargins struct {
	Left   float64
	Right  float64
	Top    float64
	Bottom float64
	Header float64
	Footer float64
}

// PageSetup 对应 pageSetup 的属性。
//
// 数值型属性以 0 表示"文件未写"，写回时不产出该属性，由 Excel 套用它的默认。
// FitToWidth/FitToHeight 例外：OOXML 里显式的 0 表示"不限页数"，
// 因此这一对由 HasFit 决定是否连值一起写出。
type PageSetup struct {
	PaperSize   int
	Orientation string
	Scale       int
	Spacing     string
	// FirstPageNumber 为 0 表示"自动编号"，与未写等效。
	FirstPageNumber int
	PageOrder       string
	BlackAndWhite   bool
	Draft           bool
	// CellComments 取值 asDisplayed / atEnd / none，空表示未写。
	CellComments string
	// Errors 取值 displayed / blank / dash / NA，空表示未写。
	Errors string
	// HorizontalDPI 与 VerticalDPI 为 0 表示用打印机默认值。
	HorizontalDPI      int
	VerticalDPI        int
	UsePrinterDefaults bool

	// HasFit 表示文件确实写过 fitToWidth/fitToHeight，
	// 此时即使两者为 0（不限页数）也要原样写出。
	HasFit      bool
	FitToWidth  int
	FitToHeight int

	// PrinterSettings 是 pageSetup/@r:id 指向的打印机设置部件名，
	// HeadRef/FootRef 对应 @head 与 @foot 的页眉页脚图片部件。
	//
	// 存部件名而不是 rId：关系表由写侧按实际产出的部件重新生成，
	// 原文件里的 rId3 到了新包很可能指向别处，照抄会让 Excel 报修复。
	PrinterSettings string
	HeadRef         string
	FootRef         string

	// Extra 收纳本包未建模且不包含 r:id 的属性原文（以及未来新增的取值），
	// 写回时一并吐出，避免"不认识即丢弃"。
	Extra map[string]string
}

// PrintOptions 对应 printOptions：打印时附带的内容。
type PrintOptions struct {
	// GridLines 是是否打印网格线，与 View.ShowGridLines（是否显示）是两件事。
	GridLines bool
	// GridLinesSet 对应 gridLinesSet，OOXML 默认 true；显式写 0 才会连
	// 上面这个开关一起忽略。
	GridLinesSet bool
	// Headings 是是否打印 A/B/C 与 1/2/3 这些行列标题。
	Headings           bool
	HorizontalCentered bool
	VerticalCentered   bool
}

// HeaderFooter 对应 headerFooter 元素及其六个文本子元素。
//
// 文本里的 &L/&C/&R、&P/&N 等控制码原样保存，不做解析：
// 它们决定同一页眉内左右分段的格式，重新拼写只会引入差异。
type HeaderFooter struct {
	OddHeader   string
	OddFooter   string
	EvenHeader  string
	EvenFooter  string
	FirstHeader string
	FirstFooter string

	DifferentOddEven bool
	DifferentFirst   bool
	// ScaleWithDoc 与 AlignWithMargins 的 OOXML 默认值都是 true。
	ScaleWithDoc     bool
	AlignWithMargins bool
}

// SheetPr 是 sheetPr 上影响行为的开关（页签颜色在 Sheet.TabColor）。
type SheetPr struct {
	// FitToPage 决定 Excel 用 Scale 还是用 FitToWidth/FitToHeight 排版。
	FitToPage bool
	// SummaryBelow/SummaryRight 决定分级显示 +/- 按钮落在组的下方还是右侧。
	SummaryBelow bool
	SummaryRight bool
	// FilterMode 记录自动筛选按钮当前是否处于展示态。
	FilterMode bool
	// EnableCFACalculation 对应 enableFormatConditionsCalculation，默认 true。
	EnableCFACalculation bool
}

// PageBreak 是一条手动分页符，对应 rowBreaks/colBreaks 下的 brk。
type PageBreak struct {
	// ID 是 1-based 的行号或列号，即分页符所在的位置。
	ID int
	// Min/Max 是被断开的那一段的起止，语义随所属集合（行/列）而变。
	Min int
	Max int
	// Manual 对应 man 属性（注意反义：man="0" 表示自动分页）。
	Manual bool
	// NoEndCase 与 Standard 是 OOXML 的边界处理开关，默认 true。
	NoEndCase bool
	Standard  bool
}

// Page 是工作表的打印与分页设置集合。
//
// 各子字段为 nil 表示原文件没写过对应元素，写侧据此整段不产出，
// 让 Excel 套用它的默认值 —— 凭空写一组"我们以为的默认值"反而会
// 覆盖掉依赖主题与区域设置的真实默认。
type Page struct {
	Margins *PageMargins
	Setup   *PageSetup
	Options *PrintOptions
	// Footer 是页眉页脚，名字避开 Footer 以免与页脚文本字段混淆。
	Footer *HeaderFooter
	Sheet  *SheetPr

	RowBreaks []PageBreak
	ColBreaks []PageBreak
}

// HasContent 报告这份设置里是否还有任何需要产出的内容。
// 调用方据此决定要不要写 sheetPr 与打印元素。
func (p *Page) HasContent() bool {
	if p == nil {
		return false
	}
	return p.Margins != nil || p.Setup != nil || p.Options != nil ||
		p.Footer != nil || p.Sheet != nil ||
		len(p.RowBreaks) != 0 || len(p.ColBreaks) != 0
}
