package model

import (
	"iter"
	"strings"

	excelerr "github.com/ZY2012303834/excel/errors"
)

// SheetState 是工作表可见性。
type SheetState uint8

const (
	SheetVisible SheetState = iota
	SheetHidden
	SheetVeryHidden
)

// String 返回可见性名称。
func (s SheetState) String() string {
	switch s {
	case SheetHidden:
		return "hidden"
	case SheetVeryHidden:
		return "veryHidden"
	default:
		return "visible"
	}
}

// 活动窗格位置。
const (
	PaneBottomRight uint8 = iota
	PaneTopRight
	PaneBottomLeft
	PaneTopLeft
)

// 窗格状态。
const (
	PaneFrozen uint8 = iota
	PaneSplit
)

// PaneInfo 描述冻结或拆分窗格。
type PaneInfo struct {
	XSplit      int
	YSplit      int
	TopLeftCell string
	ActivePane  uint8
	State       uint8 // PaneFrozen / PaneSplit
}

// ColumnInfo 是一段连续列的列宽与格式设置（对应 OOXML 的 col 元素）。
type ColumnInfo struct {
	Min          int // 0-based，含
	Max          int // 0-based，含
	Width        float64
	CustomWidth  bool
	Hidden       bool
	OutlineLevel int
	BestFit      bool
	StyleID      uint32
}

// Sheet 是一个工作表的统一表示。
type Sheet struct {
	Name  string
	Index int
	State SheetState

	Rows RowStore

	Merged     []Range
	Columns    []ColumnInfo
	FreezePane *PaneInfo
	AutoFilter *AutoFilter

	Dimensions    Range
	HasDimensions bool

	Hyperlinks         []*Hyperlink
	Images             []*Image
	Charts             []*Chart
	Validations        []*DataValidation
	ConditionalFormats []*ConditionalFormat
	DefinedNames       []DefinedName
	Protection         *SheetProtection

	View     *View
	Format   *SheetFormat
	Page     *Page
	TabColor Color

	// Dirty 表示本表的内容或格式被改动过（自 Workbook.MarkClean 起算）。
	// 写侧用它仲裁「本表对应的 worksheet 部件是按原字节回写还是重建」：
	// 未脏且读侧标了部分映射的表走原字节，一旦脏了就必须重建 ——
	// 用户的改动比模型表达不全的那部分保真更重要。
	// 只追踪经由本包方法的修改，语义见 Workbook.Dirty。
	Dirty bool

	// RawParts 保存本表相关但无法映射到统一模型的原始部件，
	// 用于往返保真（见 docs/architecture.md §13）。
	RawParts map[string]*RawPart
}

// NewSheet 创建以 name 命名的工作表，使用内存行存储。
func NewSheet(name string, index int) *Sheet {
	return &Sheet{
		Name:  name,
		Index: index,
		State: SheetVisible,
		Rows:  NewMemRowStore(),
		View:  NewView(),

		RawParts: make(map[string]*RawPart),
	}
}

// NewSheetWithStore 创建使用指定行存储的工作表。
func NewSheetWithStore(name string, index int, store RowStore) *Sheet {
	s := NewSheet(name, index)
	if store != nil {
		s.Rows = store
	}
	return s
}

// MarkDirty 声明本表被绕过本包方法的修改改动过。
//
// 典型场景：从 Rows.Row(i) 拿到 *Row 后直接改 Cell，或给
// Merged / Columns 追加元素。这些入口不经过表级方法，需自行调用。
func (s *Sheet) MarkDirty() {
	if s != nil {
		s.Dirty = true
	}
}

// EnsureView 返回可写的窗口设置，未创建时给出带 OOXML 默认值的一份。
// 直接改返回值的字段属于绕过表级方法，需自行 MarkDirty。
func (s *Sheet) EnsureView() *View {
	if s.View == nil {
		s.View = NewView()
	}
	return s.View
}

// EnsurePage 返回可写的打印设置，未创建时给出全空的一份。
// 各子字段仍为 nil 时写侧整段不产出，因此"建了但没填"与"没建"等效。
func (s *Sheet) EnsurePage() *Page {
	if s.Page == nil {
		s.Page = &Page{}
	}
	return s.Page
}

// Cell 返回指定坐标的单元格，不存在时返回 nil。
func (s *Sheet) Cell(row, col int) *Cell {
	if s == nil || s.Rows == nil {
		return nil
	}
	r, ok := s.Rows.Row(row)
	if !ok {
		return nil
	}
	return r.Cell(col)
}

// Value 返回指定坐标的值，空位返回空值。
func (s *Sheet) Value(row, col int) CellValue {
	c := s.Cell(row, col)
	if c == nil {
		return BlankVal()
	}
	return c.Value
}

// SetCell 写入单元格并维护数据维度。
func (s *Sheet) SetCell(c *Cell) error {
	if c == nil {
		return excelerr.New(excelerr.CodeInvalidCell, "nil cell")
	}
	if c.Row < 0 || c.Row > MaxRowIndex {
		return excelerr.OutOfRange("row", c.Row, MaxRowIndex)
	}
	if c.Col < 0 || c.Col > MaxColIndex {
		return excelerr.OutOfRange("column", c.Col, MaxColIndex)
	}
	if s.Rows == nil {
		s.Rows = NewMemRowStore()
	}
	r, ok := s.Rows.Row(c.Row)
	if !ok {
		r = NewRow(c.Row)
		if err := s.Rows.SetRow(c.Row, r); err != nil {
			return err
		}
	}
	r.SetCell(c.Col, c)
	s.Dirty = true
	s.trackDimension(c.Row, c.Col)
	return nil
}

// SetValue 写入一个值，必要时沿用该位置已有单元格的样式。
func (s *Sheet) SetValue(row, col int, v CellValue) error {
	c := s.Cell(row, col)
	if c == nil {
		c = NewCell(row, col, v)
		return s.SetCell(c)
	}
	c.Kind = v.Kind
	c.Value = v
	s.Dirty = true
	return nil
}

// SetString 是写入文本的便捷方法。
func (s *Sheet) SetString(row, col int, text string) error {
	return s.SetValue(row, col, StringVal(text))
}

// SetNumber 是写入数值的便捷方法。
func (s *Sheet) SetNumber(row, col int, num float64) error {
	return s.SetValue(row, col, NumberVal(num))
}

// TrackCell 把坐标并入本表的数据维度盒，但不登记单元格本身。
//
// 读取器在行末统一把整行写进行存储，这里只让维度盒跟上已出现的格子，
// 避免为合并维度而重复建行、重复置脏。
func (s *Sheet) TrackCell(row, col int) {
	if s == nil {
		return
	}
	s.trackDimension(row, col)
}

func (s *Sheet) trackDimension(row, col int) {
	if !s.HasDimensions {
		s.Dimensions = Range{
			From: Position{row, col},
			To:   Position{row, col},
		}
		s.HasDimensions = true
		return
	}
	if row < s.Dimensions.From.Row {
		s.Dimensions.From.Row = row
	}
	if col < s.Dimensions.From.Col {
		s.Dimensions.From.Col = col
	}
	if row > s.Dimensions.To.Row {
		s.Dimensions.To.Row = row
	}
	if col > s.Dimensions.To.Col {
		s.Dimensions.To.Col = col
	}
}

// IterRows 按行号升序遍历存在的行。
//
// 方法名不叫 Rows：字段 Rows 已占用该名字，Go 不允许结构体字段与方法重名。
func (s *Sheet) IterRows() iter.Seq[*Row] {
	if s == nil || s.Rows == nil {
		return func(func(*Row) bool) {}
	}
	return s.Rows.Iter()
}

// MaxRow 返回最后一个有数据的行号，空表返回 -1。
func (s *Sheet) MaxRow() int {
	if s == nil || s.Rows == nil {
		return -1
	}
	last := -1
	for r := range s.Rows.Iter() {
		if r.Index > last {
			last = r.Index
		}
	}
	return last
}

// MaxCol 返回最后一个有数据的列号，空表返回 -1。
func (s *Sheet) MaxCol() int {
	if s == nil || s.Rows == nil {
		return -1
	}
	last := -1
	for r := range s.Rows.Iter() {
		if c := r.LastCol(); c > last {
			last = c
		}
	}
	return last
}

// AddMerged 追加一个合并区域，重复与越界会被拒绝。
func (s *Sheet) AddMerged(r Range) error {
	ref := r.String()
	for _, exist := range s.Merged {
		if exist.String() == ref {
			return nil
		}
	}
	s.Merged = append(s.Merged, r)
	s.Dirty = true
	return nil
}

// ValueWithMerge 返回 (row, col) 的取值；若该格落在某个合并区域内但不是
// 左上角锚点，回取锚点格的值。
//
// 合并单元格只有锚点存有值，其余格子是空的：直接 Value()/Cell() 取非
// 锚点得到空值，按固定行取合并标题时就会丢内容。
//
// 这里只读，绝不回填进模型——回填会把每个被合并格都置脏，破坏
// 「未脏部件按原字节回写」的保真路径。合并少时线性扫描开销可忽。
func (s *Sheet) ValueWithMerge(row, col int) CellValue {
	if s == nil {
		return BlankVal()
	}
	if c := s.Cell(row, col); c != nil && c.Kind != CellBlank {
		return c.Value
	}
	// 本格为空（不存在或显式空值）：若处在合并区域，回取左上角锚点的值。
	if rng, ok := s.mergeCovering(row, col); ok {
		if a := s.Cell(rng.From.Row, rng.From.Col); a != nil {
			return a.Value
		}
	}
	return BlankVal()
}

// mergeCovering 返回第一个覆盖 (row,col) 的合并区域。
func (s *Sheet) mergeCovering(row, col int) (Range, bool) {
	if s == nil {
		return Range{}, false
	}
	for _, r := range s.Merged {
		if r.Contains(row, col) {
			return r, true
		}
	}
	return Range{}, false
}

// SetColumn 记录一段列的宽度与格式设置。
func (s *Sheet) SetColumn(info ColumnInfo) error {
	if info.Min < 0 || info.Min > MaxColIndex {
		return excelerr.OutOfRange("column", info.Min, MaxColIndex)
	}
	if info.Max < info.Min {
		info.Max = info.Min
	}
	if info.Max > MaxColIndex {
		info.Max = MaxColIndex
	}
	s.Columns = append(s.Columns, info)
	s.Dirty = true
	return nil
}

// ColumnAt 返回作用于指定列的设置，未设置时返回 ok=false。
func (s *Sheet) ColumnAt(col int) (ColumnInfo, bool) {
	for _, c := range s.Columns {
		if col >= c.Min && col <= c.Max {
			return c, true
		}
	}
	return ColumnInfo{}, false
}

// CellCount 统计本表实际存在的单元格数（跳过 nil 空洞）。
//
// 单独放在表级而不只提供 Workbook 级的聚合：读取器要按表累计资源上限，
// 反复调用 Workbook.CellCount 会把代价放大成 表数 × 全簿格数。
func (s *Sheet) CellCount() int {
	if s == nil || s.Rows == nil {
		return 0
	}
	n := 0
	for r := range s.Rows.Iter() {
		for _, c := range r.Cells {
			if c != nil {
				n++
			}
		}
	}
	return n
}

// validateSheetName 检查 Excel 的工作表命名限制。
func validateSheetName(name string) error {
	if name == "" {
		return excelerr.New(excelerr.CodeInvalidSheetName, "sheet name is empty")
	}
	if len([]rune(name)) > 31 {
		return excelerr.New(excelerr.CodeInvalidSheetName, "sheet name longer than 31 characters: "+name)
	}
	if strings.ContainsAny(name, "[]:*?/\\") {
		return excelerr.New(excelerr.CodeInvalidSheetName, "sheet name contains illegal character: "+name)
	}
	if strings.HasPrefix(name, "'") || strings.HasSuffix(name, "'") {
		return excelerr.New(excelerr.CodeInvalidSheetName, "sheet name cannot start or end with apostrophe: "+name)
	}
	return nil
}
