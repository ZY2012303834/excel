package model

// Row 是一行的数据与元信息。
//
// Cells 按列号索引，允许存在 nil 空洞（稀疏列不分配结构体）。
type Row struct {
	Index        int // 0-based 行号
	Cells        []*Cell
	Height       float64
	CustomHeight bool
	Hidden       bool
	OutlineLevel int
	StyleID      uint32
	CustomFormat bool
}

// NewRow 构造指定行号的空行。
func NewRow(index int) *Row {
	return &Row{Index: index}
}

// Cell 返回指定列的单元格，不存在时返回 nil。
func (r *Row) Cell(col int) *Cell {
	if r == nil || col < 0 || col >= len(r.Cells) {
		return nil
	}
	return r.Cells[col]
}

// SetCell 写入单元格，必要时扩展 Cells 切片。
func (r *Row) SetCell(col int, c *Cell) {
	if col < 0 {
		return
	}
	if col >= len(r.Cells) {
		grow := make([]*Cell, col+1)
		copy(grow, r.Cells)
		r.Cells = grow
	}
	if c != nil {
		c.Row = r.Index
		c.Col = col
	}
	r.Cells[col] = c
}

// Len 返回已分配的列槽位数（含空洞）。
func (r *Row) Len() int {
	if r == nil {
		return 0
	}
	return len(r.Cells)
}

// LastCol 返回最后一个非空单元格的列号，空行返回 -1。
func (r *Row) LastCol() int {
	if r == nil {
		return -1
	}
	for i := len(r.Cells) - 1; i >= 0; i-- {
		if r.Cells[i] != nil && !r.Cells[i].IsEmpty() {
			return i
		}
	}
	return -1
}

// Values 按列顺序返回值切片，空洞以空值填充。
func (r *Row) Values() []CellValue {
	last := r.LastCol()
	if last < 0 {
		return nil
	}
	out := make([]CellValue, last+1)
	for i := 0; i <= last; i++ {
		if c := r.Cell(i); c != nil {
			out[i] = c.Value
		} else {
			out[i] = BlankVal()
		}
	}
	return out
}

// Texts 按列顺序返回文本表示，供 CSV 导出与调试使用。
func (r *Row) Texts() []string {
	vals := r.Values()
	out := make([]string, len(vals))
	for i, v := range vals {
		out[i] = v.String()
	}
	return out
}
