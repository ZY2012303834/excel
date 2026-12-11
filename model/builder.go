package model

import (
	"time"

	excelerr "github.com/ZY2012303834/excel/errors"
)

var errNilWorkbook = excelerr.New(excelerr.CodeInvalidFile, "workbook is nil")

// CellValueOf 把 Go 值转换为 CellValue，供导入与批量写入使用。
//
// 支持 string / 各整型与浮点 / bool / time.Time / *time.Time / error / nil。
// 无法识别的类型返回 CellString 形式，保证不静默丢数据。
func CellValueOf(v any) CellValue {
	switch x := v.(type) {
	case nil:
		return BlankVal()
	case string:
		if x == "" {
			return BlankVal()
		}
		return StringVal(x)
	case *string:
		if x == nil {
			return BlankVal()
		}
		return StringVal(*x)
	case bool:
		return BoolVal(x)
	case float64:
		return NumberVal(x)
	case float32:
		return NumberVal(float64(x))
	case int:
		return NumberVal(float64(x))
	case int8:
		return NumberVal(float64(x))
	case int16:
		return NumberVal(float64(x))
	case int32:
		return NumberVal(float64(x))
	case int64:
		return NumberVal(float64(x))
	case uint:
		return NumberVal(float64(x))
	case uint8:
		return NumberVal(float64(x))
	case uint16:
		return NumberVal(float64(x))
	case uint32:
		return NumberVal(float64(x))
	case uint64:
		return NumberVal(float64(x))
	case time.Time:
		return StringVal(x.Format(time.RFC3339))
	case *time.Time:
		if x == nil {
			return BlankVal()
		}
		return StringVal(x.Format(time.RFC3339))
	case CellValue:
		return x
	case *Cell:
		if x == nil {
			return BlankVal()
		}
		return x.Value
	default:
		return StringVal(formatAny(x))
	}
}

// SetCellValue 向指定工作表写入一个 Go 值。
func (w *Workbook) SetCellValue(sheet string, row, col int, v any) error {
	s, err := w.SheetByName(sheet)
	if err != nil {
		return err
	}
	return s.SetValue(row, col, CellValueOf(v))
}

// SetFormula 写入带公式的单元格。缓存值可传 nil。
func (s *Sheet) SetFormula(row, col int, expr string, styleID uint32, cached *CellValue) error {
	if row < 0 || row > MaxRowIndex {
		return excelerr.OutOfRange("row", row, MaxRowIndex)
	}
	if col < 0 || col > MaxColIndex {
		return excelerr.OutOfRange("column", col, MaxColIndex)
	}
	f := NewFormula(expr)
	c := NewCell(row, col, BlankVal())
	c.Formula = f
	c.StyleID = styleID
	if cached != nil {
		c.Kind = cached.Kind
		c.Value = *cached
		f.Cached = *cached
		f.HasCache = true
	}
	return s.SetCell(c)
}

// AddHyperlink 把超链接挂到目标单元格；目标不存在时先创建空单元格。
func (s *Sheet) AddHyperlink(row, col int, link Hyperlink) error {
	c := s.Cell(row, col)
	if c == nil {
		c = NewCell(row, col, StringVal(link.Target))
		if err := s.SetCell(c); err != nil {
			return err
		}
	}
	cp := link
	c.Hyperlink = &cp
	s.Hyperlinks = append(s.Hyperlinks, &cp)
	return nil
}
