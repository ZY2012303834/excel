package model

import (
	"strconv"
	"strings"
	"time"
)

// CellKind 是单元格的值类型。
//
// 注意 CellDate 只应作为写入侧的便捷值：Excel 存储层没有日期类型，
// 日期是"浮点序列号 + 日期数字格式"，因此 Reader 必须存成 CellNumber
// 并保留原始序列号，否则跨格式往返会丢数据（见 docs/architecture.md §6.3）。
type CellKind uint8

const (
	CellBlank CellKind = iota
	CellString
	CellNumber
	CellBoolean
	CellError
	CellDate
)

// String 返回类型名。
func (k CellKind) String() string {
	switch k {
	case CellString:
		return "string"
	case CellNumber:
		return "number"
	case CellBoolean:
		return "boolean"
	case CellError:
		return "error"
	case CellDate:
		return "date"
	default:
		return "blank"
	}
}

// CellErr 表示 Excel 的错误值。
//
// 类型名刻意不叫 CellError：同包内已有 CellKind 常量 CellError，重名会编译失败。
type CellErr uint8

const (
	CellErrNone    CellErr = iota
	CellErrDivZero         // #DIV/0!
	CellErrRef             // #REF!
	CellErrName            // #NAME?
	CellErrValue           // #VALUE!
	CellErrNull            // #NULL!
	CellErrNum             // #NUM!
	CellErrNa              // #N/A
	CellErrGetData         // #GET_DATA!
	CellErrConnect         // #CONNECT!
	CellErrSpill           // #SPILL!
	CellErrCalc            // #CALC!
	CellErrUnknown         // 无法识别的错误文本
)

var cellErrText = map[CellErr]string{
	CellErrDivZero: "#DIV/0!",
	CellErrRef:     "#REF!",
	CellErrName:    "#NAME?",
	CellErrValue:   "#VALUE!",
	CellErrNull:    "#NULL!",
	CellErrNum:     "#NUM!",
	CellErrNa:      "#N/A",
	CellErrGetData: "#GET_DATA!",
	CellErrConnect: "#CONNECT!",
	CellErrSpill:   "#SPILL!",
	CellErrCalc:    "#CALC!",
}

// String 返回 Excel 显示的错误文本。
func (e CellErr) String() string {
	if s, ok := cellErrText[e]; ok {
		return s
	}
	return "#ERROR!"
}

// ParseCellErr 把错误文本解析为 CellErr。
func ParseCellErr(s string) (CellErr, bool) {
	for e, text := range cellErrText {
		if strings.EqualFold(text, s) {
			return e, true
		}
	}
	return CellErrUnknown, false
}

// CellValue 是单元格的值。Kind 决定哪个字段有效。
type CellValue struct {
	Kind    CellKind
	Text    string
	Number  float64
	Boolean bool
	Err     CellErr
}

// BlankVal 构造空值。
func BlankVal() CellValue { return CellValue{Kind: CellBlank} }

// StringVal 构造文本值。
func StringVal(s string) CellValue { return CellValue{Kind: CellString, Text: s} }

// NumberVal 构造数值（含日期序列号）。
func NumberVal(f float64) CellValue { return CellValue{Kind: CellNumber, Number: f} }

// BoolVal 构造布尔值。
func BoolVal(b bool) CellValue { return CellValue{Kind: CellBoolean, Boolean: b} }

// ErrorVal 构造错误值。
func ErrorVal(e CellErr) CellValue { return CellValue{Kind: CellError, Err: e, Text: e.String()} }

// String 返回值的文本表示，供日志与 CSV 导出使用。
func (v CellValue) String() string {
	switch v.Kind {
	case CellString:
		return v.Text
	case CellNumber:
		return formatNumber(v.Number)
	case CellBoolean:
		if v.Boolean {
			return "TRUE"
		}
		return "FALSE"
	case CellError:
		return v.Err.String()
	case CellDate:
		return v.Text
	default:
		return ""
	}
}

func formatNumber(f float64) string {
	return strconv.FormatFloat(f, 'g', -1, 64)
}

// Cell 是一个单元格的完整信息。
type Cell struct {
	Row, Col  int
	Kind      CellKind
	Value     CellValue
	Formula   *Formula // nil 表示无公式
	StyleID   uint32
	Hyperlink *Hyperlink
	Comment   *Comment
}

// NewCell 构造位于 (row, col) 的单元格。
func NewCell(row, col int, v CellValue) *Cell {
	return &Cell{Row: row, Col: col, Kind: v.Kind, Value: v}
}

// Position 返回单元格坐标。
func (c *Cell) Position() Position { return Position{Row: c.Row, Col: c.Col} }

// IsEmpty 报告单元格是否既无值也无公式。
func (c *Cell) IsEmpty() bool {
	if c == nil {
		return true
	}
	return c.Kind == CellBlank && c.Formula == nil
}

// IsDate 报告该单元格是否携带日期格式。
func (c *Cell) IsDate(wb *Workbook) bool {
	if c == nil || wb == nil || wb.Styles == nil {
		return false
	}
	if c.Kind == CellDate {
		return true
	}
	return IsDateFormat(wb.Styles.FormatCode(c.StyleID))
}

// Time 把单元格解释为时间。数值按工作簿的日期系统换算。
func (c *Cell) Time(wb *Workbook) (time.Time, bool) {
	if c == nil || wb == nil {
		return time.Time{}, false
	}
	switch c.Kind {
	case CellNumber:
		if !c.IsDate(wb) {
			return time.Time{}, false
		}
		return wb.SerialToTime(c.Value.Number), true
	case CellDate:
		return wb.SerialToTime(c.Value.Number), true
	default:
		return time.Time{}, false
	}
}

// SetTime 写入时间：保存序列号并确保样式带日期格式。
func (c *Cell) SetTime(wb *Workbook, t time.Time) error {
	if wb == nil {
		return errNilWorkbook
	}
	c.Kind = CellNumber
	c.Value = NumberVal(wb.TimeToSerial(t))
	c.Value.Text = t.Format(time.RFC3339)
	if !IsDateFormat(wb.Styles.FormatCode(c.StyleID)) {
		st, _ := wb.Styles.Style(c.StyleID)
		st.NumFmtID = 0
		st.NumFmt = "yyyy-mm-dd"
		c.StyleID = wb.Styles.Intern(st)
	}
	return nil
}
