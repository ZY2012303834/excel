package model

// FormulaKind 区分普通公式、共享公式的主/从属单元格与数组公式。
type FormulaKind uint8

const (
	FormulaNormal       FormulaKind = iota
	FormulaSharedMaster             // 共享公式的持有者，Ref 给出覆盖区域
	FormulaSharedSlave              // 共享公式的从属单元格，表达式由主单元格偏移推导
	FormulaArray                    // 数组公式
)

// String 返回公式类型名。
func (k FormulaKind) String() string {
	switch k {
	case FormulaSharedMaster:
		return "shared-master"
	case FormulaSharedSlave:
		return "shared-slave"
	case FormulaArray:
		return "array"
	default:
		return "normal"
	}
}

// Formula 同时保存文本表达式与原始编译态字节。
//
// XLSX 存文本公式，而 XLS(BIFF8) 与 XLSB(BIFF12) 存的是 Ptg 字节码。
// 只有 Expression 时无法做同格式无损往返，因此 Raw 是必备字段
// （见 docs/architecture.md §6.4 与 §12）。
type Formula struct {
	// Expression 是去掉前导 '=' 的公式文本，如 "SUM(A1:A9)"。
	// 读取 XLSX 时已剥离 _xlfn. 前缀，写回时由驱动重新加上。
	Expression string

	// Raw 是该格式的原始编译态公式字节（BIFF Ptg 序列）。
	// 同格式往返时优先回写 Raw，避免解析-再生成的信息损失。
	Raw []byte

	// Ref 是数组公式或共享公式覆盖的区域引用，如 "A1:C3"。
	Ref string

	Kind     FormulaKind
	SharedID int // XLSX 共享公式的 si 属性；-1 表示无

	// Cached 是 Excel 上次计算并保存的结果。本库不做求值。
	Cached   CellValue
	HasCache bool
}

// NewFormula 构造普通公式。
func NewFormula(expr string) *Formula {
	return &Formula{Expression: trimEquals(expr), SharedID: -1, Kind: FormulaNormal}
}

// IsShared 报告是否为共享公式相关单元格。
func (f *Formula) IsShared() bool {
	return f != nil && (f.Kind == FormulaSharedMaster || f.Kind == FormulaSharedSlave)
}

// IsArray 报告是否为数组公式。
func (f *Formula) IsArray() bool { return f != nil && f.Kind == FormulaArray }

// Display 返回带前导 '=' 的公式文本。
func (f *Formula) Display() string {
	if f == nil {
		return ""
	}
	return "=" + f.Expression
}

func trimEquals(s string) string {
	if len(s) > 0 && s[0] == '=' {
		return s[1:]
	}
	return s
}
