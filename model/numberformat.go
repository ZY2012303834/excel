package model

import "strings"

// NumberFormat 描述一个数字格式。ID <= 163 为内置格式（Code 可为空），
// 自定义格式在 BIFF8 与 OOXML 中均从 164 起分配。
type NumberFormat struct {
	ID   uint32
	Code string
}

// 常用内置格式 ID。
const (
	NumFmtGeneral    uint32 = 0
	NumFmtInteger    uint32 = 1
	NumFmtDecimal1   uint32 = 2
	NumFmtThousand1  uint32 = 4
	NumFmtPercent0   uint32 = 9
	NumFmtPercent1   uint32 = 10
	NumFmtDate1      uint32 = 14
	NumFmtDate2      uint32 = 15
	NumFmtDate3      uint32 = 16
	NumFmtDate4      uint32 = 17
	NumFmtTime1      uint32 = 18
	NumFmtTime2      uint32 = 20
	NumFmtDateTime   uint32 = 22
	NumFmtTime3      uint32 = 45
	NumFmtTime4      uint32 = 46
	NumFmtCustomFrom uint32 = 164
)

var builtinNumFmts = map[uint32]string{
	0:  "General",
	1:  "0",
	2:  "0.00",
	3:  "#,##0",
	4:  "#,##0.00",
	5:  "$#,##0_);($#,##0)",
	6:  "$#,##0_);[Red]($#,##0)",
	7:  "$#,##0.00_);($#,##0.00)",
	8:  "$#,##0.00_);[Red]($#,##0.00)",
	9:  "0%",
	10: "0.00%",
	11: "0.00E+00",
	12: "# ?/?",
	13: "# ??/??",
	14: "m/d/yy",
	15: "d-mmm-yy",
	16: "d-mmm",
	17: "mmm-yy",
	18: "h:mm AM/PM",
	19: "h:mm:ss AM/PM",
	20: "h:mm",
	21: "h:mm:ss",
	22: "m/d/yy h:mm",
	37: "#,##0_);(#,##0)",
	38: "#,##0_);[Red](#,##0)",
	39: "#,##0.00_);(#,##0.00)",
	40: "#,##0.00_);[Red](#,##0.00)",
	45: "mm:ss",
	46: "h:[mm]:ss",
	47: "mm:ss.0",
	48: "##0.0E+0",
	49: "@",
	57: "h:mm:ss AM/PM",
}

// BuiltinNumFmt 返回内置格式代码；非内置 ID 返回 ok=false。
func BuiltinNumFmt(id uint32) (string, bool) {
	code, ok := builtinNumFmts[id]
	return code, ok
}

// IsBuiltinNumFmt 报告该 ID 是否落在内置保留区。规范定义 0~163 为内置（含空洞），
// 自定义格式从 164 起分配。
func IsBuiltinNumFmt(id uint32) bool {
	return id < NumFmtCustomFrom
}

// builtinIDForCode 反查内置格式 ID；多个 ID 共享同一代码时返回最小者，
// 以保证去重结果确定。
func builtinIDForCode(code string) (uint32, bool) {
	var best uint32
	found := false
	for id, c := range builtinNumFmts {
		if c != code {
			continue
		}
		if !found || id < best {
			best, found = id, true
		}
	}
	return best, found
}

// BuiltinIDForCode 反查内置格式代码对应的 ID，供写侧判断
// "这条格式声明是不是多余"：内置区已有同一代码时不该再占一个自定义槽位。
func BuiltinIDForCode(code string) (uint32, bool) {
	return builtinIDForCode(code)
}

// 日期/时间令牌。用于从格式代码推断"这是不是日期格式"。
var timeBrackets = map[string]bool{
	"h": true, "hh": true, "m": true, "mm": true, "s": true, "ss": true,
	"[h]": true, "[m]": true, "[s]": true,
	"[hh]": true, "[mm]": true, "[ss]": true,
}

// IsDateFormat 依据格式代码启发式判断其是否为日期或时间格式。
//
// Excel 存储层没有日期类型，日期就是带日期格式的浮点序列号，
// 因此"是否日期"只能由格式代码推导（见 docs/architecture.md §6.3）。
// 该判断刻意保守：无法确定时返回 false，宁可当数字也不误判。
func IsDateFormat(code string) bool {
	if code == "" || code == "General" || code == "@" {
		return false
	}
	residue := stripFormatLiterals(code)
	for i := 0; i < len(residue); i++ {
		switch residue[i] {
		case 'y', 'Y', 'd', 'D', 'h', 'H', 's', 'S', 'm', 'M':
			return true
		}
	}
	return false
}

// stripFormatLiterals 去掉格式代码中不构成日期/时间令牌的文本，
// 包括引号字面量、\ 转义、_ 占位，以及 [Red]、[>=100] 一类的非时间方括号项。
func stripFormatLiterals(code string) string {
	var b strings.Builder
	for i := 0; i < len(code); {
		switch c := code[i]; c {
		case '"', '\'':
			// 跳过引号字面量
			i++
			for i < len(code) && code[i] != c {
				i++
			}
			i++
		case '\\':
			i += 2
		case '_':
			i += 2
		case '[':
			j := strings.IndexByte(code[i:], ']')
			if j < 0 {
				i++
				continue
			}
			item := strings.ToLower(code[i : i+j+1])
			if timeBrackets[item] {
				b.WriteString(item)
			}
			i += j + 1
		default:
			b.WriteByte(c)
			i++
		}
	}
	return b.String()
}
