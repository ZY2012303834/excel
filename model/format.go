// Package model 定义跨格式统一的电子表格数据模型。
//
// 本包是依赖树的最底层：只允许依赖标准库与 excelerr，
// 不得 import 任何格式包（xls/xlsx/xlsm/xlsb/csv）、driver 包或根包 excel。
//
// 封装风格：结构体字段导出，配合 New* 构造器与必要的方法。
// 这样各格式驱动包才能跨包填充数据（详见 docs/architecture.md §6）。
package model

import "strings"

// Format 标识一种电子表格文件格式。
type Format uint8

const (
	// FormatUnknown 表示未能识别的格式。
	FormatUnknown       Format = iota
	FormatXLS                  // BIFF5/BIFF8 + OLE CFB 容器
	FormatXLSX                 // OOXML + ZIP/OPC
	FormatXLSM                 // OOXML + VBA 宏
	FormatXLSB                 // BIFF12 二进制 + OPC
	FormatCSV                  // 逗号分隔文本
	FormatTSV                  // 制表符分隔文本
	FormatSpreadsheetML        // Excel 2003 XML 工作簿
	FormatHTML                 // HTML 表格（常见的"伪装成 .xls"来源）
	FormatODS                  // OpenDocument 电子表格
)

// String 返回格式的小写名称，同时用作稳定标识。
func (f Format) String() string {
	switch f {
	case FormatXLS:
		return "xls"
	case FormatXLSX:
		return "xlsx"
	case FormatXLSM:
		return "xlsm"
	case FormatXLSB:
		return "xlsb"
	case FormatCSV:
		return "csv"
	case FormatTSV:
		return "tsv"
	case FormatSpreadsheetML:
		return "spreadsheetml"
	case FormatHTML:
		return "html"
	case FormatODS:
		return "ods"
	default:
		return "unknown"
	}
}

// Extension 返回带点的小写扩展名；未知格式返回空串。
func (f Format) Extension() string {
	switch f {
	case FormatUnknown:
		return ""
	default:
		return "." + f.String()
	}
}

// IsOOXML 报告该格式是否基于 OPC 容器（xlsx/xlsm/xlsb）。
// 注意返回 true 不代表内部部件相同：xlsb 用 BIFF12 二进制，另两者用 XML。
func (f Format) IsOOXML() bool {
	switch f {
	case FormatXLSX, FormatXLSM, FormatXLSB:
		return true
	default:
		return false
	}
}

// IsBIFF 报告该格式是否基于 BIFF 记录流（xls 用 BIFF5/8，xlsb 用 BIFF12）。
func (f Format) IsBIFF() bool {
	return f == FormatXLS || f == FormatXLSB
}

// HasMacros 报告该格式是否可携带 VBA 工程。
func (f Format) HasMacros() bool {
	return f == FormatXLSM || f == FormatXLS
}

// IsText 报告该格式是否为纯文本（无容器、无二进制记录）。
func (f Format) IsText() bool {
	return f == FormatCSV || f == FormatTSV
}

// SupportsMultipleSheets 报告该格式能否承载多个工作表。
func (f Format) SupportsMultipleSheets() bool {
	return !f.IsText() && f != FormatUnknown
}

// MaxRows 返回该格式的行数上限，0 表示不受格式限制。
func (f Format) MaxRows() int {
	switch f {
	case FormatXLS:
		return 65536
	default:
		return 0
	}
}

// MaxCols 返回该格式的列数上限，0 表示不受格式限制。
func (f Format) MaxCols() int {
	switch f {
	case FormatXLS:
		return 256
	default:
		return 0
	}
}

var extToFormat = map[string]Format{
	".xls":  FormatXLS,
	".xlsx": FormatXLSX,
	".xlsm": FormatXLSM,
	".xlsb": FormatXLSB,
	".csv":  FormatCSV,
	".tsv":  FormatTSV,
	".xml":  FormatSpreadsheetML,
	".html": FormatHTML,
	".htm":  FormatHTML,
	".ods":  FormatODS,
}

// FormatByExtension 仅依据扩展名给出建议格式。
//
// 它只用于写入时推断目标格式或读取时的同分判定，
// 绝不能作为格式识别的唯一依据（见 docs/architecture.md §8）。
func FormatByExtension(name string) (Format, bool) {
	ext := name
	if i := strings.LastIndexByte(name, '.'); i >= 0 {
		ext = name[i:]
	}
	f, ok := extToFormat[strings.ToLower(ext)]
	return f, ok
}

// ParseFormat 解析格式名称（不带点），如 "xlsx"、"CSV"。
func ParseFormat(s string) (Format, bool) {
	s = strings.ToLower(strings.TrimSpace(s))
	s = strings.TrimPrefix(s, ".")
	if s == "" {
		return FormatUnknown, false
	}
	for f := FormatXLS; f <= FormatODS; f++ {
		if f.String() == s {
			return f, true
		}
	}
	return FormatUnknown, false
}
