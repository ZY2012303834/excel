// Package excel 是多格式电子表格框架的统一入口。
//
// 本包只负责调度：识别格式、选择驱动、组织导入导出链路，
// 不实现任何 BIFF / OOXML / CSV 的解析细节。
// 用户通常只需要接触这一个包。
//
// 支持格式：XLS(BIFF5/8)、XLSX、XLSM、XLSB(BIFF12)、CSV/TSV，
// 以及 SpreadsheetML、HTML 等常见"伪装成 Excel"的来源。
//
// 基本用法：
//
//	wb, err := excel.Open("source.xlsx")
//	if err != nil {
//		return err
//	}
//	defer wb.Close()
//
//	sheet, err := wb.SheetByName("Sheet1")
//	if err != nil {
//		return err
//	}
//	for row := range sheet.IterRows() {
//		fmt.Println(row.Texts())
//	}
//
//	err = excel.Save(wb, "result.csv")
//
// 转换链路恒为 source.Reader -> model.Workbook -> target.Writer，
// 因此 N 种格式只需维护 N 个读取器与 N 个写入器。
//
// 并发约定：Workbook 及其 Sheet、RowStore 均不是并发安全的，
// 多 goroutine 访问同一工作簿需由调用方自行加锁。
package excel

import (
	"github.com/ZY2012303834/excel/model"
)

// 类型别名让根包与 model 包指向同一类型，用户可任选其一，无需转换。
//
// 之所以用别名而非新类型：若定义 `type Workbook model.Workbook`，
// 两个类型互不兼容，跨包传递就要写转换代码。
type (
	Workbook   = model.Workbook
	Sheet      = model.Sheet
	Row        = model.Row
	Cell       = model.Cell
	CellValue  = model.CellValue
	CellKind   = model.CellKind
	CellErr    = model.CellErr
	Formula    = model.Formula
	Style      = model.Style
	StyleTable = model.StyleTable
	Font       = model.Font
	Fill       = model.Fill
	Border     = model.Border
	Color      = model.Color
	Alignment  = model.Alignment
	Range      = model.Range
	Position   = model.Position
	Hyperlink  = model.Hyperlink
	Comment    = model.Comment
	Image      = model.Image
	Chart      = model.Chart
	Properties = model.Properties
	Format     = model.Format
	DateSystem = model.DateSystem
	RowStore   = model.RowStore
	RawPart    = model.RawPart
	PartStore  = model.PartStore

	ReadOptions    = model.ReadOptions
	WriteOptions   = model.WriteOptions
	ConvertOptions = model.ConvertOptions
	FormulaMode    = model.FormulaMode
	PreservePolicy = model.PreservePolicy
)

// 常用常量再导出，避免用户为了一个枚举值额外 import model 包。
const (
	FormatUnknown       = model.FormatUnknown
	FormatXLS           = model.FormatXLS
	FormatXLSX          = model.FormatXLSX
	FormatXLSM          = model.FormatXLSM
	FormatXLSB          = model.FormatXLSB
	FormatCSV           = model.FormatCSV
	FormatTSV           = model.FormatTSV
	FormatSpreadsheetML = model.FormatSpreadsheetML
	FormatHTML          = model.FormatHTML
	FormatODS           = model.FormatODS

	CellBlank  = model.CellBlank
	CellString = model.CellString
	CellNumber = model.CellNumber
	CellBool   = model.CellBoolean
	CellError  = model.CellError
	CellDate   = model.CellDate

	Date1900 = model.Date1900
	Date1904 = model.Date1904

	MaxRowIndex = model.MaxRowIndex
	MaxColIndex = model.MaxColIndex

	// PreserveBestEffort 保留策略跟着导出来：WithWritePreserve 收的就是这个枚举，
	// 让用户为一个档位额外 import model 包不值。
	PreserveBestEffort = model.PreserveBestEffort
	PreserveRaw        = model.PreserveRaw
	PreserveSkip       = model.PreserveSkip
)
