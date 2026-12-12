package biff

import (
	"encoding/binary"
	"fmt"
	"math"
	"unicode/utf16"

	"github.com/ZY2012303834/excel/model"
)

// boundSheet 是 globals 里 BoundSheet8 记录给出的一张表的定位信息。
type boundSheet struct {
	name     string
	offset   uint32 // 该表 BOF 在 Workbook 流内的字节偏移
	hidden   uint8
	fallback bool // 无 BoundSheet 时合成的兜底表，允许从头重扫
}

// Decode 把一段 BIFF8 Workbook 流解码为统一模型。
//
// 处理范围：多工作表（BoundSheet8）、共享字符串表（SST + CONTINUE）、
// 数字/文本/布尔/错误单元格（NUMBER/RK/MULRK/LABELSST/BOOLERR/LABEL）、
// 公式的缓存值、以及 XF/FORMAT 带来的数字格式（用于日期识别）。
// 未覆盖：图形、批注、富文本样式（跳过其字节但仍取出纯文本）、
// Ptg 公式反编译（读成缓存值并挂一条 warning）。
func Decode(b []byte) (*model.Workbook, error) {
	if len(b) < recHeaderSize {
		return nil, fmt.Errorf("biff: workbook stream too short: %d", len(b))
	}
	wb := model.NewWorkbook()
	wb.SourceFormat = model.FormatXLS

	var sheets []boundSheet
	var sst []string
	var xfIfmt []uint32
	customFormats := map[uint32]string{}
	sawFormula := false

	rd := newReader(b, 0)
globals:
	for !rd.done() {
		r, ok, err := rd.next()
		if err != nil {
			return nil, err
		}
		if !ok {
			break
		}
		switch r.typ {
		case rtEOF:
			break globals
		case rtBoundSheet:
			bs, okp := parseBoundSheet(r.data)
			if okp {
				sheets = append(sheets, bs)
			}
		case rtSST:
			list, e := decodeSST(r.data, r.cont)
			if e != nil {
				return nil, e
			}
			sst = list
		case rtXF:
			// XF 头 [2:4] 是 ifmt（数字格式索引）；按出现顺序登记，
			// 使原始 ixfe 与本表下标对齐。
			if len(r.data) >= 4 {
				xfIfmt = append(xfIfmt, uint32(binary.LittleEndian.Uint16(r.data[2:])))
			}
		case rtFormat:
			if id, code, okp := parseFormat(r.data); okp {
				customFormats[id] = code
			}
		case rtDate1904:
			// 必须看值：xlwt 及部分 Excel 版本总是写这条记录但值为 0（仍是 1900 系统），
			// 只看记录存在会让全部日期列偏移 1462 天。
			if date1904Flag(r.data) {
				wb.DateSystem = model.Date1904
			}
		}
	}

	// 样式表：把每个 XF 的 ifmt 翻成 model.Style 并 Intern，
	// 得到 raw ixfe → styleID 的映射。
	xfToStyle := buildStyles(wb, xfIfmt, customFormats)

	if len(sheets) == 0 {
		// 没有 BoundSheet（异常或极简文件）：把 globals 之后的内容当作一张表。
		sheets = []boundSheet{{name: "Sheet1", offset: uint32(rd.pos), fallback: true}}
	}

	lostSST := 0
	for i, bs := range sheets {
		sh, err := addSheet(wb, bs.name, i)
		if err != nil {
			return nil, err
		}
		start := int(bs.offset)
		if start <= 0 || start >= len(b) {
			if !bs.fallback {
				// 坏偏移不做取模兜底：那会把解析器送到流中随机位置，产出静默的错数据。
				wb.AddWarning(fmt.Sprintf("xls: sheet %q has invalid stream offset %d; its content was skipped", bs.name, bs.offset))
				continue
			}
			// 兜底表且 globals 已扫到流尾：从流首重扫（单流极简文件的记录混在一起）。
			start = 0
		}
		gotFormula, lost, err := parseSheet(b, start, sh, sst, xfToStyle)
		if err != nil {
			return nil, err
		}
		lostSST += lost
		sawFormula = sawFormula || gotFormula
	}

	if lostSST > 0 {
		wb.AddWarning(fmt.Sprintf("xls: %d cell(s) reference a missing shared string and were skipped", lostSST))
	}
	if sawFormula {
		wb.AddWarning("xls formulas are read as their cached values; the Ptg expressions are not decompiled")
	}
	wb.MarkClean()
	return wb, nil
}

// parseBoundSheet 解析 BoundSheet8：[0:4] lbPlyPos、[4:6] hsState、[6] cch、
// [7] 编码标志、[8:] 名称（XLUnicodeString 头是 1 字节 cch，不是 2 字节）。
func parseBoundSheet(d []byte) (boundSheet, bool) {
	if len(d) < 8 {
		return boundSheet{}, false
	}
	off := binary.LittleEndian.Uint32(d[0:])
	cch := int(d[6])
	hidden := d[4] // hsState 低字节：0 可见、1 隐藏、2 深度隐藏
	utf16 := d[7] != 0
	name := ""
	if utf16 {
		end := 8 + cch*2
		if end > len(d) {
			end = len(d)
		}
		name = decodeUTF16LE(d[8:end])
	} else {
		end := 8 + cch
		if end > len(d) {
			end = len(d)
		}
		name = decodeLatin1(d[8:end])
	}
	return boundSheet{name: name, offset: off, hidden: hidden}, true
}

// date1904Flag 读取 DATE1904 记录的 2 字节布尔值（截断时宽容到 1 字节）。
func date1904Flag(d []byte) bool {
	switch {
	case len(d) >= 2:
		return binary.LittleEndian.Uint16(d) != 0
	case len(d) == 1:
		return d[0] != 0
	default:
		return false
	}
}

// parseFormat 解析 FORMAT 记录：[2] ifmt、其后一条 Unicode 串（跨 CONTINUE 已并入？
// FORMAT 一般不超长，这里只读主记录；超长格式代码极少见）。
func parseFormat(d []byte) (uint32, string, bool) {
	if len(d) < 2 {
		return 0, "", false
	}
	id := uint32(binary.LittleEndian.Uint16(d[0:]))
	s := newSegReader(d[2:], nil)
	code, ok := s.unicodeString()
	if !ok {
		return 0, "", false
	}
	return id, code, true
}

// buildStyles 依据 XF 的 ifmt 列表与自定义格式表，向样式表登记样式并返回 ixfe→styleID。
func buildStyles(wb *model.Workbook, ifmts []uint32, custom map[uint32]string) []uint32 {
	out := make([]uint32, len(ifmts))
	for i, ifmt := range ifmts {
		st := model.Style{NumFmtID: ifmt}
		if ifmt >= model.NumFmtCustomFrom {
			if code, ok := custom[ifmt]; ok {
				st.NumFmt = code
			}
		}
		out[i] = wb.Styles.Intern(st)
	}
	return out
}

// parseSheet 从给定偏移解析一张工作表的记录，填充 sh；返回是否遇到公式
// 以及因 SST 索引越界而丢掉的单元格数。
func parseSheet(b []byte, start int, sh *model.Sheet, sst []string, xfToStyle []uint32) (bool, int, error) {
	rd := newReader(b, start)
	sawFormula := false
	lost := 0
	for !rd.done() {
		r, ok, err := rd.next()
		if err != nil {
			return sawFormula, lost, err
		}
		if !ok {
			break
		}
		switch r.typ {
		case rtEOF:
			return sawFormula, lost, nil
		case rtLabelSST:
			if len(r.data) < 10 {
				continue
			}
			isst := int(binary.LittleEndian.Uint32(r.data[6:]))
			if isst < 0 || isst >= len(sst) {
				lost++ // 坏索引静默丢格会让缺数据不可观察，计入汇总 warning
				continue
			}
			setCell(sh, r.data, model.StringVal(sst[isst]), xfToStyle)
		case rtNumber:
			if len(r.data) < 14 {
				continue
			}
			setCell(sh, r.data, model.NumberVal(math.Float64frombits(binary.LittleEndian.Uint64(r.data[6:]))), xfToStyle)
		case rtRK:
			if len(r.data) < 10 {
				continue
			}
			setCell(sh, r.data, model.NumberVal(DecodeRK(binary.LittleEndian.Uint32(r.data[6:]))), xfToStyle)
		case rtMulRK:
			if err := parseMulRK(sh, r.data, xfToStyle); err != nil {
				return sawFormula, lost, err
			}
		case rtBoolErr:
			if len(r.data) < 8 {
				continue
			}
			var v model.CellValue
			if r.data[7] == 0 {
				v = model.BoolVal(r.data[6] != 0)
			} else {
				v = model.ErrorVal(mapBIFFError(r.data[6]))
			}
			setCell(sh, r.data, v, xfToStyle)
		case rtLabel:
			if len(r.data) < 8 {
				continue
			}
			cch := int(binary.LittleEndian.Uint16(r.data[6:]))
			body := r.data[8:]
			if len(body) < cch {
				cch = len(body)
			}
			setCell(sh, r.data, model.StringVal(decodeLatin1(body[:cch])), xfToStyle)
		case rtFormula:
			sawFormula = true
			if len(r.data) < 14 {
				continue
			}
			v, kind, okv := parseFormulaResult(r.data[6:14])
			if !okv {
				continue
			}
			if kind == frString {
				// 结果字符串在紧随其后的 STRING 记录里。
				s2, ok2, e2 := rd.next()
				if e2 != nil {
					return sawFormula, lost, e2
				}
				if ok2 && s2.typ == rtString {
					if txt, okt := parseStringRecord(s2); okt {
						setCell(sh, r.data, model.StringVal(txt), xfToStyle)
					}
				}
				continue
			}
			setCell(sh, r.data, v, xfToStyle)
		}
	}
	return sawFormula, lost, nil
}

// parseMulRK 解析连续 RK 单元格：rw、colFirst、[ixfe,rk]*、colLast。
func parseMulRK(sh *model.Sheet, d []byte, xfToStyle []uint32) error {
	if len(d) < 6 {
		return nil
	}
	row := int(binary.LittleEndian.Uint16(d[0:]))
	colFirst := int(binary.LittleEndian.Uint16(d[2:]))
	body := d[4 : len(d)-2] // 去掉行、colFirst、colLast
	if len(body)%6 != 0 {
		return nil
	}
	for i := 0; i+6 <= len(body); i += 6 {
		col := colFirst + i/6
		ixfe := int(binary.LittleEndian.Uint16(body[i:]))
		rk := binary.LittleEndian.Uint32(body[i+2:])
		setCellAt(sh, row, col, ixfe, model.NumberVal(DecodeRK(rk)), xfToStyle)
	}
	return nil
}

// parseStringRecord 解析 STRING 记录（公式结果串）：rw、col、ixfe、Unicode 串。
func parseStringRecord(r record) (string, bool) {
	if len(r.data) < 6 {
		return "", false
	}
	s := newSegReader(r.data[6:], r.cont)
	return s.unicodeString()
}

type formulaKind uint8

const (
	frNumber formulaKind = iota
	frString
	frBool
	frErr
)

// parseFormulaResult 解读 FORMULA 记录里 8 字节的缓存结果变体。
func parseFormulaResult(res []byte) (model.CellValue, formulaKind, bool) {
	switch {
	case res[6] == 0xFF && res[7] == 0xFF:
		return model.CellValue{}, frString, true
	case res[6] == 0xFF && res[7] == 0x00:
		return model.BoolVal(res[0] != 0), frBool, true
	case res[6] == 0xFF && res[7] == 0x02:
		return model.ErrorVal(mapBIFFError(res[0])), frErr, true
	case res[6] == 0xFF && res[7] == 0x03:
		return model.StringVal(""), frString, true // 空串结果
	default:
		return model.NumberVal(math.Float64frombits(binary.LittleEndian.Uint64(res))), frNumber, true
	}
}

// setCell 用记录前 6 字节（rw,col,ixfe）作为坐标与样式写入一个值。
func setCell(sh *model.Sheet, d []byte, v model.CellValue, xfToStyle []uint32) {
	row := int(binary.LittleEndian.Uint16(d[0:]))
	col := int(binary.LittleEndian.Uint16(d[2:]))
	ixfe := int(binary.LittleEndian.Uint16(d[4:]))
	setCellAt(sh, row, col, ixfe, v, xfToStyle)
}

func setCellAt(sh *model.Sheet, row, col, ixfe int, v model.CellValue, xfToStyle []uint32) {
	if v.Kind == model.CellString && v.Text == "" {
		return // 空文本不建格，与稀疏模型一致
	}
	c := model.NewCell(row, col, v)
	if ixfe >= 0 && ixfe < len(xfToStyle) {
		c.StyleID = xfToStyle[ixfe]
	}
	_ = sh.SetCell(c) // 越界坐标由模型拒绝，这里不因个别坏格整体失败
}

// mapBIFFError 把 BIFF 8 位错误码映射到模型错误枚举。
func mapBIFFError(code uint8) model.CellErr {
	switch code {
	case 0x00:
		return model.CellErrNull
	case 0x07:
		return model.CellErrDivZero
	case 0x08:
		return model.CellErrValue
	case 0x09:
		return model.CellErrRef
	case 0x0A:
		return model.CellErrName
	case 0x0B:
		return model.CellErrNum
	case 0x0C:
		return model.CellErrNa
	default:
		return model.CellErrUnknown
	}
}

// addSheet 用 BoundSheet 名建表，非法或重名时退化为 SheetN。
func addSheet(wb *model.Workbook, name string, i int) (*model.Sheet, error) {
	if name != "" {
		if sh, err := wb.AddSheet(name); err == nil {
			return sh, nil
		}
	}
	// 名称为空或撞了 Excel 命名限制：给一个稳定且唯一的兜底名。
	for n := 0; n < 1000; n++ {
		cand := fmt.Sprintf("Sheet%d", i+1+n)
		if sh, err := wb.AddSheet(cand); err == nil {
			return sh, nil
		}
	}
	return nil, fmt.Errorf("biff: cannot name sheet %d", i)
}

func decodeUTF16LE(b []byte) string {
	units := make([]uint16, 0, len(b)/2)
	for i := 0; i+1 < len(b); i += 2 {
		units = append(units, binary.LittleEndian.Uint16(b[i:]))
	}
	return string(utf16.Decode(units))
}

func decodeLatin1(b []byte) string {
	rs := make([]rune, len(b))
	for i, c := range b {
		rs[i] = rune(c)
	}
	return string(rs)
}
