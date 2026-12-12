package biff

import (
	"encoding/binary"
	"fmt"
	"math"

	"github.com/ZY2012303834/excel/model"
)

// sheetRef12 是工作簿全局里一张表的定位信息：名称 + 关系 ID + 可见性。
type sheetRef12 struct {
	name   string
	relID  string
	hidden uint32
}

// Decode12 把 XLSB（BIFF12）各部件字节解码为统一模型。
//
// wb / sst / styles 分别是 xl/workbook.bin、xl/sharedStrings.bin、xl/styles.bin
// 的原始字节（后两者可为 nil）。sheetData 按 BundleSh 里的 relId 取回对应工作表
// 部件字节，容器/关系解析交给调用方，本函数只管记录。
//
// 处理范围：多工作表、SST、数字/文本/布尔/错误单元格（含 RK、内联串、SST 引用）、
// 公式缓存值、XF/Fmt 数字格式（日期识别）、1904 日期制。
// 未覆盖：Ptg 公式反编译（读缓存值并挂 warning）、富文本运行、图形、批注。
func Decode12(wb, sst, styles []byte, sheetData func(relID string) ([]byte, bool)) (*model.Workbook, error) {
	if len(wb) == 0 {
		return nil, fmt.Errorf("biff: empty xlsb workbook part")
	}
	book := model.NewWorkbook()
	book.SourceFormat = model.FormatXLSB

	sheets := parseWorkbook12(wb, book)
	strs := parseSST12(sst)
	xfIfmt, custom := parseStyles12(styles)
	xfToStyle := buildStyles(book, xfIfmt, custom)

	if len(sheets) == 0 {
		// 没有 BundleSh：兜底一张空表，避免产出零表工作簿。
		if _, err := addSheet(book, "", 0); err != nil {
			return nil, err
		}
	}

	sawFormula := false
	for i, sr := range sheets {
		sh, err := addSheet(book, sr.name, i)
		if err != nil {
			return nil, err
		}
		if sheetData == nil {
			continue
		}
		data, ok := sheetData(sr.relID)
		if !ok || len(data) == 0 {
			continue // 部件缺失：保留空表，不让整簿失败
		}
		if gf := parseSheet12(data, sh, strs, xfToStyle); gf {
			sawFormula = true
		}
	}

	if sawFormula {
		book.AddWarning("xlsb formulas are read as their cached values; the Ptg expressions are not decompiled")
	}
	book.MarkClean()
	return book, nil
}

// parseWorkbook12 扫描工作簿全局，取 1904 标志与表清单（名称/relId/可见性）。
func parseWorkbook12(b []byte, book *model.Workbook) []sheetRef12 {
	var sheets []sheetRef12
	rd := newRec12(b)
	for !rd.done() {
		typ, body, ok := rd.next()
		if !ok {
			break
		}
		switch typ {
		case rt12WbProp:
			if len(body) >= 1 && body[0]&0x01 != 0 {
				book.DateSystem = model.Date1904
			}
		case rt12BundleSh:
			if sr, okp := parseBundleSh(body); okp {
				sheets = append(sheets, sr)
			}
		case rt12EndBundleShs:
			return sheets
		}
	}
	return sheets
}

// parseBundleSh 解析一张表：hsState(4)、dt(4)、relId(cch u32 + UTF-16)、名称(宽串)。
func parseBundleSh(body []byte) (sheetRef12, bool) {
	if len(body) < 12 {
		return sheetRef12{}, false
	}
	sr := sheetRef12{hidden: binary.LittleEndian.Uint32(body[0:])}
	relCch := int(binary.LittleEndian.Uint32(body[8:]))
	if relCch == 0xFFFFFFFF {
		// 无关系 ID：外部/对话框等非常规表，跳过。
		return sheetRef12{}, false
	}
	relBytes := relCch * 2
	pos := 12
	if pos+relBytes > len(body) {
		return sheetRef12{}, false
	}
	sr.relID = decodeUTF16LE(body[pos : pos+relBytes])
	pos += relBytes
	if name, _, ok := wideStr12(body[pos:]); ok {
		sr.name = name
	}
	return sr, true
}

// parseSST12 解出共享字符串表。逐项 0x0013，遇 0x00A0 结束；
// 中间的未来记录（BrtBeginFrt 等）按记录框自然跳过。
func parseSST12(b []byte) []string {
	if len(b) == 0 {
		return nil
	}
	var out []string
	rd := newRec12(b)
	for !rd.done() {
		typ, body, ok := rd.next()
		if !ok {
			break
		}
		switch typ {
		case rt12SSTItem:
			// 载荷首字节是保留/富文本标志，宽串从其后可解析。
			if len(body) >= 1 {
				if s, _, ook := wideStr12(body[1:]); ook {
					out = append(out, s)
				}
			}
		case rt12EndSst:
			return out
		}
	}
	return out
}

// parseStyles12 收集自定义格式码与单元格 XF 的 ifmt 列表（下标即 iStyleRef）。
// 只取 BeginCellXFs 组，避免 styleXfs/dxfs 的 XF 扰乱索引。
func parseStyles12(b []byte) ([]uint32, map[uint32]string) {
	custom := map[uint32]string{}
	var ifmts []uint32
	if len(b) == 0 {
		return ifmts, custom
	}
	rd := newRec12(b)
	for !rd.done() {
		typ, body, ok := rd.next()
		if !ok {
			break
		}
		switch typ {
		case rt12Fmt:
			if len(body) >= 2 {
				id := uint32(binary.LittleEndian.Uint16(body[0:]))
				if code, _, okc := wideStr12(body[2:]); okc {
					custom[id] = code
				}
			}
		case rt12BeginCellXFs:
			count := 0
			if len(body) >= 4 {
				count = int(binary.LittleEndian.Uint32(body[0:]))
			}
			for i := 0; i < count; i++ {
				t2, b2, ok2 := rd.next()
				if !ok2 {
					return ifmts, custom
				}
				if t2 == rt12XF && len(b2) >= 4 {
					ifmts = append(ifmts, uint32(binary.LittleEndian.Uint16(b2[2:])))
				}
			}
			return ifmts, custom // 单元格 XF 组读毕，后续 styleXfs 不再需要
		}
	}
	return ifmts, custom
}

// parseSheet12 解析一张工作表的单元格，填充 sh；返回是否遇到公式记录。
func parseSheet12(b []byte, sh *model.Sheet, sst []string, xfToStyle []uint32) bool {
	rd := newRec12(b)
	var curRow uint32
	hasPrev := false
	var prevCol uint32
	sawFormula := false

	for !rd.done() {
		typ, body, ok := rd.next()
		if !ok {
			break
		}

		// 短形式：补齐列字段并映射回完整形式，使后续偏移与完整形式一致。
		if typ >= rt12ShortMin && typ <= rt12ShortMax {
			col := uint32(0)
			if hasPrev {
				col = prevCol + 1
			}
			eff := make([]byte, 4+len(body))
			binary.LittleEndian.PutUint32(eff, col)
			copy(eff[4:], body)
			body = eff
			typ -= shortDelta
		}

		// 记录列（供紧随其后的短形式续接）——完整形式在前 4 字节带列。
		if typ >= rt12CellBlank && typ <= rt12FmlaError && len(body) >= 4 {
			prevCol = binary.LittleEndian.Uint32(body)
			hasPrev = true
		}

		switch typ {
		case rt12EndSheetData:
			return sawFormula
		case rt12RowHdr:
			if len(body) >= 4 {
				curRow = binary.LittleEndian.Uint32(body)
			}
			hasPrev = false
		case rt12CellRk:
			if len(body) >= 12 {
				setCell12(sh, curRow, body, model.NumberVal(DecodeRK(binary.LittleEndian.Uint32(body[8:]))), xfToStyle)
			}
		case rt12CellReal, rt12FmlaNum:
			if typ == rt12FmlaNum {
				sawFormula = true
			}
			if len(body) >= 16 {
				setCell12(sh, curRow, body, model.NumberVal(math.Float64frombits(binary.LittleEndian.Uint64(body[8:]))), xfToStyle)
			}
		case rt12CellBool, rt12FmlaBool:
			if typ == rt12FmlaBool {
				sawFormula = true
			}
			if len(body) >= 9 {
				setCell12(sh, curRow, body, model.BoolVal(body[8] != 0), xfToStyle)
			}
		case rt12CellError, rt12FmlaError:
			if typ == rt12FmlaError {
				sawFormula = true
			}
			if len(body) >= 9 {
				setCell12(sh, curRow, body, model.ErrorVal(mapXLSBError(body[8])), xfToStyle)
			}
		case rt12CellSt, rt12FmlaString:
			if typ == rt12FmlaString {
				sawFormula = true
			}
			if len(body) >= 8 {
				if s, _, ok := wideStr12(body[8:]); ok {
					setCell12(sh, curRow, body, model.StringVal(s), xfToStyle)
				}
			}
		case rt12CellIsst:
			if len(body) >= 12 {
				idx := int(binary.LittleEndian.Uint32(body[8:]))
				if idx >= 0 && idx < len(sst) {
					setCell12(sh, curRow, body, model.StringVal(sst[idx]), xfToStyle)
				}
			}
		}
	}
	return sawFormula
}

// setCell12 依据单元格头（列在 [0:4]、iStyleRef 在 [4:7]）写入一个值。
func setCell12(sh *model.Sheet, row uint32, body []byte, v model.CellValue, xfToStyle []uint32) {
	if v.Kind == model.CellString && v.Text == "" {
		return // 空文本不建格，与稀疏模型一致
	}
	col := int(binary.LittleEndian.Uint32(body))
	c := model.NewCell(int(row), col, v)
	if st := int(styleRefOf(body)); st >= 0 && st < len(xfToStyle) {
		c.StyleID = xfToStyle[st]
	}
	_ = sh.SetCell(c)
}

// mapXLSBError 把 BIFF12 错误码映射到模型错误枚举。
// 注意 XLSB 的错误码与 BIFF8 不同（见 MS-XLSB 2.5.116 BErr）。
func mapXLSBError(code uint8) model.CellErr {
	switch code {
	case 0x00:
		return model.CellErrNull
	case 0x07:
		return model.CellErrDivZero
	case 0x0F:
		return model.CellErrValue
	case 0x17:
		return model.CellErrRef
	case 0x1D:
		return model.CellErrName
	case 0x24:
		return model.CellErrNum
	case 0x2A:
		return model.CellErrNa
	default:
		return model.CellErrUnknown
	}
}
