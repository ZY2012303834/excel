package biff

import (
	"encoding/binary"
)

// BIFF12（.xlsb）记录类型常量。
//
// 与 BIFF8 是两套编号：XLSB 记录头由「变长类型 + 变长长度」组成（见 record12
// 的 readType/readLen），单元格记录用一组小整数 opcode，且不存在 CONTINUE 分段
// ——记录长度是变长 28 位整数，串与富文本都完整落在单条记录里。
const (
	// 通用
	rt12EOF = 0x000A

	// 工作簿全局（xl/workbook.bin）
	rt12WbProp       = 0x0099 // 含 fDate1904（body[0]&0x01）
	rt12BundleSh     = 0x009C // 每张表：状态、relId、名称
	rt12EndBundleShs = 0x0090

	// 共享字符串表（xl/sharedStrings.bin，独立部件）
	rt12BeginSst = 0x009F
	rt12SSTItem  = 0x0013
	rt12EndSst   = 0x00A0

	// 样式表（xl/styles.bin，独立部件）
	rt12BeginFmts    = 0x0267
	rt12Fmt          = 0x002C // 自定义数字格式：[2]ifmt + 宽串
	rt12BeginCellXFs = 0x0269 // 单元格 XF 组，iStyleRef 索引这一组
	rt12XF           = 0x002F // XF：ifmt 在 [2:4]

	// 工作表（xl/worksheets/*.bin）
	rt12BeginSheet     = 0x0081
	rt12EndSheet       = 0x0082
	rt12WsProp         = 0x0093
	rt12WsDim          = 0x0094
	rt12BeginSheetData = 0x0091
	rt12EndSheetData   = 0x0092

	// 单元格记录（完整形式）
	rt12RowHdr     = 0x0000
	rt12CellBlank  = 0x0001
	rt12CellRk     = 0x0002
	rt12CellError  = 0x0003
	rt12CellBool   = 0x0004
	rt12CellReal   = 0x0005
	rt12CellSt     = 0x0006 // 内联串
	rt12CellIsst   = 0x0007 // 引用 SST
	rt12FmlaString = 0x0008
	rt12FmlaNum    = 0x0009
	rt12FmlaBool   = 0x000A
	rt12FmlaError  = 0x000B

	// 短形式：无列字段，列 = 同排前一格列 + 1；编号 = 完整形式 + 0x000B。
	rt12ShortMin = 0x000C // 对应 CellBlank
	rt12ShortMax = 0x0012 // 对应 CellIsst
	shortDelta   = 0x000B
)

// rec12 在一段 BIFF12 记录流上按记录迭代。
type rec12 struct {
	b   []byte
	pos int
}

func newRec12(b []byte) *rec12 { return &rec12{b: b} }

// done 报告是否已到缓冲区末尾。
func (r *rec12) done() bool { return r.pos >= len(r.b) }

// readType 读变长记录类型（1~2 字节，7 位分组）。
func (r *rec12) readType() (uint16, bool) {
	if r.pos >= len(r.b) {
		return 0, false
	}
	b := r.b[r.pos]
	r.pos++
	if b&0x80 == 0 {
		return uint16(b), true
	}
	if r.pos >= len(r.b) {
		return 0, false
	}
	b2 := r.b[r.pos]
	r.pos++
	return uint16(b&0x7F) | uint16(b2&0x7F)<<7, true
}

// readLen 读变长记录长度（最多 4 字节，7 位分组），并做越界防护。
func (r *rec12) readLen() (int, bool) {
	var length uint32
	for i := 0; i < 4; i++ {
		if r.pos >= len(r.b) {
			return 0, false
		}
		b := r.b[r.pos]
		r.pos++
		length |= uint32(b&0x7F) << (7 * i)
		if b&0x80 == 0 {
			break
		}
	}
	// 长度越过缓冲区视为损坏：拒绝而非 panic / 负索引。
	if uint64(r.pos)+uint64(length) > uint64(len(r.b)) {
		return 0, false
	}
	return int(length), true
}

// next 读一条记录，返回类型与载荷切片。ok=false 表示已到末尾或记录不完整。
func (r *rec12) next() (typ uint16, body []byte, ok bool) {
	t, okt := r.readType()
	if !okt {
		return 0, nil, false
	}
	n, okl := r.readLen()
	if !okl {
		return 0, nil, false
	}
	body = r.b[r.pos : r.pos+n]
	r.pos += n
	return t, body, true
}

// wideStr12 解析一条 XLSB 宽串：cch(u32) + UTF-16LE。返回文本与消耗字节数。
func wideStr12(b []byte) (string, int, bool) {
	if len(b) < 4 {
		return "", 0, false
	}
	cch := int(binary.LittleEndian.Uint32(b))
	need := 4 + cch*2
	if need < 4 || need > len(b) {
		return "", 0, false
	}
	return decodeUTF16LE(b[4:need]), need, true
}

// styleRefOf 取单元格头 [4:7] 的 24 位 iStyleRef。
func styleRefOf(body []byte) uint32 {
	if len(body) < 7 {
		return 0
	}
	return uint32(body[4]) | uint32(body[5])<<8 | uint32(body[6])<<16
}
