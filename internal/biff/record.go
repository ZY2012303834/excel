// Package biff 提供 BIFF8（.xls 的工作簿流）记录的只读解码。
//
// 本包只负责把 Workbook 流的字节还原成统一模型，不涉及 OLE 容器（那是
// internal/cfb 的事），也不做公式 Ptg 反编译（首版把公式读成缓存值）。
// 所有读取都对截断/越界做了防护：损坏文件只会被拒绝，不会 panic。
package biff

import (
	"encoding/binary"
	"fmt"
	"math"
)

// 记录类型（BIFF8 opcode）。
const (
	rtBOF      = 0x0809
	rtEOF      = 0x000A
	rtDIMENS   = 0x0100
	rtSST      = 0x00FC
	rtCONTINUE = 0x003C

	rtLabelSST = 0x00FD
	rtNumber   = 0x0203
	rtRK       = 0x027E
	rtMulRK    = 0x00BD
	rtMulBlank = 0x00BE
	rtBlank    = 0x0201
	rtBoolErr  = 0x0205
	rtLabel    = 0x0204
	rtFormula  = 0x0006
	rtString   = 0x0207

	rtBoundSheet = 0x0085
	rtXF         = 0x00E0
	rtFormat     = 0x041E
	rtCodePage   = 0x0042
	rtDate1904   = 0x0022

	recHeaderSize = 4
)

// record 是一条 BIFF 记录。cont 是紧随其后的 CONTINUE 记录载荷，
// 仅对可能超长的记录（SST、超长 Unicode 串）有意义。
type record struct {
	typ  uint16
	data []byte
	cont [][]byte
}

// reader 在一段字节区间上按记录迭代。
type reader struct {
	b   []byte
	pos int
}

func newReader(b []byte, pos int) *reader { return &reader{b: b, pos: pos} }

// readOne 读一条裸记录（不吸收 CONTINUE）。
func (rd *reader) readOne() (record, bool, error) {
	if rd.pos+recHeaderSize > len(rd.b) {
		return record{}, false, nil
	}
	typ := binary.LittleEndian.Uint16(rd.b[rd.pos:])
	n := int(binary.LittleEndian.Uint16(rd.b[rd.pos+2:]))
	start := rd.pos + recHeaderSize
	end := start + n
	if end > len(rd.b) || end < start {
		return record{}, false, fmt.Errorf("biff: record %04X length %d overruns stream at %d", typ, n, rd.pos)
	}
	r := record{typ: typ, data: rd.b[start:end]}
	rd.pos = end
	return r, true, nil
}

// next 读一条记录，并把紧随其后的 CONTINUE 载荷并入 cont。
// 若当前记录没有 CONTINUE 跟随，读取位置回退，留给后续迭代。
func (rd *reader) next() (record, bool, error) {
	r, ok, err := rd.readOne()
	if !ok || err != nil {
		return r, ok, err
	}
	save := rd.pos
	for {
		c, ok2, err2 := rd.readOne()
		if err2 != nil {
			rd.pos = save
			break
		}
		if !ok2 || c.typ != rtCONTINUE {
			rd.pos = save
			break
		}
		r.cont = append(r.cont, c.data)
		save = rd.pos
	}
	return r, true, nil
}

// atEOF 报告迭代位置是否已越过缓冲区末尾。
func (rd *reader) done() bool { return rd.pos >= len(rd.b) }

// segReader 在"主记录 + 若干 CONTINUE 段"之上顺序取值。
//
// 关键约定（MS-XLS）：只有字符串的字符数据跨越 CONTINUE 时，续接段开头
// 才会多出一个 grbit 字节标示剩余字符的新编码；富文本运行、注音、以及
// 记录头字段本身都不插这个字节，故用 readRaw 直接跨段拼接。
type segReader struct {
	segs [][]byte
	i    int
	off  int
}

func newSegReader(primary []byte, cont [][]byte) *segReader {
	segs := make([][]byte, 0, 1+len(cont))
	segs = append(segs, primary)
	segs = append(segs, cont...)
	return &segReader{segs: segs}
}

func (s *segReader) cur() []byte {
	if s.i < len(s.segs) {
		return s.segs[s.i]
	}
	return nil
}

func (s *segReader) avail() int {
	c := s.cur()
	if c == nil {
		return 0
	}
	return len(c) - s.off
}

// goSeg 推进到下一段（越过当前段尾）。返回是否还有段。
func (s *segReader) goSeg() bool {
	s.i++
	s.off = 0
	return s.i < len(s.segs)
}

// readRaw 跨段读取 n 个原始字节（不解释 grbit），用于记录头/富文本/注音。
func (s *segReader) readRaw(n int) ([]byte, bool) {
	if n <= 0 {
		return nil, true
	}
	out := make([]byte, 0, n)
	for len(out) < n {
		if s.avail() == 0 {
			if !s.goSeg() {
				return nil, false
			}
			continue
		}
		take := s.avail()
		if take > n-len(out) {
			take = n - len(out)
		}
		out = append(out, s.cur()[s.off:s.off+take]...)
		s.off += take
	}
	return out, true
}

func (s *segReader) readByte() (uint8, bool) {
	b, ok := s.readRaw(1)
	if !ok {
		return 0, false
	}
	return b[0], true
}

func (s *segReader) readU16() (uint16, bool) {
	b, ok := s.readRaw(2)
	if !ok {
		return 0, false
	}
	return binary.LittleEndian.Uint16(b), true
}

func (s *segReader) readU32() (uint32, bool) {
	b, ok := s.readRaw(4)
	if !ok {
		return 0, false
	}
	return binary.LittleEndian.Uint32(b), true
}

func (s *segReader) skip(n int) { _, _ = s.readRaw(n) }

// readUnicode 读取 cch 个字符，并在字符数据跨 CONTINUE 段时读取续接段
// 首字节的 grbit 以切换 8/16 位编码。这是 SST 解析最容易出错的地方。
func (s *segReader) readUnicode(cch int, high bool) string {
	rs := make([]rune, 0, cch)
	rem := cch
	for rem > 0 {
		if s.avail() == 0 {
			if !s.goSeg() {
				break
			}
			if s.avail() == 0 {
				continue // 空段（理论不该出现），跳到下一段
			}
			g := s.cur()[s.off]
			s.off++
			high = g&0x01 != 0
			continue
		}
		seg := s.cur()
		if high {
			n := s.avail() / 2
			if n == 0 {
				// 段尾剩 1 个零头字节凑不成一个 UTF-16 字符：丢弃零头并推进到
				// 下一段（含 grbit 重读），否则 rem 不减、循环不进反退。
				s.off = len(seg)
				continue
			}
			if n > rem {
				n = rem
			}
			for k := 0; k < n; k++ {
				rs = append(rs, rune(binary.LittleEndian.Uint16(seg[s.off:])))
				s.off += 2
			}
			rem -= n
		} else {
			n := s.avail()
			if n > rem {
				n = rem
			}
			for k := 0; k < n; k++ {
				// 8 位字符按码页解码，标准库无 cp1252 等表，此处按 Latin-1 近似；
				// BIFF8 的 SST 绝大多数是 UTF-16，受影响的只有旧式压缩串。
				rs = append(rs, rune(seg[s.off]))
				s.off++
			}
			rem -= n
		}
	}
	return string(rs)
}

// unicodeString 解析一条"记录内"的 Unicode 串（记录头 cch+grbit 不跨段）。
// 供 SST 单项与 LABEL/FORMAT/BoundSheet 之类复用。
func (s *segReader) unicodeString() (string, bool) {
	cch, ok := s.readU16()
	if !ok {
		return "", false
	}
	flags, ok := s.readByte()
	if !ok {
		return "", false
	}
	high := flags&0x01 != 0
	rich := flags&0x04 != 0
	ext := flags&0x02 != 0
	var cRun uint16
	if rich {
		if cRun, ok = s.readU16(); !ok {
			return "", false
		}
	}
	var cbExt uint32
	if ext {
		if cbExt, ok = s.readU32(); !ok {
			return "", false
		}
	}
	text := s.readUnicode(int(cch), high)
	s.skip(int(cRun) * 4)
	s.skip(int(cbExt))
	return text, true
}

// decodeSST 把 SST 记录（含 CONTINUE）解成唯一字符串表。
func decodeSST(primary []byte, cont [][]byte) ([]string, error) {
	s := newSegReader(primary, cont)
	if _, ok := s.readU32(); !ok { // 累计出现次数（uncompressed）
		return nil, fmt.Errorf("biff: SST too short")
	}
	uniq, ok := s.readU32()
	if !ok {
		return nil, fmt.Errorf("biff: SST missing unique count")
	}
	if int64(uniq) > 10_000_000 { // 明显的坏计数，拒绝而不是 OOM
		return nil, fmt.Errorf("biff: implausible SST count %d", uniq)
	}
	out := make([]string, 0, uniq)
	for i := uint32(0); i < uniq; i++ {
		text, ok := s.unicodeString()
		if !ok {
			// 计数与实际串数不符：截断即止，保留已解出的部分。
			break
		}
		out = append(out, text)
	}
	return out, nil
}

// DecodeRK 把 RK 值解码为浮点。bit0=除 100，bit1=整数形式。
func DecodeRK(rk uint32) float64 {
	var v float64
	if rk&0x02 != 0 {
		v = float64(int32(rk) >> 2) // 30 位有符号整数（算术右移）
	} else {
		// 高 30 位是 IEEE-754 双精度的高位，低 34 位补零。
		v = math.Float64frombits(uint64(rk&0xFFFFFFFC) << 32)
	}
	if rk&0x01 != 0 {
		v /= 100
	}
	return v
}
