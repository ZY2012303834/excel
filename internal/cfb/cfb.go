// Package cfb 提供 OLE Compound File Binary 容器的最小只读实现。
//
// 阶段 1 只需要"列出容器内的流名"用于格式识别（见 docs/architecture.md §8）。
// 完整的流读取与写入在阶段 5 支持 XLS 时补齐。
package cfb

import (
	"encoding/binary"
	"fmt"
	"io"
	"unicode/utf16"
)

// Signature 是 CFB 文件的 8 字节魔数。
const Signature = "\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1"

const (
	headerSize   = 512
	dirEntrySize = 128
	maxDIFAT     = 109

	sectFAT        = 0xFFFFFFFA // 该扇区属于 FAT
	sectDIFAT      = 0xFFFFFFFB // 该扇区属于 DIFAT
	sectEndOfChain = 0xFFFFFFFE
	sectFree       = 0xFFFFFFFF
	sectNoStream   = 0xFFFFFFFF
)

// 目录项对象类型。
const (
	TypeUnknown uint8 = 0
	TypeStorage uint8 = 1
	TypeStream  uint8 = 2
	TypeRoot    uint8 = 5
)

// Entry 是目录中的一项。
type Entry struct {
	Name  string
	Type  uint8
	Size  uint64
	Start uint32
}

// HasSignature 报告给定字节是否以 CFB 魔数开头。
func HasSignature(head []byte) bool {
	return len(head) >= len(Signature) && string(head[:len(Signature)]) == Signature
}

// Header 是 CFB 文件头中本库需要用到的字段。
type Header struct {
	MinorVersion    uint16
	MajorVersion    uint16
	SectorShift     uint16
	MiniShift       uint16
	NumFATSectors   uint32
	FirstDirSector  uint32
	MiniCutoff      uint32
	FirstMiniFAT    uint32
	FirstDIFAT      uint32
	NumDIFATSectors uint32

	SectorSize int
}

// ParseHeader 解析文件头。
func ParseHeader(b []byte) (*Header, error) {
	if !HasSignature(b) {
		return nil, fmt.Errorf("cfb: bad signature")
	}
	if len(b) < headerSize {
		return nil, fmt.Errorf("cfb: header too short: %d", len(b))
	}
	h := &Header{
		MinorVersion:    binary.LittleEndian.Uint16(b[24:]),
		MajorVersion:    binary.LittleEndian.Uint16(b[26:]),
		SectorShift:     binary.LittleEndian.Uint16(b[30:]),
		MiniShift:       binary.LittleEndian.Uint16(b[32:]),
		NumFATSectors:   binary.LittleEndian.Uint32(b[44:]),
		FirstDirSector:  binary.LittleEndian.Uint32(b[48:]),
		MiniCutoff:      binary.LittleEndian.Uint32(b[56:]),
		FirstMiniFAT:    binary.LittleEndian.Uint32(b[60:]),
		FirstDIFAT:      binary.LittleEndian.Uint32(b[68:]),
		NumDIFATSectors: binary.LittleEndian.Uint32(b[72:]),
	}
	if h.MajorVersion != 3 && h.MajorVersion != 4 {
		return nil, fmt.Errorf("cfb: unsupported major version %d", h.MajorVersion)
	}
	// 字节序标记位于偏移 28，是 uint16 常量 0xFFFE（小端）。
	// 偏移 40 在 v3 文件里通常是未使用的目录扇区计数，不能拿来做校验。
	if binary.LittleEndian.Uint16(b[28:]) != 0xFFFE {
		return nil, fmt.Errorf("cfb: big-endian byte order is not supported")
	}
	if h.SectorShift < 7 || h.SectorShift > 16 {
		return nil, fmt.Errorf("cfb: invalid sector shift %d", h.SectorShift)
	}
	h.SectorSize = 1 << h.SectorShift
	if h.SectorSize < 128 {
		return nil, fmt.Errorf("cfb: sector too small: %d", h.SectorSize)
	}
	return h, nil
}

// difatSectors 收集 FAT 所在扇区号。
func (h *Header) difatSectors(head []byte) []uint32 {
	out := make([]uint32, 0, h.NumFATSectors+8)
	for i := 0; i < maxDIFAT; i++ {
		off := 76 + i*4
		if off+4 > len(head) {
			break
		}
		v := binary.LittleEndian.Uint32(head[off:])
		if v == sectFree || v == sectEndOfChain {
			break
		}
		out = append(out, v)
	}
	return out
}

// readFAT 读出完整 FAT 表。
func readFAT(r io.ReaderAt, h *Header, head []byte, totalSectors int64) ([]uint32, error) {
	perSector := h.SectorSize / 4
	fat := make([]uint32, 0, perSector*int(len(h.difatSectors(head))+1))
	buf := make([]byte, h.SectorSize)

	for _, sect := range h.difatSectors(head) {
		if int64(sect) >= totalSectors {
			return nil, fmt.Errorf("cfb: FAT sector %d beyond file", sect)
		}
		if err := readSector(r, buf, h.SectorSize, sect); err != nil {
			return nil, err
		}
		for i := 0; i < perSector; i++ {
			fat = append(fat, binary.LittleEndian.Uint32(buf[i*4:]))
		}
	}
	if len(fat) == 0 {
		return nil, fmt.Errorf("cfb: empty FAT")
	}

	// 跟随 DIFAT 链（大文件才会用到）。
	next := h.FirstDIFAT
	for count := h.NumDIFATSectors; count > 0 && next != sectEndOfChain && next != sectFree; count-- {
		if int64(next) >= totalSectors {
			break
		}
		if err := readSector(r, buf, h.SectorSize, next); err != nil {
			break
		}
		limit := h.SectorSize/4 - 1
		for i := 0; i < limit; i++ {
			v := binary.LittleEndian.Uint32(buf[i*4:])
			if v == sectFree || v == sectEndOfChain {
				break
			}
			if int64(v) >= totalSectors {
				continue
			}
			if err := readSector(r, buf, h.SectorSize, v); err != nil {
				return nil, err
			}
			for j := 0; j < perSector; j++ {
				fat = append(fat, binary.LittleEndian.Uint32(buf[j*4:]))
			}
		}
		next = binary.LittleEndian.Uint32(buf[limit*4:])
	}
	return fat, nil
}

func readSector(r io.ReaderAt, buf []byte, sectorSize int, sector uint32) error {
	off := int64(sector+1) * int64(sectorSize)
	n, err := r.ReadAt(buf, off)
	if err != nil && n < len(buf) {
		return fmt.Errorf("cfb: read sector %d: %w", sector, err)
	}
	return nil
}

// Streams 列出容器内所有流与存储的名字。
//
// 只做目录遍历，不解引用 mini stream 数据，因此对损坏文件也足够健壮。
func Streams(r io.ReaderAt, size int64) ([]Entry, error) {
	if r == nil || size < headerSize {
		return nil, fmt.Errorf("cfb: file too small")
	}
	head := make([]byte, headerSize)
	if _, err := r.ReadAt(head, 0); err != nil && len(head) > 0 {
		if err != io.EOF {
			return nil, fmt.Errorf("cfb: read header: %w", err)
		}
	}
	h, err := ParseHeader(head)
	if err != nil {
		return nil, err
	}
	totalSectors := (size - headerSize) / int64(h.SectorSize)
	if totalSectors <= 0 {
		return nil, fmt.Errorf("cfb: no sectors")
	}
	fat, err := readFAT(r, h, head, totalSectors)
	if err != nil {
		return nil, err
	}

	buf := make([]byte, h.SectorSize)
	entriesPerSector := h.SectorSize / dirEntrySize
	var entries []Entry

	// 目录扇区数量上限用 FAT 长度约束，避免环形 FAT 造成死循环。
	maxWalk := len(fat) + 1
	sect := h.FirstDirSector
	for walk := 0; walk < maxWalk; walk++ {
		if sect >= uint32(len(fat)) || int64(sect) >= totalSectors {
			break
		}
		if err := readSector(r, buf, h.SectorSize, sect); err != nil {
			return nil, err
		}
		for i := 0; i < entriesPerSector; i++ {
			e, ok := parseEntry(buf[i*dirEntrySize:])
			if ok {
				entries = append(entries, e)
			}
		}
		next := fat[sect]
		if next == sectEndOfChain || next == sectFree || next >= uint32(len(fat)) {
			break
		}
		sect = next
	}
	if len(entries) == 0 {
		return nil, fmt.Errorf("cfb: empty directory")
	}
	return entries, nil
}

// EntryNames 返回目录中全部条目的名字。
func EntryNames(r io.ReaderAt, size int64) ([]string, error) {
	entries, err := Streams(r, size)
	if err != nil {
		return nil, err
	}
	out := make([]string, len(entries))
	for i, e := range entries {
		out[i] = e.Name
	}
	return out, nil
}

// HasEntry 报告容器内是否存在指定名字的条目（大小写不敏感）。
func HasEntry(entries []string, name string) bool {
	for _, e := range entries {
		if equalFold(e, name) {
			return true
		}
	}
	return false
}

func parseEntry(b []byte) (Entry, bool) {
	if len(b) < dirEntrySize {
		return Entry{}, false
	}
	typ := b[66]
	if typ == TypeUnknown {
		return Entry{}, false
	}
	nameLen := int(binary.LittleEndian.Uint16(b[64:]))
	if nameLen < 2 || nameLen > 64 {
		return Entry{}, false
	}
	name := decodeUTF16(b[:nameLen-2])
	if name == "" {
		return Entry{}, false
	}
	start := binary.LittleEndian.Uint32(b[116:])
	lo := uint64(binary.LittleEndian.Uint32(b[120:]))
	hi := uint64(binary.LittleEndian.Uint32(b[124:]))
	return Entry{Name: name, Type: typ, Start: start, Size: lo | hi<<32}, true
}

func decodeUTF16(b []byte) string {
	units := make([]uint16, 0, len(b)/2)
	for i := 0; i+1 < len(b); i += 2 {
		u := binary.LittleEndian.Uint16(b[i:])
		if u == 0 {
			break
		}
		units = append(units, u)
	}
	return string(utf16.Decode(units))
}

func equalFold(a, b string) bool {
	if len(a) != len(b) {
		return false
	}
	for i := 0; i < len(a); i++ {
		ca, cb := a[i], b[i]
		if 'A' <= ca && ca <= 'Z' {
			ca += 'a' - 'A'
		}
		if 'A' <= cb && cb <= 'Z' {
			cb += 'a' - 'A'
		}
		if ca != cb {
			return false
		}
	}
	return true
}
