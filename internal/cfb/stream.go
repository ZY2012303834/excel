package cfb

import (
	"encoding/binary"
	"fmt"
	"io"
)

// 本文件补齐阶段 5 需要的"读取流内容"能力（cfb.go 只做目录列举）。
//
// CFB 有两种寻址：不小于 MiniCutoff（典型 4096）的流直接占普通扇区，
// 由 FAT 串链；更小的流挤在 Root Entry 指向的 mini stream 里，
// 以 64 字节的 mini 扇区寻址，由 miniFAT 串链。读取 .xls 时 Workbook
// 流通常较大走普通链，但小工作簿会落到 mini，两者都必须支持。

const miniSectorSize = 64

// container 是一次解析得到的容器状态，供按名读取流复用。
type container struct {
	h            *Header
	fat          []uint32
	entries      []Entry
	dirSectors   []uint32
	totalSectors int64
}

func open(r io.ReaderAt, size int64) (*container, error) {
	if r == nil || size < headerSize {
		return nil, fmt.Errorf("cfb: file too small")
	}
	head := make([]byte, headerSize)
	if _, err := r.ReadAt(head, 0); err != nil && err != io.EOF {
		return nil, fmt.Errorf("cfb: read header: %w", err)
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
	c := &container{h: h, fat: fat, totalSectors: totalSectors}

	// 走目录链，收集全部条目（含 Root Entry）。
	buf := make([]byte, h.SectorSize)
	perSector := h.SectorSize / dirEntrySize
	sect := h.FirstDirSector
	for walk := 0; walk <= len(fat); walk++ {
		if sect >= uint32(len(fat)) || int64(sect) >= totalSectors {
			break
		}
		if err := readSector(r, buf, h.SectorSize, sect); err != nil {
			return nil, err
		}
		c.dirSectors = append(c.dirSectors, sect)
		for i := 0; i < perSector; i++ {
			if e, ok := parseEntry(buf[i*dirEntrySize:]); ok {
				c.entries = append(c.entries, e)
			}
		}
		next := fat[sect]
		if next == sectEndOfChain || next == sectFree || next >= uint32(len(fat)) {
			break
		}
		sect = next
	}
	if len(c.entries) == 0 {
		return nil, fmt.Errorf("cfb: empty directory")
	}
	return c, nil
}

// chain 沿 FAT 收集扇区号，maxWalk 上界防环形 FAT 死循环。
func (c *container) chain(start uint32) []uint32 {
	out := make([]uint32, 0, 16)
	sect := start
	for walk := 0; walk <= len(c.fat); walk++ {
		if sect == sectEndOfChain || sect == sectFAT || sect == sectDIFAT || sect >= uint32(len(c.fat)) {
			break
		}
		out = append(out, sect)
		sect = c.fat[sect]
	}
	return out
}

func (c *container) readChain(r io.ReaderAt, start uint32, size uint64) ([]byte, error) {
	sectors := c.chain(start)
	buf := make([]byte, 0, int64(len(sectors))*int64(c.h.SectorSize)+1)
	tmp := make([]byte, c.h.SectorSize)
	for _, s := range sectors {
		if err := readSector(r, tmp, c.h.SectorSize, s); err != nil {
			return nil, err
		}
		buf = append(buf, tmp...)
	}
	if uint64(len(buf)) < size {
		return nil, fmt.Errorf("cfb: stream truncated (%d < %d)", len(buf), size)
	}
	return buf[:size], nil
}

// readMiniStream 读取 Root Entry 指向的 mini stream 容器（普通扇区寻址）。
func (c *container) readMiniStream(r io.ReaderAt) ([]byte, error) {
	root := c.rootEntry()
	if root == nil || root.Size == 0 {
		return nil, nil
	}
	return c.readChain(r, root.Start, root.Size)
}

// miniFAT 读出全部 mini FAT 扇区拼接成的 uint32 表。
func (c *container) miniFAT(r io.ReaderAt) ([]uint32, error) {
	if c.h.FirstMiniFAT == sectEndOfChain || c.h.FirstMiniFAT == sectFree {
		return nil, nil
	}
	tmp := make([]byte, c.h.SectorSize)
	var out []uint32
	for _, s := range c.chain(c.h.FirstMiniFAT) {
		if err := readSector(r, tmp, c.h.SectorSize, s); err != nil {
			return nil, err
		}
		for i := 0; i+4 <= len(tmp); i += 4 {
			out = append(out, binary.LittleEndian.Uint32(tmp[i:]))
		}
	}
	return out, nil
}

func (c *container) rootEntry() *Entry {
	for i := range c.entries {
		if c.entries[i].Type == TypeRoot {
			return &c.entries[i]
		}
	}
	return nil
}

func (c *container) find(name string) *Entry {
	for i := range c.entries {
		if equalFold(c.entries[i].Name, name) {
			return &c.entries[i]
		}
	}
	return nil
}

// ReadStream 按名读取容器内一条流的完整字节。
//
// name 大小写不敏感。found 为 false 表示不存在该流；此时 err 也为 nil，
// 由调用方决定回退（例如 .xls 优先找 "Workbook"，找不到再试旧版 "Book"）。
func ReadStream(r io.ReaderAt, size int64, name string) (data []byte, found bool, err error) {
	c, err := open(r, size)
	if err != nil {
		return nil, false, err
	}
	e := c.find(name)
	if e == nil {
		return nil, false, nil
	}
	return c.readEntry(r, e)
}

// readEntry 依据流大小选择普通链或 mini 链。
func (c *container) readEntry(r io.ReaderAt, e *Entry) ([]byte, bool, error) {
	if e.Type == TypeRoot {
		// Root Entry 本身承载 mini stream；直接按普通链读出。
		data, err := c.readChain(r, e.Start, e.Size)
		return data, true, err
	}
	if e.Size == 0 {
		return []byte{}, true, nil
	}
	if e.Size < uint64(c.h.MiniCutoff) {
		mini, err := c.readMiniStream(r)
		if err != nil {
			return nil, true, err
		}
		mfat, err := c.miniFAT(r)
		if err != nil {
			return nil, true, err
		}
		data, err := readMiniSectorChain(mini, mfat, e.Start, e.Size)
		return data, true, err
	}
	data, err := c.readChain(r, e.Start, e.Size)
	return data, true, err
}

// readMiniSectorChain 在 mini stream 容器内沿 miniFAT 串起 64 字节 mini 扇区。
func readMiniSectorChain(mini []byte, mfat []uint32, start uint32, size uint64) ([]byte, error) {
	out := make([]byte, 0, size+miniSectorSize)
	sect := start
	for walk := 0; walk <= len(mfat)+1; walk++ {
		if sect == sectEndOfChain || sect == sectFree || sect == sectNoStream {
			break
		}
		off := int64(sect) * miniSectorSize
		if off+miniSectorSize > int64(len(mini)) {
			break
		}
		out = append(out, mini[off:off+miniSectorSize]...)
		if int(sect) >= len(mfat) {
			break
		}
		sect = mfat[sect]
	}
	if uint64(len(out)) < size {
		return nil, fmt.Errorf("cfb: mini stream truncated (%d < %d)", len(out), size)
	}
	return out[:size], nil
}
