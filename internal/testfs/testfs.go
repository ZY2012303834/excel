// Package testfs 在内存里构造最小可用的电子表格容器，仅供测试使用。
//
// 这里的构造器不追求产出 Excel 能打开的文件，只求容器结构与
// 目录项符合规范，足以驱动格式识别逻辑（见 docs/architecture.md §8）。
package testfs

import (
	"archive/zip"
	"bytes"
	"encoding/binary"
	"sort"
)

// Zip 按文件名顺序生成一个 ZIP/OPC 容器。
//
// 排序是为了让同一份输入永远产出同样的字节，
// 否则 golden 测试会因为 zip 条目顺序而抖动。
func Zip(files map[string]string) []byte {
	names := make([]string, 0, len(files))
	for n := range files {
		names = append(names, n)
	}
	sort.Strings(names)

	var buf bytes.Buffer
	zw := zip.NewWriter(&buf)
	for _, n := range names {
		f, err := zw.Create(n)
		if err != nil {
			panic(err)
		}
		if _, err := f.Write([]byte(files[n])); err != nil {
			panic(err)
		}
	}
	if err := zw.Close(); err != nil {
		panic(err)
	}
	return buf.Bytes()
}

// OPCXLSX 构造一个可被识别为 xlsx 的最小 OOXML 包。
func OPCXLSX() []byte {
	return Zip(map[string]string{
		"[Content_Types].xml": `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>`,
		"_rels/.rels":         `<?xml version="1.0"?><Relationships/>`,
		"xl/workbook.xml":     `<?xml version="1.0"?><workbook/>`,
	})
}

// XLSM 构造一个带 VBA 工程的包（xlsx 加一个 xl/vbaProject.bin）。
func XLSM() []byte {
	files := map[string]string{
		"[Content_Types].xml": `<Types/>`,
		"xl/workbook.xml":     `<workbook/>`,
		"xl/vbaProject.bin":   "\xD0\xCF\x11\xE0fake vba",
	}
	return Zip(files)
}

// XLSB 构造一个 BIFF12 二进制工作簿包。
func XLSB() []byte {
	return Zip(map[string]string{
		"[Content_Types].xml": `<Types/>`,
		"xl/workbook.bin":     "\x85\x09\x06\x00fake biff12",
	})
}

// ODS 构造一个 OpenDocument 电子表格包。
func ODS() []byte {
	return Zip(map[string]string{
		"mimetype":    "application/vnd.oasis.opendocument.spreadsheet",
		"content.xml": `<?xml version="1.0"?><office:document-content/>`,
		"meta.xml":    `<meta/>`,
	})
}

const (
	cfbHeaderSize = 512
	cfbSectorSize = 512
	dirEntrySize  = 128
	entriesPerSec = cfbSectorSize / dirEntrySize // 4

	sectFAT        = 0xFFFFFFFA
	sectEndOfChain = 0xFFFFFFFE
	sectFree       = 0xFFFFFFFF
)

// CFB 构造一个只含文件头、FAT 与目录的 OLE 复合文档。
//
// streams 是顶层流名（如 "Workbook"、"EncryptedPackage"）。
// 流内容一律留空——格式识别只读目录，不触碰流数据。
//
// 扇区布局：
//
//	[header 512B][sector0 = FAT][sector1..N = 目录]
func CFB(streams ...string) []byte {
	dirCount := 1 + len(streams) // Root Entry + 各流
	dirSectors := (dirCount + entriesPerSec - 1) / entriesPerSec
	fatSectors := 1

	total := cfbHeaderSize + (fatSectors+dirSectors)*cfbSectorSize
	buf := make([]byte, total)

	writeCFBHeader(buf, uint32(fatSectors), 1)

	// FAT：扇区 0 自身是 FAT，其后是目录链。
	fat := buf[cfbHeaderSize:]
	binary.LittleEndian.PutUint32(fat[0:], sectFAT)
	for i := 1; i <= dirSectors; i++ {
		next := uint32(sectEndOfChain)
		if i < dirSectors {
			next = uint32(i + 1)
		}
		binary.LittleEndian.PutUint32(fat[i*4:], next)
	}
	for i := 1 + dirSectors; i*4 < len(fat); i++ {
		binary.LittleEndian.PutUint32(fat[i*4:], sectFree)
	}

	// 目录。
	dir := buf[cfbHeaderSize+cfbSectorSize:]
	writeEntry(dir[0:], "Root Entry", 5)
	for i, name := range streams {
		writeEntry(dir[(1+i)*dirEntrySize:], name, 2)
	}
	return buf
}

func writeCFBHeader(b []byte, numFAT, firstDir uint32) {
	copy(b, "\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1")
	binary.LittleEndian.PutUint16(b[24:], 0x003E) // minor version
	binary.LittleEndian.PutUint16(b[26:], 3)      // major version v3
	binary.LittleEndian.PutUint16(b[28:], 0xFFFE) // byte order marker
	binary.LittleEndian.PutUint16(b[30:], 9)      // sector shift -> 512
	binary.LittleEndian.PutUint16(b[32:], 6)      // mini sector shift -> 64
	binary.LittleEndian.PutUint32(b[44:], numFAT)
	binary.LittleEndian.PutUint32(b[48:], firstDir)
	binary.LittleEndian.PutUint32(b[56:], 4096) // mini stream cutoff
	binary.LittleEndian.PutUint32(b[60:], sectEndOfChain)
	binary.LittleEndian.PutUint32(b[68:], sectEndOfChain) // no DIFAT sectors
	// DIFAT 数组从偏移 76 开始，头 109 项内联在文件头中。
	for i := 0; i < 109; i++ {
		v := uint32(sectFree)
		if i == 0 {
			v = 0 // FAT 位于扇区 0
		}
		binary.LittleEndian.PutUint32(b[76+i*4:], v)
	}
}

func writeEntry(b []byte, name string, entryType uint8) {
	encoded := utf16LE(name)
	// nameLen 含结尾的 UTF-16 NUL，因此是 len+2。
	binary.LittleEndian.PutUint16(b[64:], uint16(len(encoded)+2))
	b[66] = entryType
	copy(b, encoded)
	binary.LittleEndian.PutUint32(b[116:], sectEndOfChain) // 无数据扇区
	binary.LittleEndian.PutUint32(b[120:], 0)
	binary.LittleEndian.PutUint32(b[124:], 0)
}

func utf16LE(s string) []byte {
	var b bytes.Buffer
	for _, r := range s {
		var tmp [2]byte
		binary.LittleEndian.PutUint16(tmp[:], uint16(r))
		b.Write(tmp[:])
	}
	return b.Bytes()
}
