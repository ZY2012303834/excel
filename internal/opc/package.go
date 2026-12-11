package opc

import (
	"archive/zip"
	"bytes"
	"io"
	"strings"

	excelerr "github.com/ZY2012303834/excel/errors"
	"github.com/ZY2012303834/excel/model"
)

// DefaultMaxFiles 是包内条目数上限。
// 1000 张表的工作簿会产出约 5000 个部件，留足余量又不至于让
// 构造出来的巨型包把内存吃穿。
const DefaultMaxFiles = 20000

// zip 通用标志位 bit0 表示条目被加密。
const flagEncrypted = 1

// Limits 是包级资源上限（docs/architecture.md §14）。
// 零值字段取默认值，负数表示不限制。
type Limits struct {
	// MaxFiles 是条目数上限。
	MaxFiles int
	// MaxFileSize 是单个部件解压后的上限。
	MaxFileSize int64
	// MaxTotal 是全包解压后的总量上限，跨部件累计。
	MaxTotal int64
	// MaxRatio 是解压后/压缩前的上限，防 zip bomb。
	MaxRatio int
}

// DefaultLimits 返回默认上限。
func DefaultLimits() Limits {
	return Limits{
		MaxFiles:    DefaultMaxFiles,
		MaxFileSize: int64(256) << 20,
		MaxTotal:    model.DefaultMaxDecompressed,
		MaxRatio:    model.DefaultMaxRatio,
	}
}

// LimitsOf 从读取配置推导包上限。opt 为 nil 时返回默认值。
func LimitsOf(opt *model.ReadOptions) Limits {
	lim := DefaultLimits()
	if opt == nil {
		return lim
	}
	if opt.MaxDecompressed != 0 {
		lim.MaxTotal = opt.MaxDecompressed
	}
	if opt.MaxRatio != 0 {
		lim.MaxRatio = opt.MaxRatio
	}
	return lim
}

func (l Limits) unlimited() bool { return l.MaxTotal < 0 }

// File 是包内一个部件的元信息。
type File struct {
	// Name 是归一化后的部件名（正斜杠、无前导斜杠）。
	Name string
	// Size 是声明的解压后字节数，未知时为 -1。
	Size int64
	// Compressed 是压缩后字节数。
	Compressed int64
	// Encrypted 表示该条目使用了 zip 原生加密。
	Encrypted bool
}

// Package 是一个已打开的 OPC 包。
//
// 采用惰性读取：条目列表、内容类型与关系表在 Open 时就绪，
// 部件字节按需读取，因此超大包不会在打开阶段占满内存。
// 非并发安全，与 model.Workbook 的约定一致。
type Package struct {
	zr     *zip.Reader
	byName map[string]*zip.File
	files  []File
	types  *Types
	rels   map[string]*Relationships
	limits Limits
	read   int64 // 已解压字节累计
}

// Open 读取一个 OPC 包。
//
// size 是 r 的可读长度；zip 中央目录在文件尾部，无法只靠头部字节判定，
// 因此调用方需要给出完整长度（驱动层已持有 ReaderAt+Size）。
func Open(r io.ReaderAt, size int64, lim Limits) (*Package, error) {
	if r == nil {
		return nil, excelerr.New(excelerr.CodeInvalidFile, "opc: nil reader")
	}
	if size < 0 {
		return nil, excelerr.New(excelerr.CodeInvalidFile, "opc: negative size")
	}
	if lim.MaxFiles == 0 {
		lim.MaxFiles = DefaultMaxFiles
	}
	if lim.MaxFileSize == 0 {
		lim.MaxFileSize = int64(256) << 20
	}
	if lim.MaxTotal == 0 {
		lim.MaxTotal = model.DefaultMaxDecompressed
	}
	if lim.MaxRatio == 0 {
		lim.MaxRatio = model.DefaultMaxRatio
	}

	zr, err := zip.NewReader(r, size)
	if err != nil {
		// 中央目录缺失/损坏最常见于传输截断，报损坏而不是"不是 zip"：
		// 上层已经通过魔数确认过容器类型。
		return nil, excelerr.Corrupted("cannot read package central directory", err)
	}
	if lim.MaxFiles > 0 && len(zr.File) > lim.MaxFiles {
		return nil, excelerr.TooLarge("package entries", int64(len(zr.File)), int64(lim.MaxFiles))
	}

	p := &Package{
		zr:     zr,
		byName: make(map[string]*zip.File, len(zr.File)),
		files:  make([]File, 0, len(zr.File)),
		rels:   make(map[string]*Relationships),
		limits: lim,
	}

	for _, f := range zr.File {
		if f.Name == "" || strings.HasSuffix(f.Name, "/") {
			continue // 目录条目
		}
		// 校验的是包内原始名，而不是归一化后的结果：
		// 包含 ../ 或盘符的名字必须拒收，越界部件一旦落盘就是 zip-slip；
		// 而 "/abs.xml" 这类名字如果静默改写，会让 RawPart 的键与包内条目
		// 不再一致，回写时无法原样还原。
		if !validPartName(f.Name) {
			return nil, excelerr.Corrupted("illegal part name in package: "+f.Name, nil)
		}
		name := normalize(f.Name)
		if name == "" {
			continue
		}
		info := File{
			Name:       name,
			Size:       int64(f.UncompressedSize64),
			Compressed: int64(f.CompressedSize64),
			Encrypted:  f.Flags&flagEncrypted != 0,
		}
		if f.UncompressedSize64 == ^uint64(0) {
			// zip64 占位值：尺寸未知，不能参与上限预判。
			info.Size = -1
		}
		p.byName[name] = f
		p.files = append(p.files, info)
	}

	if err := p.loadTypes(); err != nil {
		return nil, err
	}
	if err := p.loadRel("_rels/.rels"); err != nil {
		return nil, err
	}
	return p, nil
}

// loadTypes 读取内容类型表。缺失时退回内置默认值：
// 现实里确有简陋写出器漏掉该部件，读侧宽容、写侧必须补齐。
func (p *Package) loadTypes() error {
	data, err := p.readBytes(ContentPart)
	if err != nil {
		if isMissing(err) {
			p.types = NewTypes()
			return nil
		}
		return err
	}
	t, err := ParseContentTypes(data)
	if err != nil {
		return err
	}
	p.types = t
	return nil
}

// loadRel 解析指定关系部件；不存在时记为空集合，便于上层按"无关系"处理。
func (p *Package) loadRel(relsPart string) error {
	key := normalize(relsPart)
	source := SourceOf(key)
	data, err := p.readBytes(key)
	if err != nil {
		if isMissing(err) {
			p.rels[source] = &Relationships{Source: source}
			return nil
		}
		return err
	}
	rs, err := ParseRelationships(source, data)
	if err != nil {
		return err
	}
	p.rels[rs.Source] = rs
	return nil
}

func (p *Package) missing(name string) error {
	return excelerr.Errorf(excelerr.CodeInvalidFile, "opc: part not found: %s", name)
}

// Names 返回全部部件名，保持包内顺序。
func (p *Package) Names() []string {
	out := make([]string, len(p.files))
	for i, f := range p.files {
		out[i] = f.Name
	}
	return out
}

// Files 返回全部部件的元信息。
func (p *Package) Files() []File { return p.files }

// Has 报告部件是否存在。
func (p *Package) Has(name string) bool {
	_, ok := p.byName[normalize(name)]
	return ok
}

// Stat 返回部件元信息。
func (p *Package) Stat(name string) (File, bool) {
	key := normalize(name)
	for _, f := range p.files {
		if f.Name == key {
			return f, true
		}
	}
	return File{}, false
}

// Types 返回内容类型表。
func (p *Package) Types() *Types { return p.types }

// ContentType 返回部件的内容类型。
func (p *Package) ContentType(name string) string { return p.types.ContentType(name) }

// Size 返回部件声明的解压后字节数，未知时与 Stat 一致返回 -1。
func (p *Package) Size(name string) (int64, bool) {
	f, ok := p.Stat(name)
	if !ok {
		return 0, false
	}
	return f.Size, true
}

// Encrypted 报告包内是否存在 zip 原生加密条目。
// 这类文件要按"已加密"处理，而不是"损坏"。
func (p *Package) Encrypted() bool {
	for _, f := range p.files {
		if f.Encrypted {
			return true
		}
	}
	return false
}

// ReadTotal 返回已累计解压的字节数，用于诊断与内存预算。
func (p *Package) ReadTotal() int64 { return p.read }

// Read 整体读入一个部件，按上限校验。
func (p *Package) Read(name string) ([]byte, error) {
	rc, err := p.Open(name)
	if err != nil {
		return nil, err
	}
	defer rc.Close()
	var buf bytes.Buffer
	if _, err := buf.ReadFrom(rc); err != nil {
		return nil, err
	}
	return buf.Bytes(), nil
}

// Open 返回部件的读取流。调用方必须 Close。
//
// 上限在这里生效：声明尺寸先做预判（zip bomb 的常见形态是头部写天量尺寸
// 或极小压缩体），实际读取再用计数流兜底，因为声明值可以造假。
func (p *Package) Open(name string) (io.ReadCloser, error) {
	key := normalize(name)
	f, ok := p.byName[key]
	if !ok {
		return nil, p.missing(key)
	}
	if f.Flags&flagEncrypted != 0 {
		return nil, excelerr.New(excelerr.CodePasswordProtected, "opc: part is zip-encrypted: "+key)
	}
	size := int64(f.UncompressedSize64)
	if f.UncompressedSize64 == ^uint64(0) {
		size = -1 // 与 Stat 一致：未知尺寸不做上限预判，交给计数流兜底
	}
	if err := p.checkSize(key, size, int64(f.CompressedSize64)); err != nil {
		return nil, err
	}
	rc, err := f.Open()
	if err != nil {
		return nil, excelerr.Wrap(excelerr.CodeCorruptedFile, err)
	}
	return &chargedReader{rc: rc, p: p, name: key}, nil
}

// readBytes 是包内部使用的整体读取，不额外做存在性判断分支。
func (p *Package) readBytes(name string) ([]byte, error) {
	if _, ok := p.byName[normalize(name)]; !ok {
		return nil, p.missing(name)
	}
	return p.Read(name)
}

func (p *Package) checkSize(name string, size, compressed int64) error {
	lim := p.limits
	if size < 0 {
		return nil
	}
	if lim.MaxFileSize > 0 && size > lim.MaxFileSize {
		return excelerr.TooLarge("part "+name, size, lim.MaxFileSize)
	}
	if !lim.unlimited() && size > p.limits.MaxTotal-p.read && size > model.MinCompressionThreshold {
		return excelerr.TooLarge("total decompressed", p.read+size, lim.MaxTotal)
	}
	// 比例检查只在小压缩体上做：压缩体越大，说明内容越可能真实，
	// 而 zip bomb 的特征是"几百字节的压缩体解压出几百兆"。
	if lim.MaxRatio > 0 && compressed > 0 && compressed < 1<<20 {
		if size > compressed*int64(lim.MaxRatio) {
			return excelerr.TooLarge("decompression ratio of "+name, size, compressed*int64(lim.MaxRatio))
		}
	}
	return nil
}

// chargedReader 把累计解压量记回 Package，并在超过总预算时报错。
type chargedReader struct {
	rc   io.ReadCloser
	p    *Package
	name string
}

func (r *chargedReader) Read(b []byte) (int, error) {
	if !r.p.limits.unlimited() && r.p.read >= r.p.limits.MaxTotal {
		return 0, excelerr.TooLarge("total decompressed", r.p.read, r.p.limits.MaxTotal)
	}
	n, err := r.rc.Read(b)
	r.p.read += int64(n)
	return n, err
}

func (r *chargedReader) Close() error { return r.rc.Close() }

// Relationships 返回源部件的关系表，不存在时返回空集合（err 为 nil）。
// 传空串取包级关系；误传关系部件名也能定位到源部件。
func (p *Package) Relationships(source string) (*Relationships, error) {
	key := normalize(source)
	if isRelsPart(key) {
		key = SourceOf(key)
	}
	if rs, ok := p.rels[key]; ok {
		return rs, nil
	}
	part := PartName(key)
	if !p.Has(part) {
		rs := &Relationships{Source: key}
		p.rels[key] = rs
		return rs, nil
	}
	data, err := p.Read(part)
	if err != nil {
		return nil, err
	}
	rs, err := ParseRelationships(key, data)
	if err != nil {
		return nil, err
	}
	p.rels[key] = rs
	return rs, nil
}

// Resolve 把源部件的某个 rId 解析为包内部件名。
func (p *Package) Resolve(source, id string) (string, Relationship, error) {
	rs, err := p.Relationships(source)
	if err != nil {
		return "", Relationship{}, err
	}
	r, ok := rs.ByID(id)
	if !ok {
		return "", Relationship{}, excelerr.Errorf(excelerr.CodeInvalidFile,
			"opc: relationship %s not found in %s", id, PartName(source))
	}
	if r.IsExternal() {
		return "", r, nil
	}
	return Resolve(source, r.Target), r, nil
}

// Close 释放底层句柄。archive/zip 本身不持有文件描述符，
// 这里只是给调用方一个对称的收尾入口。
//
// 条目索引要一起清掉：只清 byName 会让 Names 继续报出全部部件，
// 而 Read 已经读不出东西 —— 写侧正是拿 Names 判"原字节还在不在"，
// 这份自相矛盾会让它写出一个空部件而不是退回模型重建。
func (p *Package) Close() error {
	if p == nil {
		return nil
	}
	p.files = nil
	p.byName = nil
	p.rels = nil
	return nil
}

// validPartName 复核包内条目名：禁止越出包根、绝对路径、盘符、
// 反斜杠与空/点/点点段。
func validPartName(name string) bool {
	if strings.HasPrefix(name, "/") || strings.Contains(name, "\\") {
		return false
	}
	if strings.Contains(name, ":") {
		return false
	}
	for _, seg := range strings.Split(name, "/") {
		switch seg {
		case "", ".", "..":
			return false
		}
	}
	return true
}

func isMissing(err error) bool {
	e, ok := err.(*excelerr.Error)
	return ok && e.Code == excelerr.CodeInvalidFile
}
