package opc

import (
	"archive/zip"
	"compress/flate"
	"encoding/xml"
	"io"
	"sort"
	"strconv"
	"strings"
	"time"

	excelerr "github.com/ZY2012303834/excel/errors"
)

// 本文件是包的写出侧：zip 容器、[Content_Types].xml 与 _rels/*.rels。
//
// 与读取侧对称的是"能写出去"，不对称的是责任：写出去的包必须让 Excel 认为
// 结构自洽。因此这里只有两条硬规矩，都在 Write 里兜底 ——
//  1. 内容类型表只声明确实写出的部件：留着指向已消失部件的 Override，
//     Excel 会弹"文件已损坏，需要修复"；完全没声明同样会弹。
//  2. 关系表只为还在包里的源部件生成：悬空的 .rels 是结构性错误。

// NSContentTypes 是内容类型文档的命名空间。
const NSContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types"

// xmlHeader 与 Excel 写出的声明保持一致。standalone="yes" 表示不依赖外部 DTD，
// 少了它 Excel 也认，但会让往返产物与原文件多出一处无谓差异。
const xmlHeader = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`

// fixedModified 是写进 zip 条目头的默认时间戳。
//
// 刻意不用当前时间：时间戳会进条目头，用它同一个工作簿两次写出字节就不同，
// golden 往返测试只能退化成"结构比对"。取 1980-02-01 而不是 1980-01-01，
// 是因为 DOS 时间戳存的是本地时间，UTC 年初再往西边走几个时区就下溢到 1979。
var fixedModified = time.Date(1980, time.February, 1, 0, 0, 0, 0, time.UTC)

// storeExtensions 是已经自带压缩的格式：对它们再做 deflate 只会白耗 CPU，
// 有时还会让体积变大（zip 里图片类部件常见的写法就是直接 Store）。
var storeExtensions = map[string]bool{
	"png": true, "jpg": true, "jpeg": true, "gif": true, "webp": true,
	"tiff": true, "tif": true, "ico": true, "mp3": true, "mp4": true,
	"m4a": true, "wmv": true, "avi": true,
}

// Clone 返回内容类型表的深拷贝。
// 写出阶段要在原表上增删 Override，直接改读侧那份会让 Package 的后续读取看到脏数据。
func (t *Types) Clone() *Types {
	out := NewTypes()
	if t == nil {
		return out
	}
	for k, v := range t.Defaults {
		out.Defaults[k] = v
	}
	for k, v := range t.Overrides {
		out.Overrides[k] = v
	}
	return out
}

// EnsureDefaults 补齐 OPC 规范内置的两条 Default（rels 与 xml）。
// 原表漏写时按规范补上，而不是让写出的包找不到关系表入口。
func (t *Types) EnsureDefaults() {
	if t.Defaults == nil {
		t.Defaults = map[string]string{}
	}
	if _, ok := t.Defaults["rels"]; !ok {
		t.Defaults["rels"] = CTRelationships
	}
	if _, ok := t.Defaults["xml"]; !ok {
		t.Defaults["xml"] = CTXML
	}
}

type typesDoc struct {
	XMLName   xml.Name     `xml:"Types"`
	Defaults  []ctDefault  `xml:"Default"`
	Overrides []ctOverride `xml:"Override"`
}

// marshalTypes 生成内容类型文档。written 非 nil 时只保留仍在包里的 Override。
//
// 两套映射都按键名升序输出：内容类型表是包里第一个条目，它稳定下来
// 往返产物才有可比性。
func (t *Types) marshalTypes(written map[string]bool) ([]byte, error) {
	doc := typesDoc{
		XMLName: xml.Name{Local: "Types", Space: NSContentTypes},
	}
	if t != nil {
		exts := make([]string, 0, len(t.Defaults))
		for ext := range t.Defaults {
			exts = append(exts, ext)
		}
		sort.Strings(exts)
		for _, ext := range exts {
			if ct := t.Defaults[ext]; ct != "" {
				doc.Defaults = append(doc.Defaults, ctDefault{Extension: ext, ContentType: ct})
			}
		}
		names := make([]string, 0, len(t.Overrides))
		for name := range t.Overrides {
			names = append(names, name)
		}
		sort.Strings(names)
		for _, name := range names {
			key := normalize(name)
			if key == "" || key == ContentPart {
				continue
			}
			if written != nil && !written[key] {
				continue
			}
			doc.Overrides = append(doc.Overrides, ctOverride{PartName: "/" + key, ContentType: t.Overrides[name]})
		}
	}
	body, err := xml.Marshal(&doc)
	if err != nil {
		return nil, excelerr.Wrap(excelerr.CodeWriteFailed, err)
	}
	return append([]byte(xmlHeader), body...), nil
}

// relEntry 是 .rels 的输出单元：TargetMode 为空时必须整个省掉，
// 写成 TargetMode="" 会撞上 ST_TargetMode 的闭集枚举，Excel 视之为损坏。
type relEntry struct {
	ID         string `xml:"Id,attr"`
	Type       string `xml:"Type,attr"`
	Target     string `xml:"Target,attr"`
	TargetMode string `xml:"TargetMode,attr,omitempty"`
}

type relsOutDoc struct {
	XMLName xml.Name   `xml:"Relationships"`
	Items   []relEntry `xml:"Relationship"`
}

// NewRelationships 建一份空关系表，供写出侧逐条追加。
// source 是源部件名；包级关系传空串。
func NewRelationships(source string) *Relationships {
	return &Relationships{Source: normalize(source), byID: make(map[string]Relationship)}
}

// Add 追加一条包内关系，返回分配到的 rId。
func (rs *Relationships) Add(relType, target string) string {
	return rs.add(relType, target, "")
}

// AddExternal 追加一条指向包外目标的关系。
// 外部目标的 Target 是 URL 或本地路径，不做包内路径归一化。
func (rs *Relationships) AddExternal(relType, url string) string {
	return rs.add(relType, url, "External")
}

func (rs *Relationships) add(relType, target, mode string) string {
	if rs.byID == nil {
		rs.byID = make(map[string]Relationship)
	}
	id := rs.nextID()
	r := Relationship{ID: id, Type: relType, Target: target, TargetMode: mode}
	rs.Items = append(rs.Items, r)
	rs.byID[id] = r
	return id
}

// nextID 沿用已有编号的最大值再 +1，而不是从 1 开始找空位。
// 读侧拷来的关系表里 rId7 可能仍在用（例如被别的部件按号引用过），
// 复用低位号会把那条引用指到别处去。
func (rs *Relationships) nextID() string {
	max := 0
	for _, r := range rs.Items {
		if n, ok := relationshipNumber(r.ID); ok && n > max {
			max = n
		}
	}
	for {
		max++
		id := "rId" + strconv.Itoa(max)
		if _, taken := rs.byID[id]; !taken {
			return id
		}
	}
}

// relationshipNumber 取出 rId 末尾的数字；不是这种形态时返回 false。
func relationshipNumber(id string) (int, bool) {
	if !strings.HasPrefix(id, "rId") {
		return 0, false
	}
	return parseIntStrict(id[len("rId"):])
}

func parseIntStrict(s string) (int, bool) {
	n, err := strconv.Atoi(strings.TrimSpace(s))
	if err != nil {
		return 0, false
	}
	return n, true
}

// Remove 按 rId 删掉一条关系，返回是否删动。
// 部件被丢弃（例如重建的工作表不再引用打印机设置）时要连着删它的关系。
func (rs *Relationships) Remove(id string) bool {
	for i, r := range rs.Items {
		if r.ID != id {
			continue
		}
		rs.Items = append(rs.Items[:i], rs.Items[i+1:]...)
		delete(rs.byID, id)
		return true
	}
	return false
}

// Marshal 生成 .rels 的字节。
func (rs *Relationships) Marshal() ([]byte, error) {
	doc := relsOutDoc{XMLName: xml.Name{Local: "Relationships", Space: RelNS}}
	if rs != nil {
		for _, r := range rs.Items {
			if r.Type == "" || r.Target == "" {
				return nil, excelerr.New(excelerr.CodeWriteFailed, "opc: relationship without type or target")
			}
			id := r.ID
			if id == "" {
				id = rs.nextID()
			}
			doc.Items = append(doc.Items, relEntry{ID: id, Type: r.Type, Target: r.Target, TargetMode: r.TargetMode})
		}
	}
	body, err := xml.Marshal(&doc)
	if err != nil {
		return nil, excelerr.Wrap(excelerr.CodeWriteFailed, err)
	}
	return append([]byte(xmlHeader), body...), nil
}

// Body 惰性提供部件字节。
//
// 收函数而不是收 []byte：按原字节回写的部件加起来可能远大于可用内存，
// 按写出顺序现取才能免掉"先把整包复制一遍"（§14 的内存预算）。
// 每个 Body 恰好被调用一次，调用方需要重读时自行缓存。
type Body func() ([]byte, error)

// Static 把已在内存里的字节包成 Body。
func Static(data []byte) Body {
	return func() ([]byte, error) { return data, nil }
}

// WriterOptions 是写出配置。
type WriterOptions struct {
	// CompressionLevel 取压缩档位：0 与 CompressDefault(-1) 为默认档，
	// 1~9 直接交给 compress/flate（越大越慢），小于 CompressDefault 则完全不压。
	// 自带压缩的部件（图片、音视频）一律 Store，不受此项影响。
	//
	// 零值刻意当"未设置"而不是"不压缩"：本包的默认必须偏保守，
	// 否则一个忘记填档位的新包会白胖一倍。
	CompressionLevel int
	// Modified 写入各条目的时间戳，零值取 fixedModified。
	Modified time.Time
}

const (
	// CompressDefault 交给压缩器选默认档。
	CompressDefault = -1
	// CompressNone 不压缩，条目一律存原文。
	CompressNone = -2
)

type outPart struct {
	name string
	body Body
}

// Writer 写出一个 OPC 包。
//
// 用法是先 Add 全部部件、Rels 追加关系，最后 Write：Write 之前不落任何字节，
// 因此内容类型表与关系表能按最终确实写出的部件集合生成。非并发安全。
type Writer struct {
	dst   io.Writer
	parts map[string]*outPart
	order []string
	rels  map[string]*Relationships
	types *Types
	opt   WriterOptions
}

// NewWriter 创建写出器。types 为 nil 时用内置默认值建一份空表。
func NewWriter(dst io.Writer, types *Types, opt WriterOptions) *Writer {
	if types == nil {
		types = NewTypes()
	} else {
		types = types.Clone()
	}
	types.EnsureDefaults()
	return &Writer{
		dst:   dst,
		parts: make(map[string]*outPart),
		rels:  make(map[string]*Relationships),
		types: types,
		opt:   opt,
	}
}

// Types 返回写出器实际使用的内容类型表副本。
func (w *Writer) Types() *Types { return w.types }

// Add 登记一个部件。
//
// contentType 非空时顺带登记它的 Override；为空表示已有声明够用
// （按原字节回写的部件多数如此，其类型来自原包的内容类型表）。
func (w *Writer) Add(name, contentType string, body Body) error {
	if body == nil {
		return excelerr.New(excelerr.CodeWriteFailed, "opc: nil part body")
	}
	key := normalize(name)
	if key == "" || key == ContentPart || isRelsPart(key) || !validPartName(key) {
		return excelerr.Errorf(excelerr.CodeWriteFailed, "opc: cannot write part %q", name)
	}
	if _, dup := w.parts[key]; dup {
		return excelerr.Errorf(excelerr.CodeWriteFailed, "opc: part %q added twice", key)
	}
	if contentType != "" {
		w.types.SetOverride(key, contentType)
	}
	w.parts[key] = &outPart{name: key, body: body}
	w.order = append(w.order, key)
	return nil
}

// AddBytes 登记一个字节部件。
func (w *Writer) AddBytes(name, contentType string, data []byte) error {
	return w.Add(name, contentType, Static(data))
}

// Has 报告部件是否已登记。
func (w *Writer) Has(name string) bool {
	_, ok := w.parts[normalize(name)]
	return ok
}

// Rels 返回 source 的关系表，不存在时新建一份空的并登记。
// 拿到返回值后直接 Add 即可，不必再写回。
func (w *Writer) Rels(source string) *Relationships {
	key := normalize(source)
	if rs, ok := w.rels[key]; ok {
		return rs
	}
	rs := NewRelationships(key)
	w.rels[key] = rs
	return rs
}

// SetRels 用给定关系表替换 source 的关系。传 nil 表示不写这个源的关系。
func (w *Writer) SetRels(source string, rs *Relationships) {
	key := normalize(source)
	if rs == nil {
		delete(w.rels, key)
		return
	}
	rs.Source = key
	w.rels[key] = rs
}

// SourceRels 返回 source 已登记的关系表，没有时返回 nil（区别于 Rels 的建空表）。
func (w *Writer) SourceRels(source string) *Relationships { return w.rels[normalize(source)] }

// Parts 返回已登记的部件名，按名升序（不含内容类型表与关系表）。
func (w *Writer) Parts() []string {
	out := make([]string, 0, len(w.parts))
	for name := range w.parts {
		out = append(out, name)
	}
	sort.Strings(out)
	return out
}

// Write 生成内容类型表与全部关系表，再按固定顺序写出 zip。
//
// 条目顺序是 [Content_Types].xml、_rels/.rels、其余按部件名升序。
// OPC 不要求顺序，固定它是为了让往返产物可逐字节比对。
func (w *Writer) Write() error {
	if w.dst == nil {
		return excelerr.New(excelerr.CodeWriteFailed, "opc: writer has no destination")
	}

	relsFor := make(map[string][]byte, len(w.rels))
	written := make(map[string]bool, len(w.parts)+len(w.rels)+1)
	for name := range w.parts {
		written[name] = true
	}
	for source, rs := range w.rels {
		if rs.Len() == 0 {
			continue // 空关系表不产出：Excel 不写它，留着只会让包多一个无意义条目。
		}
		if source != "" && !written[source] {
			return excelerr.Errorf(excelerr.CodeWriteFailed,
				"opc: relationship part for %q but that part is not written", source)
		}
		data, err := rs.Marshal()
		if err != nil {
			return err
		}
		part := PartName(source)
		if _, dup := w.parts[part]; dup {
			return excelerr.Errorf(excelerr.CodeWriteFailed, "opc: %q is both a part and a relationship part", part)
		}
		relsFor[part] = data
		written[part] = true
	}

	// 未声明的部件必须在这里拦住：写出去只会得到一个 Excel 打不开的包，
	// 而错误要到用户手上才暴露，排查成本高得多。
	for name := range written {
		if name == ContentPart || isRelsPart(name) {
			continue
		}
		if w.types.ContentType(name) == "" {
			return excelerr.Errorf(excelerr.CodeWriteFailed, "opc: no content type for part %q", name)
		}
	}

	typesData, err := w.types.marshalTypes(written)
	if err != nil {
		return err
	}

	zw := zip.NewWriter(w.dst)
	// archive/zip 没有公开的级别旋钮，1~9 只能靠接管 Deflate 压缩器递下去。
	if level := w.compression(); level > CompressDefault {
		zw.RegisterCompressor(zip.Deflate, func(out io.Writer) (io.WriteCloser, error) {
			return flate.NewWriter(out, level)
		})
	}

	if err := w.writeEntry(zw, ContentPart, typesData); err != nil {
		return err
	}
	for _, name := range w.sortedNames(relsFor) {
		if err := w.writeEntry(zw, name, relsFor[name]); err != nil {
			return err
		}
	}
	for _, name := range w.Parts() {
		data, err := w.parts[name].body()
		if err != nil {
			return err
		}
		if err := w.writeEntry(zw, name, data); err != nil {
			return err
		}
	}
	return zw.Close()
}

// sortedNames 返回关系表的写出顺序：包级关系在前，其余按名升序。
func (w *Writer) sortedNames(relsFor map[string][]byte) []string {
	out := make([]string, 0, len(relsFor))
	for name := range relsFor {
		out = append(out, name)
	}
	sort.Slice(out, func(i, j int) bool {
		if (out[i] == "_rels/.rels") != (out[j] == "_rels/.rels") {
			return out[i] == "_rels/.rels"
		}
		return out[i] < out[j]
	})
	return out
}

func (w *Writer) writeEntry(zw *zip.Writer, name string, data []byte) error {
	modified := w.opt.Modified
	if modified.IsZero() {
		modified = fixedModified
	}
	method := zip.Deflate
	if w.compression() < CompressDefault || storedAsIs(name) {
		method = zip.Store
	}
	hdr := &zip.FileHeader{Name: name, Method: method, Modified: modified}
	fw, err := zw.CreateHeader(hdr)
	if err != nil {
		return excelerr.Wrap(excelerr.CodeWriteFailed, err)
	}
	if _, err := fw.Write(data); err != nil {
		return excelerr.Wrap(excelerr.CodeWriteFailed, err)
	}
	return nil
}

// compression 归一档位：零值按默认档处理。
func (w *Writer) compression() int {
	if w.opt.CompressionLevel == 0 {
		return CompressDefault
	}
	return w.opt.CompressionLevel
}

// RelTarget 把包内部件名换算成相对源部件的 Target 写法，是 Resolve 的反向。
//
// 关系的 Target 按 OPC 规定既可相对也可绝对，但 Excel 一律写相对路径，
// 跟着写才能让往返产物与人手工用 Excel 生成的文件长得一样。
// source 传空串表示包级关系，此时结果不带 ../ 前缀。
func RelTarget(source, target string) string {
	src := normalize(source)
	dst := normalize(target)
	if dst == "" {
		return ""
	}
	dir := ""
	if i := strings.LastIndexByte(src, '/'); i >= 0 {
		dir = src[:i]
	}
	srcSegs := pathSegments(dir)
	dstSegs := pathSegments(dst)
	// 最后一段是文件名，不参与公共前缀消去，否则 ../ 会少算一层。
	common := 0
	for common < len(srcSegs) && common < len(dstSegs)-1 && srcSegs[common] == dstSegs[common] {
		common++
	}
	var b strings.Builder
	for i := common; i < len(srcSegs); i++ {
		b.WriteString("../")
	}
	b.WriteString(strings.Join(dstSegs[common:], "/"))
	return b.String()
}

// pathSegments 按 / 拆分路径，忽略空段（前导斜杠归一化后不应出现，防御性处理）。
func pathSegments(p string) []string {
	if p == "" {
		return nil
	}
	out := make([]string, 0, strings.Count(p, "/")+1)
	for _, s := range strings.Split(p, "/") {
		if s != "" {
			out = append(out, s)
		}
	}
	return out
}

func storedAsIs(name string) bool {
	i := strings.LastIndexByte(name, '.')
	if i < 0 {
		return false
	}
	return storeExtensions[strings.ToLower(name[i+1:])]
}
