package model

import (
	"sort"
	"strings"
	"sync"
)

// RawPart 是一个未能映射进统一模型、但必须原样保留的文件部件。
//
// 往返保真的核心：读取时收集，写入时按策略回写（见 docs/architecture.md §13）。
type RawPart struct {
	// Name 是部件名，统一使用不带前导斜杠的形式，如 "xl/vbaProject.bin"。
	Name string
	// ContentType 是 [Content_Types].xml 中登记的类型，空表示沿用原文件中的声明。
	ContentType string
	// SourcePart 记录该部件所属的容器内原始路径（与 Name 不同时才有意义）。
	SourcePart string

	data     []byte
	lazy     func() ([]byte, error)
	modified bool
}

// NewRawPart 以已知字节构造部件。
func NewRawPart(name, contentType string, data []byte) *RawPart {
	return &RawPart{Name: normalizePartName(name), ContentType: contentType, data: data}
}

// NewLazyRawPart 构造延迟加载的部件，避免一次性把整个包读进内存。
func NewLazyRawPart(name, contentType string, load func() ([]byte, error)) *RawPart {
	return &RawPart{Name: normalizePartName(name), ContentType: contentType, lazy: load}
}

// Bytes 返回部件字节。
func (p *RawPart) Bytes() ([]byte, error) {
	if p == nil {
		return nil, nil
	}
	if p.data != nil {
		return p.data, nil
	}
	if p.lazy != nil {
		return p.lazy()
	}
	return nil, nil
}

// SetData 覆盖部件内容并标记为已修改。
func (p *RawPart) SetData(data []byte) {
	p.data = data
	p.lazy = nil
	p.modified = true
}

// Modified 报告部件是否被本库改动过。
// 未改动的部件在 PreserveRaw 策略下按原字节回写。
func (p *RawPart) Modified() bool { return p != nil && p.modified }

// SizeHint 返回已知字节长度，未知（延迟加载）时返回 -1。
func (p *RawPart) SizeHint() int {
	if p == nil || p.data == nil {
		return -1
	}
	return len(p.data)
}

// VerbatimSource 提供"按名字取回原包部件字节"的能力，是往返保真的另一条腿。
//
// 与 RawParts 的分工得说清，否则两者看着重叠：RawParts 存的是
// "模型接不住、必须留"的那少数部件；VerbatimSource 面向整个原包，
// 让写侧在未修改的部件上直接拷原字节，不必在读取时把整包复制进内存
// （§14 的内存预算）。因此它是"能力"而不是"数据"：取不到字节
// （源已关闭、非文件来源）时写侧必须能回退到模型重建，而不是报错。
type VerbatimSource interface {
	// PartNames 返回原包内的全部部件名（正斜杠、无前导斜杠）。
	PartNames() []string
	// ReadPart 返回部件的原始字节，不存在时返回 (nil, nil)。
	ReadPart(name string) ([]byte, error)
	// PartContentType 返回该部件在 [Content_Types].xml 里登记的类型。
	PartContentType(name string) string
}

// verbatimSourceKey 是原包在 Extensions 上的键，与 reportKey 同一路数：
// 加包名前缀是为了避开驱动自己放的扩展键。
const verbatimSourceKey = "excel/verbatim-source"

// AttachVerbatimSource 把原包挂到工作簿上供写侧取字节。
//
// Driver.Open 只能回传 *Workbook，而"未修改部件按原字节回写"（§13）
// 需要一个能随机读取原包的通道，Extensions 就是为这类格式侧信息准备的。
func (w *Workbook) AttachVerbatimSource(src VerbatimSource) {
	if w == nil || src == nil {
		return
	}
	if w.Extensions == nil {
		w.Extensions = make(map[string]any)
	}
	w.Extensions[verbatimSourceKey] = src
}

// VerbatimOf 取出读取阶段挂上的原包。没有则返回 nil：
// 新建的工作簿、以及只保留字节的链路本来就没有原包。
func VerbatimOf(w *Workbook) VerbatimSource {
	if w == nil || w.Extensions == nil {
		return nil
	}
	src, _ := w.Extensions[verbatimSourceKey].(VerbatimSource)
	return src
}

func normalizePartName(name string) string {
	name = strings.ReplaceAll(name, "\\", "/")
	return strings.TrimPrefix(name, "/")
}

// PartStore 是并发安全的部件集合。
type PartStore struct {
	mu    sync.RWMutex
	parts map[string]*RawPart
}

// NewPartStore 创建空部件存储。
func NewPartStore() *PartStore {
	return &PartStore{parts: make(map[string]*RawPart)}
}

// Set 放入部件，同名覆盖。
func (s *PartStore) Set(p *RawPart) {
	if s == nil || p == nil || p.Name == "" {
		return
	}
	s.mu.Lock()
	defer s.mu.Unlock()
	if s.parts == nil {
		s.parts = make(map[string]*RawPart)
	}
	s.parts[p.Name] = p
}

// SetBytes 放入一个已知内容的部件。
func (s *PartStore) SetBytes(name, contentType string, data []byte) {
	s.Set(NewRawPart(name, contentType, data))
}

// Get 按名取部件。
func (s *PartStore) Get(name string) (*RawPart, bool) {
	if s == nil {
		return nil, false
	}
	s.mu.RLock()
	defer s.mu.RUnlock()
	p, ok := s.parts[normalizePartName(name)]
	return p, ok
}

// Bytes 取部件内容；不存在返回 ok=false。
func (s *PartStore) Bytes(name string) ([]byte, bool, error) {
	p, ok := s.Get(name)
	if !ok {
		return nil, false, nil
	}
	b, err := p.Bytes()
	return b, err == nil, err
}

// Delete 移除部件。
func (s *PartStore) Delete(name string) {
	if s == nil {
		return
	}
	s.mu.Lock()
	defer s.mu.Unlock()
	delete(s.parts, normalizePartName(name))
}

// Names 返回按字典序排序的部件名，便于生成确定性的输出。
func (s *PartStore) Names() []string {
	if s == nil {
		return nil
	}
	s.mu.RLock()
	defer s.mu.RUnlock()
	out := make([]string, 0, len(s.parts))
	for name := range s.parts {
		out = append(out, name)
	}
	sort.Strings(out)
	return out
}

// Len 返回部件数量。
func (s *PartStore) Len() int {
	if s == nil {
		return 0
	}
	s.mu.RLock()
	defer s.mu.RUnlock()
	return len(s.parts)
}

// Each 按名字升序遍历部件，回调返回 error 会中止遍历。
func (s *PartStore) Each(fn func(*RawPart) error) error {
	for _, name := range s.Names() {
		p, ok := s.Get(name)
		if !ok {
			continue
		}
		if err := fn(p); err != nil {
			return err
		}
	}
	return nil
}
