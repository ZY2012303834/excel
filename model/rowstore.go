package model

import (
	"iter"
	"sort"

	excelerr "github.com/ZY2012303834/excel/errors"
)

// RowStore 解耦"行从哪里来"，使内存、稀疏、临时文件、按需解析等策略共存。
//
// Sheet 不得直接持有 map[int]*Row，否则大文件优化无路可走
// （见 docs/architecture.md §6.2）。
type RowStore interface {
	// RowCount 返回已覆盖的最大行号 + 1（即数据维度高度），空表返回 0。
	RowCount() int

	// Row 取行；不存在返回 ok=false。
	Row(index int) (*Row, bool)

	// SetRow 写入整行；index 为负或越界返回 ErrOutOfRange。
	// r 为 nil 表示删除该行。
	SetRow(index int, r *Row) error

	// Iter 按行号升序遍历实际存在的行，跳过空洞。
	Iter() iter.Seq[*Row]

	// Close 释放底层资源（临时文件句柄等），内存实现为空操作。
	Close() error
}

// MemRowStore 用切片连续存放行，适合中小尺寸、列较密集的表。
type MemRowStore struct {
	rows []*Row
}

// NewMemRowStore 创建空的内存行存储。
func NewMemRowStore() *MemRowStore { return &MemRowStore{} }

// NewMemRowStoreCap 预分配 n 个行槽位。
func NewMemRowStoreCap(n int) *MemRowStore {
	if n < 0 {
		n = 0
	}
	return &MemRowStore{rows: make([]*Row, 0, n)}
}

// RowCount 实现 RowStore。
func (s *MemRowStore) RowCount() int {
	if s == nil {
		return 0
	}
	return len(s.rows)
}

// Row 实现 RowStore。
func (s *MemRowStore) Row(index int) (*Row, bool) {
	if s == nil || index < 0 || index >= len(s.rows) {
		return nil, false
	}
	r := s.rows[index]
	return r, r != nil
}

// SetRow 实现 RowStore。
func (s *MemRowStore) SetRow(index int, r *Row) error {
	if index < 0 || index > MaxRowIndex {
		return excelerr.OutOfRange("row", index, MaxRowIndex)
	}
	if index >= len(s.rows) {
		// 几何扩容：逐行 SetRow 到第 n 行若每次都按 index+1 整片重建，
		// 大表会退化成 O(n²) 拷贝（9.4 万行实测约 44 亿次指针拷贝，
		// GC 被喂爆）。容量够就只延长 len（新槽位天然为 nil，空行语义
		// 与按坐标寻址不变），不够才按倍增重建一次。
		if index < cap(s.rows) {
			s.rows = s.rows[:index+1]
		} else {
			size := index + 1
			if doubled := cap(s.rows) * 2; doubled > size {
				size = doubled
			}
			grow := make([]*Row, size)
			copy(grow, s.rows)
			s.rows = grow[:index+1]
		}
	}
	if r != nil {
		r.Index = index
	}
	s.rows[index] = r
	return nil
}

// Iter 实现 RowStore。
func (s *MemRowStore) Iter() iter.Seq[*Row] {
	return func(yield func(*Row) bool) {
		if s == nil {
			return
		}
		for _, r := range s.rows {
			if r == nil {
				continue
			}
			if !yield(r) {
				return
			}
		}
	}
}

// Close 实现 RowStore。
func (s *MemRowStore) Close() error { return nil }

// SparseRowStore 用 map 存放行，适合行数少但行号跨度大的表
// （例如仅第 1 行与第 100000 行有数据）。
type SparseRowStore struct {
	rows   map[int]*Row
	keys   []int
	sorted bool
}

// NewSparseRowStore 创建空的稀疏行存储。
func NewSparseRowStore() *SparseRowStore {
	return &SparseRowStore{rows: make(map[int]*Row, 16)}
}

// RowCount 实现 RowStore，返回最大行号 + 1。
func (s *SparseRowStore) RowCount() int {
	if s == nil || len(s.rows) == 0 {
		return 0
	}
	max := -1
	for i := range s.rows {
		if i > max {
			max = i
		}
	}
	return max + 1
}

// Len 返回实际存在的行数（不含空洞）。
func (s *SparseRowStore) Len() int {
	if s == nil {
		return 0
	}
	return len(s.rows)
}

// Row 实现 RowStore。
func (s *SparseRowStore) Row(index int) (*Row, bool) {
	if s == nil {
		return nil, false
	}
	r, ok := s.rows[index]
	return r, ok && r != nil
}

// SetRow 实现 RowStore。
func (s *SparseRowStore) SetRow(index int, r *Row) error {
	if index < 0 || index > MaxRowIndex {
		return excelerr.OutOfRange("row", index, MaxRowIndex)
	}
	if r == nil {
		if _, ok := s.rows[index]; !ok {
			return nil
		}
		delete(s.rows, index)
		s.sorted = false
		return nil
	}
	r.Index = index
	if _, ok := s.rows[index]; !ok {
		s.keys = append(s.keys, index)
		s.sorted = false
	}
	s.rows[index] = r
	return nil
}

// Iter 实现 RowStore，按行号升序。
func (s *SparseRowStore) Iter() iter.Seq[*Row] {
	return func(yield func(*Row) bool) {
		if s == nil || len(s.rows) == 0 {
			return
		}
		s.ensureSorted()
		for _, k := range s.keys {
			r := s.rows[k]
			if r == nil {
				continue
			}
			if !yield(r) {
				return
			}
		}
	}
}

func (s *SparseRowStore) ensureSorted() {
	if s.sorted {
		return
	}
	// keys 可能因删除而残留，重建以保证与实际行集合一致。
	s.keys = s.keys[:0]
	for k := range s.rows {
		s.keys = append(s.keys, k)
	}
	sort.Ints(s.keys)
	s.sorted = true
}

// Close 实现 RowStore。
func (s *SparseRowStore) Close() error { return nil }
