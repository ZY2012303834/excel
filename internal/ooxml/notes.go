package ooxml

import (
	"fmt"
	"strings"
)

// Notes 收集解析过程中的非致命问题。
//
// 它们不是 error：文件能读出来，但调用方需要知道哪些信息是近似的。
// 编排层最终把它们转进 model.Workbook.Warnings。
//
// 去重是必要的：共享公式从属格、sst 索引越界这类问题会按单元格触发，
// 一个百万格的表能产出百万条完全相同的文本。
type Notes struct {
	seen map[string]bool
	list []string
}

// Addf 追加一条警告。
func (n *Notes) Addf(format string, args ...any) {
	if n == nil {
		return
	}
	n.Add(fmt.Sprintf(format, args...))
}

// Add 追加一条警告，重复文本忽略。
func (n *Notes) Add(msg string) {
	if n == nil || msg == "" {
		return
	}
	if n.seen == nil {
		n.seen = make(map[string]bool)
	}
	if n.seen[msg] {
		return
	}
	n.seen[msg] = true
	n.list = append(n.list, msg)
}

// All 按加入顺序返回全部警告。
func (n *Notes) All() []string {
	if n == nil {
		return nil
	}
	return n.list
}

// truncText 截断过长文本，用于警告消息里的片段。
func truncText(s string, max int) string {
	s = strings.TrimSpace(s)
	r := []rune(s)
	if len(r) <= max {
		return s
	}
	return string(r[:max]) + "…"
}
