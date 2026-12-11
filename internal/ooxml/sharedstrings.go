package ooxml

import (
	"encoding/xml"
	"io"
	"strings"
)

// StringTable 是 xl/sharedStrings.xml 的解析结果。
//
// 它是随机访问表：worksheet 里 t="s" 的单元格存的是索引，
// 因此整表必须驻留内存。这一点无法回避——除非把索引延迟到
// 单元格被访问时再解析，而那需要包句柄常驻，收益不足以换来复杂度。
type StringTable struct {
	items []string

	// rich 是由多段 <r> 拼成的条目数，语义见 Rich。
	rich int
}

// Rich 返回富文本条目数。
//
// 拼接成纯文本就意味着 rPr 里的字符级格式（局部加粗、颜色、字体）
// 在模型里没有落点。它们不是显示细节：一个只加粗了前三个字的标题，
// 回写后会变成全粗或全不粗。调用方据此决定要不要保留原部件字节。
func (t *StringTable) Rich() int {
	if t == nil {
		return 0
	}
	return t.rich
}

// ParseSharedStrings 流式解析共享字符串表。
//
// 每个 <si> 可能由多段 <r> 富文本组成，模型只保留拼接后的纯文本：
// 富文本的内部字符样式在统一模型里无处存放，由 Read 按"部分映射"
// 把整个部件的原字节留在 Workbook.RawParts 上兜住往返。
func ParseSharedStrings(r io.Reader) (*StringTable, error) {
	dec := newDecoder(r)
	t := &StringTable{}
	for {
		tok, err := dec.Token()
		if err == io.EOF {
			return t, nil
		}
		if err != nil {
			return nil, wrapDecodeError(err)
		}
		start, ok := tok.(xml.StartElement)
		if !ok {
			continue
		}
		switch start.Name.Local {
		case "sst":
			// 根元素跳过会吞掉整张表，必须放行。
			// 其 count / uniqueCount 属性不参与长度判定：写坏的产出器很常见，
			// 真实长度只能由 <si> 计数得出。
		case "si":
			s, runs, err := readStringItem(dec)
			if err != nil {
				return nil, err
			}
			if runs > 0 {
				t.rich++
			}
			t.items = append(t.items, s)
		default:
			if err := skipElement(dec); err != nil {
				return nil, err
			}
		}
	}
}

// readStringItem 收集一个 <si> 内的全部文本，并回传富文本段数。
// 调用前刚读完 <si> 开始标签。富文本的拼接规则见 collectTextRuns。
func readStringItem(dec *xml.Decoder) (string, int, error) {
	var b strings.Builder
	runs, err := collectTextRuns(dec, &b, "si")
	if err != nil {
		return "", runs, err
	}
	return b.String(), runs, nil
}

// Len 返回条目数。
func (t *StringTable) Len() int {
	if t == nil {
		return 0
	}
	return len(t.items)
}

// Get 按索引取文本。越界返回 ok=false，由调用方决定是报错还是记警告：
// 索引越界说明 sst 与 sheet 不一致，属于文件自身的问题。
func (t *StringTable) Get(i int) (string, bool) {
	if t == nil || i < 0 || i >= len(t.items) {
		return "", false
	}
	return t.items[i], true
}

// Items 返回底层切片，仅供测试与调试使用。
func (t *StringTable) Items() []string {
	if t == nil {
		return nil
	}
	return t.items
}
