// 本文件是 quickxml 事件流的遍历工具，与 decoder.go 里的 encoding/xml
// 版一一对应（Q 后缀区分）。分工是立项时定死的：worksheet 热部件走
// quickxml，冷部件（workbook/styles/sharedStrings/rels）继续走 stdlib。
// 新增调用点前先确认自己在哪一侧，勿混用两套栈。
package ooxml

import (
	"io"
	"strconv"
	"strings"

	excelerr "github.com/ZY2012303834/excel/errors"
	"github.com/ZY2012303834/excel/internal/quickxml"
)

// wrapQ 收敛 quickxml 错误，语义对齐 wrapDecodeError。
//
// io.EOF 出现在这些工具内部时同样是"元素没读完流就断了"：
// 各顶层循环都先自行判 EOF 再退出，能走到这里的只剩截断。
func wrapQ(err error) error {
	if err == io.EOF || err == io.ErrUnexpectedEOF {
		return excelerr.Corrupted("XML is truncated: the element ended before its closing tag", err)
	}
	if e, ok := err.(*excelerr.Error); ok {
		return e
	}
	return excelerr.Corrupted("malformed XML: "+err.Error(), err)
}

// attrMap 是当前 Start 事件属性字典（冷元素路径用）：键已剥前缀，
// 同名取首个（与 Attr 口径一致）。热路径（row/c/v）不经它，直接 Attr 探测。
// 注意值只在事件期内有效，这里入 map 时已完成 string 拷贝。
// 定义成命名类型（底层 map[string]string）：既能在其上挂 str/boolean 等
// 取值方法，又能按底层类型直接传给 page.go 那批 map[string]string 签名的 take 系列。
type attrMap map[string]string

func attrMapOf(d *quickxml.Dec) attrMap {
	kvs := d.Attrs()
	if len(kvs) == 0 {
		return attrMap{}
	}
	m := make(attrMap, len(kvs))
	for _, a := range kvs {
		k := string(a.Key)
		if _, dup := m[k]; !dup {
			m[k] = string(a.Val)
		}
	}
	return m
}

func (m attrMap) str(name, def string) string {
	if v, ok := m[name]; ok {
		return v
	}
	return def
}

func (m attrMap) has(name string) bool {
	_, ok := m[name]
	return ok
}

func (m attrMap) boolean(name string, def bool) bool {
	v, ok := m[name]
	if !ok {
		return def
	}
	return onBool(v)
}

func (m attrMap) integer(name string, def int) int {
	v, ok := m[name]
	if !ok {
		return def
	}
	n, err := strconv.Atoi(strings.TrimSpace(v))
	if err != nil {
		return def
	}
	return n
}

func (m attrMap) unsigned(name string, def uint32) uint32 {
	v, ok := m[name]
	if !ok {
		return def
	}
	n, err := strconv.ParseUint(strings.TrimSpace(v), 10, 32)
	if err != nil {
		return def
	}
	return uint32(n)
}

func (m attrMap) floaty(name string, def float64) float64 {
	v, ok := m[name]
	if !ok {
		return def
	}
	f, err := strconv.ParseFloat(strings.TrimSpace(v), 64)
	if err != nil {
		return def
	}
	return f
}

// skipElementQ 把游标推进到当前元素的结束标签之后（刚读完 StartElement 时调用）。
// 自闭合标签 quickxml 会补发 End，depth 逻辑与 stdlib 版完全一致。
func skipElementQ(d *quickxml.Dec) error {
	depth := 0
	for {
		op, err := d.Next()
		if err != nil {
			return wrapQ(err)
		}
		switch op {
		case quickxml.OpStart:
			depth++
		case quickxml.OpEnd:
			if depth == 0 {
				return nil
			}
			depth--
		}
	}
}

// textUntilQ 收当前元素的直接字符数据直到自身闭合，结果写进 *buf
// （调用方提供复用缓冲，从 *buf[:0] 起步）。口径与 stdlib 版 textUntil
// 一致：嵌套子元素的文本不计（depth==0 段才收）。
func textUntilQ(d *quickxml.Dec, buf *[]byte) error {
	*buf = (*buf)[:0]
	depth := 0
	for {
		op, err := d.Next()
		if err != nil {
			return wrapQ(err)
		}
		switch op {
		case quickxml.OpStart:
			depth++
		case quickxml.OpEnd:
			if depth == 0 {
				return nil
			}
			depth--
		case quickxml.OpText:
			if depth == 0 {
				*buf = append(*buf, d.Bytes()...)
			}
		}
	}
}

// attrStringQ 取字符串属性，缺失时返回默认值。
func attrStringQ(d *quickxml.Dec, name, def string) string {
	v := d.Attr(name)
	if v == nil {
		return def
	}
	return string(v)
}

// attrBoolQ 取布尔属性（onBool 口径不变）。
func attrBoolQ(d *quickxml.Dec, name string, def bool) bool {
	v := d.Attr(name)
	if v == nil {
		return def
	}
	return onBool(string(v))
}

// attrIntQ 取整数属性，解析失败返回默认值而不报错（口径同 attrInt）。
func attrIntQ(d *quickxml.Dec, name string, def int) int {
	v := d.Attr(name)
	if v == nil {
		return def
	}
	n, err := strconv.Atoi(strings.TrimSpace(string(v)))
	if err != nil {
		return def
	}
	return n
}

// attrUintQ 取非负整数属性（口径同 attrUint）。
func attrUintQ(d *quickxml.Dec, name string, def uint32) uint32 {
	v := d.Attr(name)
	if v == nil {
		return def
	}
	n, err := strconv.ParseUint(strings.TrimSpace(string(v)), 10, 32)
	if err != nil {
		return def
	}
	return uint32(n)
}

// attrFloatQ 取浮点属性（口径同 attrFloat）。
func attrFloatQ(d *quickxml.Dec, name string, def float64) float64 {
	v := d.Attr(name)
	if v == nil {
		return def
	}
	f, err := strconv.ParseFloat(strings.TrimSpace(string(v)), 64)
	if err != nil {
		return def
	}
	return f
}

// forEachChildQ 遍历当前元素的直接子元素，刚读完父元素开始标签时调用。
// 契约与 forEachChild 相同：回调必须把子元素读完。
func forEachChildQ(d *quickxml.Dec, name string, fn func() error) error {
	for {
		op, err := d.Next()
		if err != nil {
			return wrapQ(err)
		}
		switch op {
		case quickxml.OpEnd:
			if string(d.Name()) == name {
				return nil
			}
		case quickxml.OpStart:
			if err := fn(); err != nil {
				return err
			}
		}
	}
}

// eachChildAttrsQ 遍历父元素的直接子元素，回调拿到 local 名与属性字典，
// 子树自动跳过。适用于 <cols><col/>、<mergeCells><mergeCell/> 这类扁平容器。
func eachChildAttrsQ(d *quickxml.Dec, name string, fn func(elName string, attrs attrMap)) error {
	return forEachChildQ(d, name, func() error {
		el := string(d.Name())
		fn(el, attrMapOf(d))
		return skipElementQ(d)
	})
}

// collectTextRunsQ 收集 end 元素闭合之前的全部正文文本进 b，
// 另回传 <r> 富文本段数。口径与 collectTextRuns 逐分支一致
// （t 收文本、r 递归计段、rPh/phoneticPr/rPr 及未知元素跳过）。
func collectTextRunsQ(d *quickxml.Dec, b *strings.Builder, end string) (int, error) {
	runs := 0
	var scratch []byte
	for {
		op, err := d.Next()
		if err != nil {
			return runs, wrapQ(err)
		}
		switch op {
		case quickxml.OpEnd:
			if string(d.Name()) == end {
				return runs, nil
			}
		case quickxml.OpStart:
			switch string(d.Name()) {
			case "t":
				if err := textUntilQ(d, &scratch); err != nil {
					return runs, err
				}
				b.Write(scratch)
			case "r":
				if _, err := collectTextRunsQ(d, b, "r"); err != nil {
					return runs, err
				}
				runs++
			default:
				// rPh/phoneticPr/rPr 与未知元素一律跳过。
				if err := skipElementQ(d); err != nil {
					return runs, err
				}
			}
		}
	}
}

// parseIntBytes 从字节切片直接手解十进制整数，绕开 string 中转与 strconv 分配。
// 口径对齐 parseInt：允许首尾 ASCII 空白与单个 +/- 号，其余字符或位数溢出返回 ok=false。
// 热路径（<row r>、<c r> 的行数字）每格都走这里，故不走 strconv。
func parseIntBytes(b []byte) (int, bool) {
	i, j := 0, len(b)
	for i < j && isSpaceByte(b[i]) {
		i++
	}
	for j > i && isSpaceByte(b[j-1]) {
		j--
	}
	if i == j {
		return 0, false
	}
	neg := false
	switch b[i] {
	case '+':
		i++
	case '-':
		neg = true
		i++
	}
	if i == j || j-i > 18 {
		return 0, false
	}
	n := 0
	for ; i < j; i++ {
		c := b[i]
		if c < '0' || c > '9' {
			return 0, false
		}
		n = n*10 + int(c-'0')
	}
	if neg {
		n = -n
	}
	return n, true
}

// isSpaceByte 判断 XML 属性值里可忽略的 ASCII 空白。
func isSpaceByte(c byte) bool {
	return c == ' ' || c == '\t' || c == '\n' || c == '\r'
}
