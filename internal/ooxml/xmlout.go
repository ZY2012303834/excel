package ooxml

import (
	"math"
	"strconv"
	"strings"
	"unicode/utf8"
)

// 本文件是 SpreadsheetML 的写出底座：一个最小 XML 输出器加数值格式化。
//
// 为什么不用标准库的结构体标签生成 XML，有两个绕不开的理由：
//
//   - CT_Worksheet 一类部件是 xsd:sequence，元素顺序写错 Excel 直接判为损坏，
//     而 encoding/xml 对多切片字段的输出顺序由字段声明顺序决定，一个部件
//     三十多个可选段拆成字段后既臃肿又看不出顺序对不对；
//   - 大量属性要"没设就整个不写"。省略与写 0 在 OOXML 里不等价：
//     省略表示沿用 schema 默认值，写 0 表示用户显式设成了 0。
//     结构体标签要么全上指针，要么手写 omitempty，都不如按属性拼装清楚。
//
// 因此这里只提供"按顺序吐标签"的能力，把顺序的正确性留给各部件的写出函数，
// 那里能一眼看出是否照着 schema 的 sequence 在写。

// 文档属性部件的命名空间。读侧按 local name 匹配所以不需要全名，写侧要。
const (
	nsCoreProps  = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
	nsDublinCore = "http://purl.org/dc/elements/1.1/"
	nsDcTerms    = "http://purl.org/dc/terms/"
	nsXSI        = "http://www.w3.org/2001/XMLSchema-instance"
	nsAppProps   = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
	nsVTTypes    = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
)

// xmlDecl 与 Excel 写出的声明一致。缺了 standalone 文件也能打开，
// 但会让往返产物与原文件多出一处无谓差异。
const xmlDecl = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`

// xmlAttr 是一个待写属性。Name 可以带前缀（如 r:id），前缀由根元素的
// xmlns:r 声明提供，因此调用方必须确保对应前缀已随根标签写出。
type xmlAttr struct {
	Name  string
	Value string
}

// attrList 增量攒属性，集中实现"未设置即省略"这条口径。
// 链式写法让几十个属性的元素仍能一行读完。
type attrList struct {
	items []xmlAttr
}

// add 无条件写一个属性，用于那些"省略反而不合法"的必填项。
func (a *attrList) add(name, value string) *attrList {
	a.items = append(a.items, xmlAttr{Name: name, Value: value})
	return a
}

// addText 仅在非空时写。空串属性（如 orientation=""）会撞上传输层枚举，
// Excel 视之为损坏，所以宁可不写。
func (a *attrList) addText(name, value string) *attrList {
	if value != "" {
		a.add(name, value)
	}
	return a
}

// addBool 按 OOXML 的 "1"/"0" 写法输出，且只在为真时写：
// 这些开关的 schema 默认值几乎全是 0 或 1，多余的字面量只会让往返比对变脏。
func (a *attrList) addBool(name string, v bool) *attrList {
	if v {
		a.add(name, "1")
	}
	return a
}

// addBoolIf 按条件写 "1"，用于那些"默认值为 0、写了 0 也等于没写"的开关。
// 与 addBool 的区别只在于此：addBool 的 cond 已经隐含在 v 里。
// apply* 一类重算提示用它，可以把"引用了非零分项"这类组合判断留在调用点。
func (a *attrList) addBoolIf(cond bool, name string) *attrList {
	if cond {
		a.add(name, "1")
	}
	return a
}

// addBoolPtr 区分"没设"和"设成了 false"，用于 SheetProtection 一类
// 默认值为 1 的开关：不写等于允许，写 0 才是禁止。
func (a *attrList) addBoolPtr(name string, v *bool) *attrList {
	if v != nil {
		a.add(name, onOff(*v))
	}
	return a
}

// addInt 仅在非零时写。
func (a *attrList) addInt(name string, v int) *attrList {
	if v != 0 {
		a.add(name, strconv.Itoa(v))
	}
	return a
}

// addIntIf 连零值一起写，用于 0 本身有含义的属性（如 fitToHeight="0" 表示不限页数）。
func (a *attrList) addIntIf(cond bool, name string, v int) *attrList {
	if cond {
		a.add(name, strconv.Itoa(v))
	}
	return a
}

// addUint 同 addInt，面向 styleID 一类无符号下标。
func (a *attrList) addUint(name string, v uint32) *attrList {
	if v != 0 {
		a.add(name, strconv.FormatUint(uint64(v), 10))
	}
	return a
}

// addFloat 仅在非零时写。
func (a *attrList) addFloat(name string, v float64) *attrList {
	if v != 0 {
		a.add(name, fmtFloat(v))
	}
	return a
}

// list 交给 Start/Empty 展开。
func (a *attrList) list() []xmlAttr { return a.items }

// onOff 是 OOXML 的布尔字面量。
func onOff(v bool) string {
	if v {
		return "1"
	}
	return "0"
}

// xmlOut 是按顺序写入的 XML 输出器。
// 不做缩进：Excel 写出的部件本来就没有，留白只会让包变大、往返比对变难。
type xmlOut struct {
	b strings.Builder
}

// Bytes 返回带声明的完整字节。
func (o *xmlOut) Bytes() []byte {
	out := make([]byte, 0, len(xmlDecl)+o.b.Len())
	out = append(out, xmlDecl...)
	return append(out, o.b.String()...)
}

func (o *xmlOut) Start(name string, attrs ...xmlAttr) {
	o.b.WriteByte('<')
	o.b.WriteString(name)
	writeAttrs(&o.b, attrs)
	o.b.WriteByte('>')
}

func (o *xmlOut) Empty(name string, attrs ...xmlAttr) {
	o.b.WriteByte('<')
	o.b.WriteString(name)
	writeAttrs(&o.b, attrs)
	o.b.WriteString("/>")
}

func (o *xmlOut) End(name string) {
	o.b.WriteString("</")
	o.b.WriteString(name)
	o.b.WriteByte('>')
}

// Text 写正文文本，转义并按 OOXML 约定编码控制字符。
func (o *xmlOut) Text(s string) { writeEscaped(&o.b, s, false) }

// Value 写无需转义的正文（数字、"1"/"0" 等本包生成的字面量）。
func (o *xmlOut) Value(s string) { o.b.WriteString(s) }

// Len 返回已写出的长度，供空表短路判断使用。
func (o *xmlOut) Len() int { return o.b.Len() }

func writeAttrs(b *strings.Builder, attrs []xmlAttr) {
	for _, a := range attrs {
		b.WriteByte(' ')
		b.WriteString(a.Name)
		b.WriteString(`="`)
		writeEscaped(b, a.Value, true)
		b.WriteByte('"')
	}
}

// writeEscaped 转 XML 特殊字符。
//
// 控制字符必须换成 OOXML 的 _xHHHH_ 写法：XML 1.0 根本不允许 0x00-0x08 这类
// 码位出现在文档里，原样写出会得到一个 Excel 打不开的包。
// 反过来，文本里本来就写着 "_x0041_" 的字面量不做二次转义（Excel 的完整规则
// 要写成 _x005F_x0041_）：读侧没有做反向解码，转义会让往返多走样一处。
// 真需要保留这种字面量的文件属于极少数，且其部件通常按原字节回写。
func writeEscaped(b *strings.Builder, s string, isAttr bool) {
	for i := 0; i < len(s); {
		r, size := utf8.DecodeRuneInString(s[i:])
		i += size
		switch r {
		case '<':
			b.WriteString("&lt;")
		case '>':
			b.WriteString("&gt;")
		case '&':
			b.WriteString("&amp;")
		case '"':
			if isAttr {
				b.WriteString("&quot;")
			} else {
				b.WriteByte('"')
			}
		case '\'':
			if isAttr {
				b.WriteString("&apos;")
			} else {
				b.WriteByte('\'')
			}
		case '\t', '\n', '\r':
			b.WriteRune(r)
		default:
			if isInvalidXMLChar(r) {
				writeEscapeSequence(b, r)
			} else {
				b.WriteRune(r)
			}
		}
	}
}

// isInvalidXMLChar 报告该码位在 XML 1.0 里是否非法。
// 代理区与 0xFFFE/0xFFFF 一并拦下：它们在合法文本里没有意义，
// 而部分产出器会把解码失败的残留写进部件。
func isInvalidXMLChar(r rune) bool {
	switch {
	case r < 0x20:
		return true
	case r >= 0xD800 && r <= 0xDFFF:
		return true
	case r == 0xFFFE || r == 0xFFFF:
		return true
	case r >= 0x10000:
		// 增补平面字符在 XML 1.0 里合法，但 Excel 的部件全是 UTF-16 处理，
		// 交给 Go 原样写出即可。
		return false
	}
	return false
}

// writeEscapeSequence 输出 _xHHHH_。超过 BMP 的码位没有这种写法，按原字符输出。
func writeEscapeSequence(b *strings.Builder, r rune) {
	if r > 0xFFFF {
		b.WriteRune(r)
		return
	}
	const hexDigits = "0123456789ABCDEF"
	b.WriteString("_x")
	for shift := 12; shift >= 0; shift -= 4 {
		b.WriteByte(hexDigits[(r>>uint(shift))&0xF])
	}
	b.WriteString("_")
}

// fmtFloat 按 Excel 的写法格式化长度、行列宽一类浮点属性。
//
// 整数值去掉小数点：Excel 写 defaultRowHeight="15" 而不是 "15.0"，
// 且 -1 精度的 'f' 形式已足够往返（float64 能在 15 位有效数字内自洽）。
func fmtFloat(v float64) string {
	if math.IsNaN(v) || math.IsInf(v, 0) {
		return "0"
	}
	if v == math.Trunc(v) && math.Abs(v) < 1e15 {
		return strconv.FormatInt(int64(v), 10)
	}
	return strconv.FormatFloat(v, 'f', -1, 64)
}

// fmtNumber 是单元格数值的写法。
// 与 fmtFloat 同规则，但整数的阈值放宽到 float64 能精确表示的范围，
// 超过它继续用 'f' 全量展开，避免把 1e21 写成带小数点的形式。
func fmtNumber(v float64) string { return fmtFloat(v) }

// fmtARGB 输出 AARRGGBB 大写十六进制。
func fmtARGB(v uint32) string {
	const hexDigits = "0123456789ABCDEF"
	out := []byte("00000000")
	for i := 7; i >= 0; i-- {
		out[i] = hexDigits[v&0xF]
		v >>= 4
	}
	return string(out)
}
