// Package ooxml 解码 OOXML（ECMA-376）SpreadsheetML 部件。
//
// 设计约束（docs/architecture.md §9、§17 阶段 2）：
//
//   - 只用标准库 encoding/xml，不引入任何第三方依赖；
//   - worksheet 是热路径且体积可达数百 MB，必须流式 token 解析，
//     不允许整体 Unmarshal 成中间结构；
//   - 属性一律按 local name 取值并配显式布尔解析：Excel 写 hidden="1"，
//     WPS 与 LibreOffice 偶尔写 hidden="true"，Go 的 struct tag 布尔转换
//     不做归整，因此这里统一用 onBool。
package ooxml

import (
	"encoding/xml"
	"io"
	"strconv"
	"strings"

	excelerr "github.com/ZY2012303834/excel/errors"
	"github.com/ZY2012303834/excel/model"
)

// SpreadsheetML 与相关命名空间。
const (
	NSMain = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
	NSRel  = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
)

// newDecoder 构造宽容模式的 XML 解码器。
//
// Strict=false 是为了容忍现实文件的常见瑕疵（未声明的实体如 &nbsp;）：
// 读侧宁可原样保留文本，也不要整个文件解析失败。
// CharsetReader 直接透传字节：部件声明的编码若是 ISO-8859-1 之类，
// 单字节区间的 ASCII 与控制结构仍可按 token 解析，非法序列由 Go 替换为 U+FFFD。
// 本项目不引入 golang.org/x/text，避免外部依赖。
func newDecoder(r io.Reader) *xml.Decoder {
	dec := xml.NewDecoder(r)
	dec.Strict = false
	dec.CharsetReader = func(charset string, input io.Reader) (io.Reader, error) {
		return input, nil
	}
	return dec
}

// attr 按 local name 取属性值，忽略命名空间前缀。
// 这样 r:id、dc:title 之类的带前缀写法也能命中。
func attr(start xml.StartElement, local string) (string, bool) {
	for _, a := range start.Attr {
		if a.Name.Local == local {
			return a.Value, true
		}
	}
	return "", false
}

// attrString 取字符串属性，缺失时返回默认值。
func attrString(start xml.StartElement, local, def string) string {
	if v, ok := attr(start, local); ok {
		return v
	}
	return def
}

// onBool 解析 OOXML 的布尔属性。
// 缺省值随属性而异：applyFont 之类默认 1，hidden 之类默认 0。
func onBool(v string) bool {
	switch strings.ToLower(strings.TrimSpace(v)) {
	case "1", "true", "on", "yes":
		return true
	default:
		return false
	}
}

// attrBool 取布尔属性。
func attrBool(start xml.StartElement, local string, def bool) bool {
	v, ok := attr(start, local)
	if !ok {
		return def
	}
	return onBool(v)
}

// attrInt 取整数属性，解析失败时返回默认值而不报错：
// 单个属性写坏不该让整个工作簿读不出来。
func attrInt(start xml.StartElement, local string, def int) int {
	v, ok := attr(start, local)
	if !ok {
		return def
	}
	n, err := strconv.Atoi(strings.TrimSpace(v))
	if err != nil {
		return def
	}
	return n
}

// attrUint 取非负整数属性，负数按默认值处理。
func attrUint(start xml.StartElement, local string, def uint32) uint32 {
	v, ok := attr(start, local)
	if !ok {
		return def
	}
	n, err := strconv.ParseUint(strings.TrimSpace(v), 10, 32)
	if err != nil {
		return def
	}
	return uint32(n)
}

// attrFloat 取浮点属性。
func attrFloat(start xml.StartElement, local string, def float64) float64 {
	v, ok := attr(start, local)
	if !ok {
		return def
	}
	f, err := strconv.ParseFloat(strings.TrimSpace(v), 64)
	if err != nil {
		return def
	}
	return f
}

// forEachChild 遍历 name 元素的直接子元素，刚读完 name 的开始标签时调用。
//
// 契约：回调必须把拿到的子元素读完（游标停在它的结束标签之后）。
// 只读属性时请结尾补 skipElement(dec)，或者直接改用 eachChildAttrs；
// 要下钻则递归调用本函数或 eachChildAttrs。
//
// 不在这里统一跳过，是因为 encoding/xml 没有 peek 能力：
// 无条件 skipElement 会把已经读完的子元素的结束标签当成待关闭标签，
// 从而吞掉父元素的结束标签，导致整个后续结构错位。
func forEachChild(dec *xml.Decoder, name string, fn func(xml.StartElement) error) error {
	for {
		tok, err := dec.Token()
		if err != nil {
			return wrapDecodeError(err)
		}
		switch t := tok.(type) {
		case xml.EndElement:
			if t.Name.Local == name {
				return nil
			}
		case xml.StartElement:
			if err := fn(t); err != nil {
				return err
			}
		}
	}
}

// eachChildAttrs 遍历 name 的直接子元素，回调只读属性，子树由本函数跳过。
// 适用于 <cols><col/>、<mergeCells><mergeCell/> 这类扁平容器。
func eachChildAttrs(dec *xml.Decoder, name string, fn func(xml.StartElement)) error {
	return forEachChild(dec, name, func(child xml.StartElement) error {
		fn(child)
		return skipElement(dec)
	})
}

// parseInt 是属性数字解析的公开版本，供调用方区分"未提供"与"提供但非法"。
func parseInt(s string) (int, bool) {
	n, err := strconv.Atoi(strings.TrimSpace(s))
	if err != nil {
		return 0, false
	}
	return n, true
}

// parseFloat 同上。
func parseFloat(s string) (float64, bool) {
	f, err := strconv.ParseFloat(strings.TrimSpace(s), 64)
	if err != nil {
		return 0, false
	}
	return f, true
}

// skipElement 把游标推进到当前元素的结束标签之后。
// 调用时 dec 刚读完 StartElement，且尚未处理任何子元素。
func skipElement(dec *xml.Decoder) error {
	depth := 0
	for {
		tok, err := dec.Token()
		if err != nil {
			return wrapDecodeError(err)
		}
		switch tok.(type) {
		case xml.StartElement:
			depth++
		case xml.EndElement:
			if depth == 0 {
				return nil
			}
			depth--
		}
	}
}

// textUntil 读取当前元素内的字符数据，遇到子元素则跳过其内容。
// 用于 <v>、<f>、<t> 这类以文本为主体的元素。
func textUntil(dec *xml.Decoder) (string, error) {
	var b strings.Builder
	depth := 0
	for {
		tok, err := dec.Token()
		if err != nil {
			return "", wrapDecodeError(err)
		}
		switch t := tok.(type) {
		case xml.StartElement:
			depth++
		case xml.EndElement:
			if depth == 0 {
				return b.String(), nil
			}
			depth--
		case xml.CharData:
			if depth == 0 {
				b.Write(t)
			}
		}
	}
}

// collectTextRuns 收集 end 元素闭合之前的全部正文文本，供共享字符串与
// 内联字符串共用，另回传其中 <r> 富文本段的数量。
//
// OOXML 的文本容器有两种写法：直接挂一个 <t>，或者拆成多段 <r> 富文本。
// 后者在真实文件里占绝大多数（只要对单元格局部加过粗或改过颜色），
// 所以必须下钻进 <r>；把注音 rPh 与字符属性 rPr 整棵跳过即可。
// 只读直接子元素会把富文本读成空串，而空串是个合法值，连警告都发不出来。
//
// 段数不是诊断信息：拼接成纯文本就意味着 rPr 里的字符级格式没了，
// 调用方据此决定要不要把部件原字节留一份。
func collectTextRuns(dec *xml.Decoder, b *strings.Builder, end string) (int, error) {
	runs := 0
	for {
		tok, err := dec.Token()
		if err != nil {
			return runs, wrapDecodeError(err)
		}
		switch t := tok.(type) {
		case xml.EndElement:
			if t.Name.Local == end {
				return runs, nil
			}
		case xml.StartElement:
			switch t.Name.Local {
			case "t":
				text, err := textUntil(dec)
				if err != nil {
					return runs, err
				}
				b.WriteString(text)
			case "r":
				// 嵌套调用的返回值是本轮自身计数之外的事，只算一段。
				if _, err := collectTextRuns(dec, b, "r"); err != nil {
					return runs, err
				}
				runs++
			case "rPh", "phoneticPr", "rPr":
				if err := skipElement(dec); err != nil {
					return runs, err
				}
			default:
				if err := skipElement(dec); err != nil {
					return runs, err
				}
			}
		}
	}
}

// wrapDecodeError 把底层 XML 错误收敛为框架的损坏类别。
//
// 这里的 io.EOF 不是"正常读完"：本包每个顶层循环都先自行判 io.EOF 再退出，
// 能走到这里的只可能是元素读到一半文件就断了（下载不完整、截断）。
// 直接透传会让调用方拿到一个无法归类的裸 io.EOF，CodeOf 只能给出 CodeUnknown。
func wrapDecodeError(err error) error {
	if err == io.EOF {
		return excelerr.Corrupted("XML is truncated: the element ended before its closing tag", err)
	}
	if e, ok := err.(*excelerr.Error); ok {
		return e
	}
	if e, ok := err.(*xml.SyntaxError); ok {
		return excelerr.Corrupted("malformed XML: "+e.Msg, e)
	}
	return excelerr.Corrupted("cannot parse XML", err)
}

// parseSQRef 拆分 sqref 属性。
//
// sqref 可以是 "A1"、"A1:B2"，也可以是空格分隔的多个区域，
// 甚至整列 "A:C" 与"跨表引用"。整列写法在本模型里按最大行列展开，
// 无法解析的片段原样保留在返回的 errors 计数里由调用方记报告。
func parseSQRef(sqref string) (refs []string, bad int) {
	for _, part := range strings.Fields(sqref) {
		if part == "" {
			continue
		}
		if r, ok := parseRangeLoose(part); ok {
			refs = append(refs, r.String())
			continue
		}
		bad++
	}
	return refs, bad
}

// parseRangeLoose 解析区域，额外支持 "A:C" 整列与 "1:3" 整行写法。
func parseRangeLoose(ref string) (model.Range, bool) {
	if strings.ContainsAny(ref, "!") {
		// 跨表区域不属于本表，交回调用方按未映射处理。
		return model.Range{}, false
	}
	if a, b, ok := cutRange(ref); ok {
		if isWholeCols(a) && isWholeCols(b) {
			c1, err1 := model.ParseColName(a)
			c2, err2 := model.ParseColName(b)
			if err1 != nil || err2 != nil {
				return model.Range{}, false
			}
			r, err := model.NewRange(0, min(c1, c2), model.MaxRowIndex, max(c1, c2))
			return r, err == nil
		}
		if isWholeRows(a) && isWholeRows(b) {
			r1, err1 := strconv.Atoi(a)
			r2, err2 := strconv.Atoi(b)
			if err1 != nil || err2 != nil {
				return model.Range{}, false
			}
			r, err := model.NewRange(min(r1, r2)-1, 0, max(r1, r2)-1, model.MaxColIndex)
			return r, err == nil
		}
	}
	parsed, err := model.ParseRange(ref)
	if err != nil {
		return model.Range{}, false
	}
	return parsed, true
}

func cutRange(ref string) (string, string, bool) {
	sep := ":"
	if !strings.Contains(ref, ":") {
		if !strings.Contains(ref, ",") {
			return ref, ref, true
		}
		sep = ","
	}
	parts := strings.SplitN(ref, sep, 2)
	if len(parts) != 2 {
		return "", "", false
	}
	return parts[0], parts[1], true
}

func isWholeCols(s string) bool {
	for i := 0; i < len(s); i++ {
		if c := s[i]; c < 'A' || c > 'Z' {
			return false
		}
	}
	return s != ""
}

func isWholeRows(s string) bool {
	for i := 0; i < len(s); i++ {
		if c := s[i]; c < '0' || c > '9' {
			return false
		}
	}
	return s != ""
}
