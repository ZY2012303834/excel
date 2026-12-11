package ooxml

import (
	"bufio"
	"encoding/xml"
	"io"
	"strings"

	"github.com/ZY2012303834/excel/model"
)

// ParseComments 解析 xl/commentsN.xml。
//
// 返回的 map 以 "A1" 形式的单元格引用为键，值里的 Author 已经过 authorId
// 展开。批注形状（VML legacyDrawing）不进模型：它按清单原样保留，
// 而统一模型只需要文本、作者与位置。
//
// 注意引用大小写：OOXML 一律写大写，但为稳妥起见这里统一转大写再作键。
func ParseComments(r io.Reader) (map[string]*model.Comment, error) {
	dec := newDecoder(bufio.NewReader(r))
	var authors []string
	out := make(map[string]*model.Comment)

	for {
		tok, err := dec.Token()
		if err == io.EOF {
			return out, nil
		}
		if err != nil {
			return nil, wrapDecodeError(err)
		}
		start, ok := tok.(xml.StartElement)
		if !ok {
			continue
		}
		switch start.Name.Local {
		case "comments", "commentList", "authors":
			// 容器与根元素都要放行，否则子元素会被当作已结束的元素跳过。
			// authors 同样如此：它包着一串 <author>，当成叶子跳过会让
			// authorId 无法展开，批注作者安静地变成空串。
		case "author":
			name, err := textUntil(dec)
			if err != nil {
				return nil, err
			}
			authors = append(authors, name)
		case "comment":
			c, err := readComment(dec, start, authors)
			if err != nil {
				return nil, err
			}
			if c.CellRef == "" {
				continue
			}
			out[strings.ToUpper(c.CellRef)] = c
		default:
			if err := skipElement(dec); err != nil {
				return nil, err
			}
		}
	}
}

// readComment 读取一个 <comment>。调用前刚读完它的开始标签。
func readComment(dec *xml.Decoder, start xml.StartElement, authors []string) (*model.Comment, error) {
	c := &model.Comment{CellRef: attrString(start, "ref", "")}
	if id, ok := attr(start, "authorId"); ok {
		if n, valid := parseInt(id); valid && n >= 0 && n < len(authors) {
			c.Author = authors[n]
		}
	}
	// 早期产出器直接写 author 属性而不建 authorId 表。
	if c.Author == "" {
		c.Author = attrString(start, "author", "")
	}

	var b strings.Builder
	for {
		tok, err := dec.Token()
		if err != nil {
			return c, wrapDecodeError(err)
		}
		switch t := tok.(type) {
		case xml.EndElement:
			if t.Name.Local == "comment" {
				c.Text = b.String()
				return c, nil
			}
		case xml.StartElement:
			switch t.Name.Local {
			case "text", "r":
				// 纯容器：放行让同一层循环看到里面的 <t>。
				// 在这里 skipElement 会把整段正文一起跳过。
				continue
			case "t":
				text, err := textUntil(dec)
				if err != nil {
					return c, err
				}
				b.WriteString(text)
			case "rPh", "phoneticPr", "rPr":
				// 注音与字符样式不属于批注正文。
				if err := skipElement(dec); err != nil {
					return c, err
				}
			default:
				if err := skipElement(dec); err != nil {
					return c, err
				}
			}
		}
	}
}
