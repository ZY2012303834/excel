package ooxml

import (
	"strconv"

	"github.com/ZY2012303834/excel/model"
)

// 本文件重建 xl/commentsN.xml。
//
// 批注在统一模型里是单元格属性（Cell.Comment），读侧已经从
// authorId + <author> 表展开成 Author 文本，这里再把两套索引重建回去。
//
// 不重建批注形状的 VML（xl/drawings/vmlDrawingN.vml）：那是一套与
// comments.xml 平行的图形定义，本引擎只按原字节带回。因此重建一张
// 改过的表时，若批注条数与原来的 VML 形状数不再相等，多出来的批注
// 会没有气泡、少掉的批注会留下空气泡 —— 数据不丢，外观有差。
// 这也是批注部件在清单里被定为完整映射、而 VML 被定为无法映射的原因：
// 两者能保真的程度根本不同。

// CommentsXML 由表内单元格重建批注部件。没有批注时返回 nil，
// 调用方据此跳过部件、关系与内容类型声明。
//
// 顺序取行主序（行升序、同行列升序），作者表按首次出现排序：
// 两者都不影响读回的内容，但能让同一模型的产出字节稳定。
func (e *Encoder) CommentsXML(sh *model.Sheet) []byte {
	if sh == nil {
		return nil
	}
	type entry struct {
		ref    string
		author int
		text   string
	}
	var (
		list    []entry
		authors []string
		byName  = make(map[string]int)
	)
	for row := range sh.IterRows() {
		for col, c := range row.Cells {
			if c == nil || c.Comment == nil {
				continue
			}
			cm := c.Comment
			id, ok := byName[cm.Author]
			if !ok {
				id = len(authors)
				authors = append(authors, cm.Author)
				byName[cm.Author] = id
			}
			ref := model.Position{Row: row.Index, Col: col}.String()
			if cm.CellRef != "" {
				// 读侧保留的是文件里的原始写法（已统一转大写作 map 键），
				// 优先沿用它，避免为越界格另算一个引用。
				ref = cm.CellRef
			}
			list = append(list, entry{ref: ref, author: id, text: cm.Text})
		}
	}
	if len(list) == 0 {
		return nil
	}

	o := &xmlOut{}
	o.Start("comments", xmlAttr{Name: "xmlns", Value: NSMain})
	o.Start("authors")
	for _, name := range authors {
		o.Start("author")
		o.Text(name)
		o.End("author")
	}
	o.End("authors")
	o.Start("commentList")
	for _, item := range list {
		o.Start("comment",
			xmlAttr{Name: "ref", Value: item.ref},
			xmlAttr{Name: "authorId", Value: strconv.Itoa(item.author)})
		a := &attrList{}
		if needsSpacePreserve(item.text) {
			a.add("xml:space", "preserve")
		}
		o.Start("t", a.list()...)
		o.Text(item.text)
		o.End("t")
		o.End("comment")
	}
	o.End("commentList")
	o.End("comments")
	return o.Bytes()
}
