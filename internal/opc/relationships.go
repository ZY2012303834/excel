package opc

import (
	"encoding/xml"
	"strings"

	excelerr "github.com/ZY2012303834/excel/errors"
)

// 命名空间与关系类型常量。
//
// 关系类型是完整 URI，比较时不做前缀猜测：拼错的 URI 会让部件悄悄失联，
// 因此这里只列规范值，调用方直接引用常量。
const (
	// RelNS 是关系文档的命名空间。
	RelNS = "http://schemas.openxmlformats.org/package/2006/relationships"

	// RelRefNS 是部件内 r: 前缀的命名空间。
	// 与关系文档自身的 RelNS 不同：前者用于 <hyperlink r:id> 这类引用，
	// 后者只出现在 _rels/*.rels 的根元素上。写错会让引用整体失效。
	RelRefNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

	odRel   = RelRefNS + "/"
	pkgMeta = "http://schemas.openxmlformats.org/package/2006/metadata/"

	RelOfficeDocument   = odRel + "officeDocument"
	RelWorksheet        = odRel + "worksheet"
	RelChartsheet       = odRel + "chartsheet"
	RelDialogSheet      = odRel + "dialogsheet"
	RelMacroSheet       = odRel + "macrosheet"
	RelSharedStrings    = odRel + "sharedStrings"
	RelStyles           = odRel + "styles"
	RelTheme            = odRel + "theme"
	RelHyperlink        = odRel + "hyperlink"
	RelComments         = odRel + "comments"
	RelVMLDrawing       = odRel + "vmlDrawing"
	RelDrawing          = odRel + "drawing"
	RelImage            = odRel + "image"
	RelPackage          = odRel + "package"
	RelExternalLink     = odRel + "externalLink"
	RelTable            = odRel + "table"
	RelPivotTable       = odRel + "pivotTable"
	RelPivotCache       = odRel + "pivotCache"
	RelQueryTable       = odRel + "queryTable"
	RelCustomProperties = odRel + "custom-properties"
	RelThreadedComment  = odRel + "threadedComment"
	RelPrinterSettings  = odRel + "printerSettings"
	RelMetadata         = odRel + "sheetMetadata"

	// docProps 的关系 URI 分属两套前缀：core 走包级 metadata，
	// app 走 officeDocument 关系命名空间。拼错会让属性默默读不到。
	RelCoreProperties     = pkgMeta + "core-properties"
	RelExtendedProperties = odRel + "extended-properties"
	RelThumbnail          = pkgMeta + "thumbnail"
)

// Relationship 是一条关系记录。
type Relationship struct {
	ID         string
	Type       string
	Target     string
	TargetMode string
}

// IsExternal 报告目标是否在包外（URL、本地路径等）。
func (r Relationship) IsExternal() bool { return strings.EqualFold(r.TargetMode, "External") }

// Relationships 是某个源部件的全部关系。
//
// 源部件名使用归一化后的部件名；包级关系（_rels/.rels）的源部件名为空串。
type Relationships struct {
	Source string
	Items  []Relationship

	byID map[string]Relationship
}

type relXML struct {
	ID         string `xml:"Id,attr"`
	Type       string `xml:"Type,attr"`
	Target     string `xml:"Target,attr"`
	TargetMode string `xml:"TargetMode,attr"`
}

type relsDoc struct {
	Items []relXML `xml:"Relationship"`
}

// ParseRelationships 解析一个 *.rels 部件。
// sourcePart 用于填充 Relationships.Source 并解析相对 Target，
// 允许为空串（包级关系）。
func ParseRelationships(sourcePart string, data []byte) (*Relationships, error) {
	var doc relsDoc
	if err := xml.Unmarshal(data, &doc); err != nil {
		return nil, excelerr.Corrupted("relationship part is not well-formed", err)
	}
	rs := &Relationships{Source: normalize(sourcePart), byID: make(map[string]Relationship, len(doc.Items))}
	for _, item := range doc.Items {
		if item.Type == "" || item.Target == "" {
			return nil, excelerr.Corrupted("relationship missing Type or Target in "+sourcePart, nil)
		}
		r := Relationship{ID: item.ID, Type: item.Type, Target: item.Target, TargetMode: item.TargetMode}
		if r.ID != "" {
			if _, dup := rs.byID[r.ID]; dup {
				return nil, excelerr.Corrupted("duplicate relationship id "+r.ID+" in "+sourcePart, nil)
			}
			rs.byID[r.ID] = r
		}
		rs.Items = append(rs.Items, r)
	}
	return rs, nil
}

// Len 返回关系条数。
func (rs *Relationships) Len() int {
	if rs == nil {
		return 0
	}
	return len(rs.Items)
}

// ByID 按 rId 查关系。workbook.xml 的 sheet 元素只带 r:id，
// 必须靠它定位实际部件。
func (rs *Relationships) ByID(id string) (Relationship, bool) {
	if rs == nil {
		return Relationship{}, false
	}
	r, ok := rs.byID[id]
	return r, ok
}

// ByType 返回指定类型的全部关系，保持文档顺序。
func (rs *Relationships) ByType(relType string) []Relationship {
	if rs == nil {
		return nil
	}
	var out []Relationship
	for _, r := range rs.Items {
		if r.Type == relType {
			out = append(out, r)
		}
	}
	return out
}

// First 返回指定类型的第一条关系。
func (rs *Relationships) First(relType string) (Relationship, bool) {
	list := rs.ByType(relType)
	if len(list) == 0 {
		return Relationship{}, false
	}
	return list[0], true
}

// isRelsPart 报告名字本身就是一个关系部件。
func isRelsPart(name string) bool {
	return name == "_rels/.rels" ||
		strings.HasSuffix(name, ".rels") ||
		strings.Contains(name, "/_rels/")
}

// PartName 返回源部件所对应的关系部件名。
//
//	xl/workbook.xml -> xl/_rels/workbook.xml.rels
//	""              -> _rels/.rels
//
// 传入的已经是关系部件名时原样返回，使调用方两种写法都能用。
func PartName(source string) string {
	key := normalize(source)
	if isRelsPart(key) {
		return key
	}
	if key == "" {
		return "_rels/.rels"
	}
	if i := strings.LastIndexByte(key, '/'); i >= 0 {
		return key[:i+1] + "_rels/" + key[i+1:] + ".rels"
	}
	return "_rels/" + key + ".rels"
}

// SourceOf 反向求出关系部件对应的源部件名。
//
//	xl/_rels/workbook.xml.rels -> xl/workbook.xml
//	_rels/.rels                -> ""
func SourceOf(relsPart string) string {
	key := normalize(relsPart)
	if key == "_rels/.rels" {
		return ""
	}
	// 根目录下的关系部件：_rels/foo.rels 对应源部件 foo。
	if strings.HasPrefix(key, "_rels/") {
		return strings.TrimSuffix(key[len("_rels/"):], ".rels")
	}
	i := strings.LastIndex(key, "/_rels/")
	if i < 0 {
		return ""
	}
	base := key[i+len("/_rels/"):]
	base = strings.TrimSuffix(base, ".rels")
	if base == "" {
		return ""
	}
	if i == 0 {
		return base
	}
	return key[:i] + "/" + base
}

// Resolve 把关系 Target 解析为包内部件名。
//
// Target 可能是绝对路径（"/xl/workbook.xml"）、相对路径（"worksheets/sheet1.xml"
// 相对源部件所在目录）或 "../../xl/foo.bin"。外部目标（TargetMode=External）
// 不做解析，原样返回。
func Resolve(source, target string) string {
	key := normalize(target)
	if strings.HasPrefix(strings.TrimSpace(target), "/") {
		return key
	}
	base := normalize(source)
	dir := ""
	if i := strings.LastIndexByte(base, '/'); i >= 0 {
		dir = base[:i+1]
	}
	return cleanPath(dir + key)
}

// cleanPath 消解 "." 与 ".." 段。
// 出现越出包根的 ".." 时返回空串，调用方据此判损坏（zip-slip 防线）。
func cleanPath(p string) string {
	if p == "" {
		return ""
	}
	var segs []string
	for _, s := range strings.Split(p, "/") {
		switch s {
		case "", ".":
			continue
		case "..":
			if len(segs) == 0 {
				return ""
			}
			segs = segs[:len(segs)-1]
		default:
			segs = append(segs, s)
		}
	}
	out := strings.Join(segs, "/")
	if strings.HasSuffix(p, "/") && out != "" {
		out += "/"
	}
	return out
}
