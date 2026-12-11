// Package opc 实现 OPC（Open Packaging Conventions）包的读取：
// zip 容器、[Content_Types].xml 与 _rels/*.rels。
//
// 它是 xlsx / xlsm / xlsb 的共同底座（docs/architecture.md §9 复用边界），
// 因此这里只谈"包"，不涉及任何 spreadsheet 语义。
// 只用标准库：archive/zip + encoding/xml，无第三方依赖。
package opc

import (
	"encoding/xml"
	"strings"

	excelerr "github.com/ZY2012303834/excel/errors"
)

// ContentPart 是包内声明内容类型的部件名。OPC 规定它必须存在且自身不被声明。
const ContentPart = "[Content_Types].xml"

// OPC 规范内置的两个内容类型。
const (
	CTRelationships = "application/vnd.openxmlformats-package.relationships+xml"
	CTXML           = "application/xml"
)

// Types 是 [Content_Types].xml 的解析结果。
//
// 两套映射：Override 按部件名精确命中，Default 按扩展名兜底。
// Excel 两者都会写；LibreOffice 有时只写 Override。
type Types struct {
	// Defaults 的键是小写、不带点的扩展名。
	Defaults map[string]string
	// Overrides 的键是归一化后的部件名（正斜杠、无前导斜杠）。
	Overrides map[string]string
}

// NewTypes 返回带有 OPC 内置兜底值的空表。
// 内置 rels 与 xml 两条 Default 是规范要求的语义，缺失会让
// 简陋的写出器产出无法定位关系表的包。
func NewTypes() *Types {
	return &Types{
		Defaults:  map[string]string{"rels": CTRelationships, "xml": CTXML},
		Overrides: map[string]string{},
	}
}

type ctDefault struct {
	Extension   string `xml:"Extension,attr"`
	ContentType string `xml:"ContentType,attr"`
}

type ctOverride struct {
	PartName    string `xml:"PartName,attr"`
	ContentType string `xml:"ContentType,attr"`
}

type ctDoc struct {
	Defaults  []ctDefault  `xml:"Default"`
	Overrides []ctOverride `xml:"Override"`
}

// ParseContentTypes 解析 [Content_Types].xml。
// 属性缺失与非法 PartName 都属结构性问题，直接报损坏而不是忽略：
// 内容类型缺失会让写入阶段无法重建部件声明。
func ParseContentTypes(data []byte) (*Types, error) {
	var doc ctDoc
	if err := xml.Unmarshal(data, &doc); err != nil {
		return nil, excelerr.Corrupted(ContentPart+" is not well-formed", err)
	}
	t := NewTypes()
	for _, d := range doc.Defaults {
		ext := strings.ToLower(strings.TrimPrefix(strings.TrimSpace(d.Extension), "."))
		if ext == "" || d.ContentType == "" {
			continue
		}
		t.Defaults[ext] = d.ContentType
	}
	for _, o := range doc.Overrides {
		name := strings.TrimSpace(o.PartName)
		// 规范明确要求 PartName 以斜杠开头，不带斜杠的写法一律视为损坏，
		// 否则同名部件无法与相对路径区分。
		if !strings.HasPrefix(name, "/") {
			return nil, excelerr.Corrupted(ContentPart+": Override PartName must start with '/': "+name, nil)
		}
		key := normalize(name)
		if key == "" {
			return nil, excelerr.Corrupted(ContentPart+": empty Override PartName", nil)
		}
		t.Overrides[key] = o.ContentType
	}
	return t, nil
}

// ContentType 返回部件的内容类型，未知时为空串。
func (t *Types) ContentType(name string) string {
	if t == nil {
		return ""
	}
	key := normalize(name)
	if ct, ok := t.Overrides[key]; ok {
		return ct
	}
	if i := strings.LastIndexByte(key, '.'); i >= 0 {
		if ct, ok := t.Defaults[strings.ToLower(key[i+1:])]; ok {
			return ct
		}
	}
	return ""
}

// SetOverride 登记一个按部件名的内容类型。
// 读取阶段用于补齐缺失声明，写入阶段（阶段 3）重建声明表时复用同一入口。
func (t *Types) SetOverride(name, contentType string) {
	if t.Overrides == nil {
		t.Overrides = make(map[string]string)
	}
	t.Overrides[normalize(name)] = contentType
}

// DefaultFor 返回扩展名对应的内容类型。
func (t *Types) DefaultFor(ext string) (string, bool) {
	if t == nil {
		return "", false
	}
	ct, ok := t.Defaults[strings.ToLower(strings.TrimPrefix(ext, "."))]
	return ct, ok
}

func normalize(name string) string {
	name = strings.ReplaceAll(name, "\\", "/")
	name = strings.TrimPrefix(name, "/")
	return strings.TrimPrefix(name, "./")
}
