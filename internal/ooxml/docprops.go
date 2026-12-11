package ooxml

import (
	"encoding/xml"
	"io"
	"strings"
	"time"

	"github.com/ZY2012303834/excel/model"
)

// ParseCoreProps 解析 docProps/core.xml（Dublin Core）。
//
// 元素名带 dc:/cp:/dcterms: 前缀，attr 与 local name 匹配都忽略命名空间，
// 因此同一份解析代码对 Excel、WPS、LibreOffice 的写法都适用。
func ParseCoreProps(r io.Reader) (model.Properties, error) {
	props := model.Properties{}
	dec := newDecoder(r)
	for {
		tok, err := dec.Token()
		if err == io.EOF {
			return props, nil
		}
		if err != nil {
			return props, wrapDecodeError(err)
		}
		start, ok := tok.(xml.StartElement)
		if !ok {
			continue
		}
		if start.Name.Local == "coreProperties" {
			continue
		}
		text, err := textUntil(dec)
		if err != nil {
			return props, err
		}
		text = strings.TrimSpace(text)
		switch start.Name.Local {
		case "title":
			props.Title = text
		case "subject":
			props.Subject = text
		case "creator":
			props.Creator = text
		case "keywords":
			props.Keywords = text
		case "description":
			props.Description = text
		case "lastModifiedBy":
			props.LastModifiedBy = text
		case "category":
			props.Category = text
		case "contentStatus":
			props.ContentStatus = text
		case "version":
			props.Version = text
		case "identifier":
			props.Identifier = text
		case "language":
			props.Language = text
		case "created":
			props.Created = parseW3CDTF(text)
		case "modified":
			props.Modified = parseW3CDTF(text)
		default:
			// revision、contentType 等模型里没有对应字段，
			// 收进 Raw 以保证信息不丢。
			if text != "" {
				if props.Raw == nil {
					props.Raw = make(map[string]string)
				}
				props.Raw["core:"+start.Name.Local] = text
			}
		}
	}
}

// ParseAppProps 解析 docProps/app.xml（扩展属性）。
//
// 统一模型的 Properties 没有 Application/Company/Manager 这些字段，
// 因此全部写进 Raw，键名不加前缀，便于跨格式（BIFF 的 HWID/USERTYPE）
// 复用同一套键。TitlesOfParts 之类含子元素的条目会读出空文本，
// 自动跳过：工作表名已经从 workbook.xml 得到，不需要重复一份。
func ParseAppProps(r io.Reader, props *model.Properties) error {
	if props == nil {
		return nil
	}
	dec := newDecoder(r)
	for {
		tok, err := dec.Token()
		if err == io.EOF {
			return nil
		}
		if err != nil {
			return wrapDecodeError(err)
		}
		start, ok := tok.(xml.StartElement)
		if !ok {
			continue
		}
		if start.Name.Local == "Properties" {
			continue
		}
		text, err := textUntil(dec)
		if err != nil {
			return err
		}
		text = strings.TrimSpace(text)
		if text == "" {
			continue
		}
		if props.Raw == nil {
			props.Raw = make(map[string]string)
		}
		props.Raw[start.Name.Local] = text
	}
}

// parseW3CDTF 解析 ISO 8601 时间戳。
// Excel 写 "2026-01-02T03:04:05Z"，部分产出器带毫秒或时区偏移。
func parseW3CDTF(s string) time.Time {
	if s == "" {
		return time.Time{}
	}
	layouts := []string{
		time.RFC3339Nano,
		time.RFC3339,
		"2006-01-02T15:04:05",
		"2006-01-02",
	}
	for _, layout := range layouts {
		if t, err := time.Parse(layout, s); err == nil {
			return t.UTC()
		}
	}
	return time.Time{}
}
