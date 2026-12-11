package ooxml

import (
	"encoding/xml"
	"io"
	"strings"

	excelerr "github.com/ZY2012303834/excel/errors"
	"github.com/ZY2012303834/excel/model"
)

// SheetRef 是 xl/workbook.xml 中一个 <sheet> 项。
//
// 这里只保留引用信息：真正的部件位置由 r:id 经关系表解析得到，
// 因为 workbook.xml 里存的是 rId 而不是路径。
type SheetRef struct {
	Name    string
	SheetID int
	State   string // visible / hidden / veryHidden，空按 visible
	RID     string
}

// WorkbookFile 是 xl/workbook.xml 的解析结果。
type WorkbookFile struct {
	Sheets         []SheetRef
	Date1904       bool
	DefinedNames   []model.DefinedName
	Protection     *model.WorkbookProtection
	CalcMode       string
	FullCalcOnLoad bool

	// Revision 只做诊断用：统一模型里没有工作簿修订号这个概念（XLS 与 CSV
	// 都没有），写进模型反而会让调用方以为改对版本号就能骗过 Excel。
	Revision int

	// Dropped 列出读到了但模型接不下的构造，例如 "element <externalReferences>"。
	// 它决定 workbook.xml 要不要按原字节留在 Workbook.RawParts 上。
	//
	// 这里的"接不下"只指会改变文件行为的那一类（缓存值、口令散列、
	// 迭代求解参数）；bookViews 的窗口尺寸与 calcId 这类重建得出、
	// 只影响外观与版本标记的属性不算，否则每个真实文件都要背上整份
	// workbook.xml 的字节，却换不来任何行为保真。worksheet 层的
	// pageMargins/pageSetUpPr 就是按同一口径不单独标记的。
	Dropped []string
}

// semanticWorkbookElements 是内容一旦丢失就会改变文件行为的块级元素。
var semanticWorkbookElements = map[string]bool{
	// 外部工作簿的缓存值：不留下原字节，引用了别的文件的公式就变成空值。
	"externalReferences": true,
	// 透视表定义与其缓存的源数据。
	"pivotCaches": true,
	// 用户自建文档属性，Excel 不会替它重新生成。
	"customDocumentProperties": true,
}

// behaviorWorkbookPrAttrs 是 workbookPr 上会改变编辑与求值行为的属性。
// codeName 属于 VBA 工程标识，丢了宏代码会找不到自己的宿主。
var behaviorWorkbookPrAttrs = []string{
	"codeName", "showFormulas", "promptForCellChanges", "ignoreExternalLinks",
	"showPendingText", "hidePivotFieldList", "classicArray",
}

// behaviorCalcPrAttrs 是 calcPr 上影响公式求值的属性。
// 迭代求解一旦启用，循环引用公式会算出完全不同的结果。
var behaviorCalcPrAttrs = []string{
	"iterate", "iterateCount", "iterateDelta", "iterateMaxChange",
}

// noteDropped 记录一个模型表达不了的构造。
func (w *WorkbookFile) noteDropped(what string) {
	for _, exist := range w.Dropped {
		if exist == what {
			return
		}
	}
	w.Dropped = append(w.Dropped, what)
}

// noteUnmappedAttrs 把 elem 上没被 consumed 列出的属性逐个记为丢弃。
func (w *WorkbookFile) noteUnmappedAttrs(elem string, start xml.StartElement, consumed ...string) {
	for _, a := range start.Attr {
		// 命名空间声明不属于内容，XML 层自己消化。
		if a.Name.Space == "xmlns" || a.Name.Local == "xmlns" {
			continue
		}
		hit := false
		for _, name := range consumed {
			if name == a.Name.Local {
				hit = true
				break
			}
		}
		if !hit {
			w.noteDropped(elem + " @" + a.Name.Local)
		}
	}
}

// noteBehaviorAttrs 只在 elem 命中 names 时记丢弃。
func (w *WorkbookFile) noteBehaviorAttrs(elem string, start xml.StartElement, names ...string) {
	for _, name := range names {
		if _, ok := attr(start, name); ok {
			w.noteDropped(elem + " @" + name)
		}
	}
}

// SheetIndexByRID 按 r:id 找表序，找不到返回 -1。
func (w *WorkbookFile) SheetIndexByRID(rid string) int {
	for i, s := range w.Sheets {
		if s.RID == rid {
			return i
		}
	}
	return -1
}

// ParseWorkbook 解析工作簿主部件。
func ParseWorkbook(r io.Reader) (*WorkbookFile, error) {
	dec := newDecoder(r)
	wb := &WorkbookFile{}
	for {
		tok, err := dec.Token()
		if err == io.EOF {
			break
		}
		if err != nil {
			return nil, wrapDecodeError(err)
		}
		start, ok := tok.(xml.StartElement)
		if !ok {
			continue
		}
		switch start.Name.Local {
		case "workbook":
			// 根元素本身不能跳过，否则子元素一个也读不到。
		case "workbookPr":
			wb.Date1904 = attrBool(start, "date1904", false)
			wb.Revision = attrInt(start, "revision", 0)
			wb.noteBehaviorAttrs("workbookPr", start, behaviorWorkbookPrAttrs...)
		case "workbookProtection":
			wb.Protection = parseWorkbookProtection(start)
			// 模型只接住 lockStructure/lockWindows 两个开关：其余编辑权限
			// 与 OOXML 的强哈希（算法名/salt/spinCount）都无处存放，
			// 只记一个 PasswordSet 等于把用户的保护改成了另一套规则。
			wb.noteUnmappedAttrs("workbookProtection", start, "lockStructure", "lockWindows")
		case "calcPr":
			wb.CalcMode = attrString(start, "calcMode", "auto")
			wb.FullCalcOnLoad = attrBool(start, "fullCalcOnLoad", false)
			wb.noteBehaviorAttrs("calcPr", start, behaviorCalcPrAttrs...)
		case "sheets":
			if err := wb.readSheets(dec); err != nil {
				return nil, err
			}
		case "definedNames":
			if err := wb.readDefinedNames(dec); err != nil {
				return nil, err
			}
		default:
			// bookViews、fileSharing、customWorkbookViews 等只影响窗口与发布，
			// 跳过不会改坏数据；externalReferences 一类则必须连带留下整份
			// 部件字节，由 keepPartial 兜住（见 Dropped 字段说明）。
			if semanticWorkbookElements[start.Name.Local] {
				wb.noteDropped("element <" + start.Name.Local + ">")
			}
			if err := skipElement(dec); err != nil {
				return nil, err
			}
		}
	}
	if len(wb.Sheets) == 0 {
		return nil, excelerr.Corrupted("workbook.xml contains no sheets", nil)
	}
	return wb, nil
}

func parseWorkbookProtection(start xml.StartElement) *model.WorkbookProtection {
	p := &model.WorkbookProtection{
		LockStructure: attrBool(start, "lockStructure", false),
		LockWindows:   attrBool(start, "lockWindows", false),
	}
	// 模型用 uint16 存 BIFF 时代的口令哈希，而 OOXML 写的是 base64 散列，
	// 两者不可互转。这里只记录"设了口令"这一事实，原始 XML 由清单保留。
	if v, ok := attr(start, "workbookPassword"); ok && v != "" {
		p.PasswordSet = true
	}
	if v, ok := attr(start, "workbookAlgorithmName"); ok && v != "" {
		p.PasswordSet = true
	}
	return p
}

func (w *WorkbookFile) readSheets(dec *xml.Decoder) error {
	for {
		tok, err := dec.Token()
		if err != nil {
			return wrapDecodeError(err)
		}
		switch t := tok.(type) {
		case xml.EndElement:
			if t.Name.Local == "sheets" {
				return nil
			}
		case xml.StartElement:
			if t.Name.Local != "sheet" {
				if err := skipElement(dec); err != nil {
					return err
				}
				continue
			}
			ref := SheetRef{
				Name:    attrString(t, "name", ""),
				SheetID: attrInt(t, "sheetId", 0),
				State:   attrString(t, "state", "visible"),
			}
			// r:id 的属性 local name 是 id，命名空间前缀不参与匹配。
			ref.RID = attrString(t, "id", "")
			if ref.Name == "" {
				return excelerr.Corrupted("workbook.xml sheet without name", nil)
			}
			w.Sheets = append(w.Sheets, ref)
		}
	}
}

func (w *WorkbookFile) readDefinedNames(dec *xml.Decoder) error {
	for {
		tok, err := dec.Token()
		if err != nil {
			return wrapDecodeError(err)
		}
		switch t := tok.(type) {
		case xml.EndElement:
			if t.Name.Local == "definedNames" {
				return nil
			}
		case xml.StartElement:
			if t.Name.Local != "definedName" {
				if err := skipElement(dec); err != nil {
					return err
				}
				continue
			}
			name := attrString(t, "name", "")
			if name == "" {
				if err := skipElement(dec); err != nil {
					return err
				}
				continue
			}
			dn := model.DefinedName{
				Name:       name,
				ScopeSheet: -1, // 缺省即工作簿作用域
				Hidden:     attrBool(t, "hidden", false),
				Comment:    attrString(t, "comment", ""),
			}
			if local, ok := attr(t, "localSheetId"); ok {
				if idx, valid := parseInt(local); valid && idx >= 0 && idx < len(w.Sheets) {
					dn.ScopeSheet = idx
				} else {
					// 作用域接不上时名称会从表级升到工作簿级，
					// 这是个看得见的行为变化，不能只靠表名对不上去猜。
					w.noteDropped("definedName " + name + " @localSheetId")
				}
			}
			// function/xlm/publishToServer/workbookParameter 会改变名称的求值方式，
			// 模型里没有对应开关，只能靠原始部件带回。
			w.noteBehaviorAttrs("definedName "+name, t,
				"function", "xlm", "publishToServer", "workbookParameter")
			text, err := textUntil(dec)
			if err != nil {
				return err
			}
			// 原样保留：Excel 对名称引用是否带前导 '=' 有区分
			// （单元格区域不带，常量与公式带），归一化会破坏往返。
			dn.RefersTo = strings.TrimSpace(text)
			w.DefinedNames = append(w.DefinedNames, dn)
		}
	}
}
