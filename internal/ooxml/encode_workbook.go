package ooxml

import (
	"sort"
	"strconv"
	"strings"
	"time"

	"github.com/ZY2012303834/excel/internal/opc"
	"github.com/ZY2012303834/excel/model"
)

// 本文件重建 xl/workbook.xml 与 docProps/*.xml，并保存表级部件落点。
//
// 与 encode_sheet.go 同一口径：只产字节、只提关系需求，zip 与关系表的
// 事务交给写出编排。

// SpreadsheetML 各部件的内容类型。
//
// internal/opc 刻意不含这些常量：它只谈"包"，不认识 spreadsheet 语义。
// 但写出编排要给新建部件登记 Override，因此在本层给出。
const (
	CTWorkbook        = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
	CTMacroWorkbook   = "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
	CTWorksheet       = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
	CTChartsheet      = "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"
	CTDialogSheet     = "application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml"
	CTMacroSheet      = "application/vnd.ms-excel.macrosheet+xml"
	CTStyles          = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"
	CTSharedStrings   = "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"
	CTTheme           = "application/vnd.openxmlformats-officedocument.theme+xml"
	CTComments        = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"
	CTCalcChain       = "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"
	CTVMLDrawing      = "application/vnd.openxmlformats-officedocument.vmlDrawing"
	CTPrinterSettings = "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"
	CTCoreProps       = "application/vnd.openxmlformats-package.core-properties+xml"
	CTAppProps        = "application/vnd.openxmlformats-officedocument.extended-properties+xml"
)

// ContentTypeForKind 返回某类表部件应登记的内容类型。
func ContentTypeForKind(kind SheetKind) string {
	switch kind {
	case KindChartsheet:
		return CTChartsheet
	case KindDialogSheet:
		return CTDialogSheet
	case KindMacroSheet:
		return CTMacroSheet
	default:
		return CTWorksheet
	}
}

// SheetOrigin 记录一张表在源文件里的落点。
//
// 统一模型不存部件名 —— "第 3 张表对应 xl/worksheets/sheet7.xml" 是 OOXML 的
// 事实，不是模型语义。但写侧离不开它：未脏的表要按原名拷回原字节，关系表要
// 重新指向同一个部件，sheetId 也要沿用原值（Excel 用它做公式的外部引用锚点，
// 重新编号会让别的文件里写死的引用失效）。
type SheetOrigin struct {
	// Name 是登记时的表名，用于校验本表与 wb.Sheets 的对齐关系。
	Name string
	// Part 是源部件名，空表示这张表没有对应的源部件（新建的表，
	// 或关系断掉且猜路径也落空的占位表）。
	Part string
	// SheetID 是 workbook.xml 里 sheetId 的原值，0 表示没有。
	SheetID int
	// Kind 是部件类别。非 worksheet 三类只读出了空壳，必须按原字节带回。
	Kind SheetKind
	// State 是 workbook.xml 里的可见性原值。
	//
	// 单独记它是因为改可见性只动 workbook.xml、不动表部件：
	// 没有这一项，"把某张表隐藏再保存"会被判成没改过，簿级部件
	// 按原字节带回，用户的隐藏就白做了。
	State model.SheetState
}

// mainPartKey 是主部件名在 Extensions 上的键，与 originsKey 同路数。
const mainPartKey = "excel/ooxml/main-part"

func attachMainPart(wb *model.Workbook, name string) {
	if wb == nil || name == "" {
		return
	}
	if wb.Extensions == nil {
		wb.Extensions = make(map[string]any)
	}
	wb.Extensions[mainPartKey] = name
}

// MainPart 返回工作簿主部件在源文件里的名字，没有源文件时返回空。
//
// 清单按 "xl/workbook.xml" 精确匹配，但主部件确实可能放在别的路径上
// （非 Excel 产出器会这么干）。写侧必须沿用原名，否则按原字节带回的
// 主部件与重建出来的那份会同时躺在包里。
func MainPart(wb *model.Workbook) string {
	if wb == nil || wb.Extensions == nil {
		return ""
	}
	name, _ := wb.Extensions[mainPartKey].(string)
	return name
}

// originsKey 是落点表在 Extensions 上的键。
//
// 走 Extensions 而不是模型字段：Driver.Write 的签名只有 error，
// 写侧又拿不到 reader，这是唯一的传话通道（同 verbatimSourceKey 的路数）。
const originsKey = "excel/ooxml/sheet-origins"

func attachOrigins(wb *model.Workbook, origins []SheetOrigin) {
	if wb == nil || len(origins) == 0 {
		return
	}
	if wb.Extensions == nil {
		wb.Extensions = make(map[string]any)
	}
	wb.Extensions[originsKey] = origins
}

// SheetOrigins 取回表级部件落点，顺序与 wb.Sheets 一一对应。
//
// 对不上就返回 nil，让调用方把每张表都当成"无源部件"处理：
// 表被增删或重排过，按下标取到的部件名会指向另一张表，
// 那等于把 A 表的字节按 B 表的名字写回去 —— 静默错乱，比全部重建更糟。
// 名称比对而不是长度比对：删一张再补一张同名表时长度不变，下标却全错位了。
func SheetOrigins(wb *model.Workbook) []SheetOrigin {
	if wb == nil || wb.Extensions == nil {
		return nil
	}
	list, _ := wb.Extensions[originsKey].([]SheetOrigin)
	if len(list) != len(wb.Sheets) {
		return nil
	}
	for i, o := range list {
		if !strings.EqualFold(o.Name, wb.Sheets[i].Name) {
			return nil
		}
	}
	return list
}

// rawOrigins 取回登记时的原始落点表，不做对齐校验。
//
// SheetOrigins 在对不上时返回 nil，那是给"按下标取 sheetId"这类用法兜底的。
// 写出编排要的是另一件事：表被增删过，剩下的每张表仍然对着自己原来那个部件，
// 按名重新配对就能保住这一点，不必把整簿的表部件全部重建一遍。
func rawOrigins(wb *model.Workbook) []SheetOrigin {
	if wb == nil || wb.Extensions == nil {
		return nil
	}
	list, _ := wb.Extensions[originsKey].([]SheetOrigin)
	return list
}

// WorkbookTargets 是 xl/workbook.xml 需要指向的部件名。
//
// Sheets 必须与 wb.Sheets 同序同长；留空的项由编排层自行命名后回填。
type WorkbookTargets struct {
	Sheets        []string
	Styles        string
	SharedStrings string
	Theme         string
}

// relIDs 里簿级的槽位名。表级用 sheet:序号，其余按部件种类命名。
const (
	keyWorkbookStyles        = "styles"
	keyWorkbookSharedStrings = "sharedStrings"
	keyWorkbookTheme         = "theme"
	sheetKeyPrefix           = "sheet:"
)

func sheetKey(i int) string { return sheetKeyPrefix + strconv.Itoa(i) }

// WorkbookRels 列出重建 workbook.xml 需要的关系，顺序即建议的 rId 顺序。
// 与 Excel 的写法对齐：表在前，随后 theme、styles、sharedStrings。
func (e *Encoder) WorkbookRels(tgt WorkbookTargets) []RelRequest {
	var out []RelRequest
	for i, part := range tgt.Sheets {
		if part == "" {
			// 没有目标部件可指就整个跳过：WorkbookXML 会按 relIDs 缺项
			// 处理这张表，宁可少一张 sheet 也不要写一条空 r:id。
			continue
		}
		kind := KindWorksheet
		if origins := SheetOrigins(e.wb); i < len(origins) && origins[i].Part == part {
			kind = origins[i].Kind
		}
		relType := opc.RelWorksheet
		switch kind {
		case KindChartsheet:
			relType = opc.RelChartsheet
		case KindDialogSheet:
			relType = opc.RelDialogSheet
		case KindMacroSheet:
			relType = opc.RelMacroSheet
		}
		out = append(out, RelRequest{Key: sheetKey(i), Type: relType, Target: part})
	}
	if tgt.Theme != "" {
		out = append(out, RelRequest{Key: keyWorkbookTheme, Type: opc.RelTheme, Target: tgt.Theme})
	}
	if tgt.Styles != "" {
		out = append(out, RelRequest{Key: keyWorkbookStyles, Type: opc.RelStyles, Target: tgt.Styles})
	}
	if tgt.SharedStrings != "" {
		out = append(out, RelRequest{Key: keyWorkbookSharedStrings, Type: opc.RelSharedStrings, Target: tgt.SharedStrings})
	}
	return out
}

// WorkbookXML 由模型重建 xl/workbook.xml。
//
// 元素顺序照 Excel 的实际写法：workbookPr、workbookProtection、sheets、
// definedNames、calcPr。CT_Workbook 用的是 xsd:choice，顺序本身不致命，
// 但 <sheet> 的排列必须与 wb.Sheets 一致 —— 定义名的 localSheetId
// 写的就是这个位置下标，错位会让表级名称挂到别的表上。
func (e *Encoder) WorkbookXML(tgt WorkbookTargets, relIDs map[string]string) []byte {
	o := &xmlOut{}
	o.Start("workbook",
		xmlAttr{Name: "xmlns", Value: NSMain},
		xmlAttr{Name: "xmlns:r", Value: opc.RelRefNS})

	e.writeWorkbookPr(o)
	e.writeWorkbookProtection(o)
	e.writeSheets(o, tgt, relIDs)
	e.writeDefinedNames(o)
	e.writeCalcPr(o)

	o.End("workbook")
	return o.Bytes()
}

func (e *Encoder) writeWorkbookPr(o *xmlOut) {
	if e.wb == nil || e.wb.DateSystem != model.Date1904 {
		return
	}
	// date1904 的 schema 默认是 false，只在为真时写；但它是行为性设置，
	// 漏掉会让所有日期序列号整体偏移 4 年。
	// defaultThemeVersion、codeName 一类不进模型：前者只影响新建对象的
	// 默认配色，后者属于 VBA 工程。带着它们的文件会被标成部分映射，
	// 未修改时按原字节回写，只有真改了簿级内容才走到这里。
	o.Empty("workbookPr", xmlAttr{Name: "date1904", Value: "1"})
}

func (e *Encoder) writeWorkbookProtection(o *xmlOut) {
	p := e.wb.Protection
	if p == nil || (!p.LockStructure && !p.LockWindows && !p.PasswordSet) {
		return
	}
	a := &attrList{}
	// 这两项默认 false，为真才写，与读侧的 attrBool(..., false) 对称。
	// 基类 CT_SheetProtection 那一串默认 true 的开关读侧接不下、也没进模型，
	// 文件里写过就会被标成部分映射，因此这里不需要补写。
	a.addBool("lockStructure", p.LockStructure)
	a.addBool("lockWindows", p.LockWindows)
	if p.PasswordSet {
		if p.Hash != 0 {
			// 只认得 BIFF 那套 16 位散列，对应 OOXML 的 legacy 属性名。
			a.add("workbookPassword", strconv.FormatUint(uint64(p.Hash), 16))
		} else {
			// 现代 OOXML 口令是 algorithmName+saltHash 的 SHA 串，模型装不下。
			// 凭空写一个 0 等于把用户的口令换成了空口令以外的另一个值。
			e.note("workbook protection password was dropped: only the legacy 16-bit " +
				"hash can be written back")
		}
	}
	o.Empty("workbookProtection", a.list()...)
}

// writeSheets 写表清单，顺序即 wb.Sheets 的顺序。
func (e *Encoder) writeSheets(o *xmlOut, tgt WorkbookTargets, relIDs map[string]string) {
	origins := SheetOrigins(e.wb)
	next := 1
	used := make(map[int]bool, len(origins))
	for _, or := range origins {
		if or.SheetID > 0 {
			used[or.SheetID] = true
		}
	}
	o.Start("sheets")
	for i, sh := range e.wb.Sheets {
		if sh == nil {
			continue
		}
		a := &attrList{}
		a.addText("name", sh.Name)
		id := 0
		if i < len(origins) && origins[i].Part == sheetTarget(tgt, i) {
			id = origins[i].SheetID
		}
		if id <= 0 {
			for used[next] {
				next++
			}
			id = next
			next++
		}
		used[id] = true
		// sheetId 是必填属性，且全簿不得重复。
		a.add("sheetId", strconv.Itoa(id))
		if sh.State != model.SheetVisible {
			a.addText("state", sh.State.String())
		}
		if rid := relIDs[sheetKey(i)]; rid != "" {
			a.add("r:id", rid)
		}
		o.Empty("sheet", a.list()...)
	}
	o.End("sheets")
}

// sheetTarget 取出第 i 张表的目标部件名，越界返回空。
func sheetTarget(tgt WorkbookTargets, i int) string {
	if i < 0 || i >= len(tgt.Sheets) {
		return ""
	}
	return tgt.Sheets[i]
}

// writeDefinedNames 合并簿级与表级定义名写回。
//
// 读侧按 localSheetId 把它们拆到了两处，这里用表的位序还原作用域下标。
// 簿级在前、表级按表序在后：与原文件的交错顺序可能不同，但名称管理器
// 的排列不影响任何公式的求值结果。
func (e *Encoder) writeDefinedNames(o *xmlOut) {
	type scoped struct {
		dn    model.DefinedName
		scope int
	}
	var all []scoped
	for _, dn := range e.wb.DefinedNames {
		all = append(all, scoped{dn, -1})
	}
	for i, sh := range e.wb.Sheets {
		if sh == nil {
			continue
		}
		for _, dn := range sh.DefinedNames {
			all = append(all, scoped{dn, i})
		}
	}
	if len(all) == 0 {
		return
	}
	o.Start("definedNames")
	for _, item := range all {
		a := &attrList{}
		a.addText("name", item.dn.Name)
		// 0 是有含义的作用域（第一张表），必须用 addIntIf 而不是 addInt。
		a.addIntIf(item.scope >= 0, "localSheetId", item.scope)
		a.addBool("hidden", item.dn.Hidden)
		a.addText("comment", item.dn.Comment)
		o.Start("definedName", a.list()...)
		// 原样吐回：Excel 区分"区域引用不带前导 ="与"常量/公式带"，
		// 归一化会改变名称的语义。
		o.Text(item.dn.RefersTo)
		o.End("definedName")
	}
	o.End("definedNames")
}

func (e *Encoder) writeCalcPr(o *xmlOut) {
	wb := e.wb
	if wb == nil || (wb.CalcMode == "" && !wb.FullCalcOnLoad) {
		return
	}
	a := &attrList{}
	a.addText("calcMode", wb.CalcMode)
	a.addBool("fullCalcOnLoad", wb.FullCalcOnLoad)
	// calcId 是产出器的版本标记，不写等于交给 Excel 自己填。
	// iterate 一类影响求值的属性会让部件被标成部分映射，未修改时走原字节。
	o.Empty("calcPr", a.list()...)
}

// CorePropsXML 重建 docProps/core.xml。
//
// 全部属性为空时返回 nil，调用方据此跳过部件与对应关系：
// 写一个空的 coreProperties 进去只会让包多一个没用的文件。
//
// CT_CoreProperties 用的是 xsd:all，元素顺序不受约束，因此按 Excel 的
// 常见顺序写，未建模项靠 Properties.Raw 带回（读侧给键加了 core: 前缀）。
func (e *Encoder) CorePropsXML() []byte {
	p := e.wb.Properties
	type elem struct {
		prefix string
		name   string
		text   string
	}
	items := []elem{
		{"dc", "title", p.Title},
		{"dc", "subject", p.Subject},
		{"dc", "creator", p.Creator},
		{"cp", "keywords", p.Keywords},
		{"dc", "description", p.Description},
		{"cp", "lastModifiedBy", p.LastModifiedBy},
		{"cp", "category", p.Category},
		{"cp", "contentStatus", p.ContentStatus},
		{"dc", "identifier", p.Identifier},
		{"dc", "language", p.Language},
		{"cp", "version", p.Version},
		{"cp", "comments", p.Comments},
	}
	written := make(map[string]bool, len(items)+len(p.Raw))
	for _, it := range items {
		written[it.name] = true
	}
	// Raw 键不带前缀信息，因此统一按 cp: 写回。读侧按 local name 匹配，
	// 前缀是谁都不影响再次读出，往返稳定。
	for _, key := range sortedKeys(p.Raw) {
		if !strings.HasPrefix(key, "core:") {
			continue
		}
		name := strings.TrimPrefix(key, "core:")
		if name == "" || written[name] {
			continue
		}
		written[name] = true
		items = append(items, elem{"cp", name, p.Raw[key]})
	}

	nonEmpty := 0
	for _, it := range items {
		if it.text != "" {
			nonEmpty++
		}
	}
	hasTime := !p.Created.IsZero() || !p.Modified.IsZero()
	if nonEmpty == 0 && !hasTime {
		return nil
	}

	o := &xmlOut{}
	o.Start("cp:coreProperties",
		xmlAttr{Name: "xmlns:cp", Value: nsCoreProps},
		xmlAttr{Name: "xmlns:dc", Value: nsDublinCore},
		xmlAttr{Name: "xmlns:dcterms", Value: nsDcTerms},
		xmlAttr{Name: "xmlns:xsi", Value: nsXSI})
	for _, it := range items {
		if it.text == "" {
			continue
		}
		o.Start(it.prefix + ":" + it.name)
		o.Text(it.text)
		o.End(it.prefix + ":" + it.name)
	}
	// xsi:type 是 W3CDTF 的强制标记，缺了部分产出器会把它读成普通字符串。
	if !p.Created.IsZero() {
		writeW3CDTF(o, "dcterms:created", p.Created)
	}
	if !p.Modified.IsZero() {
		writeW3CDTF(o, "dcterms:modified", p.Modified)
	}
	o.End("cp:coreProperties")
	return o.Bytes()
}

func writeW3CDTF(o *xmlOut, name string, t time.Time) {
	o.Start(name, xmlAttr{Name: "xsi:type", Value: "dcterms:W3CDTF"})
	o.Value(t.UTC().Format(time.RFC3339))
	o.End(name)
}

// AppPropsXML 重建 docProps/app.xml。
//
// 统一模型没有 Application/Company/Manager 这些字段，读侧把整份扩展属性
// 收进了 Properties.Raw（键不带 core: 前缀），因此这里按键名字母序原样写回。
// 排序是为了字节稳定，代价是元素顺序与 Excel 的原顺序可能不同 ——
// CT_ExtendedProperties 各元素相互独立，读侧也不依赖顺序，不影响可用性。
//
// 已知损失：TitlesOfParts、HeadingPairs 这类含子元素的 vector 结构
// 读侧只会得到空文本、因此根本没进 Raw，重建后整段消失。
// 这也是 app.xml 在清单里被定为部分映射的原因：未修改时它按原字节回写。
func (e *Encoder) AppPropsXML() []byte {
	p := e.wb.Properties
	var keys []string
	for key, text := range p.Raw {
		if strings.HasPrefix(key, "core:") || text == "" {
			continue
		}
		keys = append(keys, key)
	}
	if len(keys) == 0 {
		return nil
	}
	sort.Strings(keys)
	o := &xmlOut{}
	o.Start("Properties",
		xmlAttr{Name: "xmlns", Value: nsAppProps},
		xmlAttr{Name: "xmlns:vt", Value: nsVTTypes})
	for _, key := range keys {
		o.Start(key)
		o.Text(p.Raw[key])
		o.End(key)
	}
	o.End("Properties")
	return o.Bytes()
}
