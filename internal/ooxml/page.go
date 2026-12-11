package ooxml

import (
	"encoding/xml"
	"sort"
	"strings"

	"github.com/ZY2012303834/excel/internal/opc"
	"github.com/ZY2012303834/excel/model"
)

// 本文件读取 worksheet 的显示与打印设置：sheetPr 的开关、sheetView 的比例与
// 网格线、sheetFormatPr、printOptions、pageMargins、pageSetup、headerFooter、
// rowBreaks/colBreaks。
//
// 这批元素过去只被 skipElement 跳过。改口径的理由在读侧撑不住：worksheet
// 属于"重建会丢东西"的部件，用户只要改一个格子，整份 XML 就得由模型重写，
// 那时没读进来的打印排版会连着一起消失，而文件各处都不会报错。
// 与其让用户的数据被一次静默的排版回退陪着，不如在读取时就存进模型。

// attrsOf 把开始标签上的属性收进一份可消费的副本。
//
// 配合 take 使用，含义是"已知属性落到字段里，剩下的原样带回"：
// 闭集属性（orientation 之类）与尚未建模的新属性都能无损往返。
func attrsOf(start xml.StartElement) map[string]string {
	m := make(map[string]string, len(start.Attr))
	for _, a := range start.Attr {
		m[a.Name.Local] = a.Value
	}
	return m
}

// take 取走一个属性，未出现时 ok 为 false。
func take(attrs map[string]string, name string) (string, bool) {
	v, ok := attrs[name]
	if ok {
		delete(attrs, name)
	}
	return v, ok
}

func takeBool(attrs map[string]string, name string, def bool) bool {
	v, ok := take(attrs, name)
	if !ok {
		return def
	}
	return onBool(v)
}

func takeInt(attrs map[string]string, name string, def int) int {
	v, ok := take(attrs, name)
	if !ok {
		return def
	}
	n, valid := parseInt(v)
	if !valid {
		return def
	}
	return n
}

// leftovers 返回未被建模消费的属性。全取走时返回 nil，免得给每个
// 正常文件都挂一个空 map。
func leftovers(attrs map[string]string) map[string]string {
	if len(attrs) == 0 {
		return nil
	}
	return attrs
}

// keysOf 返回属性名升序，用于把未建模的属性拼成一条可读的警告。
func keysOf(attrs map[string]string) []string {
	out := make([]string, 0, len(attrs))
	for k := range attrs {
		out = append(out, k)
	}
	sort.Strings(out)
	return out
}

// readSheetPr 读取 sheetPr 及其子元素。
//
// 页签颜色进 Sheet.TabColor，其余开关进 Page.Sheet；发布信息与扩展
// 模型无处存放，按既定口径标记整份部件需要留原字节。
func (st *sheetState) readSheetPr(dec *xml.Decoder, start xml.StartElement, sh *model.Sheet) error {
	rest := attrsOf(start)
	pr := &model.SheetPr{
		FilterMode:           takeBool(rest, "filterMode", false),
		EnableCFACalculation: takeBool(rest, "enableFormatConditionsCalculation", true),
	}
	if left := leftovers(rest); len(left) != 0 {
		// 不认识的 sheetPr 属性：模型无处存放，只能连整份部件一起留字节。
		st.markRaw("sheetPr attributes " + strings.Join(keysOf(left), ", "))
	}
	sh.EnsurePage().Sheet = pr
	return eachChildAttrs(dec, "sheetPr", func(child xml.StartElement) {
		switch child.Name.Local {
		case "tabColor":
			sh.TabColor = readColor(child).model()
		case "outlinePr":
			pr.SummaryBelow = attrBool(child, "summaryBelow", true)
			pr.SummaryRight = attrBool(child, "summaryRight", true)
		case "pageSetUpPr":
			pr.FitToPage = attrBool(child, "fitToPage", false)
		default:
			// spu/pr/extLst：发布链接与扩展内容不在模型里。
			st.markRaw("sheetPr <" + child.Name.Local + ">")
		}
	})
}

// readSheetViews 读取第一个 sheetView 的显示设置与窗格。
func (st *sheetState) readSheetViews(dec *xml.Decoder, sh *model.Sheet) error {
	// 一个表可有多个 sheetView（多窗口显示）。统一模型只有一份窗口状态，
	// 取第一个视图，与 Excel 重新打开时的表现一致。
	first := true
	return forEachChild(dec, "sheetViews", func(view xml.StartElement) error {
		if view.Name.Local != "sheetView" {
			return skipElement(dec)
		}
		if first {
			first = false
			v := sh.EnsureView()
			v.Zoom = attrInt(view, "zoomScale", 0)
			v.ZoomNormal = attrInt(view, "zoomScaleNormal", 0)
			v.ShowGridLines = attrBool(view, "showGridLines", true)
			v.ShowRowColHeaders = attrBool(view, "showRowColHeaders", true)
			v.ShowRuler = attrBool(view, "showRuler", true)
			v.ShowFormulas = attrBool(view, "showFormulas", false)
			v.ShowZeros = attrBool(view, "showZeros", true)
			v.TabSelected = attrBool(view, "tabSelected", false)
			v.RightToLeft = attrBool(view, "rightToLeft", false)
		}
		if sh.FreezePane != nil {
			return skipElement(dec)
		}
		return eachChildAttrs(dec, "sheetView", func(child xml.StartElement) {
			if child.Name.Local != "pane" {
				// selection 只记录光标位置，不影响打开后的排版。
				return
			}
			sh.FreezePane = &model.PaneInfo{
				XSplit:      attrInt(child, "xSplit", 0),
				YSplit:      attrInt(child, "ySplit", 0),
				TopLeftCell: attrString(child, "topLeftCell", ""),
				ActivePane:  paneName(attrString(child, "activePane", "bottomRight")),
				State:       paneState(attrString(child, "state", "frozen")),
			}
		})
	})
}

func (st *sheetState) readSheetFormat(sh *model.Sheet, start xml.StartElement) {
	f := &model.SheetFormat{
		DefaultRowHeight: attrFloat(start, "defaultRowHeight", 0),
		DefaultColWidth:  attrFloat(start, "defaultColWidth", 0),
		DyDescent:        attrFloat(start, "dyDescent", 0),
		BaseColWidth:     attrInt(start, "baseColWidth", 0),
		OutlineLevelRow:  attrInt(start, "outlineLevelRow", 0),
		OutlineLevelCol:  attrInt(start, "outlineLevelCol", 0),
		CustomHeight:     attrBool(start, "customHeight", false),
		ZeroHeight:       attrBool(start, "zeroHeight", false),
		ThickTop:         attrBool(start, "thickTop", false),
		ThickBottom:      attrBool(start, "thickBottom", false),
	}
	sh.Format = f
}

func (st *sheetState) readPageMargins(sh *model.Sheet, start xml.StartElement) {
	sh.EnsurePage().Margins = &model.PageMargins{
		Left:   attrFloat(start, "left", 0),
		Right:  attrFloat(start, "right", 0),
		Top:    attrFloat(start, "top", 0),
		Bottom: attrFloat(start, "bottom", 0),
		Header: attrFloat(start, "header", 0),
		Footer: attrFloat(start, "footer", 0),
	}
}

func (st *sheetState) readPrintOptions(sh *model.Sheet, start xml.StartElement) {
	sh.EnsurePage().Options = &model.PrintOptions{
		GridLines:          attrBool(start, "gridLines", false),
		GridLinesSet:       attrBool(start, "gridLinesSet", true),
		Headings:           attrBool(start, "headings", false),
		HorizontalCentered: attrBool(start, "horizontalCentered", false),
		VerticalCentered:   attrBool(start, "verticalCentered", false),
	}
}

// readPageSetup 读取打印设置。三个 r:id 属性单独解析成部件名，
// 其余未建模的新属性留在 Extra 里原样带回。
func (st *sheetState) readPageSetup(sh *model.Sheet, start xml.StartElement) {
	rest := attrsOf(start)
	s := &model.PageSetup{
		Orientation:        takeString(rest, "orientation"),
		Spacing:            takeString(rest, "spacing"),
		PageOrder:          takeString(rest, "pageOrder"),
		CellComments:       takeString(rest, "cellComments"),
		Errors:             takeString(rest, "errors"),
		PaperSize:          takeInt(rest, "paperSize", 0),
		Scale:              takeInt(rest, "scale", 0),
		FirstPageNumber:    takeInt(rest, "firstPageNumber", 0),
		HorizontalDPI:      takeInt(rest, "horizontalDpi", 0),
		VerticalDPI:        takeInt(rest, "verticalDpi", 0),
		BlackAndWhite:      takeBool(rest, "blackAndWhite", false),
		Draft:              takeBool(rest, "draft", false),
		UsePrinterDefaults: takeBool(rest, "usePrinterDefaults", false),
	}
	// fitToWidth/fitToHeight 的 0 是有含义的（不限页数），必须先探一次存在性。
	if hasAny(rest, "fitToWidth") || hasAny(rest, "fitToHeight") {
		s.HasFit = true
	}
	s.FitToWidth = takeInt(rest, "fitToWidth", 0)
	s.FitToHeight = takeInt(rest, "fitToHeight", 0)

	// r:id 属性要过关系表才能变成部件名；解析不出来时按未写处理，
	// 因为写回一个悬空的 rId 会让 Excel 直接报文件需要修复。
	s.PrinterSettings = st.relationTarget(start, "id")
	s.HeadRef = st.relationTarget(start, "head")
	s.FootRef = st.relationTarget(start, "foot")
	for _, name := range []string{"id", "head", "foot"} {
		delete(rest, name)
	}
	s.Extra = leftovers(rest)

	sh.EnsurePage().Setup = s
}

func hasAny(attrs map[string]string, name string) bool {
	_, ok := attrs[name]
	return ok
}

// takeString 取走一个字符串属性，缺失返回空串。
func takeString(attrs map[string]string, name string) string {
	v, _ := take(attrs, name)
	return v
}

// relationTarget 把 start 上的 r:id 类属性解析为包内部件名。
// 本表没注入部件名与关系表（opt.Part 为空）时返回空串。
func (st *sheetState) relationTarget(start xml.StartElement, local string) string {
	id, ok := attr(start, local)
	if !ok || strings.TrimSpace(id) == "" {
		return ""
	}
	r, ok := st.opt.Rels[strings.TrimSpace(id)]
	if !ok {
		st.opt.Notes.Addf("worksheet %q: %s refers to relationship %s which is not defined", st.opt.Name, local, truncText(id, 16))
		return ""
	}
	if r.IsExternal() {
		return ""
	}
	if st.opt.Part == "" {
		return ""
	}
	return opc.Resolve(st.opt.Part, r.Target)
}

func (st *sheetState) readHeaderFooter(dec *xml.Decoder, sh *model.Sheet, start xml.StartElement) error {
	hf := &model.HeaderFooter{
		DifferentOddEven: attrBool(start, "differentOddEven", false),
		DifferentFirst:   attrBool(start, "differentFirst", false),
		ScaleWithDoc:     attrBool(start, "scaleWithDoc", true),
		AlignWithMargins: attrBool(start, "alignWithMargins", true),
	}
	sh.EnsurePage().Footer = hf
	return forEachChild(dec, "headerFooter", func(child xml.StartElement) error {
		// 控制码（&L/&C/&R、&P/&N）原样保存：重新拼写只会引入差异。
		text, err := textUntil(dec)
		if err != nil {
			return err
		}
		switch child.Name.Local {
		case "oddHeader":
			hf.OddHeader = text
		case "oddFooter":
			hf.OddFooter = text
		case "evenHeader":
			hf.EvenHeader = text
		case "evenFooter":
			hf.EvenFooter = text
		case "firstHeader":
			hf.FirstHeader = text
		case "firstFooter":
			hf.FirstFooter = text
		default:
			st.markRaw("headerFooter <" + child.Name.Local + ">")
		}
		return nil
	})
}

// readBreaks 读取 rowBreaks 或 colBreaks 的 brk 列表。
//
// 容器上的 count/manualBreakCount 是派生值，这里不存：写侧按子元素重算，
// 免得原文件的计数与实际分页符不符时被照抄下去。
func (st *sheetState) readBreaks(dec *xml.Decoder, sh *model.Sheet, container string) error {
	var out []model.PageBreak
	err := eachChildAttrs(dec, container, func(b xml.StartElement) {
		if b.Name.Local != "brk" {
			return
		}
		out = append(out, model.PageBreak{
			ID:        attrInt(b, "id", 0),
			Min:       attrInt(b, "min", 0),
			Max:       attrInt(b, "max", 0),
			Manual:    attrBool(b, "man", true),
			NoEndCase: attrBool(b, "noEndCase", true),
			Standard:  attrBool(b, "standard", true),
		})
	})
	if err != nil {
		return err
	}
	page := sh.EnsurePage()
	if container == "rowBreaks" {
		page.RowBreaks = out
	} else {
		page.ColBreaks = out
	}
	return nil
}
