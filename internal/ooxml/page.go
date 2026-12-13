package ooxml

import (
	"encoding/xml"
	"sort"
	"strings"

	"github.com/ZY2012303834/excel/internal/opc"
	"github.com/ZY2012303834/excel/internal/quickxml"
	"github.com/ZY2012303834/excel/model"
)

// 本文件读取 worksheet 的显示与打印设置：sheetPr 的开关、sheetView 的比例与
// 网格线、sheetFormatPr、printOptions、pageMargins、pageSetup、headerFooter、
// rowBreaks/colBreaks。
//
// 这批元素过去只被 skipElement 跳过。改口径的理由在读侧撑不住：worksheet
// 属于“重建会丢东西”的部件，用户只要改一个格子，整份 XML 就得由模型重写，
// 那时没读进来的打印排版会连着一起消失，而文件各处都不会报错。
// 与其让用户的数据被一次静默的排版回退陪着，不如在读取时就存进模型。
//
// 本文件的元素读取全部在 quickxml 热栈上（worksheet 部件整体切过），
// 属性以 attrMap 字典交接；冷部件那一套见 decoder.go。

// attrsOf 把开始标签上的属性收进一份可消费的副本。
//
// 配合 take 使用，含义是"已知属性落到字段里，剩下的原样带回"：
// 闭集属性（orientation 之类）与尚未建模的新属性都能无损往返。
// quickxml 侧直接用 attrMapOf，本函数只服务仍持 xml.StartElement 的冷栈调用点。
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
func (st *sheetState) readSheetPr(d *quickxml.Dec, sh *model.Sheet) error {
	rest := attrMapOf(d)
	pr := &model.SheetPr{
		FilterMode:           takeBool(rest, "filterMode", false),
		EnableCFACalculation: takeBool(rest, "enableFormatConditionsCalculation", true),
	}
	if left := leftovers(rest); len(left) != 0 {
		// 不认识的 sheetPr 属性：模型无处存放，只能连整份部件一起留字节。
		st.markRaw("sheetPr attributes " + strings.Join(keysOf(left), ", "))
	}
	sh.EnsurePage().Sheet = pr
	return eachChildAttrsQ(d, "sheetPr", func(name string, child attrMap) {
		switch name {
		case "tabColor":
			sh.TabColor = readColorMap(child).model()
		case "outlinePr":
			pr.SummaryBelow = child.boolean("summaryBelow", true)
			pr.SummaryRight = child.boolean("summaryRight", true)
		case "pageSetUpPr":
			pr.FitToPage = child.boolean("fitToPage", false)
		default:
			// spu/pr/extLst：发布链接与扩展内容不在模型里。
			st.markRaw("sheetPr <" + name + ">")
		}
	})
}

// readSheetViews 读取第一个 sheetView 的显示设置与窗格。
func (st *sheetState) readSheetViews(d *quickxml.Dec, sh *model.Sheet) error {
	// 一个表可有多个 sheetView（多窗口显示）。统一模型只有一份窗口状态，
	// 取第一个视图，与 Excel 重新打开时的表现一致。
	first := true
	return forEachChildQ(d, "sheetViews", func() error {
		if string(d.Name()) != "sheetView" {
			return skipElementQ(d)
		}
		if first {
			first = false
			v := sh.EnsureView()
			v.Zoom = attrIntQ(d, "zoomScale", 0)
			v.ZoomNormal = attrIntQ(d, "zoomScaleNormal", 0)
			v.ShowGridLines = attrBoolQ(d, "showGridLines", true)
			v.ShowRowColHeaders = attrBoolQ(d, "showRowColHeaders", true)
			v.ShowRuler = attrBoolQ(d, "showRuler", true)
			v.ShowFormulas = attrBoolQ(d, "showFormulas", false)
			v.ShowZeros = attrBoolQ(d, "showZeros", true)
			v.TabSelected = attrBoolQ(d, "tabSelected", false)
			v.RightToLeft = attrBoolQ(d, "rightToLeft", false)
		}
		if sh.FreezePane != nil {
			return skipElementQ(d)
		}
		return eachChildAttrsQ(d, "sheetView", func(name string, child attrMap) {
			if name != "pane" {
				// selection 只记录光标位置，不影响打开后的排版。
				return
			}
			sh.FreezePane = &model.PaneInfo{
				XSplit:      child.integer("xSplit", 0),
				YSplit:      child.integer("ySplit", 0),
				TopLeftCell: child.str("topLeftCell", ""),
				ActivePane:  paneName(child.str("activePane", "bottomRight")),
				State:       paneState(child.str("state", "frozen")),
			}
		})
	})
}

func (st *sheetState) readSheetFormat(sh *model.Sheet, start attrMap) {
	f := &model.SheetFormat{
		DefaultRowHeight: start.floaty("defaultRowHeight", 0),
		DefaultColWidth:  start.floaty("defaultColWidth", 0),
		DyDescent:        start.floaty("dyDescent", 0),
		BaseColWidth:     start.integer("baseColWidth", 0),
		OutlineLevelRow:  start.integer("outlineLevelRow", 0),
		OutlineLevelCol:  start.integer("outlineLevelCol", 0),
		CustomHeight:     start.boolean("customHeight", false),
		ZeroHeight:       start.boolean("zeroHeight", false),
		ThickTop:         start.boolean("thickTop", false),
		ThickBottom:      start.boolean("thickBottom", false),
	}
	sh.Format = f
}

func (st *sheetState) readPageMargins(sh *model.Sheet, start attrMap) {
	sh.EnsurePage().Margins = &model.PageMargins{
		Left:   start.floaty("left", 0),
		Right:  start.floaty("right", 0),
		Top:    start.floaty("top", 0),
		Bottom: start.floaty("bottom", 0),
		Header: start.floaty("header", 0),
		Footer: start.floaty("footer", 0),
	}
}

func (st *sheetState) readPrintOptions(sh *model.Sheet, start attrMap) {
	sh.EnsurePage().Options = &model.PrintOptions{
		GridLines:          start.boolean("gridLines", false),
		GridLinesSet:       start.boolean("gridLinesSet", true),
		Headings:           start.boolean("headings", false),
		HorizontalCentered: start.boolean("horizontalCentered", false),
		VerticalCentered:   start.boolean("verticalCentered", false),
	}
}

// readPageSetup 读取打印设置。三个 r:id 属性单独解析成部件名，
// 其余未建模的新属性留在 Extra 里原样带回。
func (st *sheetState) readPageSetup(sh *model.Sheet, rest attrMap) {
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
	s.PrinterSettings = st.relationTarget(rest, "id")
	s.HeadRef = st.relationTarget(rest, "head")
	s.FootRef = st.relationTarget(rest, "foot")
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

// relationTarget 把属性字典里的 r:id 类属性解析为包内部件名。
// 本表没注入部件名与关系表（opt.Part 为空）时返回空串。
func (st *sheetState) relationTarget(attrs attrMap, local string) string {
	id, ok := attrs[local]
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

func (st *sheetState) readHeaderFooter(d *quickxml.Dec, sh *model.Sheet) error {
	hf := &model.HeaderFooter{
		DifferentOddEven: attrBoolQ(d, "differentOddEven", false),
		DifferentFirst:   attrBoolQ(d, "differentFirst", false),
		ScaleWithDoc:     attrBoolQ(d, "scaleWithDoc", true),
		AlignWithMargins: attrBoolQ(d, "alignWithMargins", true),
	}
	sh.EnsurePage().Footer = hf
	var scratch []byte
	return forEachChildQ(d, "headerFooter", func() error {
		name := string(d.Name())
		// 控制码（&L/&C/&R、&P/&N）原样保存：重新拼写只会引入差异。
		if err := textUntilQ(d, &scratch); err != nil {
			return err
		}
		text := string(scratch)
		switch name {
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
			st.markRaw("headerFooter <" + name + ">")
		}
		return nil
	})
}

// readBreaks 读取 rowBreaks 或 colBreaks 的 brk 列表。
//
// 容器上的 count/manualBreakCount 是派生值，这里不存：写侧按子元素重算，
// 免得原文件的计数与实际分页符不符时被照抄下去。
func (st *sheetState) readBreaks(d *quickxml.Dec, sh *model.Sheet, container string) error {
	var out []model.PageBreak
	err := eachChildAttrsQ(d, container, func(name string, b attrMap) {
		if name != "brk" {
			return
		}
		out = append(out, model.PageBreak{
			ID:        b.integer("id", 0),
			Min:       b.integer("min", 0),
			Max:       b.integer("max", 0),
			Manual:    b.boolean("man", true),
			NoEndCase: b.boolean("noEndCase", true),
			Standard:  b.boolean("standard", true),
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
