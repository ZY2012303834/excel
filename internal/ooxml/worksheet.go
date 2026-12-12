package ooxml

import (
	"bufio"
	"encoding/xml"
	"io"
	"strconv"
	"strings"

	excelerr "github.com/ZY2012303834/excel/errors"
	"github.com/ZY2012303834/excel/internal/opc"
	"github.com/ZY2012303834/excel/model"
)

// SheetOptions 是解析单个 worksheet 部件所需的外部上下文。
//
// worksheet 的 s 属性是 cellXfs 下标、t="s" 的值是 sst 下标，
// 两者都必须先解完 styles.xml 与 sharedStrings.xml 才能落进统一模型，
// 因此这些依赖由编排层注入，本层不自己去包里取部件。
type SheetOptions struct {
	// Name/Index 取自 workbook.xml 的表名与顺序，用于构造 model.Sheet。
	Name  string
	Index int

	// Part 是本 worksheet 在包内的部件名（xl/worksheets/sheet1.xml）。
	// 关系的 Target 是相对源部件的路径，光有表名无法把 pageSetup 的
	// r:id 这类包内引用解析成部件名，所以上层要把它一并注入。
	Part string

	Strings *StringTable
	Styles  *Styles

	// DateSystem 只影响 t="d"（ISO 8601 文本日期）单元格换算成序列号。
	DateSystem model.DateSystem

	// MaxCells 大于 0 时限制本表单元格数，超限返回 TooLarge。
	MaxCells int

	// Rels 是本 worksheet 的关系表（rId -> 关系），用于解析超链接目标。
	Rels map[string]opc.Relationship

	Notes *Notes
}

// SheetResult 是 ParseWorksheet 的产出。
type SheetResult struct {
	Sheet *model.Sheet

	// NeedsRawPart 表示表内存在无法映射进统一模型的结构：
	// x14/xm 扩展、渐变色填充、数据条、图标集，或未识别的元素。
	//
	// 这些内容只在原始 XML 里存在。编排层必须据此把整个 worksheet 部件
	// 存进 Sheet.RawParts，否则"已解析"会变成"静默丢弃"。
	NeedsRawPart bool
}

// ParseWorksheet 解析 xl/worksheets/sheetN.xml。
//
// 全程流式 token 处理：单个表可能有上百万行，任何"先 Unmarshal 成中间结构"
// 的做法都会把整表搬进内存。
func ParseWorksheet(r io.Reader, opt *SheetOptions) (*SheetResult, error) {
	if opt == nil {
		opt = &SheetOptions{}
	}
	dec := newDecoder(bufio.NewReader(r))
	sh := model.NewSheet(opt.Name, opt.Index)
	res := &SheetResult{Sheet: sh}

	st := &sheetState{opt: opt}
	for {
		tok, err := dec.Token()
		if err == io.EOF {
			// 走到这里说明没读到 </worksheet>。正常文档会在下面
			// 的 EndElement 分支直接返回，因此此处一律当截断处理：
			// 当成正常结束会让表尾数据静默消失，报告里看不出来。
			return nil, excelerr.Corrupted("worksheet part is truncated", nil)
		}
		if err != nil {
			return nil, wrapDecodeError(err)
		}
		if end, ok := tok.(xml.EndElement); ok && end.Name.Local == "worksheet" {
			res.NeedsRawPart = res.NeedsRawPart || st.needsRaw
			return res, nil
		}
		start, ok := tok.(xml.StartElement)
		if !ok {
			continue
		}
		handled := true
		switch start.Name.Local {
		case "worksheet":
			// 根元素本身必须放行，否则它的子元素一个也读不到。
		case "dimension":
			readDimension(sh, start, st)
		case "sheetPr":
			if err := st.readSheetPr(dec, start, sh); err != nil {
				return nil, err
			}
		case "sheetViews":
			if err := st.readSheetViews(dec, sh); err != nil {
				return nil, err
			}
		case "cols":
			if err := st.readCols(dec, sh); err != nil {
				return nil, err
			}
		case "sheetData":
			if err := st.readSheetData(dec, sh); err != nil {
				return nil, err
			}
		case "sheetFormatPr":
			st.readSheetFormat(sh, start)
		case "sheetProtection":
			sh.Protection = readSheetProtection(st, start)
		case "printOptions":
			st.readPrintOptions(sh, start)
		case "pageMargins":
			st.readPageMargins(sh, start)
		case "pageSetup":
			st.readPageSetup(sh, start)
		case "headerFooter":
			if err := st.readHeaderFooter(dec, sh, start); err != nil {
				return nil, err
			}
		case "rowBreaks", "colBreaks":
			if err := st.readBreaks(dec, sh, start.Name.Local); err != nil {
				return nil, err
			}
		case "mergeCells":
			if err := st.readMergeCells(dec, sh); err != nil {
				return nil, err
			}
		case "hyperlinks":
			if err := st.readHyperlinks(dec, sh); err != nil {
				return nil, err
			}
		case "dataValidations":
			if err := st.readDataValidations(dec, sh); err != nil {
				return nil, err
			}
		case "conditionalFormatting":
			if err := st.readConditionalFormatting(dec, sh, start); err != nil {
				return nil, err
			}
		case "autoFilter":
			if err := st.readAutoFilter(dec, sh, start); err != nil {
				return nil, err
			}
		case "sortState", "dataConsolidate", "pivotTables", "extLst", "smartTags",
			"tableParts", "legacyDrawing", "legacyDrawingHF", "drawing", "picture",
			"oleObjects", "controls", "customProperties",
			"cellWatches", "ignoredErrors", "smartTagPr", "smartTagTypes", "webPublishing",
			"webPublishObjects", "phoneticPr", "conditionalFormatting14":
			// 透视表/图形/扩展等留给后续阶段，本层原样跳过。
			// 其中 extLst 与图形类结构一定含未映射信息，标记需要保留原始部件。
			// 打印与分页设置不在此列：它们已进模型（见 page.go），
			// 重建时由写侧负责吐回来。
			switch start.Name.Local {
			case "extLst", "drawing", "legacyDrawing", "legacyDrawingHF", "picture",
				"oleObjects", "controls", "pivotTables", "tableParts", "smartTags":
				res.NeedsRawPart = true
			}
			if err := skipElement(dec); err != nil {
				return nil, err
			}
		default:
			handled = false
		}
		if !handled {
			// 出现本层不认识的元素：不能假定它无意义，标记保留原始部件。
			res.NeedsRawPart = true
			opt.Notes.Addf("worksheet %q has unsupported element <%s>, part kept verbatim", opt.Name, start.Name.Local)
			if err := skipElement(dec); err != nil {
				return nil, err
			}
		}
	}
}

// sheetState 承载跨元素共享的游标与累计信息。
type sheetState struct {
	opt *SheetOptions

	// nextRow/nextCol 用于 r 属性缺省时按"上一格 +1"推断。
	// OOXML 允许省略 r，Excel 从不省略，但产出器不只 Excel 一家。
	nextRow int

	cells int // 已生成单元格计数，供 MaxCells 上限判定

	// needsRaw 由各子解析器置位：碰到无法映射进统一模型的结构就置真，
	// 编排层据此把整个 worksheet 部件原样存进 Sheet.RawParts。
	needsRaw bool

	// richInline 去重"内联字符串带字符级格式"这一类警告：
	// 它是一个表级事实，按格报会让几十个格子刷成几十条同样的话。
	richInline bool
}

// markRaw 记录一个无法映射的构造，并给出可读的原因。
func (st *sheetState) markRaw(what string) {
	st.needsRaw = true
	st.opt.Notes.Addf("worksheet %q: %s is not mapped to the model, part kept verbatim", st.opt.Name, what)
}

func (st *sheetState) styles() *Styles { return st.opt.Styles }

// styleID 把 cellXfs 下标换算为统一模型 styleID，越界时回落默认样式。
func (st *sheetState) styleID(xf uint32) uint32 {
	if st.opt.Styles == nil {
		return 0
	}
	if !st.opt.Styles.Known(xf) {
		st.opt.Notes.Addf("style index %d is not defined in styles.xml, fallback to default", xf)
		return 0
	}
	return st.opt.Styles.StyleID(xf)
}

// readDimension 读取 <dimension ref="A1:D10"/>。
//
// 该属性不可信：Excel 有时写成 A1，有时残留旧范围。因此这里只当作初值，
// 后续每个单元格仍会按需扩张，最终维度取两者并集。
func readDimension(sh *model.Sheet, start xml.StartElement, st *sheetState) {
	ref, ok := attr(start, "ref")
	if !ok || strings.TrimSpace(ref) == "" {
		return
	}
	r, ok := parseRangeLoose(ref)
	if !ok {
		st.opt.Notes.Addf("ignore malformed dimension %q", truncText(ref, 32))
		return
	}
	sh.Dimensions = r
	sh.HasDimensions = true
	// 用自报维度高度预分配行存储，省掉前若干轮几何翻倍。
	// dimension 不可信（Excel 时常残留旧范围或写错），故设上限：
	// 谎报成大维度但实际行很少时不至于白占内存，超出部分交给 SetRow 的倍增扩容；
	// 且仅在尚未读入任何行时替换（<dimension> 位于 <sheetData> 之前），不冲掉已解析的行。
	if height := r.To.Row - r.From.Row + 1; height > 1 && sh.Rows.RowCount() == 0 {
		if height > maxDimensionPrealloc {
			height = maxDimensionPrealloc
		}
		sh.Rows = model.NewMemRowStoreCap(height)
	}
}

// maxDimensionPrealloc 是按 <dimension> 预分配行存储的槽位上限：
// 64K 行指针约 512KB，够覆盖绝大多数真实表，又能挡住维度谎报导致的爆内存。
const maxDimensionPrealloc = 1 << 16

func paneName(s string) uint8 {
	switch strings.ToLower(s) {
	case "topright":
		return model.PaneTopRight
	case "bottomleft":
		return model.PaneBottomLeft
	case "topleft":
		return model.PaneTopLeft
	default:
		return model.PaneBottomRight
	}
}

func paneState(s string) uint8 {
	// frozenSplit 是历史写法，语义上等同拆分窗格。
	if strings.EqualFold(s, "split") || strings.EqualFold(s, "frozenSplit") {
		return model.PaneSplit
	}
	return model.PaneFrozen
}

func (st *sheetState) readCols(dec *xml.Decoder, sh *model.Sheet) error {
	return eachChildAttrs(dec, "cols", func(child xml.StartElement) {
		if child.Name.Local != "col" {
			return
		}
		// min/max 是 1-based 且含端点。
		min := attrInt(child, "min", 1)
		max := attrInt(child, "max", min)
		if min < 1 {
			min = 1
		}
		if max < min {
			max = min
		}
		info := model.ColumnInfo{
			Min:          min - 1,
			Max:          max - 1,
			Width:        attrFloat(child, "width", 0),
			CustomWidth:  attrBool(child, "customWidth", false),
			Hidden:       attrBool(child, "hidden", false),
			OutlineLevel: attrInt(child, "outlineLevel", 0),
			BestFit:      attrBool(child, "bestFit", false),
		}
		if v, ok := attr(child, "style"); ok {
			if n, valid := parseInt(v); valid && n >= 0 {
				info.StyleID = st.styleID(uint32(n))
			}
		}
		if err := sh.SetColumn(info); err != nil {
			st.opt.Notes.Add("ignore out-of-range column definition: " + err.Error())
		}
	})
}

// readSheetData 遍历 <sheetData> 下的行。
func (st *sheetState) readSheetData(dec *xml.Decoder, sh *model.Sheet) error {
	st.nextRow = 0
	for {
		tok, err := dec.Token()
		if err != nil {
			return wrapDecodeError(err)
		}
		switch t := tok.(type) {
		case xml.EndElement:
			if t.Name.Local == "sheetData" {
				return nil
			}
		case xml.StartElement:
			if t.Name.Local != "row" {
				if err := skipElement(dec); err != nil {
					return err
				}
				continue
			}
			if err := st.readRow(dec, sh, t); err != nil {
				return err
			}
		}
	}
}

// readRow 解析一行，并在该行确实携带信息时才登记进 Sheet。
func (st *sheetState) readRow(dec *xml.Decoder, sh *model.Sheet, start xml.StartElement) error {
	idx := st.nextRow
	if v, ok := attr(start, "r"); ok {
		if n, valid := parseInt(v); valid {
			idx = n - 1
		} else {
			st.opt.Notes.Addf("ignore invalid row number %q", truncText(v, 16))
		}
	}
	if idx < 0 || idx > model.MaxRowIndex {
		st.opt.Notes.Addf("row %d out of range, skipped", idx+1)
		st.nextRow = 0
		return skipElement(dec)
	}

	row := model.NewRow(idx)
	row.Height = attrFloat(start, "ht", 0)
	row.CustomHeight = attrBool(start, "customHeight", false)
	row.Hidden = attrBool(start, "hidden", false)
	row.OutlineLevel = attrInt(start, "outlineLevel", 0)
	// customFormat 决定行上的 s 是否真的作用于新单元格：
	// 没有它时 Excel 也会写 s（来自默认行样式），照搬会给整表加错格式。
	if attrBool(start, "customFormat", false) {
		row.StyleID = st.styleID(attrUint(start, "s", 0))
	}
	carries := row.CustomHeight || row.Hidden || row.OutlineLevel > 0 || row.StyleID != 0

	nextCol := 0
	for {
		tok, err := dec.Token()
		if err != nil {
			return wrapDecodeError(err)
		}
		switch t := tok.(type) {
		case xml.EndElement:
			if t.Name.Local == "row" {
				if carries {
					if err := sh.Rows.SetRow(idx, row); err != nil {
						return err
					}
				}
				st.nextRow = idx + 1
				return nil
			}
		case xml.StartElement:
			if t.Name.Local != "c" {
				// <spans> 之类只是提示，直接跳过。
				if err := skipElement(dec); err != nil {
					return err
				}
				continue
			}
			c, consumed, err := st.readCell(dec, t, idx, nextCol)
			if err != nil {
				return err
			}
			nextCol = consumed
			if c == nil {
				continue
			}
			carries = true
			row.SetCell(c.Col, c)
			// 不再调 sh.SetCell：那会为每个格子往一个“注定被行末覆盖的
			// 占位行”上追加（每行多一次 NewRow + 每格多一次无效写入），
			// 并把 SetRow 调用翻倍放大扩容成本。行的注册留到行末统一 SetRow 一次，
			// 循环内只把坐标并入维度盒。
			sh.TrackCell(idx, c.Col)
			st.cells++
			if st.opt.MaxCells > 0 && st.cells > st.opt.MaxCells {
				return excelerr.TooLarge("cells", int64(st.cells), int64(st.opt.MaxCells))
			}
		}
	}
}

// readCell 解析一个 <c>。
//
// 返回 nil 表示该格确实空无一物（无值、无公式、无格式），不必登记。
// consumed 是下一列的列号，供 r 属性缺省时的连续推断使用。
func (st *sheetState) readCell(dec *xml.Decoder, start xml.StartElement, row, nextCol int) (*model.Cell, int, error) {
	col := nextCol
	if ref, ok := attr(start, "r"); ok && strings.TrimSpace(ref) != "" {
		pos, err := model.ParseCellRef(ref)
		if err != nil {
			st.opt.Notes.Addf("ignore cell with invalid reference %q", truncText(ref, 24))
			return nil, nextCol, skipElement(dec)
		}
		col = pos.Col
		if pos.Row != row {
			// 行号与外层 <row r> 不符：以 r 属性为准，但记一条警告。
			st.opt.Notes.Addf("cell %s is inside row %d, cell reference wins", truncText(ref, 24), row+1)
		}
	}
	consumed := col + 1
	if col < 0 || col > model.MaxColIndex {
		st.opt.Notes.Addf("column %d out of range, cell skipped", col+1)
		return nil, nextCol, skipElement(dec)
	}

	c := &model.Cell{Row: row, Col: col}
	c.StyleID = st.styleID(attrUint(start, "s", 0))

	var raw cellRaw
	for {
		tok, err := dec.Token()
		if err != nil {
			return nil, consumed, wrapDecodeError(err)
		}
		switch t := tok.(type) {
		case xml.EndElement:
			if t.Name.Local == "c" {
				st.applyCellValue(c, raw)
				if c.Kind == model.CellBlank && c.StyleID == 0 && c.Formula == nil {
					// 完全空的默认格式格：登记它只会让稀疏表膨胀。
					return nil, consumed, nil
				}
				return c, consumed, nil
			}
		case xml.StartElement:
			switch t.Name.Local {
			case "v":
				raw.value, err = textUntil(dec)
				if err != nil {
					return nil, consumed, err
				}
				raw.typ = attrString(start, "t", "n")
			case "f":
				raw.expr, err = textUntil(dec)
				if err != nil {
					return nil, consumed, err
				}
				raw.formulaEl, raw.hasFormula = t, true
			case "is":
				text, runs, rerr := readInlineStr(dec)
				if rerr != nil {
					return nil, consumed, rerr
				}
				raw.inline = text
				if runs > 0 && !st.richInline {
					// <r> 里的 rPr 字符级格式模型接不住，与共享字符串同一口径：
					// 不留字节就是静默把"只加粗前三个字"改成了全粗。
					// 按表去重而不是逐格抹一次，免得一个标题表刷出上百条同质警告。
					st.richInline = true
					st.markRaw("inline strings built from character runs")
				}
				raw.typ = attrString(start, "t", "n")
			default:
				// <dm>/<vm>/<ph> 是富数据与注音索引，模型无处存放。
				if err := skipElement(dec); err != nil {
					return nil, consumed, err
				}
			}
		}
	}
}

// cellRaw 是一个 <c> 内读到的原始片段，解释推迟到读到结束标签之后。
// 用一个结构体而不是八个位置参数：布尔与字符串混排时调用点几乎无法目检。
type cellRaw struct {
	// typ 是 t 属性，缺省即 "n"（数字）。只在确实读到值时赋值。
	typ string

	value  string // <v> 文本
	inline string // <is> 拼接后的文本

	formulaEl  xml.StartElement
	expr       string
	hasFormula bool
}

// applyCellValue 把 <v>/<is> 的文本按 t 属性解释为统一值，并挂上公式。
//
// 日期按 model 的约定存成 CellNumber 并保留原始序列号（见 §6.3）：
// Excel 存储层没有日期类型，把它读成 CellDate 会让跨格式往返丢信息。
func (st *sheetState) applyCellValue(c *model.Cell, raw cellRaw) {
	// 数值同时把文件里的原文留在 Value.Text：写回时可直接按原文输出，
	// 避开 float64 格式化带来的末位差异。
	typ := raw.typ
	if typ == "" {
		typ = "n"
	}
	switch typ {
	case "s":
		n, ok := parseInt(raw.value)
		s, found := st.opt.Strings.Get(n)
		switch {
		case !ok:
			st.opt.Notes.Addf("shared string index %q is not a number", truncText(raw.value, 16))
			c.Value = model.StringVal(raw.value)
		case !found:
			st.opt.Notes.Addf("shared string index %d out of range", n)
			c.Value = model.StringVal(raw.value)
		default:
			c.Value = model.StringVal(s)
		}
		c.Kind = model.CellString
	case "str":
		c.Value = model.StringVal(raw.value)
		c.Kind = model.CellString
	case "inlineStr":
		c.Value = model.StringVal(raw.inline)
		c.Kind = model.CellString
	case "b":
		c.Value = model.BoolVal(onBool(raw.value))
		c.Kind = model.CellBoolean
	case "e":
		text := strings.TrimSpace(raw.value)
		e, _ := model.ParseCellErr(text)
		// Text 保留文件原样写法，未知错误码因此不会变成空串。
		c.Value = model.CellValue{Kind: model.CellError, Err: e, Text: text}
		c.Kind = model.CellError
	case "d":
		text := strings.TrimSpace(raw.value)
		t := parseW3CDTF(text)
		if t.IsZero() {
			st.opt.Notes.Addf("date value %q is not ISO 8601", truncText(text, 24))
			c.Value = model.StringVal(text)
			c.Kind = model.CellString
			break
		}
		c.Value = model.NumberVal(model.TimeToSerial(t, st.opt.DateSystem))
		c.Value.Text = text
		c.Kind = model.CellNumber
	default: // "n" 及未知类型
		text := strings.TrimSpace(raw.value)
		if text == "" {
			c.Kind = model.CellBlank
			break
		}
		f, err := strconv.ParseFloat(text, 64)
		if err != nil {
			// 产出器把文本写进了 t="n" 的格子：按文本保留比报错更有用。
			st.opt.Notes.Addf("numeric cell holds non-numeric text %q", truncText(text, 24))
			c.Value = model.StringVal(text)
			c.Kind = model.CellString
			break
		}
		c.Value = model.NumberVal(f)
		c.Value.Text = text
		c.Kind = model.CellNumber
	}

	if raw.hasFormula {
		c.Formula = st.readFormula(raw.formulaEl, raw.expr, c.Value)
	}
}

// readFormula 构造 Formula。
//
// 共享公式的从属格只记录 si，不推导表达式：按偏移量重写主公式里的每个引用
// 属于 internal/formula 的职责（§12 定为数月级），阶段 2 先保证缓存值与
// 主公式准确，并把这一点写进 Workbook.Warnings。
func (st *sheetState) readFormula(fStart xml.StartElement, expr string, cached model.CellValue) *model.Formula {
	f := &model.Formula{
		SharedID: attrInt(fStart, "si", -1),
		Ref:      attrString(fStart, "ref", ""),
		Cached:   cached,
		HasCache: cached.Kind != model.CellBlank,
	}
	text := strings.TrimSpace(expr)
	// _xlfn. 前缀原样保留：去掉它会让写回的文件在新版 Excel 里显示正常但
	// 语义改变，而 §6.4 的"剥离-回写"依赖 internal/formula 的函数表，尚未实现。
	f.Expression = strings.TrimPrefix(text, "=")

	switch strings.ToLower(attrString(fStart, "t", "")) {
	case "shared":
		if text == "" {
			f.Kind = model.FormulaSharedSlave
			st.opt.Notes.Addf("shared formula slave (si=%d) keeps only its cached value: "+
				"expansion needs internal/formula", f.SharedID)
		} else {
			f.Kind = model.FormulaSharedMaster
		}
	case "array":
		f.Kind = model.FormulaArray
	default:
		f.Kind = model.FormulaNormal
		// 新版 Excel 用 <f a="1"> 标记动态数组公式，与 t="array" 互斥。
		if attrBool(fStart, "a", false) {
			f.Kind = model.FormulaArray
		}
	}
	// 隐式交集运算符 @ 是新语法糖，不属模型概念但影响求值，
	// 因此连文本一起保留，不做剥离。
	return f
}

// readInlineStr 收集 <is> 内的全部文本，并回传富文本段数。
// 调用前刚读完 <is> 开始标签；富文本的拼接规则见 collectTextRuns。
func readInlineStr(dec *xml.Decoder) (string, int, error) {
	var b strings.Builder
	runs, err := collectTextRuns(dec, &b, "is")
	if err != nil {
		return "", runs, err
	}
	return b.String(), runs, nil
}

// readSheetProtection 读取 <sheetProtection>。
//
// 属性值 1 的含义是"该操作被禁止"，与 Excel 界面里那列勾选项相反，
// 这是文件格式的历史约定。这里按文件语义原样存放，界面文案由上层处理。
//
// 回落值必须照抄 schema 的 default：formatCells 一类八项的默认是 true，
// 即"没写就是禁止"。按 false 回落会让只写 sheet="1" 的简写文件读成
// 全部放行，再写回时就是一句显式的 0 —— 用户的表保护被解掉了且不报错。
func readSheetProtection(st *sheetState, start xml.StartElement) *model.SheetProtection {
	// sheet 的 schema 默认值是 false，但元素在场就说明作者有意保护这张表，
	// 按 false 回落会让不带 sheet 属性的写法整体读成未保护，与直觉相反。
	if !attrBool(start, "sheet", true) {
		return nil
	}
	pw, hasPw := attr(start, "password")
	p := &model.SheetProtection{
		Scenario:         attrBool(start, "scenarios", false),
		Object:           attrBool(start, "objects", false),
		FormatCells:      attrBool(start, "formatCells", true),
		FormatColumns:    attrBool(start, "formatColumns", true),
		FormatRows:       attrBool(start, "formatRows", true),
		InsertColumns:    attrBool(start, "insertColumns", true),
		InsertRows:       attrBool(start, "insertRows", true),
		DeleteColumns:    attrBool(start, "deleteColumns", true),
		DeleteRows:       attrBool(start, "deleteRows", true),
		SelectLocked:     attrBool(start, "selectLockedCells", false),
		SelectUnlocked:   attrBool(start, "selectUnlockedCells", false),
		Sort:             attrBool(start, "sort", false),
		AutoFilter:       attrBool(start, "autoFilter", false),
		PivotTables:      attrBool(start, "pivotTables", false),
		InsertHyperlinks: attrBool(start, "insertHyperlinks", true),
	}
	if hasPw && strings.TrimSpace(pw) != "" {
		p.PasswordSet = true
		if n, ok := parseHexU16(pw); ok {
			p.Hash = n
		}
	}
	// 剩下的属性一律说明模型接不下：新版 Excel 的 SHA 口令四件套
	// （algorithmName/hash/saltValue/spinCount）与 futureFeature 开关都在此列。
	// 不标原字节，重建时就会把用户的保护换成另一套规则甚至完全解掉。
	for _, a := range start.Attr {
		switch a.Name.Local {
		case "sheet", "password", "scenarios", "objects",
			"formatCells", "formatColumns", "formatRows",
			"insertColumns", "insertRows", "insertHyperlinks",
			"deleteColumns", "deleteRows",
			"selectLockedCells", "selectUnlockedCells", "sort", "autoFilter", "pivotTables":
		default:
			st.markRaw("sheetProtection @" + a.Name.Local)
		}
	}
	return p
}

// parseHexU16 解析 Excel 写出的 4 位十六进制口令散列。
func parseHexU16(s string) (uint16, bool) {
	v, err := strconv.ParseUint(strings.TrimSpace(s), 16, 16)
	if err != nil {
		return 0, false
	}
	return uint16(v), true
}
