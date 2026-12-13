package ooxml

import (
	"io"
	"strconv"
	"strings"

	excelerr "github.com/ZY2012303834/excel/errors"
	"github.com/ZY2012303834/excel/internal/opc"
	"github.com/ZY2012303834/excel/internal/quickxml"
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
//
// 本部件走 internal/quickxml 字节级解码器（性能立项：encoding/xml 在
// 百万行表上光空转就 7.2s）；同一 io.Reader 不能混用两套解码器，
// 因此 worksheet 子树（page.go/sheetobjects.go）全部在 quickxml 栈上。
func ParseWorksheet(r io.Reader, opt *SheetOptions) (*SheetResult, error) {
	if opt == nil {
		opt = &SheetOptions{}
	}
	d := quickxml.New(r, 128<<10)
	sh := model.NewSheet(opt.Name, opt.Index)
	res := &SheetResult{Sheet: sh}

	st := &sheetState{opt: opt}
	for {
		op, err := d.Next()
		if err == io.EOF {
			// 走到这里说明没读到 </worksheet>。正常文档会在下面
			// 的 OpEnd 分支直接返回，因此此处一律当截断处理：
			// 当成正常结束会让表尾数据静默消失，报告里看不出来。
			return nil, excelerr.Corrupted("worksheet part is truncated", nil)
		}
		if err != nil {
			return nil, wrapQ(err)
		}
		if op == quickxml.OpEnd && string(d.Name()) == "worksheet" {
			res.NeedsRawPart = res.NeedsRawPart || st.needsRaw
			return res, nil
		}
		if op != quickxml.OpStart {
			continue
		}
		name := string(d.Name())
		handled := true
		switch name {
		case "worksheet":
			// 根元素本身必须放行，否则它的子元素一个也读不到。
		case "dimension":
			readDimension(sh, d, st)
		case "sheetPr":
			if err := st.readSheetPr(d, sh); err != nil {
				return nil, err
			}
		case "sheetViews":
			if err := st.readSheetViews(d, sh); err != nil {
				return nil, err
			}
		case "cols":
			if err := st.readCols(d, sh); err != nil {
				return nil, err
			}
		case "sheetData":
			if err := st.readSheetData(d, sh); err != nil {
				return nil, err
			}
		case "sheetFormatPr":
			st.readSheetFormat(sh, attrMapOf(d))
		case "sheetProtection":
			sh.Protection = st.readSheetProtection(attrMapOf(d))
		case "printOptions":
			st.readPrintOptions(sh, attrMapOf(d))
		case "pageMargins":
			st.readPageMargins(sh, attrMapOf(d))
		case "pageSetup":
			st.readPageSetup(sh, attrMapOf(d))
		case "headerFooter":
			if err := st.readHeaderFooter(d, sh); err != nil {
				return nil, err
			}
		case "rowBreaks", "colBreaks":
			if err := st.readBreaks(d, sh, name); err != nil {
				return nil, err
			}
		case "mergeCells":
			if err := st.readMergeCells(d, sh); err != nil {
				return nil, err
			}
		case "hyperlinks":
			if err := st.readHyperlinks(d, sh); err != nil {
				return nil, err
			}
		case "dataValidations":
			if err := st.readDataValidations(d, sh); err != nil {
				return nil, err
			}
		case "conditionalFormatting":
			if err := st.readConditionalFormatting(d, sh); err != nil {
				return nil, err
			}
		case "autoFilter":
			if err := st.readAutoFilter(d, sh); err != nil {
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
			switch name {
			case "extLst", "drawing", "legacyDrawing", "legacyDrawingHF", "picture",
				"oleObjects", "controls", "pivotTables", "tableParts", "smartTags":
				res.NeedsRawPart = true
			}
			if err := skipElementQ(d); err != nil {
				return nil, err
			}
		default:
			handled = false
		}
		if !handled {
			// 出现本层不认识的元素：不能假定它无意义，标记保留原始部件。
			res.NeedsRawPart = true
			opt.Notes.Addf("worksheet %q has unsupported element <%s>, part kept verbatim", opt.Name, name)
			if err := skipElementQ(d); err != nil {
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

	// cellScr 是 <v>/<f> 文本的复用缓冲：热路径每格不再新建 []byte，
	// 只在首次撞容量时分配，后续 [:0] 重用（textUntilQ 从 *buf[:0] 起步）。
	cellScr []byte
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
func readDimension(sh *model.Sheet, d *quickxml.Dec, st *sheetState) {
	ref := attrStringQ(d, "ref", "")
	if strings.TrimSpace(ref) == "" {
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

func (st *sheetState) readCols(d *quickxml.Dec, sh *model.Sheet) error {
	return eachChildAttrsQ(d, "cols", func(name string, child attrMap) {
		if name != "col" {
			return
		}
		// min/max 是 1-based 且含端点。
		min := child.integer("min", 1)
		max := child.integer("max", min)
		if min < 1 {
			min = 1
		}
		if max < min {
			max = min
		}
		info := model.ColumnInfo{
			Min:          min - 1,
			Max:          max - 1,
			Width:        child.floaty("width", 0),
			CustomWidth:  child.boolean("customWidth", false),
			Hidden:       child.boolean("hidden", false),
			OutlineLevel: child.integer("outlineLevel", 0),
			BestFit:      child.boolean("bestFit", false),
		}
		if v, ok := child["style"]; ok {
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
func (st *sheetState) readSheetData(d *quickxml.Dec, sh *model.Sheet) error {
	st.nextRow = 0
	for {
		op, err := d.Next()
		if err != nil {
			return wrapQ(err)
		}
		switch op {
		case quickxml.OpEnd:
			if string(d.Name()) == "sheetData" {
				return nil
			}
		case quickxml.OpStart:
			if string(d.Name()) != "row" {
				if err := skipElementQ(d); err != nil {
					return err
				}
				continue
			}
			if err := st.readRow(d, sh); err != nil {
				return err
			}
		}
	}
}

// readRow 解析一行，并在该行确实携带信息时才登记进 Sheet。
//
// 热路径：r 属性字节直解行号，ht/s/customHeight/hidden/outlineLevel 在
// OpStart 即刻取值转本地类型，不跨事件保留切片。
func (st *sheetState) readRow(d *quickxml.Dec, sh *model.Sheet) error {
	idx := st.nextRow
	if v := d.Attr("r"); v != nil {
		if n, valid := parseIntBytes(v); valid {
			idx = n - 1
		} else {
			st.opt.Notes.Addf("ignore invalid row number %q", truncText(string(v), 16))
		}
	}
	if idx < 0 || idx > model.MaxRowIndex {
		st.opt.Notes.Addf("row %d out of range, skipped", idx+1)
		st.nextRow = 0
		return skipElementQ(d)
	}

	row := model.NewRow(idx)
	row.Height = attrFloatQ(d, "ht", 0)
	row.CustomHeight = attrBoolQ(d, "customHeight", false)
	row.Hidden = attrBoolQ(d, "hidden", false)
	row.OutlineLevel = attrIntQ(d, "outlineLevel", 0)
	// customFormat 决定行上的 s 是否真的作用于新单元格：
	// 没有它时 Excel 也会写 s（来自默认行样式），照搬会给整表加错格式。
	if attrBoolQ(d, "customFormat", false) {
		row.StyleID = st.styleID(attrUintQ(d, "s", 0))
	}
	carries := row.CustomHeight || row.Hidden || row.OutlineLevel > 0 || row.StyleID != 0

	nextCol := 0
	for {
		op, err := d.Next()
		if err != nil {
			return wrapQ(err)
		}
		switch op {
		case quickxml.OpEnd:
			if string(d.Name()) == "row" {
				if carries {
					if err := sh.Rows.SetRow(idx, row); err != nil {
						return err
					}
				}
				st.nextRow = idx + 1
				return nil
			}
		case quickxml.OpStart:
			if string(d.Name()) != "c" {
				// <spans> 之类只是提示，直接跳过。
				if err := skipElementQ(d); err != nil {
					return err
				}
				continue
			}
			c, consumed, err := st.readCell(d, idx, nextCol)
			if err != nil {
				return err
			}
			nextCol = consumed
			if c == nil {
				continue
			}
			carries = true
			// Excel 按列升序写出同行单元格：命中“下一格正好接在末尾”时直接
			// append，避开 model.Row.SetCell 对递增列逐格 make+copy 的 O(width²) 重分配。
			// 断列/乱序时退回 SetCell（它会自行按需扩容并回写坐标）。
			if c.Col == len(row.Cells) {
				c.Row = idx
				row.Cells = append(row.Cells, c)
			} else {
				row.SetCell(c.Col, c)
			}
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
func (st *sheetState) readCell(d *quickxml.Dec, row, nextCol int) (*model.Cell, int, error) {
	col := nextCol
	if ref := d.Attr("r"); ref != nil && !allSpace(ref) {
		r, c, ok := parseCellRefQ(ref)
		if !ok {
			st.opt.Notes.Addf("ignore cell with invalid reference %q", truncText(string(ref), 24))
			return nil, nextCol, skipElementQ(d)
		}
		col = c
		if r != row {
			// 行号与外层 <row r> 不符：以 r 属性为准，但记一条警告。
			st.opt.Notes.Addf("cell %s is inside row %d, cell reference wins", truncText(string(ref), 24), row+1)
		}
	}
	consumed := col + 1
	if col < 0 || col > model.MaxColIndex {
		st.opt.Notes.Addf("column %d out of range, cell skipped", col+1)
		return nil, nextCol, skipElementQ(d)
	}

	c := &model.Cell{Row: row, Col: col}
	c.StyleID = st.styleID(attrUintQ(d, "s", 0))
	// t 属性按首字节分派，避开 string 分配；仅在确实读到 <v>/<is> 时才写入 raw，
	// 以保持旧行为：一个带 t 但内容空的格仍回落到数字/空白口径。
	typ := cellTypeFromAttr(d.Attr("t"))

	var raw cellRaw
	for {
		op, err := d.Next()
		if err != nil {
			return nil, consumed, wrapQ(err)
		}
		switch op {
		case quickxml.OpEnd:
			if string(d.Name()) == "c" {
				st.applyCellValue(c, raw)
				if c.Kind == model.CellBlank && c.StyleID == 0 && c.Formula == nil {
					// 完全空的默认格式格：登记它只会让稀疏表膨胀。
					return nil, consumed, nil
				}
				return c, consumed, nil
			}
		case quickxml.OpStart:
			switch string(d.Name()) {
			case "v":
				if err := textUntilQ(d, &st.cellScr); err != nil {
					return nil, consumed, err
				}
				raw.value = string(st.cellScr)
				raw.typ = typ
			case "f":
				// f 属性必须在读文本前抽好：textUntilQ 会推过事件期。
				raw.fSharedID = attrIntQ(d, "si", -1)
				raw.fRef = attrStringQ(d, "ref", "")
				raw.fT = attrStringQ(d, "t", "")
				raw.fArray = attrBoolQ(d, "a", false)
				if err := textUntilQ(d, &st.cellScr); err != nil {
					return nil, consumed, err
				}
				raw.expr = string(st.cellScr)
				raw.hasFormula = true
			case "is":
				text, runs, rerr := readInlineStr(d)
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
				raw.typ = typ
			default:
				// <dm>/<vm>/<ph> 是富数据与注音索引，模型无处存放。
				if err := skipElementQ(d); err != nil {
					return nil, consumed, err
				}
			}
		}
	}
}

// cellRaw 是一个 <c> 内读到的原始片段，解释推迟到读到结束标签之后。
// 用一个结构体而不是八个位置参数：布尔与字符串混排时调用点几乎无法目检。
// 公式属性在 <f> OpStart 即刻抽成本地字段（事件切片不存活到下次 Next）。
type cellRaw struct {
	// typ 是 t 属性枚举，缺省 cellNumber（数字）。只在确实读到值时赋值。
	typ uint8

	value  string // <v> 文本
	inline string // <is> 拼接后的文本

	hasFormula bool
	expr       string
	fSharedID  int
	fRef       string
	fT         string
	fArray     bool
}

// applyCellValue 把 <v>/<is> 的文本按 t 属性解释为统一值，并挂上公式。
//
// 日期按 model 的约定存成 CellNumber 并保留原始序列号（见 §6.3）：
// Excel 存储层没有日期类型，把它读成 CellDate 会让跨格式往返丢信息。
func (st *sheetState) applyCellValue(c *model.Cell, raw cellRaw) {
	// 数值同时把文件里的原文留在 Value.Text：写回时可直接按原文输出，
	// 避开 float64 格式化带来的末位差异。
	switch raw.typ {
	case cellSharedStr:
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
	case cellStr:
		c.Value = model.StringVal(raw.value)
		c.Kind = model.CellString
	case cellInlineStr:
		c.Value = model.StringVal(raw.inline)
		c.Kind = model.CellString
	case cellBool:
		c.Value = model.BoolVal(onBool(raw.value))
		c.Kind = model.CellBoolean
	case cellError:
		text := strings.TrimSpace(raw.value)
		e, _ := model.ParseCellErr(text)
		// Text 保留文件原样写法，未知错误码因此不会变成空串。
		c.Value = model.CellValue{Kind: model.CellError, Err: e, Text: text}
		c.Kind = model.CellError
	case cellDate:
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
	default: // cellNumber 及未知类型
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
		c.Formula = st.readFormula(raw, c.Value)
	}
}

// readFormula 构造 Formula。
//
// 共享公式的从属格只记录 si，不推导表达式：按偏移量重写主公式里的每个引用
// 属于 internal/formula 的职责（§12 定为数月级），阶段 2 先保证缓存值与
// 主公式准确，并把这一点写进 Workbook.Warnings。
func (st *sheetState) readFormula(raw cellRaw, cached model.CellValue) *model.Formula {
	f := &model.Formula{
		SharedID: raw.fSharedID,
		Ref:      raw.fRef,
		Cached:   cached,
		HasCache: cached.Kind != model.CellBlank,
	}
	text := strings.TrimSpace(raw.expr)
	// _xlfn. 前缀原样保留：去掉它会让写回的文件在新版 Excel 里显示正常但
	// 语义改变，而 §6.4 的"剥离-回写"依赖 internal/formula 的函数表，尚未实现。
	f.Expression = strings.TrimPrefix(text, "=")

	switch strings.ToLower(raw.fT) {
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
		if raw.fArray {
			f.Kind = model.FormulaArray
		}
	}
	// 隐式交集运算符 @ 是新语法糖，不属模型概念但影响求值，
	// 因此连文本一起保留，不做剥离。
	return f
}

// readInlineStr 收集 <is> 内的全部文本，并回传富文本段数。
// 调用前刚读完 <is> 开始标签；富文本的拼接规则见 collectTextRunsQ。
func readInlineStr(d *quickxml.Dec) (string, int, error) {
	var b strings.Builder
	runs, err := collectTextRunsQ(d, &b, "is")
	if err != nil {
		return "", runs, err
	}
	return b.String(), runs, nil
}

// cellType 是 <c> 上 t 属性的枚举，避开每格一次 string 分配。
// 未知取值一律归 cellNumber，与旧实现的 default 分支口径一致。
const (
	cellNumber uint8 = iota
	cellSharedStr
	cellStr
	cellInlineStr
	cellBool
	cellError
	cellDate
)

// cellTypeFromAttr 按首字节分派 t 属性：单字节比 's'/'n'/'b'/'e'/'d'，
// 'str'/'inlineStr' 比长度再比内容。缺失（nil）按数字。
func cellTypeFromAttr(b []byte) uint8 {
	switch len(b) {
	case 0:
		return cellNumber
	case 1:
		switch b[0] {
		case 's':
			return cellSharedStr
		case 'b':
			return cellBool
		case 'e':
			return cellError
		case 'd':
			return cellDate
		default: // 'n' 及未知单字节
			return cellNumber
		}
	case 3:
		if b[0] == 's' && b[1] == 't' && b[2] == 'r' {
			return cellStr
		}
	case 9:
		if string(b) == "inlineStr" {
			return cellInlineStr
		}
	}
	return cellNumber
}

// allSpace 报告字节片段是否全为空白（含空片段）。
func allSpace(b []byte) bool {
	for _, c := range b {
		if !isSpaceByte(c) {
			return false
		}
	}
	return true
}

// parseCellRefQ 从字节直接解 "B123"/"$AB$12" 为 0-based 行、列，不走 model.ParseCellRef
// 的字符串分配。语义对齐 splitRef + checkPos：非法或越界返回 ok=false。
func parseCellRefQ(b []byte) (row, col int, ok bool) {
	i, j := 0, len(b)
	for i < j && isSpaceByte(b[i]) {
		i++
	}
	for j > i && isSpaceByte(b[j-1]) {
		j--
	}
	if i == j {
		return 0, 0, false
	}
	// 列：跳过 $ 后累加大写字母（大小写归一）。
	colAcc := 0
	letters := 0
	for i < j {
		c := b[i]
		if c == '$' {
			i++
			continue
		}
		if c >= 'a' && c <= 'z' {
			c -= 'a' - 'A'
		}
		if c < 'A' || c > 'Z' {
			break
		}
		colAcc = colAcc*26 + int(c-'A') + 1
		if colAcc > model.MaxColIndex+1 {
			return 0, 0, false
		}
		letters++
		i++
	}
	if letters == 0 || i == j {
		return 0, 0, false
	}
	// 行：可带前导 $，其余必须为数字。
	rawRow := b[i:j]
	if rawRow[0] == '$' {
		rawRow = rawRow[1:]
	}
	n, valid := parseIntBytes(rawRow)
	if !valid || n < 1 || n > model.MaxRowIndex+1 {
		return 0, 0, false
	}
	return n - 1, colAcc - 1, true
}

// readSheetProtection 读取 <sheetProtection>。
//
// 属性值 1 的含义是"该操作被禁止"，与 Excel 界面里那列勾选项相反，
// 这是文件格式的历史约定。这里按文件语义原样存放，界面文案由上层处理。
//
// 回落值必须照抄 schema 的 default：formatCells 一类八项的默认是 true，
// 即"没写就是禁止"。按 false 回落会让只写 sheet="1" 的简写文件读成
// 全部放行，再写回时就是一句显式的 0 —— 用户的表保护被解掉了且不报错。
func (st *sheetState) readSheetProtection(start attrMap) *model.SheetProtection {
	// sheet 的 schema 默认值是 false，但元素在场就说明作者有意保护这张表，
	// 按 false 回落会让不带 sheet 属性的写法整体读成未保护，与直觉相反。
	if !start.boolean("sheet", true) {
		return nil
	}
	pw, hasPw := start["password"]
	p := &model.SheetProtection{
		Scenario:         start.boolean("scenarios", false),
		Object:           start.boolean("objects", false),
		FormatCells:      start.boolean("formatCells", true),
		FormatColumns:    start.boolean("formatColumns", true),
		FormatRows:       start.boolean("formatRows", true),
		InsertColumns:    start.boolean("insertColumns", true),
		InsertRows:       start.boolean("insertRows", true),
		DeleteColumns:    start.boolean("deleteColumns", true),
		DeleteRows:       start.boolean("deleteRows", true),
		SelectLocked:     start.boolean("selectLockedCells", false),
		SelectUnlocked:   start.boolean("selectUnlockedCells", false),
		Sort:             start.boolean("sort", false),
		AutoFilter:       start.boolean("autoFilter", false),
		PivotTables:      start.boolean("pivotTables", false),
		InsertHyperlinks: start.boolean("insertHyperlinks", true),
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
	// 白名单口径与旧实现逐字一致；keysOf 排序后遍历，保证报告可重现。
	for _, name := range keysOf(start) {
		switch name {
		case "sheet", "password", "scenarios", "objects",
			"formatCells", "formatColumns", "formatRows",
			"insertColumns", "insertRows", "insertHyperlinks",
			"deleteColumns", "deleteRows",
			"selectLockedCells", "selectUnlockedCells", "sort", "autoFilter", "pivotTables":
		default:
			st.markRaw("sheetProtection @" + name)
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
