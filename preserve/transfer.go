package preserve

import (
	"sort"
	"strconv"
	"strings"

	"github.com/ZY2012303834/excel/model"
)

// 本文件是写侧的分流层：把"这个部件该按原字节回写，还是拿模型重建"
// 从散落在各格式包里的 if 提成一张可单测的表（docs/architecture.md §13）。
//
// 读取侧的 Report 记录的是"我们读懂了什么"，这里记录的是"我们打算怎么写回去"。
// 两者必须分开：读懂了不代表写得回（styles.xml 就是典型），
// 没读懂也不代表要丢（theme 从来不需要懂，原样带回即可）。

// Action 是写侧对一个部件的处置。
type Action uint8

const (
	// ActionOmit 不产出该部件。凡是从原包里消失的用户内容，都必须带上 Lost 说明。
	ActionOmit Action = iota
	// ActionCopy 按原字节回写，一个字节都不改。
	ActionCopy
	// ActionRebuild 由统一模型重新序列化。
	ActionRebuild
)

var actionNames = [...]string{"omit", "copy", "rebuild"}

// String 返回处置名。
func (a Action) String() string {
	if int(a) < len(actionNames) {
		return actionNames[a]
	}
	return "omit"
}

// Coverage 表达统一模型对某类部件的覆盖程度。
//
// 它与读侧的 MappedWhen 是两件事：读进模型不等于写得回去。
// 例如 cellStyles / tableStyles 能被读出来识别为"样式表的一部分"，
// 但模型里没有对应字段，重建时必然消失。
type Coverage uint8

const (
	// CovDerived 是结构性派生部件（内容类型表、关系表）：
	// 不参与拷贝/重建分流，永远由写侧生成，但必须与被拷贝、被重建的部件同步。
	CovDerived Coverage = iota
	// CovFull 模型完全覆盖，重建无损。
	CovFull
	// CovPartial 模型只覆盖一部分：未修改时必须拷原字节，
	// 一旦被改动只能重建，并把丢掉的内容记进报告。
	CovPartial
	// CovNone 模型里没有对应概念：只能拷贝，拿不到字节就是真丢了。
	CovNone
)

var coverageNames = [...]string{"derived", "full", "partial", "none"}

// String 返回覆盖度名。
func (c Coverage) String() string {
	if int(c) < len(coverageNames) {
		return coverageNames[c]
	}
	return "derived"
}

// CoverageOf 返回某类部件的模型覆盖度。
//
// 这张表是写侧的地基，取值要按"重建后 Excel 打开会不会少东西"判，
// 而不是按"我们解析了多少个元素"判。
func CoverageOf(c Category) Coverage {
	switch c {
	case CatContentTypes, CatRootRels, CatPartRels:
		return CovDerived
	case CatSharedStrings, CatComments, CatDocCore:
		// sst：模型存的是解析后的文本，纯文本条目重建等价；
		// 富文本靠读侧的 Partial 标记单独拦（见 Part.Partial）。
		// 批注与核心属性同理，字段齐备。
		return CovFull
	case CatWorkbook, CatWorksheet, CatStyles, CatDocApp:
		// workbook：bookViews、calcId、definedName 的 function/xlm 作用域。
		// worksheet：extLst、图形与控件、透视表/表格引用、本层不认识的新元素。
		//           （打印与视图设置已进模型，见 model.Page 与 model.View。）
		// styles：cellStyleXfs、cellStyles、tableStyles、colors、extLst。
		// app.xml：HeadingPairs 与 TitlesOfParts 这类派生项。
		return CovPartial
	default:
		// theme、drawings、charts、media、vba、pivot、customXml、
		// tables、metadata、richData、signatures、dialog/chartsheet 等：
		// 统一模型压根没有这些概念。
		return CovNone
	}
}

// neverCarry 是无论如何都不写出的部件类别。
//
// 计算链是公式依赖关系的缓存：改了任何单元格值它就可能过期，
// 而过期的 calcChain 会让 Excel 报"文件已损坏"而不是安静重算。
// 删掉它才是正确做法，Excel 打开时会自行重建。
var neverCarry = map[Category]bool{
	CatCalcChain: true,
}

// invalidatedByEdit 是"只要有任何内容被重写就失效"的部件类别。
//
// 数字签名覆盖的是被签名部件的摘要，包内任一字节变化都会让它对不上。
// 保留它等于交付一个打开就报"签名无效"的文件，不如去掉并如实报告。
var invalidatedByEdit = map[Category]bool{
	CatSignatures: true,
}

// Part 是分流的一个输入单元：某个部件在写侧所知的状态。
//
// 刻意不让分流层自己去摸模型：脏度、字节可得性、部分映射结论分别
// 握在 model、原包、读取报告三处，由格式包汇总后交进来，
// 这一层才是纯函数、才能单测。
type Part struct {
	// Name 是部件名（正斜杠、无前导斜杠）。
	Name string
	// Category 来自 Classify，未命中清单时为 CatUnknown。
	Category Category
	// Partial 来自读取报告：该部件只部分地进了模型。
	Partial bool
	// Dirty 表示该部件对应的模型内容自打开以来被改过。
	Dirty bool
	// HasBytes 表示写侧拿得到原字节（RawParts 或原包）。
	HasBytes bool
	// Reason 是读取报告给出的部分映射说明，用于回填丢失清单。
	Reason string
}

// Outcome 是对一个部件的分流结论。
//
// 不叫 Entry：那个名字已被读取报告占用（Report.Entry 记的是"读懂了什么"，
// 这里记的是"打算怎么写回去"），同包内两个同名类型只会让两边都读不准。
type Outcome struct {
	Name     string
	Category Category
	Coverage Coverage
	Action   Action
	// Reason 说明为什么这么判，直接进转换报告。
	Reason string
	// Lost 列出该处置会丢掉的内容。非空时绝不静默（§20 第 5 条）。
	Lost []string
	// Coupled 记录因耦合规则被连带改判的部件名。
	Coupled []string
}

// Transfer 是一次写出的分流计划。
//
// 与 Report 一样挂到 model.Workbook.Extensions 上传递：
// Driver.Write 的签名只有 error，计划与丢失清单没有别的出口。
type Transfer struct {
	outcomes []Outcome
	index    map[string]int
	// extra 装"不属于某个具体部件"的损失：重建引擎自己的口径
	// （批注气泡与拷回的 VML 对不上号、簿级视图设置被丢弃一类）。
	// 这些没有部件名可挂，但仍受 §20 第 5 条约束，不得静默。
	extra []string
}

// Plan 结合"清单覆盖度 + 读取报告 + 脏度 + 保留策略"给出整个包的分流计划。
//
// 判定顺序是有讲究的，两条原则：
//
//  1. 用户的改动永远优先于保真。一个脏了的部件即使重建会丢东西，
//     也只能重建 —— 按原字节回写等于把用户的编辑吞掉，
//     那比丢一个 colorScale 严重一个量级。丢什么必须记进 Lost。
//  2. 拿不准就重建。只有"重建必丢"（CovPartial / CovNone）或
//     用户显式选了 PreserveRaw 时才走拷贝，
//     这样漏标脏度的后果是少留一份原字节，而不是丢掉一次编辑。
func Plan(policy Policy, parts []Part) *Transfer {
	t := &Transfer{index: make(map[string]int, len(parts))}
	anyRebuild := false

	for _, p := range parts {
		e := Outcome{Name: normalize(p.Name), Category: p.Category, Coverage: CoverageOf(p.Category)}
		if p.Category == CatUnknown {
			// 清单没覆盖的一律按 CovNone 处理：宁可保守拷贝。
			e.Coverage = CovNone
		}
		switch {
		case neverCarry[p.Category]:
			e.Action = ActionOmit
			e.Reason = p.Category.String() + " is a rebuildable cache; Excel regenerates it on open"
		case !p.HasBytes:
			// 没有原字节可选：模型接得住就重建，接不住就是真丢了。
			if e.Coverage == CovNone {
				e.Action = ActionOmit
				e.Lost = append(e.Lost, p.Category.String()+" has no model representation and no source bytes")
				e.Reason = "no source bytes available"
			} else {
				e.Action = ActionRebuild
				e.Reason = "written from the model: no source bytes to copy"
			}
		case e.Coverage == CovDerived:
			// 结构部件必须重新生成：它要对齐被拷贝与被重建的部件集合，
			// 照抄原文件会让 [Content_Types].xml 指向已经不存在的部件。
			e.Action = ActionRebuild
			e.Reason = "regenerated to stay consistent with the parts actually written"
		case e.Coverage == CovNone:
			e.Action = ActionCopy
			if policy == Skip {
				e.Action = ActionOmit
				e.Lost = append(e.Lost, p.Category.String()+" dropped under PreserveSkip")
				e.Reason = "model has no representation for it; dropped under PreserveSkip"
			} else {
				e.Reason = "model has no representation for it; copied verbatim"
			}
		case e.Coverage == CovPartial, p.Partial:
			// 清单说是 full，但读取报告标了 Partial（例如富文本 sst）：
			// 按更严的那条走，否则"读进去了"会被当成"读全了"。
			e.Action = ActionCopy
			e.Reason = "model covers it only partially; copied verbatim while unmodified"
			if p.Dirty {
				e.Action = ActionRebuild
				e.Reason = "modified since read; rebuilt, so unmodelled content is lost"
				e.Lost = append(e.Lost, partialLoss(p))
			}
		default: // CovFull 且未标 Partial
			if policy == Raw && !p.Dirty {
				e.Action = ActionCopy
				e.Reason = "unmodified under PreserveRaw; copied verbatim"
			} else {
				e.Action = ActionRebuild
				e.Reason = "written from the model"
			}
		}
		if e.Action == ActionRebuild && e.Category != CatContentTypes && !isRelationshipPart(e.Name) {
			anyRebuild = true
		}
		t.add(e)
	}

	// 二次收敛：签名与已经变动的内容对不上号，留着只会让 Excel 报"签名无效"。
	if anyRebuild {
		for i := range t.outcomes {
			e := &t.outcomes[i]
			if !invalidatedByEdit[e.Category] || e.Action != ActionCopy {
				continue
			}
			e.Action = ActionOmit
			e.Coupled = append(e.Coupled, "any rebuilt part invalidates this signature")
			e.Lost = append(e.Lost, "digital signature (some parts were rewritten, so the digest no longer matches)")
			e.Reason = "invalidated by rewritten parts; not emitted"
		}
	}
	return t
}

// partialLoss 把读取报告的措辞转成一条"丢了什么"。
//
// 报告原文形如 "workbookProtection @workbookAlgorithmName is not mapped
// to the model"，取前半句即可，剩下的属于展示层。
func partialLoss(p Part) string {
	why := p.Reason
	if i := strings.Index(why, " is not mapped to the model"); i >= 0 {
		why = why[:i]
	}
	if why == "" {
		why = "content the model cannot express"
	}
	return "rebuilt after modification: " + why + " was lost"
}

func (t *Transfer) add(e Outcome) {
	if t.index == nil {
		t.index = make(map[string]int)
	}
	if i, ok := t.index[e.Name]; ok {
		t.outcomes[i] = e
		return
	}
	t.index[e.Name] = len(t.outcomes)
	t.outcomes = append(t.outcomes, e)
}

// Outcomes 返回记录顺序的分流条目。调用方不得修改返回的切片元素。
func (t *Transfer) Outcomes() []Outcome {
	if t == nil {
		return nil
	}
	return t.outcomes
}

// Get 按名查条目。
func (t *Transfer) Get(name string) (Outcome, bool) {
	if t == nil {
		return Outcome{}, false
	}
	i, ok := t.index[normalize(name)]
	if !ok {
		return Outcome{}, false
	}
	return t.outcomes[i], true
}

// Action 返回某部件的处置，未知部件按 ActionOmit。
func (t *Transfer) Action(name string) Action {
	e, ok := t.Get(name)
	if !ok {
		return ActionOmit
	}
	return e.Action
}

// Names 返回指定处置的部件名，按名排序以便逐次比对。
func (t *Transfer) Names(a Action) []string {
	if t == nil {
		return nil
	}
	var out []string
	for _, e := range t.outcomes {
		if e.Action == a {
			out = append(out, e.Name)
		}
	}
	sort.Strings(out)
	return out
}

// Copied 返回按原字节回写的部件名。
func (t *Transfer) Copied() []string { return t.Names(ActionCopy) }

// Rebuilt 返回由模型重建的部件名。
func (t *Transfer) Rebuilt() []string { return t.Names(ActionRebuild) }

// Omitted 返回不会出现在产出包里的部件名。
func (t *Transfer) Omitted() []string { return t.Names(ActionOmit) }

// NoteLoss 追加整体性的损失说明，供格式包把引擎自己的口径并进同一份计划。
// 空串与重复项会被忽略，因为同一条说明在一张表上可能触发很多次。
func (t *Transfer) NoteLoss(msgs ...string) {
	if t == nil {
		return
	}
	for _, msg := range msgs {
		if msg == "" {
			continue
		}
		seen := false
		for _, exist := range t.extra {
			if exist == msg {
				seen = true
				break
			}
		}
		if !seen {
			t.extra = append(t.extra, msg)
		}
	}
}

// LostContent 汇总全部丢失内容，一条不落。
//
// 这是 §20 第 5 条（绝不静默丢失）在写侧的落点：只要这里非空，
// 调用方就有义务把它转述给用户，ConvertReport 也据此填 LostFeatures。
func (t *Transfer) LostContent() []string {
	if t == nil {
		return nil
	}
	var out []string
	for _, e := range t.outcomes {
		out = append(out, e.Lost...)
	}
	return append(out, t.extra...)
}

// Summary 给人读的一行概览。
func (t *Transfer) Summary() string {
	var copied, rebuilt, omitted int
	if t != nil {
		for _, e := range t.outcomes {
			switch e.Action {
			case ActionCopy:
				copied++
			case ActionRebuild:
				rebuilt++
			case ActionOmit:
				omitted++
			}
		}
	}
	return "copied=" + strconv.Itoa(copied) + " rebuilt=" + strconv.Itoa(rebuilt) + " omitted=" + strconv.Itoa(omitted)
}

// transferKey 是计划挂在 model.Workbook.Extensions 上时用的键，与 reportKey 同路数。
const transferKey = "excel/preserve-transfer"

// AttachTo 把分流计划挂到工作簿上，供转换链路与调用方取用。
//
// Driver.Write 的签名只有 error，计划与丢失清单没有别的出口（§16）。
func (t *Transfer) AttachTo(wb *model.Workbook) {
	if t == nil || wb == nil {
		return
	}
	if wb.Extensions == nil {
		wb.Extensions = make(map[string]any)
	}
	wb.Extensions[transferKey] = t
}

// TransferOf 取出写出阶段的分流计划。尚未写出时返回 nil。
func TransferOf(wb *model.Workbook) *Transfer {
	if wb == nil || wb.Extensions == nil {
		return nil
	}
	t, _ := wb.Extensions[transferKey].(*Transfer)
	return t
}
