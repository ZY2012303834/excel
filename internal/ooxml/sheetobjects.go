package ooxml

import (
	"strings"

	"github.com/ZY2012303834/excel/internal/opc"
	"github.com/ZY2012303834/excel/internal/quickxml"
	"github.com/ZY2012303834/excel/model"
)

// 本文件解析 worksheet 里挂在表级而非格级的对象：
// 合并、超链接、数据验证、条件格式、自动筛选。
// 与 page.go 同理，全部在 quickxml 热栈上。

// readMergeCells 读取 <mergeCells><mergeCell ref="A1:B2"/></mergeCells>。
func (st *sheetState) readMergeCells(d *quickxml.Dec, sh *model.Sheet) error {
	return eachChildAttrsQ(d, "mergeCells", func(name string, child attrMap) {
		if name != "mergeCell" {
			return
		}
		ref := child.str("ref", "")
		r, ok := parseRangeLoose(ref)
		if !ok {
			st.opt.Notes.Addf("ignore malformed mergeCell ref %q", truncText(ref, 32))
			return
		}
		if r.IsSingle() {
			// 单格"合并"没有意义，多半是产出器写坏，忽略即可。
			return
		}
		if err := sh.AddMerged(r); err != nil {
			st.opt.Notes.Add("ignore merge range: " + err.Error())
		}
	})
}

// readHyperlinks 读取 <hyperlinks>。
//
// 目标有三种来源：r:id 指向关系表（外部 URL 或包内部件）、
// location 给出簿内跳转、两者皆无则只是一段死文本。
func (st *sheetState) readHyperlinks(d *quickxml.Dec, sh *model.Sheet) error {
	return eachChildAttrsQ(d, "hyperlinks", func(name string, child attrMap) {
		if name != "hyperlink" {
			return
		}
		ref := child.str("ref", "")
		if strings.TrimSpace(ref) == "" {
			st.opt.Notes.Add("ignore hyperlink without ref")
			return
		}
		h := &model.Hyperlink{
			Range:    ref,
			Tooltip:  child.str("tooltip", ""),
			Location: child.str("location", ""),
		}
		id, hasID := child["id"]
		switch {
		case hasID:
			rel, ok := st.opt.Rels[id]
			if !ok {
				st.opt.Notes.Addf("hyperlink %s points to unknown relationship %q", ref, id)
				st.needsRaw = true
				break
			}
			if rel.IsExternal() {
				h.Target = rel.Target
				h.Kind = linkKind(rel.Target)
				break
			}
			// 内部关系指向的是包内部件（如 sheet2.xml），对用户无意义；
			// 真正的簿内目标在 location 上。
			h.Kind = model.LinkInternal
			h.Target = h.Location
		case h.Location != "":
			h.Kind = model.LinkInternal
			h.Target = h.Location
		default:
			st.opt.Notes.Addf("hyperlink %s has neither r:id nor location", ref)
			return
		}

		sh.Hyperlinks = append(sh.Hyperlinks, h)
		st.attachHyperlink(sh, h, ref)
	})
}

// attachHyperlink 把超链接挂到锚点单元格上。
// ref 是区域时取左上角；该格不存在时只保留表级记录，
// 不为一个链接凭空造出空单元格（它会改变数据维度）。
func (st *sheetState) attachHyperlink(sh *model.Sheet, h *model.Hyperlink, ref string) {
	first, _, _ := strings.Cut(ref, ":")
	pos, err := model.ParseCellRef(first)
	if err != nil {
		st.opt.Notes.Addf("hyperlink ref %q is not a cell reference", truncText(ref, 24))
		return
	}
	if c := sh.Cell(pos.Row, pos.Col); c != nil {
		c.Hyperlink = h
		return
	}
	st.opt.Notes.Addf("hyperlink %s has no cell at its anchor, kept at sheet level", truncText(ref, 24))
}

// linkKind 依据目标写法推断超链接类别。
func linkKind(target string) uint8 {
	switch {
	case strings.HasPrefix(strings.ToLower(target), "mailto:"):
		return model.LinkEmail
	case strings.Contains(target, "://"):
		return model.LinkExternal
	default:
		// 其余写法（相对路径、UNC 路径、空值）按文件链接处理。
		return model.LinkFile
	}
}

// 数据验证类型与运算符的文本映射。
var validationTypes = map[string]uint8{
	"none":       model.ValidationNone,
	"whole":      model.ValidationWhole,
	"decimal":    model.ValidationDecimal,
	"list":       model.ValidationList,
	"date":       model.ValidationDate,
	"time":       model.ValidationTime,
	"textLength": model.ValidationTextLength,
	"custom":     model.ValidationCustom,
}

var validationOps = map[string]uint8{
	"between":            model.OpBetween,
	"notBetween":         model.OpNotBetween,
	"equal":              model.OpEqual,
	"notEqual":           model.OpNotEqual,
	"greaterThan":        model.OpGreater,
	"lessThan":           model.OpLess,
	"greaterThanOrEqual": model.OpGreaterEqual,
	"lessThanOrEqual":    model.OpLessEqual,
}

var errorStyles = map[string]uint8{
	"stop":        0,
	"warning":     1,
	"information": 2,
}

// readDataValidations 读取 <dataValidations> 容器。
func (st *sheetState) readDataValidations(d *quickxml.Dec, sh *model.Sheet) error {
	return forEachChildQ(d, "dataValidations", func() error {
		if string(d.Name()) != "dataValidation" {
			return skipElementQ(d)
		}
		v, err := st.readDataValidation(d)
		if err != nil {
			return err
		}
		sh.Validations = append(sh.Validations, v)
		return nil
	})
}

func (st *sheetState) readDataValidation(d *quickxml.Dec) (*model.DataValidation, error) {
	start := attrMapOf(d)
	v := &model.DataValidation{
		Type:       validationTypes[start.str("type", "none")],
		Operator:   validationOps[start.str("operator", "between")],
		AllowBlank: start.boolean("allowBlank", false),
		ShowInput:  start.boolean("showInputMessage", false),
		// OOXML 把输入提示叫 prompt/promptTitle，模型侧沿用 Excel 界面的叫法。
		InputTitle:   start.str("promptTitle", ""),
		InputMessage: start.str("prompt", ""),
		ShowError:    start.boolean("showErrorMessage", false),
		ErrorTitle:   start.str("errorTitle", ""),
		ErrorMessage: start.str("error", ""),
		ErrorStyle:   errorStyles[start.str("errorStyle", "stop")],
	}
	if _, ok := validationTypes[start.str("type", "none")]; !ok {
		st.markRaw("unknown data validation type " + truncText(start.str("type", ""), 24))
	}

	// sqref 可以是空格分隔的多个区域，也允许整列写法。
	sqref := start.str("sqref", "")
	refs, bad := parseSQRef(sqref)
	v.Sqref = refs
	if bad > 0 {
		// 跨表引用或写坏的片段：模型里这条规则不完整。
		st.markRaw("data validation reference outside this sheet")
	}
	if len(refs) == 0 && !strings.Contains(sqref, "!") {
		st.opt.Notes.Add("data validation without an applicable range")
	}

	var scratch []byte
	for {
		op, err := d.Next()
		if err != nil {
			return v, wrapQ(err)
		}
		switch op {
		case quickxml.OpEnd:
			if string(d.Name()) == "dataValidation" {
				return v, nil
			}
		case quickxml.OpStart:
			switch string(d.Name()) {
			case "formula1", "formula2":
				isF1 := string(d.Name()) == "formula1"
				if err := textUntilQ(d, &scratch); err != nil {
					return v, err
				}
				if isF1 {
					v.Formula1 = string(scratch)
				} else {
					v.Formula2 = string(scratch)
				}
			case "extLst":
				// x14 的扩展验证（如自定义序列）本层不解。
				st.markRaw("extended data validation")
				if err := skipElementQ(d); err != nil {
					return v, err
				}
			default:
				if err := skipElementQ(d); err != nil {
					return v, err
				}
			}
		}
	}
}

// 条件格式类型映射。未列入的类型（aboveAverage、containsText 等）
// 需要额外属性才能表达，统一按"未映射"处理并要求保留原始部件。
var condTypes = map[string]uint8{
	"cellIs":          model.CondCellIs,
	"expression":      model.CondExpression,
	"colorScale":      model.CondColorScale,
	"dataBar":         model.CondDataBar,
	"iconSet":         model.CondIconSet,
	"top10":           model.CondTop10,
	"uniqueValues":    model.CondUniqueValues,
	"duplicateValues": model.CondDuplicateValues,
	"containsText":    model.CondContainsText,
	"timePeriod":      model.CondTimePeriod,
	"blank":           model.CondBlank,
	"notBlank":        model.CondNotBlank,
	"isError":         model.CondError,
	"isNoError":       model.CondNotError,
}

// fullyMappable 报告该类型的规则是否只靠 Type/Operator/Formula/StyleID 就能表达。
var fullyMappable = map[uint8]bool{
	model.CondCellIs:          true,
	model.CondExpression:      true,
	model.CondUniqueValues:    true,
	model.CondDuplicateValues: true,
	model.CondBlank:           true,
	model.CondNotBlank:        true,
	model.CondError:           true,
	model.CondNotError:        true,
}

// readConditionalFormatting 读取一个 <conditionalFormatting> 块。
//
// 该元素在 worksheet 里可以出现多次，不像其他对象那样有统一容器，
// 因此由主循环直接派发进来。
func (st *sheetState) readConditionalFormatting(d *quickxml.Dec, sh *model.Sheet) error {
	refs, bad := parseSQRef(attrMapOf(d).str("sqref", ""))
	if bad > 0 {
		st.markRaw("conditional formatting reference outside this sheet")
	}
	rules, err := st.readCfRules(d, refs)
	if err != nil {
		return err
	}
	sh.ConditionalFormats = append(sh.ConditionalFormats, rules...)
	return nil
}

func (st *sheetState) readCfRules(d *quickxml.Dec, refs []string) ([]*model.ConditionalFormat, error) {
	var out []*model.ConditionalFormat
	for {
		op, err := d.Next()
		if err != nil {
			return out, wrapQ(err)
		}
		switch op {
		case quickxml.OpEnd:
			if string(d.Name()) == "conditionalFormatting" {
				return out, nil
			}
		case quickxml.OpStart:
			name := string(d.Name())
			if name != "cfRule" {
				// 直接挂在块下的 colorScale/dataBar/iconSet 需要专用结构，
				// 模型只记下它们存在过。
				st.markRaw("conditional formatting variant <" + name + ">")
				out = append(out, &model.ConditionalFormat{
					Type:  condTypes[name],
					Sqref: refs,
				})
				if err := skipElementQ(d); err != nil {
					return out, err
				}
				continue
			}
			cf, err := st.readCfRule(d, refs)
			if err != nil {
				return out, err
			}
			out = append(out, cf)
		}
	}
}

func (st *sheetState) readCfRule(d *quickxml.Dec, refs []string) (*model.ConditionalFormat, error) {
	start := attrMapOf(d)
	typ := start.str("type", "")
	cf := &model.ConditionalFormat{
		Type:     condTypes[typ],
		Operator: validationOps[start.str("operator", "")],
		Priority: start.integer("priority", 0),
		Sqref:    refs,
	}
	if id, ok := start["dxfId"]; ok {
		if n, valid := parseInt(id); valid && n >= 0 {
			sid, found := st.styles().DxfID(uint32(n))
			if !found {
				st.opt.Notes.Addf("conditional formatting refers to undefined dxfId %d", n)
			}
			cf.StyleID = sid
		}
	}
	if _, known := condTypes[typ]; !known {
		st.opt.Notes.Addf("unknown conditional formatting type %q", truncText(typ, 24))
		st.markRaw("unknown conditional formatting type")
	} else if !fullyMappable[cf.Type] {
		st.markRaw("conditional formatting type " + typ)
	}

	var scratch []byte
	for {
		op, err := d.Next()
		if err != nil {
			return cf, wrapQ(err)
		}
		switch op {
		case quickxml.OpEnd:
			if string(d.Name()) == "cfRule" {
				return cf, nil
			}
		case quickxml.OpStart:
			switch string(d.Name()) {
			case "formula":
				if err := textUntilQ(d, &scratch); err != nil {
					return cf, err
				}
				cf.Formula = append(cf.Formula, strings.TrimSpace(string(scratch)))
			case "extLst":
				st.markRaw("extended conditional formatting rule")
				if err := skipElementQ(d); err != nil {
					return cf, err
				}
			default:
				// 规则内的 color/icon 子结构由上面的 markRaw 覆盖。
				if err := skipElementQ(d); err != nil {
					return cf, err
				}
			}
		}
	}
}

// readAutoFilter 读取 <autoFilter>。
//
// model.AutoFilter.Ref 保存原样文本：筛选范围可以带表名，
// 展开成 Range 反而丢掉那部分信息。
func (st *sheetState) readAutoFilter(d *quickxml.Dec, sh *model.Sheet) error {
	start := attrMapOf(d)
	af := &model.AutoFilter{Ref: start.str("ref", "")}
	if v, ok := start["ref"]; ok && strings.Contains(v, "!") {
		st.opt.Notes.Addf("auto filter ref %q spans sheets, kept as text", truncText(v, 32))
	}
	err := forEachChildQ(d, "autoFilter", func() error {
		name := string(d.Name())
		switch name {
		case "filterColumn":
			col, err := st.readFilterColumn(d)
			if err != nil {
				return err
			}
			af.Columns = append(af.Columns, col)
			return nil
		case "sortState":
			// 排序状态是一次性操作的结果，模型无处存放，保留原始部件。
			st.markRaw("auto filter sort state")
		}
		return skipElementQ(d)
	})
	if err != nil {
		return err
	}
	sh.AutoFilter = af
	return nil
}

func (st *sheetState) readFilterColumn(d *quickxml.Dec) (model.FilterColumn, error) {
	col := model.FilterColumn{ColID: attrIntQ(d, "colId", 0)}
	err := forEachChildQ(d, "filterColumn", func() error {
		name := string(d.Name())
		switch name {
		case "filters":
			child := attrMapOf(d)
			col.VisibleDrops = child.boolean("blank", false)
			return eachChildAttrsQ(d, "filters", func(fName string, f attrMap) {
				if fName == "filter" {
					col.Filters = append(col.Filters, f.str("val", ""))
				}
			})
		case "customFilters":
			return eachChildAttrsQ(d, "customFilters", func(fName string, f attrMap) {
				if fName == "customFilter" {
					col.CustomFilters = append(col.CustomFilters, f.str("val", ""))
				}
			})
		case "dynamicFilter":
			col.DynamicFilter = attrMapOf(d).str("type", "")
		case "top10", "colorFilter", "iconFilter", "extLst":
			st.markRaw("filter variant <" + name + ">")
		}
		return skipElementQ(d)
	})
	return col, err
}

// relationshipTargets 汇总一个部件的关系表，供 SheetOptions.Rels 使用。
// 缺失 ID 的关系忽略：没有 ID 就无法被 r:id 引用。
func relationshipTargets(rs *opc.Relationships) map[string]opc.Relationship {
	if rs == nil {
		return nil
	}
	out := make(map[string]opc.Relationship, rs.Len())
	for _, r := range rs.Items {
		if r.ID != "" {
			out[r.ID] = r
		}
	}
	return out
}
