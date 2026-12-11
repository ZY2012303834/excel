package ooxml

import (
	"io"
	"path"
	"strconv"
	"strings"

	excelerr "github.com/ZY2012303834/excel/errors"
	"github.com/ZY2012303834/excel/internal/opc"
	"github.com/ZY2012303834/excel/model"
	"github.com/ZY2012303834/excel/preserve"
)

// 本文件是写出的编排层：把 preserve.Plan 的分流结论落成真正合法的 OPC 包。
//
// 分流只有一条判据，就是 preserve.Plan 那张表。这里做的是它管不到的三件事：
//
//  1. 部件名。未修改的部件必须沿用原名，否则按字节拷回来的其它部件里
//     那些写死的引用会集体失联；新建的部件才另取名。
//  2. 关系表与内容类型表。它们永远是重生成的，且必须与"这次真正写出去的
//     部件集合"对齐 —— 悬空的 Override 和指着没了的部件的 r:id，
//     在 Excel 里都是一句"文件已损坏，需要修复"。
//  3. 产出顺序。共享字符串要预填、表要先于 sst 与 styles，
//     这是重建引擎的副作用决定的（见 SheetXML 的说明）。
//
// 写出不改脏度基线：原包永远只是"打开时那一份"。把脏度清零会让第二次保存
// 拿第一次的编辑结果去和旧字节比，判定"没改过"于是按旧字节带回 —— 编辑被吞掉。

// Write 把统一模型写成一个 OOXML 包。
//
// 从文件打开的工作簿走"拷贝优先"：模型没动过的部件按原字节回写，
// 动过的才由 Encoder 重建，重建丢掉的内容进 preserve.Transfer。
// 纯新建的工作簿没有原字节可拷，全部部件由模型产出。
func Write(dst io.Writer, wb *model.Workbook, opt *model.WriteOptions) error {
	if dst == nil {
		return excelerr.New(excelerr.CodeWriteFailed, "no destination for the package").WithOp("write")
	}
	if wb == nil {
		return excelerr.New(excelerr.CodeWriteFailed, "no workbook to write").WithOp("write")
	}
	if opt == nil {
		opt = model.NewWriteOptions()
	}
	o := newPackWriter(wb, opt)
	return o.run(dst)
}

// sheetWrite 是一张表在本次写出里的全部落点信息。
type sheetWrite struct {
	sheet  *model.Sheet
	origin SheetOrigin
	// hasOrigin 表示这张表配到了源部件。配上才谈得上按原字节带回。
	hasOrigin bool
	// rebuild 表示要用 Encoder 重建它，而不是拷原字节。
	rebuild bool
	// rels 是它原来那份关系表，用于找回批注载体与不可重建的引用。
	rels *opc.Relationships
	// comments 与 vml 是原包里的批注部件名，空表示没有。
	comments string
	vml      string

	// 重建阶段的结果
	reqs   []RelRequest
	relIDs map[string]string
	body   []byte
	cmt    []byte
	cmtTo  string
}

// packWriter 编排一次写出。非并发安全。
type packWriter struct {
	wb  *model.Workbook
	opt *model.WriteOptions
	src model.VerbatimSource
	rep *preserve.Report
	e   *Encoder
	zw  *opc.Writer

	main     string
	xlDir    string
	sheets   []*sheetWrite
	names    []string
	has      map[string]bool
	used     map[string]bool
	relsPart map[string]*opc.Relationships

	plan *preserve.Transfer

	// owned 是这次写出由模型负责产出的部件名，按原字节带回的循环要跳过它们。
	owned map[string]bool
	// newParts 是本次新建、原包里没有的部件名：分流计划只管源部件，
	// 这些没有"拷不拷"的问题，一律由模型产出。
	newParts map[string]bool
	// generated 记的是关系表已由模型重新生成的部件，播种时要跳过。
	generated map[string]bool
	// removed 是表已不在模型里的源部件名：删表或改名失配后留下，不写出。
	removed map[string]bool
	// relSources 是需要剪枝的关系源，含包级关系的空串。
	relSources []string
	// sstOut 等是本次决定要产出的辅助部件名，空表示这次没有。
	sstOut     string
	stylesOut  string
	coreOut    string
	appOut     string
	sstName    string
	stylesName string
	themeName  string
	coreName   string
	appName    string
	anyRebuild bool
	lost       []string
}

func newPackWriter(wb *model.Workbook, opt *model.WriteOptions) *packWriter {
	o := &packWriter{
		wb:        wb,
		opt:       opt,
		src:       model.VerbatimOf(wb),
		rep:       preserve.ReportOf(wb),
		e:         NewEncoder(wb),
		has:       make(map[string]bool),
		used:      make(map[string]bool),
		relsPart:  make(map[string]*opc.Relationships),
		owned:     make(map[string]bool),
		newParts:  make(map[string]bool),
		generated: make(map[string]bool),
		removed:   make(map[string]bool),
	}
	o.main = MainPart(wb)
	if o.main == "" {
		o.main = "xl/workbook.xml"
	}
	o.xlDir = partDir(o.main)
	return o
}

func (o *packWriter) run(dst io.Writer) error {
	if err := o.prepare(); err != nil {
		return err
	}
	o.plan = preserve.Plan(o.opt.Preserve, o.inventory())
	o.plan.AttachTo(o.wb)
	o.zw = opc.NewWriter(dst, o.baseTypes(), opc.WriterOptions{
		CompressionLevel: o.opt.CompressionLevel,
	})

	if err := o.seedSharedStrings(); err != nil {
		return err
	}
	if err := o.writeSheets(); err != nil {
		return err
	}
	// 簿级部件要在表之后、也要在辅助部件定名之后：
	// workbook.xml 的关系指向 sst 与 styles 与 theme，得先知道它们还在不在。
	o.decideAux()
	if err := o.writeWorkbook(); err != nil {
		return err
	}
	if err := o.writeSharedStrings(); err != nil {
		return err
	}
	if err := o.writeStyles(); err != nil {
		return err
	}
	if err := o.writeProperties(); err != nil {
		return err
	}
	if err := o.carryRest(); err != nil {
		return err
	}
	if err := o.syncRelationships(); err != nil {
		return err
	}
	if err := o.zw.Write(); err != nil {
		return err
	}
	o.finish()
	return nil
}

// ===== 准备：落点、部件名、原关系表 =====

func (o *packWriter) prepare() error {
	o.collectNames()
	// 纯新建的工作簿没有任何源部件：主部件也得当"模型产出的新部件"登记，
	// 否则分流计划里查不到它，writeWorkbook 会去找一份根本不存在的原字节，
	// 写出来就是一个只有 [Content_Types].xml 的空包。
	if !o.has[cleanPartName(o.main)] {
		o.main = cleanPartName(o.main)
		o.used[o.main] = true
		o.newParts[o.main] = true
	}

	list := rawOrigins(o.wb)
	o.sheets = make([]*sheetWrite, len(o.wb.Sheets))
	for i, sh := range o.wb.Sheets {
		o.sheets[i] = &sheetWrite{sheet: sh, origin: SheetOrigin{State: model.SheetVisible}}
		if sh != nil {
			o.sheets[i].origin.State = sh.State
		}
	}
	o.pairOrigins(list)

	// 图表表/对话框表/宏表：模型只读出空壳，本层无法重建，一律按原字节带回。
	for _, sp := range o.sheets {
		part := cleanPartName(sp.origin.Part)
		if part != "" && !o.has[part] {
			part = "" // 记着的部件已经不在包里了
		}
		if part == "" && sp.hasOrigin {
			// 配上 Origin 却拿不到部件名，说明这张表本来就是占位空壳。
			// 给它另取名字会让 workbook.xml 凭空多出一个没内容的部件，
			// 不如维持"无源部件"，让分流层按"没有原字节"处置。
			sp.hasOrigin = false
		}
		sp.origin.Part = part
		if part == "" {
			// 新表：按 Excel 的命名惯例另取一个没用过的名字。
			part = o.alloc(o.xlDir+"/worksheets/sheet", ".xml")
			o.newParts[part] = true
			o.owned[part] = true
		}
		sp.partOf(part)
		sp.rels = o.relationshipsOf(part)
		o.traceComments(sp)
	}
	o.anyRebuild = o.detectRebuilds()
	o.markRemoved(list)
	o.wbRelsInit()
	return nil
}

// markRemoved 找出"源里有、但现在没有表指向它"的表部件。
//
// 删表与多处改名都会落到这里。两种情况下那张表的模型副本都已被重建或
// 已不存在，旧部件留着就是一份没人引用的孤儿内容：Excel 会忽略它，
// 但包会白白变大、[Content_Types].xml 里还多一条指向空气的 Override。
// 未被读侧识别为表部件的 XML（origins 里本来就没有它们）不受影响，
// 那些仍按保守原则原字节带回。
func (o *packWriter) markRemoved(list []SheetOrigin) {
	for _, or := range list {
		key := cleanPartName(or.Part)
		if key == "" || o.sheetByPart(key) != nil {
			continue
		}
		o.removed[key] = true
	}
}

// partOf 把定下来的部件名写回表记录。
func (s *sheetWrite) partOf(name string) { s.origin.Part = name }

// pairOrigins 按表名把源部件配回每张表。
//
// 不用下标配：加一张表就会让后续所有下标整体错位，那等于把 A 表的字节
// 按 B 表的名字写回去。第一趟按名字配对，第二趟只在"各只剩一个"时
// 按顺序配对 —— 那唯一能确定是改名的情形；多处改名时宁可重建也不赌。
func (o *packWriter) pairOrigins(list []SheetOrigin) {
	taken := make([]bool, len(list))
	for _, sp := range o.sheets {
		if sp.sheet == nil {
			continue
		}
		for i, or := range list {
			if taken[i] || or.Name == "" {
				continue
			}
			if strings.EqualFold(or.Name, sp.sheet.Name) {
				taken[i] = true
				sp.origin = or
				sp.hasOrigin = true
				break
			}
		}
	}
	var loose []*sheetWrite
	var looseOrigin []int
	for i := range list {
		if !taken[i] {
			looseOrigin = append(looseOrigin, i)
		}
	}
	for _, sp := range o.sheets {
		if !sp.hasOrigin && sp.sheet != nil {
			loose = append(loose, sp)
		}
	}
	if len(loose) != 1 || len(looseOrigin) != 1 {
		return
	}
	loose[0].origin = list[looseOrigin[0]]
	loose[0].hasOrigin = true
}

// detectRebuilds 算出哪些表要重建，返回"是否有表要重建"。
//
// 这个判定要在 Plan 之前拿到：sharedStrings.xml 的下标是全局的，
// 只要有一张表被重建，整张表就必须跟着重建，否则新串的编号会撞进
// 拷回的那批 worksheet 里，静默指到别的文本上。
func (o *packWriter) detectRebuilds() bool {
	var any bool
	for _, sp := range o.sheets {
		sh := sp.sheet
		if sh == nil {
			continue
		}
		if sp.origin.Kind != KindWorksheet {
			if sh.Dirty {
				// 这三类表模型里只有空壳，用户的编辑无处安放。
				// 悄悄按原字节带回等于把编辑吞掉，必须说出来。
				o.lost = append(o.lost, "edits to sheet \""+sh.Name+"\" were dropped: it is a "+
					kindLabel(sp.origin.Kind)+" part, which this engine carries verbatim instead of rewriting")
			}
			continue
		}
		switch {
		case !sp.hasOrigin, !o.has[sp.origin.Part]:
			sp.rebuild = true
		case sh.Dirty:
			sp.rebuild = true
		}
		if sp.rebuild {
			any = true
		}
	}
	return any
}

// traceComments 从原关系表里找出这张表的批注部件与 VML 载体。
func (o *packWriter) traceComments(sp *sheetWrite) {
	if sp.rels == nil {
		return
	}
	if r, ok := sp.rels.First(opc.RelComments); ok && !r.IsExternal() {
		sp.comments = opc.Resolve(sp.origin.Part, r.Target)
	}
	if r, ok := sp.rels.First(opc.RelVMLDrawing); ok && !r.IsExternal() {
		sp.vml = opc.Resolve(sp.origin.Part, r.Target)
	}
}

// collectNames 汇总"原包里有什么"。
//
// 取两处：VerbatimSource 面向整个原包，RawParts 装的是模型接不住、
// 已经读进内存的那批。后者可能包含原包没有的部件（调用方自己塞进来的），
// 前者在包已关闭时可能一个都不剩，两边都得看。
func (o *packWriter) collectNames() {
	seen := make(map[string]bool)
	var add func(string)
	add = func(name string) {
		key := cleanPartName(name)
		if key == "" || seen[key] {
			return
		}
		seen[key] = true
		o.names = append(o.names, key)
		o.used[key] = true
	}
	if o.src != nil {
		for _, name := range o.src.PartNames() {
			add(name)
		}
	}
	if o.wb.RawParts != nil {
		for _, name := range o.wb.RawParts.Names() {
			add(name)
		}
	}
	o.has = seen
}

// alloc 按前缀加序号另取一个没用过的部件名，Excel 的命名惯例就是如此。
func (o *packWriter) alloc(prefix, ext string) string {
	for n := 1; n <= 100000; n++ {
		name := prefix + strconv.Itoa(n) + ext
		if !o.used[name] {
			o.used[name] = true
			return name
		}
	}
	return ""
}

// readPart 取一个部件的原字节：先看已经在内存里的 RawParts，再看原包。
func (o *packWriter) readPart(name string) ([]byte, error) {
	key := cleanPartName(name)
	if key == "" {
		return nil, nil
	}
	if o.wb.RawParts != nil {
		if p, ok := o.wb.RawParts.Get(key); ok {
			data, err := p.Bytes()
			if err != nil {
				return nil, err
			}
			if len(data) > 0 {
				return data, nil
			}
		}
	}
	if o.src == nil {
		return nil, nil
	}
	return o.src.ReadPart(key)
}

// bodyOf 把按名取字节包成惰性 Body：按原字节带回的部件加起来可能远超内存，
// 交给 opc.Writer 按写出顺序现取才不用先把整包复制一遍（§14）。
func (o *packWriter) bodyOf(name string) opc.Body {
	key := cleanPartName(name)
	return func() ([]byte, error) { return o.readPart(key) }
}

func (o *packWriter) canRead(name string) bool { return name != "" && o.has[cleanPartName(name)] }

// relationshipsOf 取源部件的关系表，解析失败按"没有关系"处理。
// 关系表坏了不会让内容消失，交给后面的剪枝与报告。
func (o *packWriter) relationshipsOf(source string) *opc.Relationships {
	key := cleanPartName(source)
	if rs, ok := o.relsPart[key]; ok {
		return rs
	}
	data, err := o.readPart(opc.PartName(key))
	if err != nil || len(data) == 0 {
		o.relsPart[key] = nil
		return nil
	}
	rs, err := opc.ParseRelationships(key, data)
	if err != nil {
		o.relsPart[key] = nil
		return nil
	}
	o.relsPart[key] = rs
	return rs
}

// relTarget 求出某个关系类型指向的包内部件名。
func (o *packWriter) relTarget(source, relType string) string {
	rs := o.relationshipsOf(source)
	if rs == nil {
		return ""
	}
	r, ok := rs.First(relType)
	if !ok || r.IsExternal() || r.Target == "" {
		return ""
	}
	name := opc.Resolve(source, r.Target)
	if name == "" || !o.has[name] {
		return ""
	}
	return name
}

// wbRelsInit 定位 sst、styles、theme 与 docProps 的原部件名。
// 一律从关系表读，不假设 Excel 的默认路径：非 Excel 产出器会把它们放别处。
func (o *packWriter) wbRelsInit() {
	o.sstName = o.relTarget(o.main, opc.RelSharedStrings)
	o.stylesName = o.relTarget(o.main, opc.RelStyles)
	o.themeName = o.relTarget(o.main, opc.RelTheme)
	o.coreName = o.relTarget("", opc.RelCoreProperties)
	o.appName = o.relTarget("", opc.RelExtendedProperties)
}

// ===== 分流计划的输入 =====

// inventory 列出原包每个部件在写侧所知的状态。preserve.Plan 是纯函数，
// 脏度、字节可得性、部分映射三件事都得由这一层汇总了递进去。
func (o *packWriter) inventory() []preserve.Part {
	out := make([]preserve.Part, 0, len(o.names))
	for _, name := range o.names {
		if isStructuralPart(name) || o.removed[name] {
			// 内容类型表与关系表由 opc.Writer 生成，不进分流：
			// 计划里留着它们只会让 Rebuilt() 混进一堆没法拷贝的名字。
			// 被删表的部件同理：没有分流资格，也不会被写出。
			continue
		}
		cat := o.categoryOf(name)
		dirty, partial, reason := o.flags(name, cat)
		out = append(out, preserve.Part{
			Name:     name,
			Category: cat,
			Dirty:    dirty,
			Partial:  partial,
			HasBytes: o.canRead(name),
			Reason:   reason,
		})
	}
	return out
}

// categoryOf 给出部件类别。
//
// 清单是按名字匹配的，而主部件与表部件的路径都可能不合惯例（xl/workbook.xml
// 之外的写法真实存在）。这类部件一旦被当成 CatUnknown 判成"无法映射"，
// 写出时会连字节一起原样带回，用户的编辑就被吞了。
// 因此本层按结构知识覆盖清单：我知道某个部件是主表，就不该让它落到 unknown。
func (o *packWriter) categoryOf(name string) preserve.Category {
	key := cleanPartName(name)
	for _, sp := range o.sheets {
		if sp.origin.Part == "" {
			continue
		}
		if key == sp.origin.Part {
			switch sp.origin.Kind {
			case KindChartsheet:
				return preserve.CatChartsheet
			case KindDialogSheet:
				return preserve.CatDialogSheet
			case KindMacroSheet:
				return preserve.CatMacroSheet
			default:
				return preserve.CatWorksheet
			}
		}
		if key == sp.comments {
			return preserve.CatComments
		}
	}
	switch key {
	case cleanPartName(o.main):
		return preserve.CatWorkbook
	case o.sstName:
		return preserve.CatSharedStrings
	case o.stylesName:
		return preserve.CatStyles
	case o.themeName:
		return preserve.CatTheme
	case o.coreName:
		return preserve.CatDocCore
	case o.appName:
		return preserve.CatDocApp
	}
	class, ok := preserve.Classify(key)
	if !ok {
		return preserve.CatUnknown
	}
	return class.Category
}

// flags 给出一个部件的脏度与部分映射状态。
//
// 脏度不是"用户可能改过"的猜测，而是 preserve 清单要的那句话：
// 重建这个部件会不会丢掉文件里原有的东西。因此宿主表被重建的批注部件
// 要额外标成部分映射，让 Plan 按更严的那条走。
func (o *packWriter) flags(name string, cat preserve.Category) (dirty, partial bool, reason string) {
	if e, ok := o.rep.Get(name); ok {
		partial = e.Partial
		reason = e.Reason
	}
	switch cat {
	case preserve.CatWorkbook:
		dirty = o.wb.Dirty || o.bookChanged()
	case preserve.CatWorksheet:
		if sp := o.sheetByPart(name); sp != nil {
			dirty = sp.rebuild
		}
	case preserve.CatSharedStrings:
		dirty = o.anyRebuild || o.wb.Styles != nil && o.wb.Dirty
	case preserve.CatStyles:
		dirty = o.wb.Styles != nil && o.wb.Styles.Dirty
	case preserve.CatComments:
		sp := o.sheetByComment(name)
		switch {
		case sp == nil:
			// 认不出宿主表：模型里的批注无从归属，重建等于凭空换一份内容。
			partial = true
			reason = "the worksheet that owns this comment part cannot be identified"
		case sp.rebuild:
			dirty = true
			if sp.vml != "" {
				// 批注气泡的图形定义在 VML 里，那份是按原字节带回的。
				// 批注重建后条数或顺序一变，气泡就会错位甚至消失。
				partial = true
				reason = "the VML bubble layout paired with this part"
			}
		default:
			// 表本身按原字节带回，批注也得跟着带回，否则两边对不上号。
			partial = true
			reason = "the verbatim worksheet and VML parts paired with this comment part"
		}
	case preserve.CatDocCore, preserve.CatDocApp:
		dirty = o.wb.Dirty
	case preserve.CatChartsheet, preserve.CatDialogSheet, preserve.CatMacroSheet:
		// 模型里只有空壳，永远按原字节带回。
	}
	return dirty, partial, reason
}

// bookChanged 报告 workbook.xml 是否需要重建。
//
// 表清单变过会被 model.Workbook.Dirty 接住（AddSheet/RemoveSheet 都会置脏），
// 但改名与改可见性不会：那两条路是直接写导出字段的，模型里没有别的信号。
func (o *packWriter) bookChanged() bool {
	matched := 0
	for _, sp := range o.sheets {
		if sp.sheet == nil {
			continue
		}
		if !sp.hasOrigin {
			return true
		}
		if sp.origin.Name != sp.sheet.Name || sp.origin.State != sp.sheet.State {
			return true
		}
		matched++
	}
	return matched != len(rawOrigins(o.wb))
}

func (o *packWriter) sheetByPart(name string) *sheetWrite {
	key := cleanPartName(name)
	for _, sp := range o.sheets {
		if sp.origin.Part != "" && sp.origin.Part == key {
			return sp
		}
	}
	return nil
}

func (o *packWriter) sheetByComment(name string) *sheetWrite {
	key := cleanPartName(name)
	for _, sp := range o.sheets {
		if sp.comments != "" && sp.comments == key {
			return sp
		}
	}
	return nil
}

// ===== 内容类型表 =====

// baseTypes 用原包的内容类型表打底。
//
// 按原字节带回的部件不重新声明类型，靠的就是这张表里的 Default：
// .vml、.bin 这类扩展名只有原文件说得准。opc.Writer 会在收尾时
// 按最终写出的部件集合过滤 Override，所以留着已经消失的条目也安全。
func (o *packWriter) baseTypes() *opc.Types {
	if o.src == nil {
		return opc.NewTypes()
	}
	data, err := o.readPart(opc.ContentPart)
	if err != nil || len(data) == 0 {
		return opc.NewTypes()
	}
	types, err := opc.ParseContentTypes(data)
	if err != nil {
		// 读不懂就退回内置默认值：宁可丢掉几条 Override 让后面的
		// "没有内容类型"检查拦住，也不要拿着坏表写出去。
		return opc.NewTypes()
	}
	return types
}

// ===== 部件产出 =====

// seedSharedStrings 用原表预填下标。
//
// 这一步只在 sst 要被重建时才有意义，但无条件做：拷回的 worksheet 里
// t="s" 写下标指向的正是原文件的顺序，少预填一次就是整列文本错位。
func (o *packWriter) seedSharedStrings() error {
	if o.sstName == "" {
		return nil
	}
	data, err := o.readPart(o.sstName)
	if err != nil {
		// 原字节读不出来只影响下标复用，模型里已有文本照样能写出新表。
		o.lost = append(o.lost, "shared strings could not be read for index reuse: "+err.Error())
		return nil
	}
	return o.e.LoadSharedStrings(data)
}

func (o *packWriter) writeSheets() error {
	for _, sp := range o.sheets {
		if sp.sheet == nil {
			continue
		}
		part := sp.origin.Part
		o.owned[part] = true
		if !sp.rebuild {
			if err := o.carry(part); err != nil {
				return err
			}
			continue
		}
		if err := o.rebuildSheet(sp); err != nil {
			return err
		}
	}
	return nil
}

func (o *packWriter) rebuildSheet(sp *sheetWrite) error {
	part := sp.origin.Part
	// 批注要先生成：它决定批注部件到底存不存在，进而决定关系表里那条引用。
	sp.cmt = o.e.CommentsXML(sp.sheet)
	name := sp.comments
	if len(sp.cmt) > 0 && name == "" {
		name = o.alloc(o.xlDir+"/comments", ".xml")
		o.newParts[name] = true
	}
	if name != "" {
		o.owned[name] = true
	}
	sp.cmtTo = name

	tgt := SheetTargets{}
	if name != "" && len(sp.cmt) > 0 {
		tgt.Comments = name
	}
	if sp.vml != "" && o.willWrite(sp.vml) {
		tgt.VML = sp.vml
	}

	sp.reqs = o.e.SheetRels(sp.sheet, tgt)
	rs, ids := o.generateRels(part, sp.reqs, sp.rels, sheetGeneratedTypes)
	sp.relIDs = ids
	sp.body = o.e.SheetXML(sp.sheet, ids)

	if err := o.zw.Add(part, o.contentTypeFor(part, ContentTypeForKind(KindWorksheet)), opc.Static(sp.body)); err != nil {
		return err
	}
	o.zw.SetRels(part, rs)
	o.generated[part] = true
	o.trackRels(part)

	if len(sp.cmt) == 0 {
		// 原文件有批注部件，重建之后表里一个都没有：那说明是模型没接住，
		// 不是文件里本来就没写。留着旧部件会让表和产品对不上号。
		if name != "" {
			o.lost = append(o.lost, "comments of sheet \""+sp.sheet.Name+
				"\" could not be rewritten and were dropped")
		}
		return nil
	}
	if err := o.zw.Add(name, o.contentTypeFor(name, CTComments), opc.Static(sp.cmt)); err != nil {
		return err
	}
	o.trackRels(name)
	if sp.vml != "" && o.willWrite(sp.vml) {
		o.lost = append(o.lost, "comment bubbles of sheet \""+sp.sheet.Name+
			"\" may drift: the comments were rebuilt while their VML shapes were carried verbatim")
	}
	return nil
}

// generateRels 产出重建部件的关系表，并把模型管不到的引用带回来。
//
// 先按引擎给的顺序登记模型需要的关系，再补上原表里剩下的那些：
// 图形、透视表、表格引用一类部件仍按原字节在包里，留着引用才让它们在包内
// 可达（OPC 里够不着的部件属于悬空内容，Excel 会直接忽略甚至报修）。
// 已重建的表不再引用它们，所以外观照旧会少，这一条由重建引擎自己记进 Lost。
func (o *packWriter) generateRels(
	part string,
	reqs []RelRequest,
	orig *opc.Relationships,
	taken map[string]bool,
) (*opc.Relationships, map[string]string) {
	rs := opc.NewRelationships(part)
	ids := make(map[string]string, len(reqs))
	for _, req := range reqs {
		if req.Type == "" || req.Target == "" {
			continue
		}
		if req.External {
			ids[req.Key] = rs.AddExternal(req.Type, req.Target)
			continue
		}
		ids[req.Key] = rs.Add(req.Type, opc.RelTarget(part, req.Target))
	}
	if orig != nil {
		for _, r := range append([]opc.Relationship(nil), orig.Items...) {
			if r.Target == "" || taken[r.Type] || r.IsExternal() {
				continue
			}
			target := opc.Resolve(part, r.Target)
			if !o.willWrite(target) {
				continue
			}
			rs.Add(r.Type, opc.RelTarget(part, target))
		}
	}
	return rs, ids
}

// sheetGeneratedTypes 是重建 worksheet 时由模型负责的关系类型。
// 这些槽位已经生成过，不能再从原关系表里带一份，否则同一个部件会有两条 r:id。
var sheetGeneratedTypes = map[string]bool{
	opc.RelHyperlink:       true,
	opc.RelComments:        true,
	opc.RelVMLDrawing:      true,
	opc.RelPrinterSettings: true,
	opc.RelImage:           true,
}

// workbookGeneratedTypes 同理，作用于重建后的 workbook.xml。
var workbookGeneratedTypes = map[string]bool{
	opc.RelWorksheet:     true,
	opc.RelChartsheet:    true,
	opc.RelDialogSheet:   true,
	opc.RelMacroSheet:    true,
	opc.RelTheme:         true,
	opc.RelStyles:        true,
	opc.RelSharedStrings: true,
}

func (o *packWriter) writeWorkbook() error {
	main := cleanPartName(o.main)
	o.owned[main] = true
	tgt := WorkbookTargets{Sheets: make([]string, len(o.sheets))}
	for i, sp := range o.sheets {
		tgt.Sheets[i] = sp.origin.Part
	}
	if o.themeName != "" && o.willWrite(o.themeName) {
		tgt.Theme = o.themeName
	}
	tgt.Styles = o.stylesOut
	tgt.SharedStrings = o.sstOut

	if !o.rebuilds(main) {
		// 主部件按原字节带回时，它的关系表也照原样播种（后面统一剪枝）。
		return o.carry(main)
	}
	reqs := o.e.WorkbookRels(tgt)
	rs, ids := o.generateRels(main, reqs, o.relationshipsOf(main), workbookGeneratedTypes)
	data := o.e.WorkbookXML(tgt, ids)
	ct := CTWorkbook
	if o.has[cleanPartName(o.xlDir+"/vbaProject.bin")] {
		ct = CTMacroWorkbook
	}
	if err := o.zw.Add(main, o.contentTypeFor(main, ct), opc.Static(data)); err != nil {
		return err
	}
	o.zw.SetRels(main, rs)
	o.generated[main] = true
	o.trackRels(main)
	return nil
}

// decideAux 定下 sst、styles、core、app 的产出与名字。
//
// sst 要在表写完之后再判：有没有文本要进表，是写完才知道的事。
func (o *packWriter) decideAux() {
	if o.e.HasSharedStrings() {
		o.sstOut = o.sstName
		if o.sstOut == "" {
			o.sstOut = o.newName(o.allocName(o.xlDir + "/sharedStrings.xml"))
		}
	}
	o.stylesOut = o.stylesName
	if o.stylesOut == "" {
		o.stylesOut = o.newName(o.allocName(o.xlDir + "/styles.xml"))
	}
	o.coreOut = o.coreName
	o.appOut = o.appName
}

// newName 把一个源里没有、由模型产出的部件名登记为新建，
// 让"会不会写出"与"要不要重建"两个判定都不再去原包里找它。
func (o *packWriter) newName(name string) string {
	o.newParts[name] = true
	return name
}

// allocName 采用建议名，被占了就退回带序号的名字。
func (o *packWriter) allocName(name string) string {
	if !o.used[name] {
		o.used[name] = true
		return name
	}
	base := strings.TrimSuffix(name, ".xml")
	return o.alloc(base, ".xml")
}

func (o *packWriter) writeSharedStrings() error {
	name := cleanPartName(o.sstOut)
	if name == "" {
		return nil
	}
	o.owned[name] = true
	if !o.rebuilds(name) {
		if err := o.carry(name); err != nil {
			return err
		}
		o.trackRels(name)
		return nil
	}
	data := o.e.SharedStringsXML()
	return o.zw.Add(name, o.contentTypeFor(name, CTSharedStrings), opc.Static(data))
}

func (o *packWriter) writeStyles() error {
	name := cleanPartName(o.stylesOut)
	if name == "" {
		return nil
	}
	o.owned[name] = true
	if !o.rebuilds(name) {
		if err := o.carry(name); err != nil {
			return err
		}
		o.trackRels(name)
		return nil
	}
	return o.zw.Add(name, o.contentTypeFor(name, CTStyles), opc.Static(o.e.StylesXML()))
}

func (o *packWriter) writeProperties() error {
	if name := cleanPartName(o.coreOut); name != "" || o.coreName == "" {
		data := o.e.CorePropsXML()
		if len(data) > 0 {
			if name == "" {
				name = o.allocName("docProps/core.xml")
				o.newParts[name] = true
				o.coreOut = name
			}
			o.owned[name] = true
			if o.rebuilds(name) {
				if err := o.zw.Add(name, o.contentTypeFor(name, CTCoreProps), opc.Static(data)); err != nil {
					return err
				}
			} else if err := o.carry(name); err != nil {
				return err
			}
			o.trackRels(name)
		} else {
			o.coreOut = ""
		}
	}
	if name := cleanPartName(o.appOut); name != "" || o.appName == "" {
		data := o.e.AppPropsXML()
		if len(data) > 0 {
			if name == "" {
				name = o.allocName("docProps/app.xml")
				o.newParts[name] = true
				o.appOut = name
			}
			o.owned[name] = true
			if o.rebuilds(name) {
				if err := o.zw.Add(name, o.contentTypeFor(name, CTAppProps), opc.Static(data)); err != nil {
					return err
				}
			} else if err := o.carry(name); err != nil {
				return err
			}
			o.trackRels(name)
		} else {
			o.appOut = ""
		}
	}
	return nil
}

// carryRest 把剩下的部件按原字节带回：主题、图形、图片、VBA、自定义 XML、
// 外部链接、透视表，以及清单根本没覆盖的一切。
func (o *packWriter) carryRest() error {
	for _, name := range o.names {
		if isStructuralPart(name) || o.owned[name] || o.removed[name] {
			continue
		}
		switch o.plan.Action(name) {
		case preserve.ActionRebuild:
			// 模型不认识却又被派了重建，只能尽力按原字节带回；
			// 连字节都没有的话这一份是真丢了，交给 LostContent 说明。
			if !o.canRead(name) {
				o.lost = append(o.lost, "part "+name+
					" is neither in the model nor readable from the source, so it was dropped")
				o.owned[name] = true
				continue
			}
			o.lost = append(o.lost, "part "+name+
				" was scheduled for rebuilding but has no model representation; carried verbatim instead")
			fallthrough
		case preserve.ActionCopy:
			if err := o.carry(name); err != nil {
				return err
			}
			o.owned[name] = true
		default:
			// ActionOmit：calcChain 一类故意不写，报告已由 Plan 记好。
			o.owned[name] = true
		}
	}
	return nil
}

// carry 按原字节登记一个部件。内容类型沿用原表，缺声明时才补一条。
func (o *packWriter) carry(name string) error {
	key := cleanPartName(name)
	if key == "" || o.zw.Has(key) {
		return nil
	}
	if o.plan != nil && o.plan.Action(key) == preserve.ActionOmit {
		// 只认"计划明说不写"这一种情况，其余按带回处理。
		// calcChain 与失效签名就是从这里被拦住的：关系剪枝随后会删掉指向它们的引用。
		return nil
	}
	if !o.canRead(key) {
		return nil
	}
	ct := ""
	if o.zw.Types().ContentType(key) == "" {
		ct = o.derivedCT(key)
	}
	return o.zw.Add(key, ct, o.bodyOf(key))
}

// contentTypeFor 给出模型产出部件的内容类型。
// 原表里已有同名 Override 时照旧传给 Writer，它会沿用原声明；
// 这里返回值只是为了在确实没有声明时补上正确的那一条。
func (o *packWriter) contentTypeFor(name, ct string) string {
	if ct == "" {
		return ""
	}
	if o.zw.Types().ContentType(name) != "" && !o.newParts[cleanPartName(name)] {
		return ""
	}
	return ct
}

// derivedCT 按优先级推出内容类型：先 Model 里存着的原声明，再清单，再类别，最后按扩展名猜。
func (o *packWriter) derivedCT(name string) string {
	if o.wb.RawParts != nil {
		if p, ok := o.wb.RawParts.Get(name); ok && p.ContentType != "" {
			return p.ContentType
		}
	}
	if class, ok := preserve.Classify(name); ok && class.ContentType != "" {
		return class.ContentType
	}
	if ct := contentTypeOfCategory(o.categoryOf(name)); ct != "" {
		return ct
	}
	return guessContentType(name)
}

// guessContentType 是最后一道兜底：按扩展名猜。
// 真实包里 .png/.jpeg 这类一律由 [Content_Types].xml 的 Default 覆盖，
// 走到这里说明来源不规范。但"少一个图片部件"比"猜错一个内容类型"损失大：
// 前者是用户可见内容消失，后者最多是 Excel 忽略该部件。
func guessContentType(name string) string {
	switch strings.ToLower(path.Ext(name)) {
	case ".png":
		return "image/png"
	case ".jpg", ".jpeg":
		return "image/jpeg"
	case ".gif":
		return "image/gif"
	case ".bmp":
		return "image/bmp"
	case ".tif", ".tiff":
		return "image/tiff"
	case ".emf":
		return "image/x-emf"
	case ".wmf":
		return "image/x-wmf"
	case ".ico":
		return "image/x-icon"
	case ".bin":
		// Excel 的 .bin 只有两种用法：打印设置与宏工程，
		// 后者在清单里已有专门条目，这里只会接到前者。
		return CTPrinterSettings
	case ".xml":
		return "application/xml"
	default:
		return ""
	}
}

func contentTypeOfCategory(cat preserve.Category) string {
	switch cat {
	case preserve.CatWorkbook:
		return CTWorkbook
	case preserve.CatWorksheet:
		return CTWorksheet
	case preserve.CatChartsheet:
		return CTChartsheet
	case preserve.CatDialogSheet:
		return CTDialogSheet
	case preserve.CatMacroSheet:
		return CTMacroSheet
	case preserve.CatSharedStrings:
		return CTSharedStrings
	case preserve.CatStyles:
		return CTStyles
	case preserve.CatTheme:
		return CTTheme
	case preserve.CatComments:
		return CTComments
	case preserve.CatCalcChain:
		return CTCalcChain
	case preserve.CatDocCore:
		return CTCoreProps
	case preserve.CatDocApp:
		return CTAppProps
	case preserve.CatDrawing:
		return CTVMLDrawing
	case preserve.CatPrinterSettings:
		return CTPrinterSettings
	default:
		return ""
	}
}

// ===== 关系表 =====

// willWrite 报告某个源部件最后会不会在包里出现。
// 决定"要不要给它留一条关系"必须用这个，而不是问 zw.Has —— 此刻还没写完。
func (o *packWriter) willWrite(name string) bool {
	key := cleanPartName(name)
	if key == "" {
		return false
	}
	if o.newParts[key] {
		return true
	}
	if !o.has[key] {
		// 分流计划是从源部件名生成的：查不到就等于原包没有这个名字，
		// 它只可能由模型新产出，否则不会有人写它。
		return false
	}
	switch o.plan.Action(key) {
	case preserve.ActionCopy:
		return o.canRead(key)
	case preserve.ActionRebuild:
		return true
	}
	return false
}

// rebuilds 报告一个部件是否要由模型重生成。
func (o *packWriter) rebuilds(name string) bool {
	key := cleanPartName(name)
	if o.newParts[key] {
		return true
	}
	if !o.has[key] {
		// 原包没有这个部件，只能由模型写出来，没有"拷不拷"可言。
		return true
	}
	return o.plan.Action(key) == preserve.ActionRebuild
}

func (o *packWriter) trackRels(source string) {
	key := cleanPartName(source)
	for _, exist := range o.relSources {
		if exist == key {
			return
		}
	}
	o.relSources = append(o.relSources, key)
}

// syncRelationships 给按原字节带回的部件播种关系表，补齐包级关系，
// 最后按最终写出的部件集合剪掉悬空条目。
//
// 拷关系表字节而不是照抄内容，是因为 rId 会被部件 XML 写死引用：
// 重新编号就等于让那些 r:id 指向别的部件，而且不报错。
func (o *packWriter) syncRelationships() error {
	for _, name := range o.zw.Parts() {
		if o.generated[name] {
			continue
		}
		o.trackRels(name)
		if o.zw.SourceRels(name) != nil {
			continue
		}
		rs := o.relationshipsOf(name)
		if rs == nil || rs.Len() == 0 {
			continue
		}
		o.zw.SetRels(name, rs)
	}
	if err := o.ensureRootRels(); err != nil {
		return err
	}
	o.pruneRels()
	return nil
}

// ensureRootRels 保证包级关系指着主部件与产出的文档属性。
// 原表里已有同目标的条目就不动，避免一条 officeDocument 出现两个 rId。
func (o *packWriter) ensureRootRels() error {
	rs := o.zw.Rels("")
	o.trackRels("")
	required := []struct {
		relType string
		target  string
	}{
		{opc.RelOfficeDocument, cleanPartName(o.main)},
		{opc.RelCoreProperties, cleanPartName(o.coreOut)},
		{opc.RelExtendedProperties, cleanPartName(o.appOut)},
	}
	for _, req := range required {
		if req.target == "" || !o.zw.Has(req.target) {
			continue
		}
		rel := opc.RelTarget("", req.target)
		skip := false
		for _, r := range rs.Items {
			if r.Type == req.relType && !r.IsExternal() && opc.Resolve("", r.Target) == req.target {
				skip = true
				break
			}
		}
		if !skip {
			rs.Add(req.relType, rel)
		}
	}
	return nil
}

// pruneRels 删掉指向已经不在包里的部件的关系，以及源部件本身已被丢弃的关系表。
//
// 这一步必须在全部部件都登记完之后做：calcChain 不写出、签名失效被去掉、
// 批注部件重建后为空，都要在这里反映到引用上。留着就是"文件需要修复"。
func (o *packWriter) pruneRels() {
	written := make(map[string]bool)
	for _, name := range o.zw.Parts() {
		written[name] = true
	}
	for _, source := range o.relSources {
		if source != "" && !written[source] {
			o.zw.SetRels(source, nil)
			continue
		}
		rs := o.zw.SourceRels(source)
		if rs == nil {
			continue
		}
		for _, r := range append([]opc.Relationship(nil), rs.Items...) {
			if r.IsExternal() || r.Target == "" {
				continue
			}
			if !written[opc.Resolve(source, r.Target)] {
				rs.Remove(r.ID)
			}
		}
	}
}

// ===== 收尾 =====

// finish 把写侧的口径汇进分流计划，并让调用方看得见。
//
// Driver.Write 只有 error 一条返回通道，因此计划挂 Extensions、
// 损失同时追加为 Workbook 警告：§20 第 5 条不允许静默丢东西。
func (o *packWriter) finish() {
	o.plan.NoteLoss(o.lost...)
	o.plan.NoteLoss(o.e.Notes()...)
	for _, msg := range o.plan.LostContent() {
		o.wb.AddWarning(msg)
	}
}

// ===== 小工具 =====

// cleanPartName 归一化部件名：反斜杠换正斜杠、去前导斜杠。
// opc 与 preserve 各自有一份私有实现，这里是给本层用的第三份口径一致的。
func cleanPartName(name string) string {
	name = strings.ReplaceAll(name, "\\", "/")
	name = strings.TrimPrefix(name, "/")
	return strings.TrimPrefix(name, "./")
}

// isStructuralPart 报告是不是内容类型表或关系表：这两类由 opc.Writer 生成。
func isStructuralPart(name string) bool {
	key := cleanPartName(name)
	return key == opc.ContentPart || key == "_rels/.rels" || strings.HasSuffix(key, ".rels")
}

// partDir 返回部件所在目录，根目录下的部件返回 "xl" 之外的空串由调用方兜底。
func partDir(name string) string {
	key := cleanPartName(name)
	i := strings.LastIndexByte(key, '/')
	if i <= 0 {
		return "xl"
	}
	return key[:i]
}

func kindLabel(kind SheetKind) string {
	switch kind {
	case KindChartsheet:
		return "chartsheet"
	case KindDialogSheet:
		return "dialogsheet"
	case KindMacroSheet:
		return "macrosheet"
	default:
		return "worksheet"
	}
}
