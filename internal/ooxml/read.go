package ooxml

import (
	"bytes"
	"strconv"
	"strings"

	excelerr "github.com/ZY2012303834/excel/errors"
	"github.com/ZY2012303834/excel/internal/opc"
	"github.com/ZY2012303834/excel/model"
	"github.com/ZY2012303834/excel/preserve"
)

// Book 是 OOXML 读引擎的完整产出。
//
// 驱动层只需要两件事：把 WB 交给调用方，把 Report 留给 §16 的转换报告。
// Notes 与 WB.Warnings 是同一批文本，分开暴露是为了让驱动能决定
// 是否还要往里追加自己那一层的提示（例如格式识别的猜测）。
type Book struct {
	WB     *model.Workbook
	Report *preserve.Report
	Notes  *Notes
}

// reader 编排一个 OPC 包到统一模型的全过程。
//
// 失败口径只有一条：结构坏了就报错，部件够不着就降级。
// XML 不合法、超出资源上限属于前者——调用方必须知道文件有问题；
// 关系表缺条目、表名重复属于后者——能读多少算多少，逐条记进 Notes。
type reader struct {
	pkg    *opc.Package
	opt    *model.ReadOptions
	wb     *model.Workbook
	report *preserve.Report
	notes  *Notes

	features preserve.Feature
	policy   preserve.Policy

	strings *StringTable
	styles  *Styles

	// consumed 记录确实解析进模型的部件名。
	// 清单只能说明"本引擎有能力解析这一类部件"，报告要回答的是
	// "这个文件里的这个部件到底有没有被读进去"，两者必须分开统计。
	consumed map[string]bool

	// claimed 防止兜底猜路径时两张表抢同一个部件。
	claimed map[string]bool

	// partial 记录"已解析进模型但表内含模型表达不了的结构"的 worksheet
	// 部件，字节要挂到对应的 Sheet 上而不是工作簿上。
	partial map[string]*model.Sheet

	// partialReason 记录主部件（workbook.xml）这类挂在簿级而非表级的
	// 部分映射：部件已进模型，但还剩东西只能按原字节带回。
	partialReason map[string]string

	// used 是全簿已登记的单元格数，用于把 MaxCells 当作全簿上限。
	used int

	// origins 按 wb.Sheets 的顺序记录每张表的源部件落点，
	// 是写侧决定「拷原字节还是重建」以及「关系表指向哪里」的唯一依据。
	// 模型本身不存部件名（那属于 OOXML 而非统一模型），只能在这一层记账。
	origins []SheetOrigin

	// mainPart 是 workbook.xml 在源包里的实际名字：清单按惯例名分类，
	// 但写侧要沿用原名才能把未修改的主部件按字节带回。
	mainPart string
}

// Read 把一个 OPC 包读成统一模型。
//
// format 由驱动给出：xlsx 与 xlsm 共用本引擎，区别只在有没有 vbaProject.bin，
// 让解码层去猜格式会把宏包的判定权下放到不该管的地方。
//
// 成功时返回的 Workbook 接管 pkg 的释放（Workbook.Close 会关掉包），
// 失败时 pkg 仍归调用方，驱动负责关闭。
func Read(pkg *opc.Package, opt *model.ReadOptions, format model.Format) (*Book, error) {
	if pkg == nil {
		return nil, excelerr.New(excelerr.CodeInvalidFile, "no package to read").WithOp("open")
	}
	if opt == nil {
		opt = model.NewReadOptions()
	}
	// zip 原生加密条目读不出内容，报"已加密"而不是"已损坏"（§15）。
	if pkg.Encrypted() {
		return nil, excelerr.PasswordProtected(format.String())
	}

	r := &reader{
		pkg:           pkg,
		opt:           opt,
		wb:            model.NewWorkbook(),
		report:        preserve.NewReport(),
		notes:         &Notes{},
		features:      featuresOf(opt),
		policy:        opt.Preserve,
		consumed:      make(map[string]bool),
		claimed:       make(map[string]bool),
		partial:       make(map[string]*model.Sheet),
		partialReason: make(map[string]string),
	}
	r.wb.SourceFormat = format
	if r.wb.RawParts == nil {
		r.wb.RawParts = model.NewPartStore()
	}

	if err := r.run(); err != nil {
		return nil, err
	}

	// 警告必须落在 Workbook 上：Driver.Open 的签名只有 (*Workbook, error)，
	// 没有第三个返回值承载"读出来了，但有些地方是近似的"。
	for _, w := range r.notes.All() {
		r.wb.AddWarning(w)
	}
	r.wb.SetCloser(pkg)
	// 部件落点表随工作簿一起交出去：写侧拿不到 reader，只能靠 Extensions 传话
	// （Driver.Write 的签名没有第三个返回值）。
	attachOrigins(r.wb, r.origins)
	attachMainPart(r.wb, r.mainPart)
	// 读取报告同样挂在工作簿上：写侧要靠它区分"读进模型了"与"读全了"。
	// 挂在 Read 而不是挂在驱动里，是为了让每个调用方拿到的工作簿状态一致 ——
	// 少挂一次就会让 sharedStrings 从"按原字节带回"退化成"重建"。
	r.report.AttachTo(r.wb)
	// 原包挂上去，写侧才能对未修改的部件拷原字节（§13）。
	// 不把整包读进 RawParts：那是拿内存换本可以按需读取的能力。
	r.wb.AttachVerbatimSource(&packageSource{pkg: pkg})
	// 脏度基线落在读取结束这一刻：此前 Intern/SetCell 留下的痕迹属于
	// "模型被填充"，不属于"用户改了东西"。不归零，保真路径一次也走不到。
	r.wb.MarkClean()
	return &Book{WB: r.wb, Report: r.report, Notes: r.notes}, nil
}

// packageSource 把 *opc.Package 适配成 model.VerbatimSource。
//
// 接口定义在 model 而不是直接用 *opc.Package：Extensions 只能存 any，
// 而写侧取出来时必须能断到一个双方都可见的类型 —— model 在依赖树的
// 低层，opc 依赖它，反过来 model 不能 import opc，因此只能走接口。
type packageSource struct {
	pkg *opc.Package
}

func (s *packageSource) PartNames() []string { return s.pkg.Names() }

func (s *packageSource) ReadPart(name string) ([]byte, error) {
	if s.pkg == nil || !s.pkg.Has(name) {
		return nil, nil
	}
	return s.pkg.Read(name)
}

func (s *packageSource) PartContentType(name string) string { return s.pkg.ContentType(name) }

// featuresOf 把读取配置翻译成清单要用的能力集合。
//
// SkipStyles 不只是"少解析一个部件"：关掉 FeatureStyles 之后，
// preserve.Decide 会自动把 xl/styles.xml 从 Mapped 翻成 Preserved，
// 于是"用户要求不解析"和"报告口径"共用同一个事实，不需要两处各写一遍。
func featuresOf(opt *model.ReadOptions) preserve.Feature {
	f := preserve.Phase2Read
	if opt.SkipStyles {
		f &^= preserve.FeatureStyles
	}
	if opt.SkipDrawings {
		// 阶段 2 本来就没点亮绘图，这里写出来是为了阶段 3 点亮后仍然正确。
		f &^= preserve.FeatureDrawings
	}
	return f
}

func (r *reader) run() error {
	// 包级关系与内容类型表由 internal/opc 在 Open 时就解码完毕。
	if r.pkg.Has(opc.ContentPart) {
		r.mark(opc.ContentPart)
	}
	pkgRels := r.relsOf("")

	mainPart, err := r.mainDocumentPart(pkgRels)
	if err != nil {
		return err
	}
	r.mainPart = mainPart
	wbf, err := r.parseWorkbookPart(mainPart)
	if err != nil {
		return err
	}
	wbRels := r.relsOf(mainPart)
	if wbf.Date1904 {
		// 必须在解析表之前定下来：t="d" 的单元格要按纪元换算序列号。
		r.wb.DateSystem = model.Date1904
	}
	r.wb.Protection = wbf.Protection
	// 重算设置要在表之前落定：写侧与调用方都要能在读完后立刻看到
	// "这个文件本来就要求手动重算"，否则会拿过期缓存值当真数据。
	r.wb.CalcMode = wbf.CalcMode
	r.wb.FullCalcOnLoad = wbf.FullCalcOnLoad

	r.parseSharedStrings(mainPart, wbRels)
	if err := r.parseStyles(mainPart, wbRels); err != nil {
		return err
	}
	r.parseProperties(mainPart, pkgRels, wbRels)

	if err := r.parseSheets(mainPart, wbRels, wbf); err != nil {
		return err
	}
	// 名称作用域的 localSheetId 是 workbook.xml 里 <sheet> 的位置下标，
	// 因此必须等占位表也登记完才能对齐。
	r.applyDefinedNames(wbf)
	r.applyFormulaMode()
	r.collectParts()
	return nil
}

// mainDocumentPart 从包级关系定位主文档部件。
//
// 不能写死 "xl/workbook.xml"：OPC 只保证 officeDocument 关系指向主部件，
// 手工构造与部分产出器的目录结构并不遵循 Excel 的命名。
func (r *reader) mainDocumentPart(pkgRels *opc.Relationships) (string, error) {
	if pkgRels != nil {
		if rel, ok := pkgRels.First(opc.RelOfficeDocument); ok && !rel.IsExternal() {
			// Resolve 越出包根时返回空串，这里当作损坏处理（zip-slip 防线）。
			name := opc.Resolve("", rel.Target)
			switch {
			case name == "":
				return "", excelerr.Corrupted("officeDocument relationship escapes the package root", nil)
			case r.pkg.Has(name):
				return name, nil
			default:
				r.notes.Addf("officeDocument relationship points to missing part %q", truncText(name, 60))
			}
		}
	}
	const fallback = "xl/workbook.xml"
	if r.pkg.Has(fallback) {
		r.notes.Add("workbook part located by convention, the package has no usable officeDocument relationship")
		return fallback, nil
	}
	return "", excelerr.Corrupted("package contains no workbook part", nil)
}

// part 读取部件字节。不存在时返回 (nil, nil)，由调用方决定是降级还是报错。
func (r *reader) part(name string) ([]byte, error) {
	if name == "" || !r.pkg.Has(name) {
		return nil, nil
	}
	data, err := r.pkg.Read(name)
	if err != nil {
		return nil, excelerr.ReadFailed(err).WithOp("open").WithFormat(r.wb.SourceFormat.String())
	}
	return data, nil
}

// mark 声明某部件的内容已经进了模型。
func (r *reader) mark(name string) {
	if name != "" {
		r.consumed[name] = true
	}
}

// relsOf 取源部件的关系表，并把对应关系部件登记为已解析。
//
// opc 读不出关系表时只警告不报错：主部件仍可能按命名惯例找到，
// 真正致命的情况会在后续"部件够不到"的分支里显式暴露。
func (r *reader) relsOf(source string) *opc.Relationships {
	rels, err := r.pkg.Relationships(source)
	if err != nil {
		r.notes.Addf("relationships of %q are unreadable: %v", truncText(source, 48), err)
		return nil
	}
	if rels != nil && rels.Len() > 0 {
		r.mark(opc.PartName(source))
	}
	return rels
}

// targetOf 在主部件的关系表里按类型找第一个内部目标。
func (r *reader) targetOf(mainPart string, rels *opc.Relationships, relType string) string {
	if rels == nil {
		return ""
	}
	rel, ok := rels.First(relType)
	if !ok || rel.IsExternal() {
		return ""
	}
	return opc.Resolve(mainPart, rel.Target)
}

func (r *reader) parseWorkbookPart(name string) (*WorkbookFile, error) {
	data, err := r.part(name)
	if err != nil {
		return nil, err
	}
	if data == nil {
		return nil, excelerr.Corrupted("workbook part is missing from the package: "+name, nil)
	}
	wbf, err := ParseWorkbook(bytes.NewReader(data))
	if err != nil {
		return nil, err
	}
	r.mark(name)
	if len(wbf.Dropped) > 0 {
		// 与表级同一口径：读进去了一部分不等于读懂了全部。
		// bookViews 的窗口设置、calcPr 的 calcId、externalReferences 的缓存
		// 在模型里都没有落点，不留字节就会在回写时安静消失。
		r.keepPartial(name, strings.Join(wbf.Dropped, ", "), data)
	}
	return wbf, nil
}

// keepPartial 把一个"已进模型但还剩东西表达不下"的部件按原字节留在簿级。
//
// 与表级 NeedsRawPart 同一口径：报告里的"已映射"必须经得起
// "回写一次再看看丢了什么"的检验，否则"读进去了"会被当成"读全了"。
// PreserveSkip 下只留一句说明：这个策略要省的正是这些字节。
func (r *reader) keepPartial(name, why string, data []byte) {
	if name == "" {
		return
	}
	why += " is not mapped to the model"
	if r.policy == preserve.Skip {
		r.notes.Addf("part %q holds content the model cannot express (%s), dropped as configured by PreserveSkip",
			truncText(name, 40), why)
		return
	}
	if len(data) == 0 {
		// 字节不在手上就不能声称已保留：那会让报告指向一份根本不存在的副本。
		r.notes.Addf("part %q holds content the model cannot express and could not be kept verbatim",
			truncText(name, 40))
		return
	}
	r.wb.RawParts.SetBytes(name, r.pkg.ContentType(name), data)
	r.partialReason[name] = why
}

func (r *reader) parseSharedStrings(mainPart string, rels *opc.Relationships) {
	name := r.targetOf(mainPart, rels, opc.RelSharedStrings)
	if name == "" || !r.pkg.Has(name) {
		return
	}
	data, err := r.part(name)
	if err != nil {
		r.notes.Addf("sharedStrings could not be read: %v", err)
		return
	}
	tbl, err := ParseSharedStrings(bytes.NewReader(data))
	if err != nil {
		// sst 坏了，t="s" 的单元格只能退回原文索引。这属于结构问题，
		// 但文件其余部分仍可能有价值，因此降级并把 sst 原样保留。
		r.notes.Addf("sharedStrings is malformed, text cells fall back to their raw index: %v", err)
		return
	}
	r.strings = tbl
	r.mark(name)
	if tbl.Rich() > 0 {
		r.keepPartial(name, strconv.Itoa(tbl.Rich())+" shared strings are rich text whose character formatting", data)
	}
}

// parseStyles 解析样式表。SkipStyles 下整段跳过，清单会自动把该部件记为保留。
func (r *reader) parseStyles(mainPart string, rels *opc.Relationships) error {
	if r.opt.SkipStyles {
		return nil
	}
	name := r.targetOf(mainPart, rels, opc.RelStyles)
	if name == "" {
		r.notes.Add("no styles relationship in the workbook, all cells use the default style")
		return nil
	}
	data, err := r.part(name)
	if err != nil {
		return err
	}
	if data == nil {
		r.notes.Addf("styles part %q is referenced but missing, cells keep style 0", truncText(name, 48))
		return nil
	}
	st, err := ParseStyles(bytes.NewReader(data))
	if err != nil {
		return err
	}
	r.styles = st
	if st.Table != nil {
		r.wb.Styles = st.Table
	}
	r.mark(name)
	return nil
}

// parseProperties 读 docProps。
//
// 按 ECMA-376 Part 2，core.xml 与 app.xml 的关系源都是包根；但确有产出器
// 把它们写进 xl/_rels/workbook.xml.rels。两种位置都查，否则一半文档属性
// 会静默丢失，而且报告会把那个部件误报成「够不着」而白白多存一份字节。
func (r *reader) parseProperties(mainPart string, pkgRels, wbRels *opc.Relationships) {
	if name := r.docPropsPart(pkgRels, wbRels, mainPart, opc.RelCoreProperties); name != "" {
		data, err := r.part(name)
		if err != nil {
			r.notes.Addf("core properties could not be read: %v", err)
		} else if data != nil {
			props, err := ParseCoreProps(bytes.NewReader(data))
			if err != nil {
				r.notes.Addf("core properties are malformed: %v", err)
			} else {
				r.wb.Properties = props
				r.mark(name)
			}
		}
	}
	if name := r.docPropsPart(pkgRels, wbRels, mainPart, opc.RelExtendedProperties); name != "" {
		data, err := r.part(name)
		if err != nil {
			r.notes.Addf("extended properties could not be read: %v", err)
		} else if data != nil {
			if err := ParseAppProps(bytes.NewReader(data), &r.wb.Properties); err != nil {
				r.notes.Addf("extended properties are malformed: %v", err)
			} else {
				r.mark(name)
			}
		}
	}
}

// docPropsPart 在包级与工作簿级关系表里依次查找某类文档属性关系的目标部件。
func (r *reader) docPropsPart(pkgRels, wbRels *opc.Relationships, mainPart, relType string) string {
	if name := r.targetOf("", pkgRels, relType); name != "" {
		return name
	}
	return r.targetOf(mainPart, wbRels, relType)
}

func (r *reader) parseSheets(mainPart string, rels *opc.Relationships, wbf *WorkbookFile) error {
	for i, ref := range wbf.Sheets {
		if err := r.parseSheet(i, ref, rels, mainPart); err != nil {
			return err
		}
	}
	return nil
}

// parseSheet 解析 workbook.xml 里的一项。
//
// chartsheet / dialogsheet / macrosheet 只登记一张空表：表名、顺序、可见性
// 属于工作簿结构，即使内容读不出来也必须保住，否则后续按名字取表会失败。
func (r *reader) parseSheet(index int, ref SheetRef, wbRels *opc.Relationships, mainPart string) error {
	part, kind := r.sheetPart(index, ref, wbRels, mainPart)
	switch kind {
	case KindChartsheet:
		r.blankSheet(ref, index, part, kind, "chartsheet is not parsed in this phase, sheet is empty: "+ref.Name)
		return nil
	case KindDialogSheet, KindMacroSheet:
		r.blankSheet(ref, index, part, kind, "unsupported sheet kind, sheet is empty: "+ref.Name)
		return nil
	}
	if part == "" {
		r.blankSheet(ref, index, "", KindWorksheet, "worksheet part of "+ref.Name+" cannot be located, sheet is empty")
		return nil
	}

	data, err := r.part(part)
	if err != nil {
		return err
	}
	if data == nil {
		r.blankSheet(ref, index, "", KindWorksheet, "worksheet part "+part+" is referenced but missing, sheet is empty")
		return nil
	}

	rels := r.relsOf(part)
	opt := &SheetOptions{
		Name:       ref.Name,
		Index:      index,
		Part:       part,
		Strings:    r.strings,
		Styles:     r.styles,
		DateSystem: r.wb.DateSystem,
		Rels:       relationshipTargets(rels),
		Notes:      r.notes,
	}
	// MaxCells 是全簿上限：给每张表放行剩余额度，累计效果与全簿计数一致，
	// 但不需要反复遍历已解析的表去做校验。
	if r.opt.MaxCells > 0 {
		opt.MaxCells = r.opt.MaxCells - r.used
		if opt.MaxCells <= 0 {
			return excelerr.TooLarge("cells", int64(r.used), int64(r.opt.MaxCells))
		}
	}

	res, err := ParseWorksheet(bytes.NewReader(data), opt)
	if err != nil {
		return err
	}
	sh := res.Sheet
	sh.State = sheetStateOf(ref.State)
	r.mark(part)
	r.claimed[part] = true
	r.addSheet(sh, SheetOrigin{
		Name: sh.Name, Part: part, SheetID: ref.SheetID, Kind: kind, State: sh.State,
	})
	r.used += sh.CellCount()

	if res.NeedsRawPart {
		// 解析成功，但表里留着模型表达不了的东西（扩展、图形、渐变填充…）。
		// 不留字节就会变成静默丢弃，因此这里整份原样存进表级 RawParts。
		if r.policy == preserve.Skip {
			// PreserveSkip 就是拿保真度换内存：此时再存下整个表部件，
			// 等于把本策略想省掉的内存又吃回来。用户知情，故只记警告。
			r.notes.Addf("worksheet %q keeps structures the model cannot express, "+
				"dropped as configured by PreserveSkip", ref.Name)
		} else {
			r.partial[part] = sh
			if sh.RawParts == nil {
				sh.RawParts = make(map[string]*model.RawPart)
			}
			sh.RawParts[part] = model.NewRawPart(part, r.pkg.ContentType(part), data)
		}
	}
	r.attachComments(part, rels, sh)
	return nil
}

// SheetKind 是一个表部件在 OOXML 里的类别。
//
// 它同时是写侧的分流依据：只有 KindWorksheet 能被 SheetXML 重建，
// 其余三类本引擎只读出一张空壳表，改写时必须按原字节带回。
type SheetKind uint8

const (
	KindWorksheet SheetKind = iota
	KindChartsheet
	KindDialogSheet
	KindMacroSheet
)

// sheetPart 求出某个 <sheet> 对应的部件名，并回传它的关系类别。
//
// 优先走 r:id。关系断掉时按 Excel 的命名惯例再猜一次（先看 sheetId 再看表序），
// 且只认尚未被别的表占用的部件——宁可错猜也不能让两张表读到同一份数据。
func (r *reader) sheetPart(index int, ref SheetRef, wbRels *opc.Relationships, mainPart string) (string, SheetKind) {
	if wbRels != nil && ref.RID != "" {
		if rel, ok := wbRels.ByID(ref.RID); ok && !rel.IsExternal() {
			name := opc.Resolve(mainPart, rel.Target)
			switch {
			case name == "":
				r.notes.Addf("relationship %q of sheet %q escapes the package root", ref.RID, ref.Name)
			case !r.pkg.Has(name):
				r.notes.Addf("relationship %q of sheet %q points to missing part %q", ref.RID, ref.Name, truncText(name, 48))
			case r.claimed[name]:
				r.notes.Addf("sheet %q and an earlier sheet share part %q", ref.Name, truncText(name, 48))
			default:
				r.claimed[name] = true
				return name, kindOfRelationship(rel.Type)
			}
		} else if ok {
			// 主表部件不可能在包外；真写成外部目标就是文件坏了。
			// 但"关系不可用"与"关系缺失"对读数据来说是同一件事，
			// 因此不直接返回空，而是继续走下面的命名惯例猜测。
			r.notes.Addf("relationship %q of sheet %q is external, which is not valid for a sheet part", ref.RID, ref.Name)
		}
	}

	for _, guess := range r.sheetGuesses(mainPart, ref, index) {
		if r.pkg.Has(guess) && !r.claimed[guess] {
			r.claimed[guess] = true
			r.notes.Addf("sheet %q is mapped to %q by naming convention because its relationship is unusable",
				ref.Name, truncText(guess, 48))
			return guess, KindWorksheet
		}
	}
	return "", KindWorksheet
}

func (r *reader) sheetGuesses(mainPart string, ref SheetRef, index int) []string {
	dir := mainPart
	if i := strings.LastIndexByte(dir, '/'); i >= 0 {
		dir = dir[:i] + "/worksheets/"
	} else {
		dir = "xl/worksheets/"
	}
	out := make([]string, 0, 2)
	if ref.SheetID > 0 {
		out = append(out, dir+"sheet"+strconv.Itoa(ref.SheetID)+".xml")
	}
	out = append(out, dir+"sheet"+strconv.Itoa(index+1)+".xml")
	return out
}

func kindOfRelationship(relType string) SheetKind {
	switch relType {
	case opc.RelChartsheet:
		return KindChartsheet
	case opc.RelDialogSheet:
		return KindDialogSheet
	case opc.RelMacroSheet:
		return KindMacroSheet
	default:
		return KindWorksheet
	}
}

// blankSheet 登记一张占位表。
func (r *reader) blankSheet(ref SheetRef, index int, part string, kind SheetKind, why string) {
	sh := model.NewSheet(ref.Name, index)
	sh.State = sheetStateOf(ref.State)
	r.addSheet(sh, SheetOrigin{
		Name: ref.Name, Part: part, SheetID: ref.SheetID, Kind: kind, State: sh.State,
	})
	r.notes.Add(why)
}

// addSheet 按 workbook.xml 的顺序登记表。
//
// 不用 model.Workbook.AddSheet：它会拒绝重名，而"拒绝"在这里意味着
// 整表数据没了。重名只可能来自 Excel 之外的产出器，留着数据并警告更有用。
func (r *reader) addSheet(sh *model.Sheet, origin SheetOrigin) {
	sh.Index = len(r.wb.Sheets)
	for _, exist := range r.wb.Sheets {
		if strings.EqualFold(exist.Name, sh.Name) {
			r.notes.Addf("workbook.xml declares the sheet name %q more than once, both sheets are kept", sh.Name)
			break
		}
	}
	r.wb.Sheets = append(r.wb.Sheets, sh)
	r.origins = append(r.origins, origin)
}

// attachComments 把批注挂到单元格上。
//
// 统一模型里批注是单元格属性而不是表级列表，而批注常落在一个本来全空的格子上。
// 不替它造一个空壳单元格，批注就会静默消失，因此这里必须主动建格。
func (r *reader) attachComments(part string, rels *opc.Relationships, sh *model.Sheet) {
	if rels == nil {
		return
	}
	for _, rel := range rels.ByType(opc.RelComments) {
		if rel.IsExternal() {
			continue
		}
		name := opc.Resolve(part, rel.Target)
		if name == "" || !r.pkg.Has(name) {
			r.notes.Addf("comments part of sheet %q cannot be found, kept out of the model", sh.Name)
			continue
		}
		data, err := r.part(name)
		if err != nil {
			r.notes.Addf("comments part %q could not be read: %v", truncText(name, 48), err)
			continue
		}
		comments, err := ParseComments(bytes.NewReader(data))
		if err != nil {
			// 没进模型，也就不算 consumed：清单环节会自动把它原样保留。
			r.notes.Addf("comments part %q is malformed: %v", truncText(name, 48), err)
			continue
		}
		r.mark(name)
		for _, c := range comments {
			pos, err := model.ParseCellRef(c.CellRef)
			if err != nil {
				r.notes.Addf("comment ref %q is not a cell reference", truncText(c.CellRef, 16))
				continue
			}
			cell := sh.Cell(pos.Row, pos.Col)
			if cell == nil {
				cell = model.NewCell(pos.Row, pos.Col, model.BlankVal())
				if err := sh.SetCell(cell); err != nil {
					r.notes.Addf("comment at %s cannot be attached: %v", c.CellRef, err)
					continue
				}
				r.used++
			}
			cell.Comment = c
		}
	}
}

// applyDefinedNames 按作用域分流定义名称。
//
// localSheetId 指向 workbook.xml 的 <sheet> 位置，本层为每一项都建了表
// （含图表表的空壳），因此下标天然对齐。
func (r *reader) applyDefinedNames(wbf *WorkbookFile) {
	for _, dn := range wbf.DefinedNames {
		if dn.ScopeSheet >= 0 && dn.ScopeSheet < len(r.wb.Sheets) {
			sh := r.wb.Sheets[dn.ScopeSheet]
			sh.DefinedNames = append(sh.DefinedNames, dn)
			continue
		}
		r.wb.DefinedNames = append(r.wb.DefinedNames, dn)
	}
}

// applyFormulaMode 按配置裁剪公式结构。
//
// FormulaTextOnly 不需要动作：OOXML 没有"编译态字节"这种东西，
// model.Formula.Raw 在本引擎里恒为空。
func (r *reader) applyFormulaMode() {
	if r.opt.FormulaMode != model.FormulaCacheOnly {
		return
	}
	for _, sh := range r.wb.Sheets {
		for row := range sh.IterRows() {
			for _, c := range row.Cells {
				if c == nil || c.Formula == nil {
					continue
				}
				cached := c.Formula.Cached
				c.Formula = nil
				if cached.Kind == model.CellBlank {
					c.Kind = model.CellBlank
					c.Value = model.BlankVal()
					continue
				}
				c.Kind = cached.Kind
				c.Value = cached
			}
		}
	}
	r.notes.Add("formula structures were dropped as configured by FormulaCacheOnly mode")
}

// collectParts 生成保真报告，并把未映射的部件收进 RawParts。
//
// 遍历的是包的真实条目而不是清单，因此"文件里有但清单没写"的部件
// 同样会被记账——这正是 report.Unknown 要暴露的东西。
func (r *reader) collectParts() {
	for _, f := range r.pkg.Files() {
		// zip 目录条目不含内容，写侧也不依赖它，跳过以免报告里出现空部件。
		if strings.HasSuffix(f.Name, "/") {
			continue
		}
		d := preserve.Decide(r.features, r.policy, f.Name)
		switch {
		case r.consumed[f.Name]:
			d.Disposition = preserve.DispositionMapped
			if sh := r.partial[f.Name]; sh != nil {
				d.Partial = true
				d.Reason += ", partially mapped: raw part also kept on sheet " + sh.Name
			} else if why := r.partialReason[f.Name]; why != "" {
				d.Partial = true
				d.Reason += ", partially mapped: " + why + ", raw part kept on the workbook"
			}
		case d.Disposition == preserve.DispositionMapped:
			// 清单说本引擎会解析这一类部件，但没有任何关系指向它，
			// 说明它够不着（孤儿部件或关系表坏了）。报"已映射"是假话。
			d.Disposition = preserve.DispositionPreserved
			d.Reason = "matches a mapped class but is not reachable from the workbook; kept verbatim"
			r.notes.Addf("part %q is not reachable from the workbook, kept verbatim", truncText(f.Name, 60))
		}
		r.report.Record(f.Name, d, f.Size)

		if !d.Known && d.Disposition == preserve.DispositionPreserved {
			// 清单根本没覆盖的部件：内容原样带回了，但用户应当知道
			// 这一份是"看不懂的字节"而不是"已理解的部件"。
			r.notes.Addf("part %q is not recognised by this engine, kept verbatim", truncText(f.Name, 60))
		}

		if d.Disposition != preserve.DispositionPreserved {
			continue
		}
		if _, ok := r.partial[f.Name]; ok {
			// 字节已在表级 RawParts 里，不再重复存一份。
			continue
		}
		data, err := r.pkg.Read(f.Name)
		if err != nil {
			// 保留失败会让报告说的"已保留"落空，必须换个说法重记。
			r.report.Record(f.Name, preserve.Decision{
				Class: d.Class, Category: d.Category, Known: d.Known,
				Disposition: preserve.DispositionDropped,
				Reason:      "could not be kept: " + err.Error(),
			}, f.Size)
			r.notes.Addf("part %q could not be kept verbatim: %v", truncText(f.Name, 60), err)
			continue
		}
		r.wb.RawParts.SetBytes(f.Name, r.pkg.ContentType(f.Name), data)
	}

	if r.opt.LazyRows {
		r.notes.Add("LazyRows is not implemented, rows are held in memory")
	}
}

func sheetStateOf(s string) model.SheetState {
	switch strings.ToLower(strings.TrimSpace(s)) {
	case "hidden":
		return model.SheetHidden
	case "veryhidden":
		return model.SheetVeryHidden
	default:
		return model.SheetVisible
	}
}
