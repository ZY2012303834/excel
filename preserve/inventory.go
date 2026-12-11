package preserve

import "strings"

// Category 是部件的语义分类。它同时用于保真报告的分组与
// ConvertReport.LostFeatures 的措辞，因此取值要能直接给人读。
type Category uint8

const (
	CatUnknown         Category = iota
	CatContentTypes             // [Content_Types].xml
	CatRootRels                 // _rels/.rels
	CatPartRels                 // 各部件的 _rels/*.rels
	CatWorkbook                 // xl/workbook.xml
	CatWorksheet                // xl/worksheets/sheetN.xml
	CatDialogSheet              // xl/dialogsheets/
	CatMacroSheet               // xl/macrosheets/
	CatChartsheet               // xl/chartsheets/
	CatSharedStrings            // xl/sharedStrings.xml
	CatStyles                   // xl/styles.xml（含 dxfs）
	CatTheme                    // xl/theme/
	CatCalcChain                // xl/calcChain.xml
	CatComments                 // xl/comments*.xml、xl/threads/
	CatVBA                      // xl/vbaProject.bin、xl/vbaData.xml
	CatCustomUI                 // xl/customUI/
	CatDrawing                  // xl/drawings/（含 vmlDrawing）
	CatChart                    // xl/charts/
	CatImage                    // xl/media/
	CatEmbedded                 // xl/embeddings/ OLE 对象
	CatControls                 // xl/ctrlProps/、xl/activeX/
	CatPrinterSettings          // xl/printerSettings/
	CatCustomXml                // customXml/
	CatExternalLink             // xl/externalLinks/
	CatConnections              // xl/connections.xml
	CatQueryTable               // xl/queryTables/
	CatPivot                    // xl/pivotTables/、xl/pivotCache/
	CatSlicer                   // xl/slicers/、xl/timelineCaches/
	CatTable                    // xl/tables/
	CatPersons                  // xl/persons/
	CatMetadata                 // xl/metadata.xml
	CatRichData                 // xl/richData/、xl/richValueRel.xml
	CatDocCore                  // docProps/core.xml
	CatDocApp                   // docProps/app.xml
	CatDocCustom                // docProps/custom.xml
	CatThumbnail                // docProps/thumbnail.*
	CatSignatures               // package/services/、package/signaturexml/
)

var categoryNames = [...]string{
	CatUnknown:         "unknown",
	CatContentTypes:    "content-types",
	CatRootRels:        "package-relationships",
	CatPartRels:        "part-relationships",
	CatWorkbook:        "workbook",
	CatWorksheet:       "worksheet",
	CatDialogSheet:     "dialogsheet",
	CatMacroSheet:      "macrosheet",
	CatChartsheet:      "chartsheet",
	CatSharedStrings:   "sharedStrings",
	CatStyles:          "styles",
	CatTheme:           "theme",
	CatCalcChain:       "calcChain",
	CatComments:        "comments",
	CatVBA:             "vba-project",
	CatCustomUI:        "customUI",
	CatDrawing:         "drawings",
	CatChart:           "charts",
	CatImage:           "images",
	CatEmbedded:        "embedded-objects",
	CatControls:        "form-controls",
	CatPrinterSettings: "printer-settings",
	CatCustomXml:       "customXml",
	CatExternalLink:    "external-links",
	CatConnections:     "data-connections",
	CatQueryTable:      "query-tables",
	CatPivot:           "pivot-tables",
	CatSlicer:          "slicers",
	CatTable:           "tables",
	CatPersons:         "persons",
	CatMetadata:        "cell-metadata",
	CatRichData:        "rich-data",
	CatDocCore:         "core-properties",
	CatDocApp:          "extended-properties",
	CatDocCustom:       "custom-properties",
	CatThumbnail:       "thumbnail",
	CatSignatures:      "digital-signatures",
}

// String 返回分类的稳定短名，用于报告与错误信息。
func (c Category) String() string {
	if int(c) < len(categoryNames) {
		return categoryNames[c]
	}
	return "unknown"
}

// CarriesContent 报告该分类是否承载用户可见内容。
// 结构性部件（关系表、内容类型表）不算内容，不出现在 LostFeatures 里。
func (c Category) CarriesContent() bool {
	switch c {
	case CatUnknown, CatContentTypes, CatRootRels, CatPartRels, CatCalcChain:
		return false
	default:
		return true
	}
}

// Disposition 是对一个部件的处置决定。
type Disposition uint8

const (
	// DispositionMapped 已解析进统一模型。
	DispositionMapped Disposition = iota
	// DispositionPreserved 未映射，原样收进 RawParts。
	DispositionPreserved
	// DispositionDropped 明确丢弃，必须进报告。
	DispositionDropped
	// DispositionUnmapped 清单未覆盖，交由 Policy 决定。
	DispositionUnmapped
)

var dispositionNames = [...]string{"mapped", "preserved", "dropped", "unmapped"}

// String 返回处置名。
func (d Disposition) String() string {
	if int(d) < len(dispositionNames) {
		return dispositionNames[d]
	}
	return "unmapped"
}

// Feature 是"解析器实际会把某个部件读进模型"的能力开关。
//
// 清单基线用它把"部件语义"和"当前引擎进度"解耦：
// 阶段 2 只支持只读链路，绘图/图表/数据模型等一律落到 Preserved；
// 后续阶段点亮某个 Feature，对应部件就自动转为 Mapped，清单不必改。
type Feature uint64

const (
	// FeaturePackage 解析 [Content_Types].xml 与 _rels。
	FeaturePackage Feature = 1 << iota
	// FeatureWorkbook 解析 xl/workbook.xml。
	FeatureWorkbook
	// FeatureWorksheets 解析工作表数据。
	FeatureWorksheets
	// FeatureSharedStrings 解析共享字符串表。
	FeatureSharedStrings
	// FeatureStyles 解析样式表与数字格式。
	FeatureStyles
	// FeatureDocumentProperties 解析 docProps 的 core 与 app。
	FeatureDocumentProperties
	// FeatureComments 解析批注（含 threaded comments）。
	FeatureComments
	// FeatureDrawings 解析绘图对象。
	FeatureDrawings
	// FeatureCharts 解析图表。
	FeatureCharts
	// FeatureImages 解析内嵌图片。
	FeatureImages
	// FeatureMacros 识别 VBA 工程。
	FeatureMacros
	// FeatureCustomUI 识别功能区自定义。
	FeatureCustomUI
	// FeaturePivotTables 解析数据透视表。
	FeaturePivotTables
	// FeatureExternalLinks 解析外部引用。
	FeatureExternalLinks
	// FeatureDataModel 解析 Power Pivot 数据模型。
	FeatureDataModel
	// FeatureTables 解析表对象。
	FeatureTables
	// FeaturePrinterSettings 解析打印设置。
	FeaturePrinterSettings
	// FeatureSignatures 识别数字签名。
	FeatureSignatures
	// FeatureMetadata 解析单元格元数据（dynamic arrays 的富类型）。
	FeatureMetadata
)

// Phase2Read 是阶段 2 只读链路点亮的能力集合（docs/architecture.md §17）。
//
// 绘图、图表、透视表、VBA、外部链接等一律不解析，
// 但会按清单原样保留字节，因此不构成功能丢失。
const Phase2Read Feature = FeaturePackage |
	FeatureWorkbook |
	FeatureWorksheets |
	FeatureSharedStrings |
	FeatureStyles |
	FeatureDocumentProperties |
	FeatureComments

// Class 是清单里对一类部件的描述。
type Class struct {
	Category Category
	// ContentType 是该部件的有效内容类型，空表示无（二进制部件）。
	// 它可能来自 [Content_Types].xml 的 Override（按部件名），
	// 也可能来自 Default（按扩展名，如 .rels / .vml）。
	ContentType string
	// MappedWhen 非 0 时，只有解析器具备该能力才会把它读进模型。
	MappedWhen Feature
	// Fallback 是未映射时的默认处置。
	Fallback Disposition
	// Reconstructible 为真表示该部件可由模型重新生成，允许丢弃。
	Reconstructible bool
	// Note 记录判定依据，便于报告里给人看。
	Note string
}

// matchKind 是规则匹配方式。
type matchKind uint8

const (
	matchExact matchKind = iota
	matchPrefix
	matchSuffix
	matchContains
)

type rule struct {
	kind    matchKind
	pattern string
	class   Class
}

// xmlOOXML 与 xmlOPC 是两个常用的命名空间前缀常量，拼进 ContentType 便于对照规范。
const (
	spreadml = "application/vnd.openxmlformats-officedocument.spreadsheetml."
	pkgct    = "application/vnd.openxmlformats-package."
)

// exactCatalog 是部件名完全匹配的规则。
var exactCatalog = map[string]Class{
	"[Content_Types].xml": {
		Category: CatContentTypes, MappedWhen: FeaturePackage,
		Fallback: DispositionPreserved, Reconstructible: true,
		Note: "OPC 内容类型映射表",
	},
	"_rels/.rels": {
		Category: CatRootRels, ContentType: pkgct + "relationships+xml", MappedWhen: FeaturePackage,
		Fallback: DispositionPreserved, Reconstructible: true,
		Note: "包级关系，指向 workbook 与 docProps",
	},
	"xl/workbook.xml": {
		Category:    CatWorkbook,
		ContentType: spreadml + "sheet.main+xml",
		MappedWhen:  FeatureWorkbook,
		Fallback:    DispositionPreserved,
		Note:        "工作簿主部件",
	},
	"xl/sharedStrings.xml": {
		Category:    CatSharedStrings,
		ContentType: spreadml + "sharedStrings+xml",
		MappedWhen:  FeatureSharedStrings,
		Fallback:    DispositionPreserved,
		Note:        "共享字符串表，缺失会让 t=\"s\" 单元格无法解析",
	},
	"xl/styles.xml": {
		Category:    CatStyles,
		ContentType: spreadml + "styles+xml",
		MappedWhen:  FeatureStyles,
		Fallback:    DispositionPreserved,
		Note:        "样式表，含 numFmts/fonts/fills/borders/cellXfs/dxfs",
	},
	"xl/calcChain.xml": {
		Category:    CatCalcChain,
		ContentType: spreadml + "calcChain+xml",
		// MappedWhen 刻意为 0：这不是能力缺口，而是主动丢弃。
		// 写成 Mapped 会让报告把"我们故意不读"描述成"已处理"。
		MappedWhen: 0,
		Fallback:   DispositionDropped, Reconstructible: true,
		Note: "Excel 计算链缓存，打开文件时自行重建；带着过期内容回写反而更糟",
	},
	"xl/connections.xml": {
		Category:    CatConnections,
		ContentType: spreadml + "connections+xml",
		MappedWhen:  FeatureDataModel,
		Fallback:    DispositionPreserved,
		Note:        "数据连接定义",
	},
	"xl/metadata.xml": {
		Category:    CatMetadata,
		ContentType: spreadml + "cellMetadata+xml",
		MappedWhen:  FeatureMetadata,
		Fallback:    DispositionPreserved,
		Note:        "单元格元数据（富数据类型、动态数组依赖）",
	},
	"xl/richValueRel.xml": {
		Category:    CatRichData,
		ContentType: spreadml + "richValueRel+xml",
		MappedWhen:  FeatureMetadata,
		Fallback:    DispositionPreserved,
	},
	"xl/persons/person.xml": {
		Category:    CatPersons,
		ContentType: spreadml + "personProperties+xml",
		MappedWhen:  0,
		Fallback:    DispositionPreserved,
		Note:        "批注作者档案；model.Comment 无对应字段，只保留字节",
	},
	"xl/vbaProject.bin": {
		Category:    CatVBA,
		ContentType: "application/vnd.ms-office.vbaProject",
		MappedWhen:  FeatureMacros,
		Fallback:    DispositionPreserved,
		Note:        "VBA 工程，内含 OLE 复合文档，必须原样保留",
	},
	"xl/vbaData.xml": {
		Category:   CatVBA,
		MappedWhen: FeatureMacros,
		Fallback:   DispositionPreserved,
	},
	"docProps/core.xml": {
		Category:    CatDocCore,
		ContentType: pkgct + "core-properties+xml",
		MappedWhen:  FeatureDocumentProperties,
		Fallback:    DispositionPreserved,
		Note:        "Dublin 核心属性",
	},
	"docProps/app.xml": {
		Category:    CatDocApp,
		ContentType: "application/vnd.openxmlformats-officedocument.extended-properties+xml",
		MappedWhen:  FeatureDocumentProperties,
		Fallback:    DispositionPreserved,
		Note:        "扩展属性：应用名、公司、工作表标题",
	},
	"docProps/custom.xml": {
		Category:    CatDocCustom,
		ContentType: "application/vnd.openxmlformats-officedocument.custom-properties+xml",
		MappedWhen:  0,
		Fallback:    DispositionPreserved,
		Note:        "自定义属性，统一模型暂无对应字段，只保留",
	},
	"customXml/itemProps1.xml": {
		Category:    CatCustomXml,
		ContentType: "application/vnd.openxmlformats-officedocument.customXmlProperties+xml",
		MappedWhen:  0,
		Fallback:    DispositionPreserved,
		Note:        "自定义 XML 的数据属性袋，统一模型无对应字段，只保留",
	},
}

// prefixCatalog 按"最长前缀优先"匹配。
// 顺序无关，Decide 会挑最长命中。
var prefixCatalog = []struct {
	prefix string
	class  Class
}{
	{"xl/worksheets/", Class{
		Category: CatWorksheet, MappedWhen: FeatureWorksheets,
		Fallback: DispositionPreserved,
	}},
	{"xl/chartsheets/", Class{
		Category: CatChartsheet, MappedWhen: FeatureCharts,
		Fallback: DispositionPreserved,
	}},
	{"xl/dialogsheets/", Class{
		Category: CatDialogSheet, MappedWhen: FeatureMacros,
		Fallback: DispositionPreserved,
	}},
	{"xl/macrosheets/", Class{
		Category: CatMacroSheet, MappedWhen: FeatureMacros,
		Fallback: DispositionPreserved,
	}},
	{"xl/comments", Class{
		Category: CatComments, MappedWhen: FeatureComments,
		Fallback: DispositionPreserved,
		Note:     "兼容 xl/comments1.xml 与 xl/comments/ 两种命名",
	}},
	{"xl/threads/", Class{
		Category: CatComments, MappedWhen: FeatureComments,
		Fallback: DispositionPreserved,
		Note:     "早期版本的对话式批注目录名",
	}},
	{"xl/threadedComments/", Class{
		Category: CatComments, MappedWhen: 0,
		Fallback: DispositionPreserved,
		Note:     "Excel 2016+ 的对话式批注，模型无会话线程字段",
	}},
	{"xl/theme/", Class{
		Category: CatTheme, MappedWhen: 0,
		Fallback: DispositionPreserved,
		Note:     "主题色板：模型只存 Theme 索引，调色定义必须原样保留",
	}},
	{"xl/drawings/", Class{
		Category: CatDrawing, MappedWhen: FeatureDrawings,
		Fallback: DispositionPreserved,
		Note:     "含 vmlDrawing*.vml，旧式批注的图形载体",
	}},
	{"xl/charts/", Class{
		Category: CatChart, MappedWhen: FeatureCharts,
		Fallback: DispositionPreserved,
	}},
	{"xl/media/", Class{
		Category: CatImage, MappedWhen: FeatureImages,
		Fallback: DispositionPreserved,
	}},
	{"xl/embeddings/", Class{
		Category: CatEmbedded, MappedWhen: FeatureDrawings,
		Fallback: DispositionPreserved,
		Note:     "嵌入的 OLE 对象",
	}},
	{"xl/ctrlProps/", Class{
		Category: CatControls, MappedWhen: FeatureDrawings,
		Fallback: DispositionPreserved,
	}},
	{"xl/activeX/", Class{
		Category: CatControls, MappedWhen: FeatureDrawings,
		Fallback: DispositionPreserved,
	}},
	{"xl/printerSettings/", Class{
		Category: CatPrinterSettings, MappedWhen: FeaturePrinterSettings,
		Fallback: DispositionPreserved,
	}},
	{"xl/customUI/", Class{
		Category: CatCustomUI, MappedWhen: FeatureCustomUI,
		Fallback: DispositionPreserved,
	}},
	{"xl/slicer", Class{
		Category: CatSlicer, MappedWhen: FeaturePivotTables,
		Fallback: DispositionPreserved,
	}},
	{"xl/timelineCaches/", Class{
		Category: CatSlicer, MappedWhen: FeaturePivotTables,
		Fallback: DispositionPreserved,
	}},
	{"xl/pivotTables/", Class{
		Category: CatPivot, MappedWhen: FeaturePivotTables,
		Fallback: DispositionPreserved,
	}},
	{"xl/pivotCache/", Class{
		Category: CatPivot, MappedWhen: FeaturePivotTables,
		Fallback: DispositionPreserved,
	}},
	{"xl/tables/", Class{
		Category: CatTable, MappedWhen: FeatureTables,
		Fallback: DispositionPreserved,
	}},
	{"xl/externalLinks/", Class{
		Category: CatExternalLink, MappedWhen: FeatureExternalLinks,
		Fallback: DispositionPreserved,
		Note:     "跨簿引用，丢失会让公式 #REF!",
	}},
	{"xl/queryTables/", Class{
		Category: CatQueryTable, MappedWhen: FeatureDataModel,
		Fallback: DispositionPreserved,
	}},
	{"xl/richData/", Class{
		Category: CatRichData, MappedWhen: FeatureMetadata,
		Fallback: DispositionPreserved,
	}},
	{"xl/smartTag", Class{
		Category: CatRichData, MappedWhen: FeatureMetadata,
		Fallback: DispositionPreserved,
	}},
	{"customXml/", Class{
		Category: CatCustomXml, MappedWhen: 0,
		Fallback: DispositionPreserved,
		Note:     "自定义 XML 数据岛，与功能无关，原样保留",
	}},
	{"docProps/thumbnail", Class{
		Category: CatThumbnail, MappedWhen: 0,
		Fallback: DispositionPreserved,
		Note:     "预览缩略图，不影响数据",
	}},
	{"docProps/", Class{
		Category: CatDocCustom, MappedWhen: 0,
		Fallback: DispositionPreserved,
	}},
	{"package/services/metadata/core-properties/", Class{
		Category: CatSignatures, MappedWhen: FeatureSignatures,
		Fallback: DispositionPreserved,
		Note:     "数字签名的 .ps7 描述项",
	}},
	{"package/services/digital-signature/", Class{
		Category: CatSignatures, MappedWhen: FeatureSignatures,
		Fallback: DispositionPreserved,
	}},
	{"package/signaturexml/", Class{
		Category: CatSignatures, MappedWhen: FeatureSignatures,
		Fallback: DispositionPreserved,
	}},
	{"package/signaturecompatibilities/", Class{
		Category: CatSignatures, MappedWhen: FeatureSignatures,
		Fallback: DispositionPreserved,
	}},
	{"package/", Class{
		Category: CatSignatures, MappedWhen: FeatureSignatures,
		Fallback: DispositionPreserved,
	}},
}

// suffixCatalog 处理无固定名字的叶子部件（扩展名决定类型）。
var suffixCatalog = []struct {
	suffix string
	class  Class
}{
	{".vml", Class{
		Category: CatDrawing, MappedWhen: FeatureDrawings,
		Fallback: DispositionPreserved,
	}},
	{".bin", Class{
		Category: CatEmbedded, MappedWhen: FeatureDrawings,
		Fallback: DispositionPreserved,
	}},
}

// relsClass 是所有关系部件的统一定义。
// 关系文件既可能写作 xl/foo.xml.rels，也可能位于任意目录下的 _rels/，
// 用结构特征判定比枚举前缀可靠得多。
var relsClass = Class{
	Category: CatPartRels, ContentType: pkgct + "relationships+xml",
	MappedWhen: FeaturePackage,
	Fallback:   DispositionPreserved, Reconstructible: true,
	Note: "部件间关系表，决定超链接/批注/绘图的目标",
}

func isRelationshipPart(name string) bool {
	return name == "_rels/.rels" ||
		strings.HasSuffix(name, ".rels") ||
		strings.Contains(name, "/_rels/")
}

// Classify 依据清单给部件分类。name 使用不带前导斜杠的 zip 条目名。
// 未命中清单时返回 ok=false，调用方应按"未知"保守处理。
func Classify(name string) (Class, bool) {
	key := normalize(name)
	// 完全匹配优先：_rels/.rels 是包级关系，不能被子目录的 *.rels 规则吸收。
	if c, ok := exactCatalog[key]; ok {
		return c, true
	}
	if isRelationshipPart(key) {
		return relsClass, true
	}

	// 前缀规则取最长命中，避免 xl/chartsheets/ 被 xl/charts/ 抢先。
	var bestLen int
	var best Class
	var found bool
	for _, r := range prefixCatalog {
		if strings.HasPrefix(key, r.prefix) && len(r.prefix) > bestLen {
			best, bestLen, found = r.class, len(r.prefix), true
		}
	}
	if found {
		return best, true
	}

	for _, r := range suffixCatalog {
		if strings.HasSuffix(key, r.suffix) {
			return r.class, true
		}
	}
	return Class{Category: CatUnknown, Fallback: DispositionUnmapped}, false
}

// Decision 是对某个部件的最终处置。
type Decision struct {
	Class       Class
	Category    Category
	Disposition Disposition
	Known       bool
	Reason      string

	// Partial 仅在 Disposition 为 Mapped 时有意义：部件确实解析进了模型，
	// 但还剩模型表达不了的内容，因此它的原字节也被另存了一份。
	//
	// 写侧必须先读这个标记：把它当成假就会拿模型重建的内容覆盖掉
	// 用户真正依赖的那份字节（工作簿保护散列、外部引用缓存都是这类）。
	// 不用 Reason 文本判断是因为措辞属于展示层，会随文案变。
	Partial bool
}

// Decide 结合"清单分类 + 当前引擎能力 + 保留策略"给出处置。
//
// 这是读取器判断一个部件该进模型、进 RawParts 还是丢弃的唯一入口，
// 保证不同格式包的行为一致。
func Decide(features Feature, policy Policy, name string) Decision {
	class, known := Classify(name)
	d := Decision{Class: class, Category: class.Category, Known: known}

	switch {
	case class.MappedWhen != 0 && features&class.MappedWhen != 0:
		d.Disposition = DispositionMapped
		d.Reason = "mapped by feature " + class.Category.String()
	case class.Fallback == DispositionUnmapped:
		// 清单未覆盖：保守保留，除非策略明确允许丢弃。
		if KeepUnknown(policy) {
			d.Disposition = DispositionPreserved
			d.Reason = "not in inventory baseline; kept under " + policy.String()
		} else {
			d.Disposition = DispositionDropped
			d.Reason = "not in inventory baseline; policy is skip"
		}
	case class.Fallback == DispositionDropped:
		d.Disposition = DispositionDropped
		d.Reason = class.Note
		if class.Reconstructible {
			d.Reason += "（可由目标应用重建）"
		}
	default:
		d.Disposition = class.Fallback
		d.Reason = class.Category.String() + " not parsed by this engine"
		// PreserveSkip 的语义是拿保真度换速度与内存：这一档部件也丢弃。
		// 丢弃不会静默——LostFeatures 会把含内容的条目全部列进报告。
		if policy == Skip {
			d.Disposition = DispositionDropped
			d.Reason += "; dropped under skip policy"
		}
	}
	return d
}

// TemplateExtension 报告文件名是否属于模板 / 外接程序族（.xltx/.xltm/.xlam/.xlt）。
//
// §8 要求这类包报 ErrUnsupportedFormat 并提示近似格式，
// 而不是按普通工作簿硬解后产出半截数据。
func TemplateExtension(name string) (suggest string, ok bool) {
	switch strings.ToLower(name) {
	case ".xltx", ".xlt":
		return "xlsx", true
	case ".xltm":
		return "xlsm", true
	case ".xlam":
		return "xlsm", true
	}
	return "", false
}

// IsTemplateFileName 对完整部件名或磁盘文件名做模板判定。
func IsTemplateFileName(name string) (suggest string, ok bool) {
	if i := strings.LastIndexByte(name, '.'); i >= 0 {
		return TemplateExtension(name[i:])
	}
	return "", false
}

func normalize(name string) string {
	name = strings.ReplaceAll(name, "\\", "/")
	return strings.TrimPrefix(name, "/")
}
