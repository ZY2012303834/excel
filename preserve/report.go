package preserve

import (
	"sort"
	"strconv"
	"strings"

	"github.com/ZY2012303834/excel/model"
)

// Entry 是报告中对一个部件的记录。
//
// 读取阶段每处置一个部件就产生一条，因此"文件里有什么、我们做了什么"
// 完全可以事后还原 —— 这是 §20 第 5 条（绝不静默丢失）的落地形式。
type Entry struct {
	// Name 是 zip 条目名（正斜杠、无前导斜杠）。
	Name string
	// Category 是清单给出的语义分类；未命中清单时为 CatUnknown。
	Category Category
	// Disposition 是实际处置结果。
	Disposition Disposition
	// Known 表示清单是否覆盖了该部件。
	Known bool
	// Reason 是可读的解释，直接进诊断输出。
	Reason string
	// Partial 说明该部件只部分地进了模型，原字节另存了一份。
	// 语义与判定口径见 Decision.Partial。
	Partial bool
	// Size 是解压后字节数，未知时为 -1。
	Size int64
}

// Report 是一次读取（或写入）的保真度记录。
//
// 非并发安全：一个 Workbook 的读取由单 goroutine 完成，
// 与 model.Workbook 的并发约定一致。
type Report struct {
	entries []Entry
	index   map[string]int
}

// NewReport 创建空报告。零值 Report 不可直接使用，请用 NewReport。
func NewReport() *Report {
	return &Report{index: make(map[string]int)}
}

// Record 追加一条处置记录。同名部件重复记录时以最后一次为准，
// 因为读取器可能在重试部件解析。
func (r *Report) Record(name string, d Decision, size int64) Entry {
	e := Entry{
		Name:        normalize(name),
		Category:    d.Category,
		Disposition: d.Disposition,
		Known:       d.Known,
		Reason:      d.Reason,
		Partial:     d.Partial && d.Disposition == DispositionMapped,
		Size:        size,
	}
	if r.index == nil {
		r.index = make(map[string]int)
	}
	if i, ok := r.index[e.Name]; ok {
		r.entries[i] = e
		return e
	}
	r.index[e.Name] = len(r.entries)
	r.entries = append(r.entries, e)
	return e
}

// Entries 返回按记录顺序排列的条目。调用方不得修改返回的切片元素。
func (r *Report) Entries() []Entry {
	if r == nil {
		return nil
	}
	return r.entries
}

// Get 按部件名查记录。
func (r *Report) Get(name string) (Entry, bool) {
	if r == nil {
		return Entry{}, false
	}
	i, ok := r.index[normalize(name)]
	if !ok {
		return Entry{}, false
	}
	return r.entries[i], true
}

// Len 返回记录条数。
func (r *Report) Len() int {
	if r == nil {
		return 0
	}
	return len(r.entries)
}

// Names 返回指定处置结果的部件名，按名称排序以便逐次比对。
func (r *Report) Names(d Disposition) []string {
	if r == nil {
		return nil
	}
	var out []string
	for _, e := range r.entries {
		if e.Disposition == d {
			out = append(out, e.Name)
		}
	}
	sort.Strings(out)
	return out
}

// Mapped 返回已解析进统一模型的部件名。
func (r *Report) Mapped() []string { return r.Names(DispositionMapped) }

// Preserved 返回原样收进 RawParts 的部件名。
func (r *Report) Preserved() []string { return r.Names(DispositionPreserved) }

// PartiallyMapped 返回"已解析进模型但同时留了原字节"的部件名。
//
// 这一批是写侧的高危区：它们记在 Mapped 里，看起来已经安全进了模型，
// 但部件里还有模型接不下的东西。写侧要么按原字节回写，要么先把
// 那部分补进模型，不能只拿模型重建一份就交付。
func (r *Report) PartiallyMapped() []string {
	if r == nil {
		return nil
	}
	var out []string
	for _, e := range r.entries {
		if e.Partial {
			out = append(out, e.Name)
		}
	}
	sort.Strings(out)
	return out
}

// Dropped 返回被明确丢弃的部件名。
func (r *Report) Dropped() []string { return r.Names(DispositionDropped) }

// Unknown 返回未命中清单的部件名。这批条目是清单基线的缺口，
// 出现新值就说明该补 inventory.go 了。
func (r *Report) Unknown() []string {
	if r == nil {
		return nil
	}
	var out []string
	for _, e := range r.entries {
		if !e.Known {
			out = append(out, e.Name)
		}
	}
	sort.Strings(out)
	return out
}

// Counts 返回各处置结果的数量，用于测试断言与摘要。
func (r *Report) Counts() map[Disposition]int {
	out := make(map[Disposition]int, 4)
	if r == nil {
		return out
	}
	for _, e := range r.entries {
		out[e.Disposition]++
	}
	return out
}

// PreservedBytes 返回保留下来的字节总量，未知部分（Size<0）不计。
func (r *Report) PreservedBytes() int64 {
	if r == nil {
		return 0
	}
	var total int64
	for _, e := range r.entries {
		if e.Disposition == DispositionPreserved && e.Size > 0 {
			total += e.Size
		}
	}
	return total
}

// LostFeatures 返回确实丢失的用户可见特性，措辞对齐 §16 ConvertReport。
//
// 只有 Disposition 为 Dropped 且分类承载内容的条目才算丢失：
// 收进 RawParts 的部件回写时仍在，不构成功能损失；
// 关系表、内容类型表等结构性部件由写入器重建，也不列出。
// 清单未覆盖却被丢弃的部件无法归类，按部件名列出，避免报告把话说圆。
func (r *Report) LostFeatures() []string {
	if r == nil {
		return nil
	}
	seen := make(map[string]bool, len(r.entries))
	var out []string
	for _, e := range r.entries {
		if e.Disposition != DispositionDropped {
			continue
		}
		// 结构性部件（关系表、内容类型表、计算链）不算特性丢失：
		// 写入器会重建，目标应用也会自行重算。
		if !e.Category.CarriesContent() && e.Category != CatUnknown {
			continue
		}
		feature := e.Category.String()
		if e.Category == CatUnknown {
			feature = "unknown part " + e.Name
		}
		if !seen[feature] {
			seen[feature] = true
			out = append(out, feature)
		}
	}
	sort.Strings(out)
	return out
}

// Warnings 返回需要提示给用户但不构成丢失的信息。
//
// 目前只有一类：清单未覆盖的部件。它说明该文件含有本框架尚未认知的
// 扩展，保留是保守行为，但用户应当知道保真度未经设计验证。
func (r *Report) Warnings() []string {
	unknown := r.Unknown()
	if len(unknown) == 0 {
		return nil
	}
	var kept, dropped int
	for _, e := range r.entries {
		if e.Known {
			continue
		}
		if e.Disposition == DispositionDropped {
			dropped++
		} else {
			kept++
		}
	}
	var b strings.Builder
	b.WriteString("inventory baseline does not cover ")
	b.WriteString(strconv.Itoa(len(unknown)))
	b.WriteString(" part(s)")
	if kept > 0 {
		b.WriteString("; ")
		b.WriteString(strconv.Itoa(kept))
		b.WriteString(" kept verbatim")
	}
	if dropped > 0 {
		b.WriteString("; ")
		b.WriteString(strconv.Itoa(dropped))
		b.WriteString(" dropped")
	}
	b.WriteString(": ")
	b.WriteString(strings.Join(unknown, ", "))
	return []string{b.String()}
}

// Summary 给人读的一行概览。
func (r *Report) Summary() string {
	c := r.Counts()
	return "mapped=" + strconv.Itoa(c[DispositionMapped]) +
		" preserved=" + strconv.Itoa(c[DispositionPreserved]) +
		" dropped=" + strconv.Itoa(c[DispositionDropped]) +
		" unknown=" + strconv.Itoa(len(r.Unknown()))
}

// Merge 把另一份报告的条目并入，已存在的名字保持不变。
// 用于分阶段读取（先包后部件）或多驱动产出同一报告。
func (r *Report) Merge(other *Report) {
	if r == nil || other == nil {
		return
	}
	for _, e := range other.entries {
		if _, ok := r.Get(e.Name); ok {
			continue
		}
		if r.index == nil {
			r.index = make(map[string]int)
		}
		r.index[e.Name] = len(r.entries)
		r.entries = append(r.entries, e)
	}
}

// reportKey 是报告挂在 model.Workbook.Extensions 上时用的键。
//
// 加包名前缀是为了避免与驱动自己放的扩展键碰撞。
const reportKey = "excel/preserve-report"

// AttachTo 把报告挂到工作簿上，随 Workbook 一起传递。
//
// Driver.Open 的签名只有 (*Workbook, error)，报告没有别的通道能到达
// 根包与调用方，而 §16 的转换报告又必须在写入阶段拿得到它。
// Extensions 正是为这类格式侧附加信息准备的字段。
func (r *Report) AttachTo(wb *model.Workbook) {
	if r == nil || wb == nil {
		return
	}
	if wb.Extensions == nil {
		wb.Extensions = make(map[string]any)
	}
	wb.Extensions[reportKey] = r
}

// ReportOf 取出读取阶段的保真报告。
// 不是由本框架读取、或该格式尚无报告时返回 nil。
func ReportOf(wb *model.Workbook) *Report {
	if wb == nil || wb.Extensions == nil {
		return nil
	}
	r, _ := wb.Extensions[reportKey].(*Report)
	return r
}
