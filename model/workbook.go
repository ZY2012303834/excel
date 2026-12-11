package model

import (
	"io"
	"math"
	"strings"
	"time"

	excelerr "github.com/ZY2012303834/excel/errors"
)

// DateSystem 是日期的基准纪元。
type DateSystem uint8

const (
	Date1900 DateSystem = iota
	Date1904
)

// String 返回纪元名称。
func (d DateSystem) String() string {
	if d == Date1904 {
		return "1904"
	}
	return "1900"
}

// Workbook 是跨格式统一的工作簿模型，也是所有格式驱动的唯一交换媒介。
//
// 转换链路恒为：source.Reader -> Workbook -> target.Writer，
// 因此不需要为 N 种格式实现 N*(N-1) 套两两转换逻辑。
//
// 并发约定：Workbook 不是并发安全的，多 goroutine 读写需调用方自行加锁。
type Workbook struct {
	Sheets     []*Sheet
	Styles     *StyleTable
	Properties Properties

	DateSystem   DateSystem
	SourceFormat Format

	// CalcMode 是文件声明的重算方式："auto"、"manual"、"iterative"。
	// 空串表示文件没说过（OOXML 无 calcPr，或 BIFF 未写全局计算记录），
	// 与显式的 "auto" 不同：前者不能用来判定"用户手设过手动重算"。
	// FullCalcOnLoad 要求打开时整簿重算一次，改动公式后必须原样带回，
	// 否则回写的文件会带着过期的缓存值被直接使用。
	CalcMode       string
	FullCalcOnLoad bool

	// RawParts 承载无法映射到统一模型的原始部件（VBA、customXml、
	// externalLinks、未知 XML 等），是往返保真的关键。
	RawParts *PartStore

	DefinedNames []DefinedName
	Protection   *WorkbookProtection

	// Warnings 记录读取阶段的非致命问题（如共享公式从属格未展开、
	// 图表表以空表占位）。它们不是错误：文件能读出来，但调用方
	// 需要知道哪些信息是近似的。跨格式转换时由 ConvertReport 汇总。
	Warnings []string

	// Dirty 表示工作簿级的结构被改动过：表清单、定义名、保护、
	// 文档属性、计算设置。它与 Sheet.Dirty、Styles.Dirty 一起构成
	// 写侧「原字节回写还是模型重建」的仲裁依据（见 §13）。
	//
	// 判定口径是「自 MarkClean 以来有没有经由本包方法改过」：
	// 直接给导出字段赋值不会被追踪 —— 本模型的字段刻意全部导出
	// （§19 第 1 条），库无从拦截。需要绕过方法改字段时自行调
	// MarkDirty；PreserveBestEffort 下漏标只会少留一份原字节，
	// 不会丢用户的改动，因为只有「重建必丢」的部件才看这个标记。
	Dirty bool

	Extensions map[string]any

	// closers 按加入顺序记录需要随工作簿一起释放的资源。
	closers []io.Closer
}

// Properties 是文档属性（对应 OOXML 的 docProps 与 BIFF 的 USERTYPE 记录）。
type Properties struct {
	Title          string
	Subject        string
	Creator        string
	Keywords       string
	Description    string
	LastModifiedBy string
	Created        time.Time
	Modified       time.Time
	Category       string
	Comments       string
	Identifier     string
	Version        string
	ContentStatus  string
	Language       string
	Raw            map[string]string
}

// WorkbookProtection 是工作簿级保护设置。
type WorkbookProtection struct {
	LockStructure bool
	LockWindows   bool
	PasswordSet   bool
	Hash          uint16
	salt          uint16
}

// SheetProtection 是工作表级保护设置。
type SheetProtection struct {
	PasswordSet      bool
	Scenario         bool
	Object           bool
	FormatCells      bool
	FormatColumns    bool
	FormatRows       bool
	InsertColumns    bool
	InsertRows       bool
	InsertHyperlinks bool
	DeleteColumns    bool
	DeleteRows       bool
	SelectLocked     bool
	SelectUnlocked   bool
	Sort             bool
	AutoFilter       bool
	PivotTables      bool
	Hash             uint16
}

// NewWorkbook 创建带默认样式表的空工作簿。
func NewWorkbook() *Workbook {
	return &Workbook{
		Styles:     NewStyleTable(),
		DateSystem: Date1900,
		RawParts:   NewPartStore(),
		Extensions: make(map[string]any),
	}
}

// SheetCount 返回工作表数量。
func (w *Workbook) SheetCount() int {
	if w == nil {
		return 0
	}
	return len(w.Sheets)
}

// Sheet 按下标取工作表。
func (w *Workbook) Sheet(i int) (*Sheet, error) {
	if w == nil || i < 0 || i >= len(w.Sheets) {
		return nil, excelerr.OutOfRange("sheet index", i, len(w.Sheets)-1)
	}
	return w.Sheets[i], nil
}

// SheetByName 按名称取工作表，名称大小写不敏感（与 Excel 一致）。
func (w *Workbook) SheetByName(name string) (*Sheet, error) {
	if w == nil {
		return nil, excelerr.New(excelerr.CodeInvalidSheetName, "workbook is nil")
	}
	for _, s := range w.Sheets {
		if strings.EqualFold(s.Name, name) {
			return s, nil
		}
	}
	return nil, excelerr.New(excelerr.CodeInvalidSheetName, "sheet not found: "+name)
}

// SheetNames 按顺序返回全部工作表名。
func (w *Workbook) SheetNames() []string {
	if w == nil {
		return nil
	}
	out := make([]string, len(w.Sheets))
	for i, s := range w.Sheets {
		out[i] = s.Name
	}
	return out
}

// AddSheet 追加一个命名唯一的工作表。
func (w *Workbook) AddSheet(name string) (*Sheet, error) {
	if err := validateSheetName(name); err != nil {
		return nil, err
	}
	for _, s := range w.Sheets {
		if strings.EqualFold(s.Name, name) {
			return nil, excelerr.New(excelerr.CodeInvalidSheetName, "duplicate sheet name: "+name)
		}
	}
	s := NewSheet(name, len(w.Sheets))
	// 新建的表没有对应原部件，workbook.xml 与关系表必须重建。
	s.Dirty = true
	w.Dirty = true
	w.Sheets = append(w.Sheets, s)
	return s, nil
}

// AddSheetWithStore 追加使用指定行存储的工作表。
func (w *Workbook) AddSheetWithStore(name string, store RowStore) (*Sheet, error) {
	s, err := w.AddSheet(name)
	if err != nil {
		return nil, err
	}
	if store != nil {
		s.Rows = store
	}
	return s, nil
}

// RemoveSheet 按下标删除工作表，并保持剩余表的 Index 连续。
func (w *Workbook) RemoveSheet(i int) error {
	s, err := w.Sheet(i)
	if err != nil {
		return err
	}
	if len(w.Sheets) == 1 {
		return excelerr.New(excelerr.CodeInvalidSheetName, "cannot remove the only sheet")
	}
	// 删表改变了表清单与 rId 分配，簿级部件不能再按原字节带回。
	w.Dirty = true
	w.Sheets = append(w.Sheets[:i], w.Sheets[i+1:]...)
	for idx, sh := range w.Sheets {
		sh.Index = idx
	}
	if s.Rows != nil {
		return s.Rows.Close()
	}
	return nil
}

// MarkDirty 显式声明工作簿级内容已被改动。
//
// 绕过本包方法直接写导出字段时调用它，让写侧放弃按原字节回写。
// 簿级改动通常连带 workbook.xml 与 docProps 一起失效，因此这里
// 一并把每张表标脏：宁可少留一份原字节，不要拿旧字节盖掉用户的改动。
func (w *Workbook) MarkDirty() {
	if w == nil {
		return
	}
	w.Dirty = true
	for _, sh := range w.Sheets {
		if sh != nil {
			sh.Dirty = true
		}
	}
	if w.Styles != nil {
		w.Styles.Dirty = true
	}
}

// MarkClean 把整簿的脏度清零，建立「原字节回写」的基线。
//
// 读取链路末尾会调一次，因此写侧看到的 Dirty 只反映打开之后的改动。
// 反过来，构造模型时（读侧 Intern 样式、SetCell 建格）会把脏度置上，
// 不在读取结束时清零的话，保真路径等于永远走不到。
func (w *Workbook) MarkClean() {
	if w == nil {
		return
	}
	w.Dirty = false
	for _, sh := range w.Sheets {
		if sh != nil {
			sh.Dirty = false
		}
	}
	if w.Styles != nil {
		w.Styles.Dirty = false
	}
}

// AnySheetDirty 报告是否有任意一张表被改动过。
//
// sharedStrings.xml 由全表文本聚合而成，单表脏就会让整表脏，
// 写侧需要的是这个聚合判定而不是逐表判定。
func (w *Workbook) AnySheetDirty() bool {
	if w == nil {
		return false
	}
	for _, sh := range w.Sheets {
		if sh != nil && sh.Dirty {
			return true
		}
	}
	return false
}

// SetCloser 注入需要随 Workbook 一起释放的底层资源。
//
// 多次调用是叠加而不是覆盖：读取链路天然是分层的（磁盘句柄 →
// OPC 包 → 行存储），覆盖会让最外层的文件句柄泄漏。
// 释放按加入的反序进行，与 defer 的直觉一致：后注入的先释放。
func (w *Workbook) SetCloser(c io.Closer) {
	if w == nil || c == nil {
		return
	}
	w.closers = append(w.closers, c)
}

// AddWarning 追加一条读取警告。重复文本只记一次，
// 因为逐单元格、逐行触发的同类问题会成百上千条。
func (w *Workbook) AddWarning(msg string) {
	if w == nil || msg == "" {
		return
	}
	for _, exist := range w.Warnings {
		if exist == msg {
			return
		}
	}
	w.Warnings = append(w.Warnings, msg)
}

// Close 只释放底层资源（临时文件、zip reader、文件句柄等），
// 不影响已经解析出来的内存数据。重复调用安全。
//
// 但写出会受影响：未修改部件是靠"按原字节回写"保住保真度的，
// 而那些字节在真正用到之前不进内存，正是从这个句柄按需读的。
// 因此 Close 之后还要写回原文件，请走根包的 Save/SaveAs：
// 它们会把字节全部写完再释放句柄，不等这一步就只剩模型重建可用。
func (w *Workbook) Close() error {
	if w == nil || len(w.closers) == 0 {
		return nil
	}
	var first error
	for i := len(w.closers) - 1; i >= 0; i-- {
		if err := w.closers[i].Close(); err != nil && first == nil {
			first = err
		}
	}
	w.closers = nil
	return first
}

// CellCount 统计实际存在的单元格数量（跳过 nil 槽位），
// 供 WithMaxCells 资源上限检查使用。
func (w *Workbook) CellCount() int {
	if w == nil {
		return 0
	}
	n := 0
	for _, s := range w.Sheets {
		n += s.CellCount()
	}
	return n
}

// 日期序列号换算。
//
// 1900 系统含 Lotus 1-2-3 遗留缺陷：序列号 60 对应并不存在的 1900-02-29。
// 因此序列号 > 60 时基准日需回退一天，否则会比 Excel 多算一天。
const (
	serialEpoch1900 = 1899 // 序列号 1 = 1900-01-01
	serialEpoch1904 = 1904 // 序列号 0 = 1904-01-01
	lotusBugSerial  = 60
)

// SerialToTime 把 Excel 序列号按工作簿日期系统换算为时间（UTC）。
func (w *Workbook) SerialToTime(serial float64) time.Time {
	return SerialToTime(serial, w.dateSystem())
}

// TimeToSerial 把时间换算为 Excel 序列号。
func (w *Workbook) TimeToSerial(t time.Time) float64 {
	return TimeToSerial(t, w.dateSystem())
}

func (w *Workbook) dateSystem() DateSystem {
	if w == nil {
		return Date1900
	}
	return w.DateSystem
}

// SerialToTime 的包级实现，供尚未构造出 Workbook 的驱动使用。
func SerialToTime(serial float64, ds DateSystem) time.Time {
	if ds == Date1904 {
		base := time.Date(serialEpoch1904, time.January, 1, 0, 0, 0, 0, time.UTC)
		return addSerial(base, serial)
	}
	whole := int64(serial)
	if whole < 0 {
		whole = 0
	}
	switch {
	case whole == lotusBugSerial:
		// 1900-02-29 不存在，退回 02-28，与 Excel 的显示保持一致。
		base := time.Date(serialEpoch1900, time.December, 31, 0, 0, 0, 0, time.UTC)
		return addSerial(base, serial-1)
	case whole > lotusBugSerial:
		base := time.Date(serialEpoch1900, time.December, 30, 0, 0, 0, 0, time.UTC)
		return addSerial(base, serial)
	default:
		base := time.Date(serialEpoch1900, time.December, 31, 0, 0, 0, 0, time.UTC)
		return addSerial(base, serial)
	}
}

func addSerial(base time.Time, offset float64) time.Time {
	whole := int64(offset)
	frac := offset - float64(whole)
	if frac < 0 {
		frac = 0
	}
	t := base.AddDate(0, 0, int(whole))
	// 序列号量级在 4~5 万时，float64 的小数位分辨率只有约 6e-7 秒，
	// 直接换算会得到 13:44:59.99999979 这样的值。这里把时间部分
	// 归整到最近微秒：现代日期的表示误差均小于 500ns，因此归整后
	// 既能还原 Excel 侧的整秒时间，也保留了有意义的亚秒信息。
	ns := math.Round(frac*float64(24*time.Hour)/1000) * 1000
	return t.Add(time.Duration(ns))
}

// TimeToSerial 的包级实现。
func TimeToSerial(t time.Time, ds DateSystem) float64 {
	u := t.UTC()
	var baseDays int64
	if ds == Date1904 {
		// 1904 系统：序列号 0 = 1904-01-01，无 Lotus 缺陷。
		baseDays = daysFromCivil(serialEpoch1904, 1, 1)
	} else {
		// 1900 系统基准取 1899-12-30，再对 1900-02-28 及以前的日期减 1，
		// 以跳过并不存在的 1900-02-29。
		baseDays = daysFromCivil(serialEpoch1900, 12, 30)
	}
	days := daysFromCivil(u.Year(), int(u.Month()), u.Day()) - baseDays
	if ds != Date1904 && days <= lotusBugSerial {
		days--
	}
	secs := u.Hour()*3600 + u.Minute()*60 + u.Second()
	frac := float64(secs)/86400 + float64(u.Nanosecond())/86400e9
	return float64(days) + frac
}

// daysFromCivil 返回给定公历日期距 1970-01-01 的天数（前为负）。
// 采用 Howard Hinnant 算法，避开 time.Duration 约 292 年的表示上限。
func daysFromCivil(year, month, day int) int64 {
	y := int64(year)
	if month <= 2 {
		y--
	}
	era := y / 400
	if era*400 > y {
		era--
	}
	yoe := y - era*400
	mp := int64(month) - 3
	if month <= 2 {
		mp = int64(month) + 9
	}
	doy := (153*mp+2)/5 + int64(day) - 1
	doo := yoe*365 + yoe/4 - yoe/100 + doy
	return era*146097 + doo - 719468
}
