package ooxml

import (
	"bufio"
	"encoding/xml"
	"io"
	"strings"

	"github.com/ZY2012303834/excel/model"
)

// Styles 是 xl/styles.xml 的解析结果。
//
// OOXML 的 cellXfs 序号与统一模型的 styleID 的关系刻意做成恒等：
// 前者按 XF 数组下标寻址，模型侧按同序 1:1 登记（见 model.StyleTable.Append），
// 这样写侧重建 styles.xml 与拷回 worksheet 的 s= 属性不会错位。
// dxfs 是另一个索引空间，单独维护在 dxfIDs。
type Styles struct {
	Table   *model.StyleTable
	xfIDs   []uint32 // cellXfs 下标 -> model styleID（恒等，保留为查表形式以兼容越界回落）
	dxfIDs  []uint32 // dxfs 下标 -> model styleID
	numFmts map[uint32]string
}

// StyleID 返回 worksheet 中 s 属性对应的模型 styleID。
// 越界时回落到 0（默认样式）并让调用方可通过 Known 判断异常。
func (s *Styles) StyleID(xfIndex uint32) uint32 {
	if s == nil || xfIndex >= uint32(len(s.xfIDs)) {
		return 0
	}
	return s.xfIDs[xfIndex]
}

// Known 报告该 XF 下标是否存在。
func (s *Styles) Known(xfIndex uint32) bool {
	return s != nil && xfIndex < uint32(len(s.xfIDs))
}

// DxfID 返回条件格式 dxfId 对应的模型 styleID。
func (s *Styles) DxfID(i uint32) (uint32, bool) {
	if s == nil || i >= uint32(len(s.dxfIDs)) {
		return 0, false
	}
	return s.dxfIDs[i], true
}

// FormatCode 返回某个 XF 下标最终生效的格式代码。
func (s *Styles) FormatCode(xfIndex uint32) string {
	if s == nil || xfIndex >= uint32(len(s.xfIDs)) {
		return ""
	}
	return s.Table.FormatCode(s.xfIDs[xfIndex])
}

// 中间记录结构：先原样收集，再统一转换，避免边读边猜。
type colorRec struct {
	set     bool
	argb    uint32
	indexed int
	theme   int
	tint    float64
	auto    bool
}

type fontRec struct {
	// set 标记本条至少解析到一个已知属性/子元素。
	// dxf 的内联字体用得到它：空 <font/> 应当当作“未声明”而不是“改成默认字体”。
	set     bool
	name    string
	size    float64
	bold    bool
	italic  bool
	strike  bool
	ul      string
	va      string
	family  int8
	charset int16
	color   colorRec
}

type fillRec struct {
	pattern string
	fg      colorRec
	bg      colorRec
}

type borderLine struct {
	style string
	color colorRec
}

type borderRec struct {
	left, right, top, bottom, diagonal borderLine
	diagonalUp, diagonalDown           bool
}

type alignRec struct {
	set             bool
	horizontal      string
	vertical        string
	indent          int
	shrinkToFit     bool
	wrapText        bool
	readingOrder    int
	textRotation    string
	justifyLastLine bool
}

type xfRec struct {
	numFmtID    uint32
	fontID      uint32
	fillID      uint32
	borderID    uint32
	quotePrefix bool
	alignment   alignRec
	locked      *bool
	hidden      *bool
	// inlineFmt 是 dxf 内联的数字格式代码。
	inlineFmt string
	// 三个 has* 字段仅用于 dxf：条件格式的 font/fill/border 不在
	// fonts/fills/borders 数组中，需要单独 Intern；
	// 主 XF 则按下标引用那三张表。
	hasFont   bool
	font      fontRec
	hasFill   bool
	fill      fillRec
	hasBorder bool
	border    borderRec
}

// ParseStyles 解析样式表。
func ParseStyles(r io.Reader) (*Styles, error) {
	dec := newDecoder(bufio.NewReader(r))
	st := &Styles{Table: model.NewStyleTable(), numFmts: make(map[uint32]string)}

	var (
		fonts   []fontRec
		fills   []fillRec
		borders []borderRec
		cellXfs []xfRec
		dxfs    []xfRec
	)

	for {
		tok, err := dec.Token()
		if err == io.EOF {
			break
		}
		if err != nil {
			return nil, wrapDecodeError(err)
		}
		start, ok := tok.(xml.StartElement)
		if !ok {
			continue
		}
		switch start.Name.Local {
		case "styleSheet":
			continue
		case "numFmts":
			if err := st.readNumFmts(dec); err != nil {
				return nil, err
			}
		case "fonts":
			if fonts, err = readContainers[fontRec](dec, "fonts", "font", readFont); err != nil {
				return nil, err
			}
		case "fills":
			if fills, err = readContainers[fillRec](dec, "fills", "fill", readFill); err != nil {
				return nil, err
			}
		case "borders":
			if borders, err = readContainers[borderRec](dec, "borders", "border", readBorder); err != nil {
				return nil, err
			}
		case "cellXfs":
			if cellXfs, err = readContainers[xfRec](dec, "cellXfs", "xf", readXf); err != nil {
				return nil, err
			}
		case "dxfs":
			if dxfs, err = readContainers[xfRec](dec, "dxfs", "dxf", readDxf); err != nil {
				return nil, err
			}
		default:
			// cellStyleXfs / cellStyles / tableStyles / colors / externalReference
			// 不参与模型样式，整段跳过。注意这里不会留原始字节：
			// 写侧靠 preserve.CoverageOf(CatStyles) == CovPartial 判定
			// "未脏就整份拷贝 styles.xml"，不需要读侧再存一份。
			if err := skipElement(dec); err != nil {
				return nil, err
			}
		}
	}

	st.build(fonts, fills, borders, cellXfs, dxfs)
	return st, nil
}

// readContainers 读取形如 <fonts><font/>...</fonts> 的容器。
// 泛型只是去掉四份重复的循环，解析函数本身仍各写各的。
func readContainers[T any](dec *xml.Decoder, container, item string, fn func(xml.StartElement, *xml.Decoder) (T, error)) ([]T, error) {
	var out []T
	for {
		tok, err := dec.Token()
		if err != nil {
			return nil, wrapDecodeError(err)
		}
		switch t := tok.(type) {
		case xml.EndElement:
			if t.Name.Local == container {
				return out, nil
			}
		case xml.StartElement:
			if t.Name.Local != item {
				if err := skipElement(dec); err != nil {
					return nil, err
				}
				continue
			}
			v, err := fn(t, dec)
			if err != nil {
				return nil, err
			}
			out = append(out, v)
		}
	}
}

func (st *Styles) readNumFmts(dec *xml.Decoder) error {
	for {
		tok, err := dec.Token()
		if err != nil {
			return wrapDecodeError(err)
		}
		switch t := tok.(type) {
		case xml.EndElement:
			if t.Name.Local == "numFmts" {
				return nil
			}
		case xml.StartElement:
			if t.Name.Local == "numFmt" {
				id := attrUint(t, "numFmtId", 0)
				code := attrString(t, "formatCode", "")
				if code != "" {
					st.numFmts[id] = code
				}
			}
			if err := skipElement(dec); err != nil {
				return err
			}
		}
	}
}

func readFont(start xml.StartElement, dec *xml.Decoder) (fontRec, error) {
	f := fontRec{size: 11, name: "Calibri"}
	for {
		tok, err := dec.Token()
		if err != nil {
			return f, wrapDecodeError(err)
		}
		switch t := tok.(type) {
		case xml.EndElement:
			if t.Name.Local == "font" {
				return f, nil
			}
		case xml.StartElement:
			switch t.Name.Local {
			case "b":
				// <b/> 与 <b val="0"/> 都合法：标签存在即加粗，val 用来显式取消。
				f.bold = attrBool(t, "val", true)
				f.set = true
			case "i":
				f.italic = attrBool(t, "val", true)
				f.set = true
			case "strike":
				f.strike = attrBool(t, "val", true)
				f.set = true
			case "u":
				f.ul = attrString(t, "val", "single")
				f.set = true
			case "vertAlign":
				f.va = attrString(t, "val", "")
				f.set = true
			case "sz":
				f.size = attrFloat(t, "val", 11)
				f.set = true
			case "name":
				f.name = attrString(t, "val", "Calibri")
				f.set = true
			case "family":
				f.family = int8(attrInt(t, "val", 0))
				f.set = true
			case "charset":
				f.charset = int16(attrInt(t, "val", 0))
				f.set = true
			case "color":
				f.color = readColor(t)
				f.set = true
			}
			if err := skipElement(dec); err != nil {
				return f, err
			}
		}
	}
}

func readFill(start xml.StartElement, dec *xml.Decoder) (fillRec, error) {
	var fl fillRec
	for {
		tok, err := dec.Token()
		if err != nil {
			return fl, wrapDecodeError(err)
		}
		switch t := tok.(type) {
		case xml.EndElement:
			if t.Name.Local == "fill" {
				return fl, nil
			}
		case xml.StartElement:
			if t.Name.Local == "patternFill" {
				fl.pattern = attrString(t, "patternType", "none")
				if err := readPatternColors(t, dec, &fl); err != nil {
					return fl, err
				}
				continue
			}
			// gradientFill 在统一模型里没有对应结构，跳过子树即可，
			// 原始 XML 由清单整段保留。
			if err := skipElement(dec); err != nil {
				return fl, err
			}
		}
	}
}

func readPatternColors(start xml.StartElement, dec *xml.Decoder, fl *fillRec) error {
	for {
		tok, err := dec.Token()
		if err != nil {
			return wrapDecodeError(err)
		}
		switch t := tok.(type) {
		case xml.EndElement:
			if t.Name.Local == "patternFill" {
				return nil
			}
		case xml.StartElement:
			switch t.Name.Local {
			case "fgColor":
				fl.fg = readColor(t)
			case "bgColor":
				fl.bg = readColor(t)
			}
			if err := skipElement(dec); err != nil {
				return err
			}
		}
	}
}

func readBorder(start xml.StartElement, dec *xml.Decoder) (borderRec, error) {
	b := borderRec{
		diagonalUp:   attrBool(start, "diagonalUp", false),
		diagonalDown: attrBool(start, "diagonalDown", false),
	}
	for {
		tok, err := dec.Token()
		if err != nil {
			return b, wrapDecodeError(err)
		}
		switch t := tok.(type) {
		case xml.EndElement:
			if t.Name.Local == "border" {
				return b, nil
			}
		case xml.StartElement:
			line := borderLine{
				style: attrString(t, "style", ""),
			}
			if err := eachChildAttrs(dec, t.Name.Local, func(child xml.StartElement) {
				if child.Name.Local == "color" {
					line.color = readColor(child)
				}
			}); err != nil {
				return b, err
			}
			switch t.Name.Local {
			case "left":
				b.left = line
			case "right":
				b.right = line
			case "top":
				b.top = line
			case "bottom":
				b.bottom = line
			case "diagonal":
				b.diagonal = line
			case "start", "end":
				// 阿拉伯语等从右到左书写的边框别名。
				if t.Name.Local == "start" {
					b.right = line
				} else {
					b.left = line
				}
			}
		}
	}
}

func readXf(start xml.StartElement, dec *xml.Decoder) (xfRec, error) {
	x := xfRec{
		numFmtID:    attrUint(start, "numFmtId", 0),
		fontID:      attrUint(start, "fontId", 0),
		fillID:      attrUint(start, "fillId", 0),
		borderID:    attrUint(start, "borderId", 0),
		quotePrefix: attrBool(start, "quotePrefix", false),
	}
	err := eachChildAttrs(dec, "xf", func(child xml.StartElement) {
		switch child.Name.Local {
		case "alignment":
			x.alignment = readAlignment(child)
		case "protection":
			locked := attrBool(child, "locked", true)
			hidden := attrBool(child, "hidden", false)
			x.locked, x.hidden = &locked, &hidden
		}
	})
	return x, err
}

func readDxf(start xml.StartElement, dec *xml.Decoder) (xfRec, error) {
	x := xfRec{}
	for {
		tok, err := dec.Token()
		if err != nil {
			return x, wrapDecodeError(err)
		}
		switch t := tok.(type) {
		case xml.EndElement:
			if t.Name.Local == "dxf" {
				return x, nil
			}
		case xml.StartElement:
			switch t.Name.Local {
			case "numFmt":
				x.inlineFmt = attrString(t, "formatCode", "")
				x.numFmtID = attrUint(t, "numFmtId", 0)
			case "font":
				// dxf 的 font/fill/border 与样式表里的同构，直接复用 reader；
				// 少数产出器会写成属性形式，补一层 apply*Attrs 兼容。
				f, err := readFont(t, dec)
				if err != nil {
					return x, err
				}
				if applyFontAttrs(&f, t) {
					x.font, x.hasFont = f, true
				}
				continue
			case "fill":
				fl, err := readFill(t, dec)
				if err != nil {
					return x, err
				}
				// Excel 在 dxf 里用 bgColor 表达填充色，并且常省略 patternType；
				// 不转成 solid+fgColor 的话条件格式的背景色会读成无填充。
				if fl.pattern == "none" && fl.bg.set {
					fl.pattern = "solid"
					fl.fg = fl.bg
				}
				x.fill, x.hasFill = fl, true
				continue
			case "border":
				bd, err := readBorder(t, dec)
				if err != nil {
					return x, err
				}
				x.border, x.hasBorder = bd, true
				continue
			case "alignment":
				x.alignment = readAlignment(t)
				x.alignment.set = true
			case "protection":
				locked := attrBool(t, "locked", true)
				hidden := attrBool(t, "hidden", false)
				x.locked, x.hidden = &locked, &hidden
			}
			if err := skipElement(dec); err != nil {
				return x, err
			}
		}
	}
}

// applyFontAttrs 读取属性写法的字体（<font b="1" sz="12"/>）。
// 返回是否至少命中一项；readFont 已经处理完子元素，两者不冲突。
func applyFontAttrs(f *fontRec, start xml.StartElement) bool {
	hit := false
	if v, ok := attr(start, "b"); ok {
		f.bold = onBool(v)
		hit = true
	}
	if v, ok := attr(start, "i"); ok {
		f.italic = onBool(v)
		hit = true
	}
	if v, ok := attr(start, "strike"); ok {
		f.strike = onBool(v)
		hit = true
	}
	if v, ok := attr(start, "u"); ok {
		f.ul = v
		hit = true
	}
	if v, ok := attr(start, "vertAlign"); ok {
		f.va = v
		hit = true
	}
	if v, ok := attr(start, "sz"); ok {
		if n, valid := parseFloat(v); valid {
			f.size = n
			hit = true
		}
	}
	if v, ok := attr(start, "name"); ok && v != "" {
		f.name = v
		hit = true
	}
	if v, ok := attr(start, "color"); ok && v != "" {
		f.color = colorRec{set: true, argb: parseARGB(v), indexed: -1, theme: -1}
		hit = true
	}
	if hit {
		f.set = true
	}
	return f.set
}

func readAlignment(start xml.StartElement) alignRec {
	return alignRec{
		set:             true,
		horizontal:      attrString(start, "horizontal", ""),
		vertical:        attrString(start, "vertical", ""),
		indent:          attrInt(start, "indent", 0),
		shrinkToFit:     attrBool(start, "shrinkToFit", false),
		wrapText:        attrBool(start, "wrapText", false),
		readingOrder:    attrInt(start, "readingOrder", 0),
		textRotation:    attrString(start, "textRotation", ""),
		justifyLastLine: attrBool(start, "justifyLastLine", false),
	}
}

// readColor 读取 OOXML 的颜色属性集合。
func readColor(start xml.StartElement) colorRec {
	return readColorMap(attrsOf(start))
}

// readColorMap 是属性字典版，供 quickxml 热栈的 sheetPr tabColor 使用
// （样式部件继续走 encoding/xml 一侧）。
func readColorMap(m attrMap) colorRec {
	c := colorRec{set: true, indexed: -1, theme: -1}
	if rgb := m.str("rgb", ""); rgb != "" {
		c.argb = parseARGB(rgb)
	}
	if v, ok := m["indexed"]; ok {
		if n, valid := parseInt(v); valid {
			c.indexed = n
		}
	}
	if v, ok := m["theme"]; ok {
		if n, valid := parseInt(v); valid {
			c.theme = n
		}
	}
	c.tint = m.floaty("tint", 0)
	if m.boolean("auto", false) {
		c.auto = true
	}
	return c
}

// parseARGB 解析 "AARRGGBB" 或 "RRGGBB"。
// 非法值（位数不对或含非十六进制字符）返回 0，等同于"未指定颜色"：
// 与 Excel 自身忽略非法 rgb 属性的行为一致，也不会伪造一个黑色。
// 刻意不做截断或补零猜测——把 "FFFFFFCC00" 这类写坏的值悄悄当成
// 某个颜色，比丢一个本来就不存在的颜色更难排查。
func parseARGB(s string) uint32 {
	s = strings.TrimSpace(strings.ToUpper(s))
	if s == "" {
		return 0
	}
	if len(s) == 6 {
		s = "FF" + s
	}
	if len(s) != 8 {
		return 0
	}
	var v uint64
	for i := 0; i < 8; i++ {
		d := s[i]
		switch {
		case d >= '0' && d <= '9':
			v = v<<4 | uint64(d-'0')
		case d >= 'A' && d <= 'F':
			v = v<<4 | uint64(d-'A'+10)
		default:
			return 0
		}
	}
	return uint32(v)
}

func (c colorRec) model() model.Color {
	if !c.set || c.auto {
		return model.AutoColor()
	}
	out := model.Color{ARGB: c.argb, Indexed: int16(c.indexed), Theme: int16(c.theme), Tint: c.tint}
	if out.Indexed < -1 {
		out.Indexed = -1
	}
	if out.Theme < -1 {
		out.Theme = -1
	}
	return out
}

func (f fontRec) model(t *model.StyleTable) uint32 {
	mf := model.Font{
		Name:    f.name,
		Size:    f.size,
		Bold:    f.bold,
		Italic:  f.italic,
		Strike:  f.strike,
		Color:   f.color.model(),
		Family:  f.family,
		Charset: f.charset,
	}
	switch strings.ToLower(f.ul) {
	case "", "none":
		mf.Underline = model.UnderlineNone
	case "double":
		mf.Underline = model.UnderlineDouble
	case "singleAccounting":
		mf.Underline = model.UnderlineSingleAccounting
	case "doubleAccounting":
		mf.Underline = model.UnderlineDoubleAccounting
	default:
		mf.Underline = model.UnderlineSingle
	}
	switch strings.ToLower(f.va) {
	case "superscript":
		mf.VerticalAlign = 1
	case "subscript":
		mf.VerticalAlign = 2
	}
	return t.InternFont(mf)
}

var patternTypes = map[string]uint8{
	"none":            model.PatternNone,
	"solid":           model.PatternSolid,
	"mediumGray":      model.PatternMediumGray,
	"darkGray":        model.PatternDarkGray,
	"lightGray":       model.PatternLightGray,
	"darkHorizontal":  model.PatternDarkHorizontal,
	"darkVertical":    model.PatternDarkVertical,
	"darkDown":        model.PatternDarkDown,
	"darkUp":          model.PatternDarkUp,
	"darkGrid":        model.PatternDarkGrid,
	"darkTrellis":     model.PatternDarkTrellis,
	"lightHorizontal": model.PatternLightHorizontal,
	"lightVertical":   model.PatternLightVertical,
	"lightDown":       model.PatternLightDown,
	"lightUp":         model.PatternLightUp,
	"lightGrid":       model.PatternLightGrid,
	"lightTrellis":    model.PatternLightTrellis,
	// 下面两项不是可选项：Excel 产出的每个文件 fills[1] 都是 gray125，
	// 漏掉它会让"无填充"与"12.5% 灰"共用一个 ID，写回时无法区分。
	"gray125":  model.PatternGray125,
	"gray0625": model.PatternGray0625,
}

var borderStyles = map[string]uint8{
	"thin":             model.BorderThin,
	"medium":           model.BorderMedium,
	"dashed":           model.BorderDashed,
	"dotted":           model.BorderDotted,
	"thick":            model.BorderThick,
	"double":           model.BorderDouble,
	"hair":             model.BorderHair,
	"mediumDashed":     model.BorderMediumDashed,
	"dashDot":          model.BorderDashDot,
	"mediumDashDot":    model.BorderMediumDashDot,
	"dashDotDot":       model.BorderDashDotDot,
	"mediumDashDotDot": model.BorderMediumDashDotDot,
	"slantDashDot":     model.BorderSlantDashDot,
}

var hAligns = map[string]uint8{
	"general":          model.HAlignGeneral,
	"left":             model.HAlignLeft,
	"center":           model.HAlignCenter,
	"right":            model.HAlignRight,
	"fill":             model.HAlignFill,
	"justify":          model.HAlignJustify,
	"centerContinuous": model.HAlignCenterContinuous,
	"distributed":      model.HAlignDistributed,
}

var vAligns = map[string]uint8{
	"top":         model.VAlignTop,
	"center":      model.VAlignCenter,
	"bottom":      model.VAlignBottom,
	"justify":     model.VAlignJustify,
	"distributed": model.VAlignDistributed,
}

func (f fillRec) model(t *model.StyleTable) uint32 {
	pattern, ok := patternTypes[f.pattern]
	if !ok {
		pattern = model.PatternNone
	}
	mf := model.Fill{Pattern: pattern, Foreground: f.fg.model(), Background: f.bg.model()}
	// OOXML 的 solid 填充把颜色写在 fgColor 上，bgColor 常写成 indexed="64"
	// （即"无"）。模型侧保留两者原样，由写入阶段决定怎么落回文件。
	return t.InternFill(mf)
}

func (b borderRec) model(t *model.StyleTable) uint32 {
	mb := model.Border{
		Left:         b.left.model(),
		Right:        b.right.model(),
		Top:          b.top.model(),
		Bottom:       b.bottom.model(),
		Diagonal:     b.diagonal.model(),
		DiagonalUp:   b.diagonalUp,
		DiagonalDown: b.diagonalDown,
	}
	return t.InternBorder(mb)
}

func (l borderLine) model() model.BorderLine {
	style, ok := borderStyles[l.style]
	if !ok {
		style = model.BorderNone
	}
	return model.BorderLine{Style: style, Color: l.color.model()}
}

func (a alignRec) model() model.Alignment {
	if !a.set {
		return model.Alignment{}
	}
	ma := model.Alignment{
		Indent:          int32(a.indent),
		ShrinkToFit:     a.shrinkToFit,
		WrapText:        a.wrapText,
		ReadingOrder:    int8(a.readingOrder),
		JustifyLastLine: a.justifyLastLine,
	}
	if v, ok := hAligns[a.horizontal]; ok {
		ma.Horizontal = v
	}
	if v, ok := vAligns[a.vertical]; ok {
		ma.Vertical = v
	}
	// textRotation="vertical" 是特殊值，等价于 255 度。
	if strings.EqualFold(a.textRotation, "vertical") {
		ma.TextRotation = 255
	} else if n, ok := parseInt(a.textRotation); ok {
		ma.TextRotation = int16(n)
	}
	return ma
}

// build 把收集到的 XF 写进 StyleTable。
func (st *Styles) build(fonts []fontRec, fills []fillRec, borders []borderRec, cellXfs, dxfs []xfRec) {
	// 每个 XF 的 FontID/FillID/BorderID 都要先转换成模型侧去重后的 ID。
	// 转换表按原下标缓存，避免同一 fontId 反复 Intern。
	fontOf := make([]uint32, len(fonts))
	for i, f := range fonts {
		fontOf[i] = f.model(st.Table)
	}
	fillOf := make([]uint32, len(fills))
	for i, f := range fills {
		fillOf[i] = f.model(st.Table)
	}
	borderOf := make([]uint32, len(borders))
	for i, b := range borders {
		borderOf[i] = b.model(st.Table)
	}

	st.xfIDs = make([]uint32, len(cellXfs))
	for i, x := range cellXfs {
		// cellXfs 必须按下标 1:1 登记，不能走 Intern 去重：
		// 两个内容相同的 xf 一旦被合并，模型 styleID 就不再等于 cellXfs 下标，
		// 而 worksheet 里的 s= 写的正是那个下标（见 model.StyleTable.Append）。
		st.xfIDs[i] = st.register(x, fontOf, fillOf, borderOf, st.Table.Append)
	}
	st.dxfIDs = make([]uint32, len(dxfs))
	for i, x := range dxfs {
		// dxfs 有自己的索引空间，不能占 cellXfs 的位置；去重后
		// 由写侧按 dxfIDs 的顺序重新吐出 <dxfs> 列表。
		st.dxfIDs[i] = st.register(x, fontOf, fillOf, borderOf, st.Table.Intern)
	}
	if len(cellXfs) == 0 {
		// 没有 cellXfs 的样式表意味着全部单元格使用默认样式，ID 0 有效。
		st.xfIDs = []uint32{0}
	}
}

func (st *Styles) register(x xfRec, fontOf, fillOf, borderOf []uint32,
	register func(model.Style) uint32) uint32 {
	s := model.Style{
		Alignment:   x.alignment.model(),
		QuotePrefix: x.quotePrefix,
	}
	// dxf 的内联定义优先；主 XF 按下标引用已转换好的 ID。
	if x.hasFont {
		s.FontID = x.font.model(st.Table)
	} else if int(x.fontID) < len(fontOf) {
		s.FontID = fontOf[x.fontID]
	}
	if x.hasFill {
		s.FillID = x.fill.model(st.Table)
	} else if int(x.fillID) < len(fillOf) {
		s.FillID = fillOf[x.fillID]
	}
	if x.hasBorder {
		s.BorderID = x.border.model(st.Table)
	} else if int(x.borderID) < len(borderOf) {
		s.BorderID = borderOf[x.borderID]
	}
	if x.locked != nil || x.hidden != nil {
		s.Protection.Locked = x.locked == nil || *x.locked
		s.Protection.Hidden = x.hidden != nil && *x.hidden
		// 元素在场就得记住：写侧省略 <protection> 等于把解锁的格子重新锁上。
		s.HasProtection = true
	}
	s.NumFmtID = x.numFmtID
	code := x.inlineFmt
	if code == "" {
		code = st.numFmts[x.numFmtID]
	}
	if code != "" {
		s.NumFmt = code
		// 自定义格式代码要登记进表，否则写入阶段无法还原 numFmts 段。
		st.Table.InternNumFmt(model.NumberFormat{ID: x.numFmtID, Code: code})
	} else if x.numFmtID >= model.NumFmtCustomFrom {
		// 自定义区（>=164）却找不到对应的 <numFmt> 定义：文件自身有问题，
		// 按 General(0) 处理，原始部件仍在 RawParts 里可查。
		// 关键：不能把内置保留区（0~163）里号表未收录的 ID（如 locale 日期
		// 27–36、50–69）也一并清零——那会在样式解析阶段就抹掉日期信息，
		// 让日期列退化成序列号；写侧重建时也会错误地吐出 numFmtId="0"。
		s.NumFmtID = 0
	}
	return register(s)
}
