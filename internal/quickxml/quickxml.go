// Package quickxml 是面向 OOXML 部件热路径的字节级 XML 事件解码器。
//
// 存在意义（性能立项实测）：worksheet 部件占账单类文件 95%+ 的字节，
// encoding/xml 的 Token()+接口装箱在 100 万行表上单空转就要 7.2s，
// 换掉 tokenizer 本身是唯一能进 3s 档的路。
//
// 与 encoding/xml 的口径对齐：
//   - 自闭合标签发出 Start→End 两个事件（skipElement 的深度逻辑可平移）；
//   - Name/Attr 键剥命名空间前缀，比较一律对 local name；
//   - 文本实体解码（含 \r\n→\n 行尾归一），未知命名实体原样透传，
//     对齐现状 Strict=false 的宽容口径；
//   - CDATA 内容作为 Text 事件发出（不解释实体）；注释、PI、DOCTYPE 静默跳过；
//   - 流正常结束 Next 返回 io.EOF。
//
// 契约：Name()/Attr()/Bytes()/Attrs() 返回的切片只存活到下一次 Next()。
// 调用方必须在事件内把需要的值转成本地类型（int/float/string），不得持有。
//
// 冷部件（workbook/styles/sharedStrings/rels）体量小，继续用 encoding/xml，
// 两套工具在 internal/ooxml 里以 Q 后缀区分，勿混用。
package quickxml

import (
	"bytes"
	"errors"
	"fmt"
	"io"
)

// Op 是事件类型。
type Op uint8

const (
	OpStart Op = iota + 1 // 开始标签（或自闭合的前半）
	OpEnd                 // 结束标签（自闭合由下一次 Next 补发）
	OpText                // 字符数据（实体已解码）
)

// maxTokenSize 是单 token（整个标签或一段连续文本/注释）的字节上限：
// 挡 sqref 巨属性与畸形文件把缓冲无限撑爆。超限按损坏处理。
const maxTokenSize = 16 << 20

// KV 是一条属性。仅在对应 OpStart 事件期间有效。
type KV struct {
	Key, Val []byte
}

// Dec 是流式 pull 解码器。非并发安全。
type Dec struct {
	r     io.Reader
	buf   []byte
	pos   int // 未消费数据起点
	hi    int // buf 有效长度
	eof   bool
	lastE error

	name    []byte // 当前事件名（nameBuf 上的副本，已剥前缀）
	nameBuf []byte
	attrs   []KV
	attrScr []byte // 属性名/值落地暂存（剥前缀+实体解码后）
	decBuf  []byte // 实体解码中转
	text    []byte // OpText 载荷
	scratch []byte // 文本实体解码暂存

	stackBuf  []byte // 深度校验栈：名字连续拼接
	stackLens []int  // 各层名字长度

	pendingEnd bool // 自闭合待补发的 End

	maxTok int
}

// New 构造解码器。bufSize 为读窗口初值（worksheet 用 128<<10），过小会放大 refill 开销。
func New(r io.Reader, bufSize int) *Dec {
	if bufSize < 64 {
		bufSize = 64
	}
	return &Dec{
		r:      r,
		buf:    make([]byte, bufSize),
		maxTok: maxTokenSize,
	}
}

// Next 推进到下一个事件。流正常耗尽返回 (0, io.EOF)。
func (d *Dec) Next() (Op, error) {
	if d.pendingEnd {
		d.pendingEnd = false
		d.attrs = d.attrs[:0] // 与 readEnd/emitText 一致：保底层数组，勿置 nil。
		return OpEnd, nil
	}
	for {
		if d.pos >= d.hi && !d.extend() {
			if d.lastE != nil {
				return 0, d.lastE
			}
			if n := len(d.stackLens); n > 0 {
				l := d.stackLens[n-1]
				return 0, fmt.Errorf("quickxml: unexpected EOF inside <%s>", d.stackBuf[len(d.stackBuf)-l:])
			}
			return 0, io.EOF
		}
		if d.buf[d.pos] != '<' {
			return d.readText()
		}
		for d.pos+1 >= d.hi && d.extend() {
		}
		if d.pos+1 >= d.hi {
			return 0, d.unexpected()
		}
		switch d.buf[d.pos+1] {
		case '/':
			return d.readEnd()
		case '!':
			op, emit, err := d.readBang()
			if err != nil {
				return 0, err
			}
			if emit {
				return op, nil
			}
		case '?':
			if err := d.skipTo([]byte("?>")); err != nil {
				return 0, err
			}
		default:
			return d.readStart()
		}
	}
}

// Name 返回当前 Start/End 事件的 local 名（剥命名空间前缀）。
func (d *Dec) Name() []byte { return d.name }

// Bytes 返回 OpText 事件的解码后文本。
func (d *Dec) Bytes() []byte { return d.text }

// Attrs 返回当前 Start 事件的全部属性（键已剥前缀；同名保留全部）。
func (d *Dec) Attrs() []KV { return d.attrs }

// Attr 按 local 名取属性值；缺失返回 nil。
func (d *Dec) Attr(name string) []byte {
	for _, a := range d.attrs {
		if string(a.Key) == name {
			return a.Val
		}
	}
	return nil
}

// Close 预留接口，当前无系统资源需要释放。
func (d *Dec) Close() error { return nil }

// ---- 事件读取 ----

func (d *Dec) readText() (Op, error) {
	i := d.pos
	for {
		for ; i < d.hi; i++ {
			if d.buf[i] == '<' {
				raw := d.buf[d.pos:i]
				d.pos = i
				return d.emitText(raw, false)
			}
		}
		if d.tokenLen(i) {
			return 0, fmt.Errorf("quickxml: text segment exceeds %d bytes", d.maxTok)
		}
		advance := i - d.pos
		if !d.extend() {
			break // 流结束：吐出尾段文本，下次 Next 报 EOF。
		}
		i = advance
	}
	raw := d.buf[d.pos:d.hi]
	d.pos = d.hi
	return d.emitText(raw, false)
}

func (d *Dec) readStart() (Op, error) {
	gt, err := d.findTagEnd(d.pos + 1)
	if err != nil {
		return 0, err
	}
	content := d.buf[d.pos+1 : gt]
	d.pos = gt + 1
	return d.emitTag(content)
}

func (d *Dec) readEnd() (Op, error) {
	gt, err := d.findFrom(d.pos+2, func(c byte) bool { return c == '>' })
	if err != nil {
		return 0, err
	}
	raw := bytes.TrimSpace(d.buf[d.pos+2 : gt])
	d.pos = gt + 1
	name := localOf(raw)

	// 深度配对校验：结束标签必须对上最近的开始标签。
	if len(d.stackLens) == 0 {
		return 0, fmt.Errorf("quickxml: unexpected closing tag </%s>", name)
	}
	n := d.stackLens[len(d.stackLens)-1]
	open := d.stackBuf[len(d.stackBuf)-n:]
	d.stackBuf = d.stackBuf[:len(d.stackBuf)-n]
	d.stackLens = d.stackLens[:len(d.stackLens)-1]
	if !bytes.Equal(open, name) {
		return 0, fmt.Errorf("quickxml: mismatched closing tag </%s>, expected </%s>", name, open)
	}
	d.nameBuf = append(d.nameBuf[:0], name...)
	d.name = d.nameBuf
	d.attrs = d.attrs[:0] // 保底层数组，勿置 nil（否则下个开始标签重新分配）。
	d.text = nil
	return OpEnd, nil
}

// emitText 产出文本事件：含实体或 \r 时解码进 scratch，否则零拷贝直出。
func (d *Dec) emitText(raw []byte, cdata bool) (Op, error) {
	if !cdata && (bytes.IndexByte(raw, '&') >= 0 || bytes.IndexByte(raw, '\r') >= 0) {
		d.scratch = decodeEntities(d.scratch[:0], raw)
		d.text = d.scratch
	} else {
		d.text = raw
	}
	d.attrs = d.attrs[:0] // 同上：保留容量，不置 nil。
	return OpText, nil
}

// emitTag 解析标签内容并产出 OpStart（自闭合置 pendingEnd，End 由下次 Next 补发）。
func (d *Dec) emitTag(content []byte) (Op, error) {
	self := false
	// 手带去首尾空白，避开 bytes.TrimRight/TrimLeft 的 makeASCIISet 分配。
	end := len(content)
	for end > 0 && isWS(content[end-1]) {
		end--
	}
	if end > 0 && content[end-1] == '/' {
		self = true
		end--
		for end > 0 && isWS(content[end-1]) {
			end--
		}
	}
	content = content[:end]
	i0 := 0
	for i0 < len(content) && isWS(content[i0]) {
		i0++
	}
	if i0 == len(content) {
		return 0, errors.New("quickxml: empty tag name")
	}

	// 名字：到第一个空白或 '/'。
	nEnd := len(content)
	for i := i0; i < len(content); i++ {
		if isWS(content[i]) || content[i] == '/' {
			nEnd = i
			break
		}
	}
	name := localOf(content[i0:nEnd])
	d.nameBuf = append(d.nameBuf[:0], name...)
	d.name = d.nameBuf

	// 属性区。
	d.attrs = d.attrs[:0]
	d.attrScr = d.attrScr[:0]
	p := nEnd
	for p < len(content) {
		for p < len(content) && isWS(content[p]) {
			p++
		}
		if p >= len(content) {
			break
		}
		if content[p] == '/' { // 中段 '/'（如 "<br />" 的残余）：自闭合标记。
			self = true
			p++
			continue
		}
		ks := p
		for p < len(content) && !isWS(content[p]) && content[p] != '=' && content[p] != '/' {
			p++
		}
		key := content[ks:p]
		if p == ks {
			return 0, fmt.Errorf("quickxml: bad attribute near %q", snippet(content[ks:]))
		}
		for p < len(content) && isWS(content[p]) {
			p++
		}
		if p >= len(content) || content[p] != '=' {
			return 0, fmt.Errorf("quickxml: attribute %q missing '='", key)
		}
		p++
		for p < len(content) && isWS(content[p]) {
			p++
		}
		if p >= len(content) {
			return 0, fmt.Errorf("quickxml: attribute %q missing value", key)
		}
		q := content[p]
		if q != '"' && q != '\'' {
			return 0, fmt.Errorf("quickxml: unquoted attribute value for %q", key)
		}
		vs := p + 1
		ve := vs
		for ve < len(content) && content[ve] != q {
			ve++
		}
		if ve >= len(content) {
			return 0, fmt.Errorf("quickxml: unterminated value for attribute %q", key)
		}
		val := content[vs:ve]
		p = ve + 1

		// 键值都落进 attrScr（事件期内有效）；含实体的值先解码。
		// xmlns/xml 保留前缀不参与命名空间解析，不剥（剥了会把 xmlns:x
		// 变成假属性 x、xml:id 变成裸 id，与 stdlib 口径对不上）。
		keyLocal := key
		if !isReservedNS(key) {
			keyLocal = localOf(key)
		}
		d.attrScr = append(d.attrScr, keyLocal...)
		kStart := len(d.attrScr) - len(keyLocal)
		if bytes.IndexByte(val, '&') >= 0 {
			d.decBuf = decodeEntities(d.decBuf[:0], val)
			val = d.decBuf
		}
		d.attrScr = append(d.attrScr, val...)
		d.attrs = append(d.attrs, KV{
			Key: d.attrScr[kStart : kStart+len(keyLocal)],
			Val: d.attrScr[len(d.attrScr)-len(val):],
		})
	}

	if !self {
		d.stackBuf = append(d.stackBuf, name...)
		d.stackLens = append(d.stackLens, len(name))
	}
	d.pendingEnd = self
	d.text = nil
	return OpStart, nil
}

// readBang 处理 "<!" 开头的四分支：注释/CDATA/DOCTYPE。
// emit=true 表示产出了文本事件（CDATA），否则调用方继续找下一个事件。
func (d *Dec) readBang() (Op, bool, error) {
	for d.pos+9 > d.hi && d.extend() {
	}
	win := d.buf[d.pos:min(d.pos+9, d.hi)]
	switch {
	case len(win) >= 4 && bytes.HasPrefix(win, []byte("<!--")):
		return 0, false, d.skipTo([]byte("-->"))
	case len(win) >= 9 && bytes.HasPrefix(win, []byte("<![CDATA[")):
		// 用 findSeq 而非 indexTo：后者是丢弃式扫描，跨缓冲时会把
		// "<![CDATA[" 头与正文前缀一并扔掉，导致 body 静默错切；且不扩容
		// 使 maxTok 守卫永不触发。findSeq 保住 d.pos 起点、按 extend 扩容，
		// 使 CDATA 正文完整可读且受 16MB 单 token 上限约束。
		j, err := d.findSeq(d.pos+9, []byte("]]>"))
		if err != nil {
			return 0, false, err
		}
		body := d.buf[d.pos+9 : j]
		d.pos = j + 3
		op, e := d.emitText(body, true)
		return op, true, e
	default:
		return 0, false, d.skipDoctype()
	}
}

// skipDoctype 跳过 <!...>：容忍内部子集 [ … ] 里出现的 '>'，
// 只有在方括号外遇到的 '>' 才算结束（Excel 产物不含 DOCTYPE，此处仅防呆）。
func (d *Dec) skipDoctype() error {
	inSubset := false
	i := d.pos + 2
	for {
		j, err := d.findFrom(i, func(c byte) bool { return c == '>' || c == '[' || c == ']' })
		if err != nil {
			return err
		}
		switch d.buf[j] {
		case '[':
			inSubset = true
		case ']':
			inSubset = false
		case '>':
			if !inSubset {
				d.pos = j + 1
				return nil
			}
		}
		i = j + 1
	}
}

// ---- 缓冲窗口 ----

// readMore 至少再读 1 字节进窗口尾（仅当尾部有空间）。false 表示本窗内读不到更多。
func (d *Dec) readMore() bool {
	if !d.eof && d.hi < len(d.buf) {
		n, err := d.r.Read(d.buf[d.hi:])
		d.hi += n
		if n > 0 {
			return true
		}
		if err == io.EOF {
			d.eof = true
		} else if err != nil {
			d.eof = true
			d.lastE = err
		}
	}
	return false
}

// extend 把未消费数据挪到窗口头再读；窗口已满时按需扩容（封顶 maxTok）。
// 找到新数据返回 true。满窗口且读到封顶后不再扩容，调用方据 token 长度判超限。
func (d *Dec) extend() bool {
	if d.pos > 0 {
		copy(d.buf, d.buf[d.pos:d.hi])
		d.hi -= d.pos
		d.pos = 0
	}
	if d.hi == len(d.buf) && len(d.buf) < d.maxTok {
		size := min(2*len(d.buf), d.maxTok)
		nb := make([]byte, size)
		copy(nb, d.buf[:d.hi])
		d.buf = nb
	}
	return d.readMore()
}

// tokenLen 报告当前 token 已占的窗口字节数（pos 起算）。
func (d *Dec) tokenLen(i int) bool { return i-d.pos >= d.maxTok }

// findFrom 从 from 起按谓词找；跨缓冲时保持逻辑游标连续。
func (d *Dec) findFrom(from int, want func(byte) bool) (int, error) {
	i := from
	for {
		for ; i < d.hi; i++ {
			if want(d.buf[i]) {
				return i, nil
			}
		}
		if d.tokenLen(i) {
			return 0, fmt.Errorf("quickxml: token exceeds %d bytes", d.maxTok)
		}
		advance := i - d.pos
		if !d.extend() {
			return 0, d.stallErr()
		}
		i = min(advance, d.hi) // extend 压缩后 pos=0，token 起点即窗口头
	}
}

// stallErr 报告扫描停摆的结局：流真断了是截断；只是撞满 maxTok 窗口
// 还读不到终止符，按单 token 超限的损坏报出。
func (d *Dec) stallErr() error {
	if d.eof {
		return d.unexpected()
	}
	return fmt.Errorf("quickxml: token exceeds %d bytes", d.maxTok)
}

// findTagEnd 从 from 起找标签收尾 '>'，跳过引号内的 '>'。
func (d *Dec) findTagEnd(from int) (int, error) {
	i := from
	var q byte
	for {
		for ; i < d.hi; i++ {
			c := d.buf[i]
			if q != 0 {
				if c == q {
					q = 0
				}
				continue
			}
			switch c {
			case '\'', '"':
				q = c
			case '>':
				if d.tokenLen(i) {
					return 0, fmt.Errorf("quickxml: tag exceeds %d bytes", d.maxTok)
				}
				return i, nil
			}
		}
		if d.tokenLen(i) {
			return 0, fmt.Errorf("quickxml: tag exceeds %d bytes", d.maxTok)
		}
		advance := i - d.pos
		if !d.extend() {
			return 0, d.stallErr()
		}
		i = advance // extend 后已扫区间恰为 buf[0:advance]，q 状态直接续用。
	}
}

// findSeq 从 from 起找 seq 首次出现的下标（跨缓冲安全）。
// 与 indexTo 的区别：走 extend 保住 [d.pos, ...) 全部内容并按需扩容，
// 供 CDATA 这类找到结束符后还要回头读正文的场合使用；受 maxTok 封顶。
func (d *Dec) findSeq(from int, seq []byte) (int, error) {
	i := from
	for {
		for ; i+len(seq) <= d.hi; i++ {
			if d.buf[i] == seq[0] && bytes.HasPrefix(d.buf[i:], seq) {
				return i, nil
			}
		}
		if d.tokenLen(i) {
			return 0, fmt.Errorf("quickxml: token exceeds %d bytes", d.maxTok)
		}
		advance := i - d.pos
		if !d.extend() {
			return 0, d.stallErr()
		}
		i = advance // extend 后已扫区间为 buf[0:advance]，seq 跨界的尾巴仍在缓冲内续配
	}
}

// indexTo 从 d.pos 起找 seq 首次出现的下标（跨缓冲安全）。
func (d *Dec) indexTo(seq []byte) (int, error) {
	for {
		if j := bytes.Index(d.buf[d.pos:d.hi], seq); j >= 0 {
			return d.pos + j, nil
		}
		if d.hi-d.pos >= d.maxTok {
			return 0, fmt.Errorf("quickxml: token exceeds %d bytes", d.maxTok)
		}
		// 保留 seq 长度的尾巴防跨界漏配，再补数据。
		keep := max(d.hi-len(seq)+1, d.pos)
		if keep > 0 {
			copy(d.buf, d.buf[keep:d.hi])
			d.hi -= keep
			d.pos = 0
		}
		if !d.readMore() {
			return 0, d.unexpected()
		}
	}
}

// skipTo 丢弃数据直到 seq 出现（含 seq 本身）。
func (d *Dec) skipTo(seq []byte) error {
	j, err := d.indexTo(seq)
	if err != nil {
		return err
	}
	d.pos = j + len(seq)
	return nil
}

// unexpected 统一构造"元素没读完流就断了"的错误（对齐 ooxml 的截断判定）。
func (d *Dec) unexpected() error {
	if d.lastE != nil {
		err := d.lastE
		d.lastE = nil
		return err
	}
	return io.ErrUnexpectedEOF
}

// ---- 小工具 ----

func isWS(c byte) bool { return c == ' ' || c == '\t' || c == '\n' || c == '\r' }

// isReservedNS 报告属性键是否属于 xmlns/xml 保留前缀（不剥）。
func isReservedNS(b []byte) bool {
	return bytes.HasPrefix(b, []byte("xmlns")) && (len(b) == 5 || b[5] == ':') ||
		bytes.HasPrefix(b, []byte("xml")) && len(b) > 3 && b[3] == ':'
}

// localOf 剥命名空间前缀（取最后一个 ':' 之后）。
func localOf(b []byte) []byte {
	if i := bytes.LastIndexByte(b, ':'); i >= 0 {
		return b[i+1:]
	}
	return b
}

func snippet(b []byte) string {
	if len(b) > 32 {
		return string(b[:32]) + "…"
	}
	return string(b)
}
