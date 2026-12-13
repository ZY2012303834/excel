package quickxml

import (
	"bytes"
	"fmt"
	"io"
	"strings"
	"testing"
)

type caseRec struct {
	name string
	xml  string
	want []string // nil 表示期望报错
}

var cases = []caseRec{
	{"plain", `<a><b>x</b></a>`, []string{"S:a", "S:b", "T:x", "E:b", "E:a"}},
	{"selfClosing", `<r><c/><c/></r>`, []string{"S:r", "S:c", "E:c", "S:c", "E:c", "E:r"}},
	{"selfClosingSpace", `<r><c /></r>`, []string{"S:r", "S:c", "E:c", "E:r"}},
	{"prefix", `<x:a xmlns:x="u"><x:b k="v"/></x:a>`, []string{"S:a", "S:b k=\"v\"", "E:b", "E:a"}},
	{"singleQuote", `<c r='B2' s='3'/>`, []string{"S:c r=\"B2\" s=\"3\"", "E:c"}},
	{"gtInQuote", `<a v="a>b">t</a>`, []string{"S:a v=\"a>b\"", "T:t", "E:a"}},
	{"ltInQuote", `<a v="x&lt;y"/>`, []string{"S:a v=\"x<y\"", "E:a"}},
	{"namedEntities", `<t>&quot;&apos;&amp;&lt;&gt;</t>`, []string{"S:t", "T:\"'&<>", "E:t"}},
	{"numericEntities", `<t>&#65;&#x41;&#20320;</t>`, []string{"S:t", "T:AA你", "E:t"}},
	{"badNumericPassthrough", `<t>&#xD800;</t>`, []string{"S:t", "T:\uFFFD", "E:t"}},
	{"unknownEntityPassthrough", `<t>a&nbsp;b</t>`, []string{"S:t", "T:a&nbsp;b", "E:t"}},
	{"bareAmpPassthrough", `<t>x & y</t>`, []string{"S:t", "T:x & y", "E:t"}},
	{"crlfNormalize", "<t>a\r\nb\rc</t>", []string{"S:t", "T:a\nb\nc", "E:t"}},
	{"cdata", `<t><![CDATA[a<b>&amp;]]></t>`, []string{"S:t", "T:a<b>&amp;", "E:t"}},
	{"comment", `<r><!-- c -->x</r>`, []string{"S:r", "T:x", "E:r"}},
	{"pi", `<?xml version="1.0"?>` + "\n" + `<r/>`, []string{"S:r", "E:r"}},
	{"doctype", `<!DOCTYPE r [<!ENTITY x "y">]>` + `<r/>`, []string{"S:r", "E:r"}},
	{"textSegments", `<t>a&#10;b</t>`, []string{"S:t", "T:a\nb", "E:t"}},
	{"attrEntity", `<a v="&amp;"/>`, []string{`S:a v="&"`, "E:a"}},
	{"mismatchEnd", `<a></b>`, nil},
	{"unexpectedEnd", `</a>`, nil},
	{"truncatedTag", `<a`, nil},
	{"truncatedEnd", `<a>`, nil},
	{"emptyDoc", ``, []string{}},
	{"trailingText", "<a>x</a>\n", []string{"S:a", "T:x", "E:a"}},
}

// TestCaseTable 默认缓冲下跑全用例表。
func TestCaseTable(t *testing.T) {
	for _, c := range cases {
		t.Run(c.name, func(t *testing.T) {
			got, err := events(t, New(bytes.NewReader([]byte(c.xml)), 4096))
			if c.want == nil {
				if err == nil {
					t.Fatalf("want error, got events %q", got)
				}
				return
			}
			if err != nil {
				t.Fatalf("unexpected error: %v", err)
			}
			if fmt.Sprint(got) != fmt.Sprint(c.want) {
				t.Fatalf("got  %q\nwant %q", got, c.want)
			}
		})
	}
}

// TestBoundaryMatrix 小缓冲全量重跑：专杀 token 跨缓冲错位。
func TestBoundaryMatrix(t *testing.T) {
	for _, size := range []int{1, 2, 3, 7, 64} {
		for _, c := range cases {
			if c.want == nil {
				continue // 错误用例的截断路径在小缓冲下可能先以 EOF 呈现，类别同表测试
			}
			got, err := events(t, New(bytes.NewReader([]byte(c.xml)), size))
			if err != nil {
				t.Fatalf("bufSize=%d case=%s: %v", size, c.name, err)
			}
			if fmt.Sprint(got) != fmt.Sprint(c.want) {
				t.Fatalf("bufSize=%d case=%s\n got %q\nwant %q", size, c.name, got, c.want)
			}
		}
	}
}

// TestCDATACrossBuffer 锁死 CDATA 跨缓冲静默错切缺陷：正文远大于缓冲且
// 内含非终止的 "]]" 干扰，真正的 "]]>" 落在多次 refill 之外。旧实现用丢弃
// 式的 indexTo 会把 "<![CDATA[" 头与正文前缀一并扔掉，body 残缺且不报错。
func TestCDATACrossBuffer(t *testing.T) {
	body := "前导<a>&amp;不解码</a>" + strings.Repeat("]x]y", 80) + "]]tail" + strings.Repeat("z", 40)
	doc := "<t><![CDATA[" + body + "]]></t>"
	want := []string{"S:t", "T:" + body, "E:t"}
	for _, size := range []int{1, 64, 65, 127, 200} {
		got, err := events(t, New(strings.NewReader(doc), size))
		if err != nil {
			t.Fatalf("bufSize=%d: %v", size, err)
		}
		if fmt.Sprint(got) != fmt.Sprint(want) {
			t.Fatalf("bufSize=%d\n got %q\nwant %q", size, got, want)
		}
	}
}

// ---- 单 token 上限 ----

type repeatReader struct {
	chunk []byte
	n     int
}

func (r *repeatReader) Read(p []byte) (int, error) {
	if r.n <= 0 {
		return 0, io.EOF
	}
	n := copy(p, r.chunk)
	r.n -= n
	return n, nil // EOF 留到下一次调用再报，避免短读时提前掐断流
}

func TestHugeAttrLimit(t *testing.T) {
	// 20MB 的属性值（>16MB 上限）。
	big := &repeatReader{chunk: bytes.Repeat([]byte("x"), 1<<20), n: 20 << 20}
	dd := New(io.MultiReader(
		strings.NewReader(`<a v="`),
		big,
		strings.NewReader(`"/>`),
	), 4096)
	if _, err := dd.Next(); err == nil {
		t.Fatal("want token-limit error for 20MB attribute")
	}
}

func TestHugeTextLimit(t *testing.T) {
	big := &repeatReader{chunk: bytes.Repeat([]byte("t"), 1<<20), n: 17 << 20}
	dd := New(io.MultiReader(strings.NewReader(`<a>`), big, strings.NewReader(`</a>`)), 4096)
	if _, err := dd.Next(); err != nil {
		t.Fatal(err)
	}
	if _, err := dd.Next(); err == nil {
		t.Fatal("want token-limit error for 17MB text run")
	}
}

func TestHugeCDATALimit(t *testing.T) {
	// CDATA 正文 17MB（>16MB 上限）：修复前 indexTo 不扩容会绕过守卫。
	big := &repeatReader{chunk: bytes.Repeat([]byte("c"), 1<<20), n: 17 << 20}
	dd := New(io.MultiReader(strings.NewReader("<a><![CDATA["), big, strings.NewReader("]]></a>")), 4096)
	if _, err := dd.Next(); err != nil {
		t.Fatal(err) // <a> 开始标签
	}
	if _, err := dd.Next(); err == nil {
		t.Fatal("want token-limit error for 17MB CDATA")
	}
}

// ---- 与 encoding/xml 差分 ----

var diffCorpus = []string{
	`<root><a/><b x="1" y="two">text</b></root>`,
	`<row r="5"><c r="B5" s="3" t="s"><v>12</v></c><c r="C5"><is><r><t>a&amp;b</t></r></is></c></row>`,
	"<t>&#20320;&#22909; line1\nline2 &lt;tag&gt;</t>",
	`<a v="q'q&quot;q"><![CDATA[raw<>&]]></a>`,
	`<x:A xmlns:x="urn:1" xmlns="urn:2" a="1" xml:id="i"><x:B>t</x:B></x:A>`,
	"<w>\r\n  <a/>\r</w>",
	`<multi a="1" a="2">x</multi>`,
}

func TestDifferentialStdlib(t *testing.T) {
	for i, src := range diffCorpus {
		want, err := StdEvents(t, []byte(src))
		if err != nil {
			t.Fatalf("corpus %d stdlib: %v", i, err)
		}
		for _, size := range []int{4096, 3, 7} {
			got, err := events(t, New(strings.NewReader(src), size))
			if err != nil {
				t.Fatalf("corpus %d bufSize %d quickxml: %v", i, size, err)
			}
			if fmt.Sprint(got) != fmt.Sprint(want) {
				t.Fatalf("corpus %d bufSize %d\n got %q\nwant %q", i, size, got, want)
			}
		}
	}
}
