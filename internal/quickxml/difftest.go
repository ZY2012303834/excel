// 差分测试的语料归一助手。做成非 _test 文件是因为外部测试包
//（internal/ooxml 的真实 worksheet 差分）要用，而 _test.go 的符号不出包；
// 本包在 internal/ 下，外部模块导入不到，常驻无暴露面。

package quickxml

import (
	"bytes"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"strings"
	"testing"
)

// Events 把解码事件压成可比对字符串序列。纯空白文本丢弃
// （stdlib 的 Token 本就吞掉元素间空白 CharData，差分在归一层吸收该差异）。
func Events(t *testing.T, r io.Reader, bufSize int) ([]string, error) {
	return events(t, New(r, bufSize))
}

// events 是包内用例表/边界矩阵共用的归一口。
func events(t *testing.T, d *Dec) ([]string, error) {
	var out []string
	for {
		op, err := d.Next()
		if errors.Is(err, io.EOF) {
			return out, nil
		}
		if err != nil {
			return out, err
		}
		switch op {
		case OpStart:
			var sb strings.Builder
			fmt.Fprintf(&sb, "S:%s", d.Name())
			for _, a := range d.Attrs() {
				if string(a.Key) == "xmlns" || strings.HasPrefix(string(a.Key), "xmlns:") {
					continue // stdlib 折叠进 Name.Space，不参与比对
				}
				fmt.Fprintf(&sb, " %s=%q", a.Key, a.Val)
			}
			out = append(out, sb.String())
		case OpEnd:
			out = append(out, "E:"+string(d.Name()))
		case OpText:
			b := d.Bytes()
			if strings.TrimSpace(string(b)) == "" {
				continue
			}
			out = append(out, "T:"+string(b))
		}
	}
}

// StdEvents 同一语料喂 encoding/xml（Strict=false）的归一序列。
func StdEvents(t *testing.T, raw []byte) ([]string, error) {
	dec := xml.NewDecoder(bytes.NewReader(raw))
	dec.Strict = false
	var out []string
	for {
		tok, err := dec.Token()
		if errors.Is(err, io.EOF) {
			return out, nil
		}
		if err != nil {
			return out, err
		}
		switch tv := tok.(type) {
		case xml.StartElement:
			var sb strings.Builder
			fmt.Fprintf(&sb, "S:%s", tv.Name.Local)
			for _, a := range tv.Attr {
				var key string
				if a.Name.Space == "xmlns" || (a.Name.Local == "xmlns" && a.Name.Space == "") {
					continue // 纯声明不参与比对
				}
				if a.Name.Space != "" {
					space := a.Name.Space
					if space == "http://www.w3.org/XML/1998/namespace" {
						space = "xml" // stdlib 把保留前缀展开成 URI，比对时折回来
					}
					key = space + ":" + a.Name.Local
				} else {
					key = a.Name.Local
				}
				fmt.Fprintf(&sb, " %s=%q", key, a.Value)
			}
			out = append(out, sb.String())
		case xml.EndElement:
			out = append(out, "E:"+tv.Name.Local)
		case xml.CharData:
			s := string(tv)
			if strings.TrimSpace(s) == "" {
				continue
			}
			out = append(out, "T:"+s)
		}
	}
}
