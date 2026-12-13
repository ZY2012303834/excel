package quickxml

import "unicode/utf8"

// decodeEntities 把 src 的 XML 实体解码追加到 dst 并返回 dst。
//
// 支持口径与 encoding/xml Strict=false 对齐：
//   - 已知命名实体 quot/apos/amp/lt/gt 与数字实体 &#N;/&#xN; 解码；
//   - 未知命名实体（如 &nbsp;）原样透传（stdlib 非严格模式亦不报错，
//     写回时由上层保留原文，此处不展开成字符以免丢真）；
//   - 裸 '&'（后面不成实体）原样透传；
//   - \r\n 与孤立 \r 归一为 \n（对齐 stdlib 的 EOL 处理）。
//
// 合法码点外的数字实体（surrogate、>0x10FFFF）按 U+FFFD 替换，
// 与 stdlib 行为一致，避免把非法 UTF-8 喂进下游。
func decodeEntities(dst, src []byte) []byte {
	for i := 0; i < len(src); {
		c := src[i]
		switch {
		case c == '\r':
			dst = append(dst, '\n')
			if i+1 < len(src) && src[i+1] == '\n' {
				i++
			}
			i++
		case c != '&':
			dst = append(dst, c)
			i++
		default:
			n, ok := decodeEntity(src[i:])
			if !ok {
				// 未知实体/裸 &：透传 '&' 一个字节，继续扫。
				dst = append(dst, '&')
				i++
				continue
			}
			dst = appendEntity(dst, src[i:i+n])
			i += n
		}
	}
	return dst
}

// entityName 是已知命名实体表。
var entityName = map[string]byte{
	"quot": '"',
	"apos": '\'',
	"amp":  '&',
	"lt":   '<',
	"gt":   '>',
}

// decodeEntity 检查 src（以 '&' 开头）是否为一个可解码实体。
// 返回 consumed（含 '&' 与结尾 ';' 的总字节数）。ok=false 表示调用方
// 应按"透传 &"处理：未知命名实体、裸 &、畸形数字实体。
func decodeEntity(src []byte) (consumed int, ok bool) {
	// src[0] == '&'
	end := -1
	for j := 1; j < len(src) && j <= 10; j++ {
		if src[j] == ';' {
			end = j
			break
		}
	}
	if end < 0 {
		return 0, false
	}
	body := src[1:end]
	if len(body) == 0 {
		return 0, false
	}
	if body[0] == '#' {
		var ok2 bool
		if len(body) > 1 && (body[1] == 'x' || body[1] == 'X') {
			_, ok2 = parseHexRune(body[2:])
		} else {
			_, ok2 = parseDecRune(body[1:])
		}
		if !ok2 {
			return 0, false
		}
		return end + 1, true // 合法性（码点范围）在 appendEntity 处理
	}
	_, known := entityName[string(body)]
	if !known {
		return 0, false
	}
	return end + 1, true
}

// appendEntity 把已判定可解码的实体文本（含 & 和 ;）写为解码结果。
func appendEntity(dst, ent []byte) []byte {
	body := ent[1 : len(ent)-1]
	if body[0] == '#' {
		var r rune
		if len(body) > 1 && (body[1] == 'x' || body[1] == 'X') {
			r, _ = parseHexRune(body[2:])
		} else {
			r, _ = parseDecRune(body[1:])
		}
		if r == 0 || r > utf8.MaxRune || (r >= 0xD800 && r <= 0xDFFF) {
			r = utf8.RuneError
		}
		var b [utf8.UTFMax]byte
		n := utf8.EncodeRune(b[:], r)
		return append(dst, b[:n]...)
	}
	return append(dst, entityName[string(body)])
}

func parseDecRune(b []byte) (rune, bool) {
	if len(b) == 0 || len(b) > 7 {
		return 0, false
	}
	v := 0
	for _, c := range b {
		if c < '0' || c > '9' {
			return 0, false
		}
		v = v*10 + int(c-'0')
		if v > utf8.MaxRune {
			return 0, false
		}
	}
	return rune(v), true
}

func parseHexRune(b []byte) (rune, bool) {
	if len(b) == 0 || len(b) > 6 {
		return 0, false
	}
	v := 0
	for _, c := range b {
		switch {
		case c >= '0' && c <= '9':
			v = v*16 + int(c-'0')
		case c >= 'a' && c <= 'f':
			v = v*16 + int(c-'a') + 10
		case c >= 'A' && c <= 'F':
			v = v*16 + int(c-'A') + 10
		default:
			return 0, false
		}
		if v > utf8.MaxRune {
			return 0, false
		}
	}
	return rune(v), true
}
