package model

import (
	"strconv"
	"strings"

	excelerr "github.com/ZY2012303834/excel/errors"
)

// OOXML 工作表的硬性边界（0-based）。XLS 另有更小的限制，见 Format.MaxRows。
const (
	MaxRowIndex = 1048575 // 1,048,576 行
	MaxColIndex = 16383   // XFD
)

// Position 是 0-based 的单元格坐标。
type Position struct {
	Row int
	Col int
}

// Range 表示一个矩形区域，From 与 To 均为 0-based 且已规范化（From <= To）。
type Range struct {
	From Position
	To   Position
}

// NewRange 由两个坐标构造区域，自动交换顺序。
func NewRange(r1, c1, r2, c2 int) (Range, error) {
	if err := checkPos(r1, c1); err != nil {
		return Range{}, err
	}
	if err := checkPos(r2, c2); err != nil {
		return Range{}, err
	}
	r := Range{From: Position{r1, c1}, To: Position{r2, c2}}
	return r.normalized(), nil
}

func (r Range) normalized() Range {
	out := r
	if out.From.Row > out.To.Row {
		out.From.Row, out.To.Row = out.To.Row, out.From.Row
	}
	if out.From.Col > out.To.Col {
		out.From.Col, out.To.Col = out.To.Col, out.From.Col
	}
	return out
}

// Rows 返回区域覆盖的行数。
func (r Range) Rows() int { return r.To.Row - r.From.Row + 1 }

// Cols 返回区域覆盖的列数。
func (r Range) Cols() int { return r.To.Col - r.From.Col + 1 }

// CellCount 返回区域覆盖的单元格总数。
func (r Range) CellCount() int { return r.Rows() * r.Cols() }

// Contains 报告给定坐标是否落在区域内。
func (r Range) Contains(row, col int) bool {
	return row >= r.From.Row && row <= r.To.Row && col >= r.From.Col && col <= r.To.Col
}

// IsSingle 报告区域是否为单个单元格。
func (r Range) IsSingle() bool { return r.From == r.To }

// String 返回 "A1:B2" 形式的引用；单格区域只返回 "A1"。
func (r Range) String() string {
	if r.IsSingle() {
		return r.From.String()
	}
	return r.From.String() + ":" + r.To.String()
}

// String 返回 "A1" 形式的绝对引用。
func (p Position) String() string {
	col, err := ColName(p.Col)
	if err != nil {
		return "?"
	}
	return col + strconv.Itoa(p.Row+1)
}

func checkPos(row, col int) error {
	if row < 0 || row > MaxRowIndex {
		return excelerr.InvalidCell(row, col, MaxRowIndex, "row")
	}
	if col < 0 || col > MaxColIndex {
		return excelerr.InvalidCell(row, col, MaxColIndex, "column")
	}
	return nil
}

// ColName 把 0-based 列号转换为 A1 记法（0 -> "A"，26 -> "AA"）。
func ColName(col int) (string, error) {
	if col < 0 || col > MaxColIndex {
		return "", excelerr.InvalidCell(0, col, MaxColIndex, "column")
	}
	var buf [3]byte
	n := len(buf)
	for c := col; ; c = c/26 - 1 {
		n--
		buf[n] = byte('A' + c%26)
		if c < 26 {
			break
		}
	}
	return string(buf[n:]), nil
}

// MustColName 与 ColName 相同，越界时 panic，仅用于常量列的构造场景。
func MustColName(col int) string {
	s, err := ColName(col)
	if err != nil {
		panic(err)
	}
	return s
}

// ParseColName 把 "A"/"XFD" 形式的列名转换为 0-based 列号，大小写不敏感。
func ParseColName(name string) (int, error) {
	name = strings.TrimSpace(strings.ToUpper(name))
	if name == "" {
		return 0, excelerr.InvalidRef(name, "column name is empty")
	}
	col := 0
	for i := 0; i < len(name); i++ {
		c := name[i]
		if c < 'A' || c > 'Z' {
			return 0, excelerr.InvalidRef(name, "invalid column name")
		}
		col = col*26 + int(c-'A') + 1
		if col > MaxColIndex+1 {
			return 0, excelerr.InvalidRef(name, "column out of range")
		}
	}
	return col - 1, nil
}

// ParseCellRef 解析 "A1"、"$AB$123" 形式的引用为 0-based 坐标。
func ParseCellRef(ref string) (Position, error) {
	row, col, err := splitRef(ref)
	if err != nil {
		return Position{}, excelerr.InvalidRef(ref, err.Error())
	}
	if err := checkPos(row, col); err != nil {
		return Position{}, err
	}
	return Position{Row: row, Col: col}, nil
}

// ParseRange 解析 "A1:B2" 或 "A1" 形式的区域引用。
func ParseRange(ref string) (Range, error) {
	raw := strings.TrimSpace(ref)
	if raw == "" {
		return Range{}, excelerr.InvalidRef(ref, "empty range")
	}
	// 区域运算符在不同本地化下是 ',' 或 ':'，两者都接受。
	sep := ":"
	if !strings.Contains(raw, ":") {
		if !strings.Contains(raw, ",") {
			p, err := ParseCellRef(raw)
			if err != nil {
				return Range{}, err
			}
			return Range{From: p, To: p}, nil
		}
		sep = ","
	}
	parts := strings.SplitN(raw, sep, 2)
	a, err := ParseCellRef(parts[0])
	if err != nil {
		return Range{}, err
	}
	b, err := ParseCellRef(parts[1])
	if err != nil {
		return Range{}, err
	}
	r, err := NewRange(a.Row, a.Col, b.Row, b.Col)
	if err != nil {
		return Range{}, err
	}
	return r, nil
}

// splitRef 拆出 0-based 行列，忽略 $ 绝对引用标记。
func splitRef(ref string) (row, col int, err error) {
	s := strings.TrimSpace(strings.ToUpper(ref))
	s = strings.ReplaceAll(s, "$", "")
	if s == "" {
		return 0, 0, refError("empty reference")
	}
	i := 0
	for i < len(s) && s[i] >= 'A' && s[i] <= 'Z' {
		i++
	}
	if i == 0 || i == len(s) {
		return 0, 0, refError("malformed reference " + ref)
	}
	col, err = ParseColName(s[:i])
	if err != nil {
		return 0, 0, refError("invalid column in " + ref)
	}
	n, convErr := strconv.Atoi(s[i:])
	if convErr != nil || n < 1 {
		return 0, 0, refError("invalid row in " + ref)
	}
	return n - 1, col, nil
}

type refError string

func (e refError) Error() string { return string(e) }
