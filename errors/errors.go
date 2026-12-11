package excelerr

import (
	"errors"
	"strings"
)

// Error 是本框架所有错误的统一载体。
type Error struct {
	Code    Code
	Format  string // 相关格式名，如 "xlsx"，可为空
	Op      string // 操作名："detect" / "open" / "write" / "convert"
	Message string
	Cause   error
}

// Error 实现 error。
func (e *Error) Error() string {
	if e == nil {
		return "<nil>"
	}
	var b strings.Builder
	b.WriteString("excel")
	if e.Op != "" {
		b.WriteByte('.')
		b.WriteString(e.Op)
	}
	b.WriteString(": ")
	if e.Format != "" {
		b.WriteString(e.Format)
		b.WriteString(": ")
	}
	b.WriteString(e.Code.String())
	if e.Message != "" {
		b.WriteString(": ")
		b.WriteString(e.Message)
	}
	if e.Cause != nil {
		b.WriteString(": ")
		b.WriteString(e.Cause.Error())
	}
	return b.String()
}

// Unwrap 支持 errors 链式穿透。
func (e *Error) Unwrap() error {
	if e == nil {
		return nil
	}
	return e.Cause
}

// Is 按 Code 比较，使 errors.Is(err, ErrCorruptedFile) 生效。
//
// 缺少这个方法时，携带同一类别的错误永远匹配不上哨兵值
// ——这是初版设计遗漏的点（见 docs/architecture.md §15）。
func (e *Error) Is(target error) bool {
	if e == nil || target == nil {
		return false
	}
	switch t := target.(type) {
	case *Error:
		return t != nil && e.Code == t.Code
	default:
		return false
	}
}

// WithOp 返回带操作名的副本，原值不变。
func (e *Error) WithOp(op string) *Error {
	if e == nil {
		return nil
	}
	c := *e
	c.Op = op
	return &c
}

// WithFormat 返回带格式名的副本。
func (e *Error) WithFormat(format string) *Error {
	if e == nil {
		return nil
	}
	c := *e
	c.Format = format
	return &c
}

// WithCause 返回带底层错误的副本。
func (e *Error) WithCause(cause error) *Error {
	if e == nil {
		return nil
	}
	c := *e
	c.Cause = cause
	return &c
}

// CodeOf 从错误链中提取错误类别，无法识别时返回 CodeUnknown。
func CodeOf(err error) Code {
	var e *Error
	if errors.As(err, &e) {
		return e.Code
	}
	return CodeUnknown
}
