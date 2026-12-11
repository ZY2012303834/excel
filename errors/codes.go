// Package excelerr 定义本框架的统一错误体系。
//
// 目录名为 errors，包名刻意取 excelerr：若包名也叫 errors，
// 项目内每个引用它的文件都会遮蔽标准库 errors，得不偿失。
//
// 判定方式有两种，都可用：
//
//	if errors.Is(err, excelerr.ErrCorruptedFile) { ... }
//
//	var e *excelerr.Error
//	if errors.As(err, &e) && e.Code == excelerr.CodeCorruptedFile { ... }
package excelerr

// Code 是错误类别。
type Code uint32

const (
	// CodeUnknown 是未分类错误。
	CodeUnknown Code = iota
	CodeUnknownFormat
	CodeInvalidFile
	CodeUnsupportedFormat
	CodeUnsupportedFeature
	CodeCorruptedFile
	CodeInvalidRecord
	CodeInvalidCell
	CodeInvalidFormula
	CodeInvalidStyle
	CodeInvalidEncoding
	CodeInvalidSheetName
	CodeInvalidRange
	CodeReadFailed
	CodeWriteFailed
	CodeConvertFailed
	CodeOutOfRange
	CodePasswordProtected
	CodeTooLarge
)

var codeNames = map[Code]string{
	CodeUnknown:            "Unknown",
	CodeUnknownFormat:      "UnknownFormat",
	CodeInvalidFile:        "InvalidFile",
	CodeUnsupportedFormat:  "UnsupportedFormat",
	CodeUnsupportedFeature: "UnsupportedFeature",
	CodeCorruptedFile:      "CorruptedFile",
	CodeInvalidRecord:      "InvalidRecord",
	CodeInvalidCell:        "InvalidCell",
	CodeInvalidFormula:     "InvalidFormula",
	CodeInvalidStyle:       "InvalidStyle",
	CodeInvalidEncoding:    "InvalidEncoding",
	CodeInvalidSheetName:   "InvalidSheetName",
	CodeInvalidRange:       "InvalidRange",
	CodeReadFailed:         "ReadFailed",
	CodeWriteFailed:        "WriteFailed",
	CodeConvertFailed:      "ConvertFailed",
	CodeOutOfRange:         "OutOfRange",
	CodePasswordProtected:  "PasswordProtected",
	CodeTooLarge:           "TooLarge",
}

// String 返回错误类别名。
func (c Code) String() string {
	if s, ok := codeNames[c]; ok {
		return s
	}
	return "Unknown"
}

// 哨兵错误。errors.Is 依赖 *Error.Is 按 Code 比较，
// 因此任何携带相同 Code 的错误都能匹配到对应哨兵。
//
// 命名约定：常量用 Code* 前缀，变量用 Err* 前缀，
// 同包内 const 与 var 重名会编译失败。
var (
	ErrUnknownFormat      = &Error{Code: CodeUnknownFormat}
	ErrInvalidFile        = &Error{Code: CodeInvalidFile}
	ErrUnsupportedFormat  = &Error{Code: CodeUnsupportedFormat}
	ErrUnsupportedFeature = &Error{Code: CodeUnsupportedFeature}
	ErrCorruptedFile      = &Error{Code: CodeCorruptedFile}
	ErrInvalidRecord      = &Error{Code: CodeInvalidRecord}
	ErrInvalidCell        = &Error{Code: CodeInvalidCell}
	ErrInvalidFormula     = &Error{Code: CodeInvalidFormula}
	ErrInvalidStyle       = &Error{Code: CodeInvalidStyle}
	ErrInvalidEncoding    = &Error{Code: CodeInvalidEncoding}
	ErrInvalidSheetName   = &Error{Code: CodeInvalidSheetName}
	ErrInvalidRange       = &Error{Code: CodeInvalidRange}
	ErrReadFailed         = &Error{Code: CodeReadFailed}
	ErrWriteFailed        = &Error{Code: CodeWriteFailed}
	ErrConvertFailed      = &Error{Code: CodeConvertFailed}
	ErrOutOfRange         = &Error{Code: CodeOutOfRange}
	ErrPasswordProtected  = &Error{Code: CodePasswordProtected}
	ErrTooLarge           = &Error{Code: CodeTooLarge}
)
