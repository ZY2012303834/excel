package excelerr

import (
	"fmt"
	"strconv"
)

// New 构造一个类别错误。
func New(code Code, message string) *Error {
	return &Error{Code: code, Message: message}
}

// Errorf 按格式化文本构造错误。
func Errorf(code Code, format string, args ...any) *Error {
	return &Error{Code: code, Message: fmt.Sprintf(format, args...)}
}

// Wrap 把底层错误包装成本框架类别。
func Wrap(code Code, cause error) *Error {
	return &Error{Code: code, Cause: cause}
}

// UnknownFormat 表示无法识别文件类型。
func UnknownFormat(hint string) *Error {
	return &Error{Code: CodeUnknownFormat, Op: "detect", Message: hint}
}

// UnsupportedFormat 表示识别成功但尚无对应驱动。
func UnsupportedFormat(format string) *Error {
	return &Error{
		Code:    CodeUnsupportedFormat,
		Format:  format,
		Message: "no driver registered for this format",
	}
}

// UnsupportedFeature 表示目标格式不支持某项特性。
// 调用方必须把它记进 ConvertReport，不得静默忽略。
func UnsupportedFeature(feature, format string) *Error {
	return &Error{
		Code:    CodeUnsupportedFeature,
		Format:  format,
		Message: feature + " is not supported by this format",
	}
}

// Corrupted 表示文件结构损坏或不符合规范。
func Corrupted(reason string, cause error) *Error {
	return &Error{Code: CodeCorruptedFile, Message: reason, Cause: cause}
}

// InvalidRecord 表示某条二进制记录非法。
func InvalidRecord(recordType uint16, offset int64, reason string) *Error {
	return &Error{
		Code:    CodeInvalidRecord,
		Message: "record " + hex(recordType) + " at offset " + strconv.FormatInt(offset, 10) + ": " + reason,
	}
}

// InvalidCell 表示坐标越界。
func InvalidCell(row, col, limit int, what string) *Error {
	return &Error{
		Code: CodeInvalidCell,
		Message: "cell " + what + " out of range: got (" + strconv.Itoa(row) + "," + strconv.Itoa(col) +
			"), max index " + strconv.Itoa(limit),
	}
}

// InvalidRef 表示 A1 记法引用无法解析。
func InvalidRef(ref, reason string) *Error {
	return &Error{Code: CodeInvalidRange, Message: "invalid reference " + strconv.Quote(ref) + ": " + reason}
}

// OutOfRange 表示下标或坐标超出允许范围。
func OutOfRange(what string, got, limit int) *Error {
	return &Error{
		Code:    CodeOutOfRange,
		Message: what + " index " + strconv.Itoa(got) + " out of range [0, " + strconv.Itoa(limit) + "]",
	}
}

// TooLarge 表示超出资源上限（解压比、单元格数等）。
func TooLarge(what string, got, limit int64) *Error {
	return &Error{
		Code:    CodeTooLarge,
		Message: what + " exceeds limit: " + strconv.FormatInt(got, 10) + " > " + strconv.FormatInt(limit, 10),
	}
}

// PasswordProtected 表示文件已加密。
// 这类文件必须报此错误，而不是笼统的"文件损坏"。
func PasswordProtected(format string) *Error {
	return &Error{
		Code:    CodePasswordProtected,
		Format:  format,
		Message: "file is encrypted; supply a password",
	}
}

// InvalidSheetName 表示工作表名不合法。
func InvalidSheetName(name, reason string) *Error {
	return &Error{
		Code:    CodeInvalidSheetName,
		Message: "sheet name " + strconv.Quote(name) + ": " + reason,
	}
}

// InvalidEncoding 表示字符编码无法解码。
func InvalidEncoding(encoding, reason string) *Error {
	return &Error{Code: CodeInvalidEncoding, Message: encoding + ": " + reason}
}

// ReadFailed 包装底层读取失败。
func ReadFailed(cause error) *Error { return &Error{Code: CodeReadFailed, Op: "open", Cause: cause} }

// WriteFailed 包装底层写入失败。
func WriteFailed(cause error) *Error { return &Error{Code: CodeWriteFailed, Op: "write", Cause: cause} }

// ConvertFailed 包装转换失败。
func ConvertFailed(cause error) *Error {
	return &Error{Code: CodeConvertFailed, Op: "convert", Cause: cause}
}

func hex(v uint16) string { return "0x" + strconv.FormatUint(uint64(v), 16) }
