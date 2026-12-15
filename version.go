package excel

// Version 是本库的语义化版本号。
const Version = "0.0.1"

// SupportedFormats 返回当前已注册驱动覆盖的格式列表。
//
// 各格式包在 init() 中自注册后自动出现，因此这份列表就是
// "这个版本到底能打开什么"的唯一答案，不必另外维护文档。
func SupportedFormats() []Format {
	return driverFormats()
}
