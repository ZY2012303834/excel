package excel

// Version 是本库的语义化版本号。
//
// 阶段 1（0.1.0）只有统一模型、错误体系、驱动契约与格式识别，未提供任何读写实现。
// 阶段 2（0.2.0）交付 xlsx / xlsm 的只读链路与部件保留基线，
// 写出仍属阶段 3，调用方会得到 ErrUnsupportedFeature。
const Version = "0.2.0"

// SupportedFormats 返回当前已注册驱动覆盖的格式列表。
//
// 各格式包在 init() 中自注册后自动出现，因此这份列表就是
// "这个版本到底能打开什么"的唯一答案，不必另外维护文档。
func SupportedFormats() []Format {
	return driverFormats()
}
