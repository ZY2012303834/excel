package excel

// 内置格式驱动统一在这里以空导入的方式挂载。
//
// 单独成文件有两个理由：
//   - "这个版本自带哪些格式"只有一处答案，不用在文档里维护第二份清单；
//   - 驱动包自身不 import 根包，注册链路始终是 格式包 -> driver -> 根包空导入，
//     不会因为图省事而在格式包里写调度逻辑而形成反向依赖。
//
// 未列出的格式（ODS、SpreadsheetML、HTML）会在
// open 处报 ErrUnsupportedFormat，而不是返回一个空工作簿骗过调用方。
import (
	_ "github.com/ZY2012303834/excel/csv"
	_ "github.com/ZY2012303834/excel/xls"
	_ "github.com/ZY2012303834/excel/xlsb"
	_ "github.com/ZY2012303834/excel/xlsx"
)
