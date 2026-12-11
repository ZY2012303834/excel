// Package preserve 定义部件保留策略与 OOXML 部件清单基线。
//
// 它解决的是本框架最核心的一条约束（docs/architecture.md §13、§20）：
//
//	读取阶段无法映射进统一模型的部件必须原样保留；
//	确实要丢弃的必须写进报告，绝不静默丢失。
//
// 本包只依赖 model 与 excelerr，处于依赖树的低层，
// 因此 internal/opc、internal/ooxml 与各格式包都可以使用它。
package preserve

import "github.com/ZY2012303834/excel/model"

// Policy 是部件保留策略。
//
// 刻意用类型别名指向 model.PreservePolicy 而不是重新定义一套枚举：
// 两份语义相同但互不兼容的常量会让驱动与根包之间到处做转换。
// 代价是别名上不能定义方法（Go 禁止为非本地类型定义方法），
// 因此下方判定写成包级函数。
type Policy = model.PreservePolicy

// 与 model 中同值同义的三个策略名，供本包与根包按 §13 的写法引用。
const (
	// Skip 丢弃无法映射的部件，最快，但必须记入报告。
	Skip = model.PreserveSkip
	// BestEffort 能映射的进模型，不能映射的收进 RawParts。
	BestEffort = model.PreserveBestEffort
	// Raw 未修改的部件一律按原字节回写，保真度最高。
	Raw = model.PreserveRaw
)

// KeepUnknown 报告清单未覆盖的部件是否需要保留。
func KeepUnknown(p Policy) bool { return p != Skip }

// KeepRaw 报告未修改部件是否应按原字节回写而非重新生成。
func KeepRaw(p Policy) bool { return p == Raw }
