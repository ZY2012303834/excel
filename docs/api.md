# 写侧链路 API 文档

本文覆盖 `github.com/ZY2012303834/excel` 根包对外暴露的**写出、落盘、转换、观测**四类能力。
读取侧 API 见 `docs/architecture.md`；本文只谈「把工作簿写回去」这一条链路。

全链路只用标准库，`go.mod` 零第三方依赖。

---

## 1. 快速上手

```go
wb, err := excel.Open("销售.xlsx")
if err != nil {
    return err
}
defer wb.Close()

sh, _ := wb.SheetByName("销售")
_ = sh.SetString(6, 3, "Q4 目标") // 行列均为 0 基，D7

// 就地覆盖来源文件（不需要先 Close）
if err := excel.Save(wb, "销售.xlsx"); err != nil {
    return err
}

// 想知道这次保存有多少内容是重建出来的、丢了什么
if rep := excel.ConversionReport(wb, excel.FormatXLSX); rep.Lossy() {
    log.Println("有损:", rep.LostFeatures)
}
```

---

## 2. 写出与落盘

### `func Write(wb *Workbook, w io.Writer, f Format, opts ...WriteOption) error`

把 `wb` 序列化为 `f` 格式写入流 `w`。

- `f == FormatUnknown` 时回退到 `wb.SourceFormat`；两者都未知则报 `CodeUnsupportedFormat`，要求显式传格式。
- 驱动未注册（该格式尚无写出实现）时报可被 `errors.Is` 捕获的 `ErrUnsupportedFormat` / `ErrUnsupportedFeature`，**原样透出、不再套一层**，以免破坏调用方的 `errors.Is` 判定。
- `wb == nil` 或 `w == nil` 报 `CodeWriteFailed`，不 panic。

### `func Marshal(wb *Workbook, f Format, opts ...WriteOption) ([]byte, error)`

`Write` 到内存字节的便捷封装，内部走 `bytes.Buffer`。

### `func Save(wb *Workbook, filename string, opts ...WriteOption) error`

按 `filename` 的**扩展名**判定格式后落盘。

- 扩展名无法判定时回退 `wb.SourceFormat`；仍未知则报 `CodeUnsupportedFormat`，提示改用 `SaveAs` 显式指定——猜一个格式写出去会让调用方直到打开文件才发现选错。
- 落盘采用「同目录临时文件 + 改名」的原子替换（见 §5）。

### `func SaveAs(wb *Workbook, filename string, f Format, opts ...WriteOption) error`

按指定格式落盘，**忽略扩展名**。

- **存回工作簿自己打开的那份文件无需先 `Close`**：字节全部写完、临时文件已关闭之后才释放来源句柄，紧接着才改名。这个顺序同时满足两条约束——写侧要在句柄存活时按需读原字节（未修改部件「按原字节回写」靠它），而 Windows 不允许改名覆盖一个仍被本进程打开的文件（实测 `Access is denied`）。
- 反过来「先 Close 再写」不成立：惰读当场断开，未修改的表只能退回模型重建。
- 就地覆盖会释放来源句柄：**同一工作簿第二次存回原文件**时，尚未进内存的原字节已读不到，那部分只能由模型重建，分流计划会如实报出来。

### `func SourceFile(wb *Workbook) string`

返回该工作簿打开时的来源路径；非文件来源（`OpenBytes` / `ConvertReader` 等）返回空串。
`SaveAs` 就是靠它 + `sameFile` 判定是否走就地覆盖路径。

---

## 3. 转换链路

### `func Convert(src, dst string, opts ...ConvertOption) (*ConvertReport, error)`

读 `src`，按 `dst` 的扩展名写出。**目标与来源无关**：

- 目标扩展名无法判定时回退来源格式。
- **拒绝把转换结果盖回来源**：`sameFile(src, dst)` 时报 `CodeConvertFailed` 并提示改用 `Save`。转换不是保存，盖回来源等于把「换格式」偷偷变成「改原件」。
- `defer wb.Close()` 由内部负责；`Convert` 不会改动 `src` 的字节。
- 返回的报告即使转换成功也可能非空——**成功不等于无损**。

### `func ConvertReader(src io.ReaderAt, size int64, dst io.Writer, target Format, opts ...ConvertOption) (*ConvertReport, error)`

流式转换，两端都没有文件名：

- `target` 应显式给出；传 `FormatUnknown` 时**回退到来源格式**（有来源字节即可判定），而非报错。
- `src == nil` 或 `dst == nil` 报 `CodeConvertFailed`——这里没有任何文件名可兜底。

### 选项组合

`ConvertOption` 同时调整读写两侧配置：

- `WithReadOptions(opts ...ReadOption)`
- `WithWriteOptions(opts ...WriteOption)`

---

## 4. 观测：分流计划与转换报告

### `func Plan(wb *Workbook) *preserve.Transfer`

返回**上一次写出**时的部件分流结论。尚未写出、或该格式驱动不产出分流计划时返回 `nil`。

`*preserve.Transfer` 提供：

| 方法 | 含义 |
| --- | --- |
| `Copied() []string` | 按原字节回写的部件名（升序） |
| `Rebuilt() []string` | 由模型重建的部件名 |
| `Omitted() []string` | 不会出现在产出包里的部件名 |
| `LostContent() []string` | 确实消失的用户内容，§20 第 5 条的落点 |
| `Action(name) Action` | 单个部件的处置（`ActionCopy/Rebuild/Omit`） |
| `Summary() string` | `copied=N rebuilt=N omitted=N` |

### `func ConversionReport(wb *Workbook, target Format) *ConvertReport`

汇总**读取阶段报告 + 写出阶段分流计划**两面结论。`wb == nil` 返回可打印的空报告，绝不返回 nil。

`*ConvertReport` 字段与方法：

| 成员 | 含义 |
| --- | --- |
| `SourceFormat / TargetFormat` | 来源与目标格式 |
| `Copied / Rebuilt / Omitted` | 与 `Plan(wb)` 三份名单**逐字一致** |
| `LostFeatures` | 去重并排序后的丢失清单 |
| `Warnings` | 不构成丢失但需告知的信息（与 LostFeatures 不重复） |
| `Lossy() bool` | 是否有内容没保住 |
| `Summary() string` | `xlsx->xlsx copied=N rebuilt=N omitted=N lost=N`；`nil` 接收者返回 `"no report"` |

> 分流计划挂在 `wb.Extensions` 上传递：`driver.Writer` 的签名只有 `error`，
> 计划与丢失清单没有别的出口。

### 分流决策口径（`preserve.Plan`）

判定顺序遵循两条原则：

1. **用户改动永远优先于保真**：脏了的部件即使重建会丢东西也只能重建——按原字节回写等于吞掉编辑，比丢一个 `colorScale` 严重一个量级。丢了什么必须记进 `Lost`。
2. **拿不准就重建**：只有「重建必丢」（`CovPartial` / `CovNone`）或用户显式选 `PreserveRaw` 时才拷贝。漏标脏度的后果是少留一份原字节，而不是丢掉一次编辑。

按部件类型（`Coverage`）分流：

| Coverage | 典型部件 | 未脏 | 脏了 |
| --- | --- | --- | --- |
| `CovDerived` | `[Content_Types].xml`、各级 `.rels` | 重建（须与实际写出的部件集合对齐） | 同左 |
| `CovFull` | sst（纯文本）、批注、docProps/core | 重建（`PreserveRaw` 时拷原字节） | 重建 |
| `CovPartial` | workbook、worksheet、styles、app.xml；及读侧标 `Partial` 的富文本 sst | **按原字节回写** | 重建并记 `LostContent` |
| `CovNone` | theme、drawings、charts、media、vba、pivot | 按原字节回写（`PreserveSkip` 时丢弃并记 Lost） | 同左（这些类别模型无对应概念，不存在「脏」） |

- `calcChain` 永远 `Omit`（是缓存，Excel 打开自行重建）。
- **二次收敛**：一旦有内容部件被重建，数字签名（`CatSignatures`）改判 `Omit` 并记 Lost——保留它只会让 Excel 报「签名无效」。
- 一张表的编辑只牵连它自己与 sst，不牵动另一张表、主题、图片或宏工程。

---

## 5. 写入选项

| 选项 | 默认 | 说明 |
| --- | --- | --- |
| `WithWritePreserve(p PreservePolicy)` | `PreserveBestEffort` | 部件保留策略：`PreserveSkip` / `PreserveRaw` / `PreserveBestEffort`，`PreserveRaw` 往返保真度最高 |
| `WithCompressionLevel(level int)` | `-1` | ZIP 压缩级别，`-1` 为默认 |
| `WithDate1904(enabled bool)` | `false` | 切换工作簿日期纪元 |
| `WithFormulaCache(enabled bool)` | 依驱动 | 是否写出公式的缓存计算结果 |
| `WithDelimiter(r rune)` | `,` | CSV 分隔符 |
| `WithBOM(enabled bool)` | 依驱动 | CSV 是否写 UTF-8 BOM（Excel 中文环境识别需要） |
| `WithCSVInjectionGuard(enabled bool)` | `true` | 对 `= + - @` 开头的 CSV 字段加转义前缀 |
| `WithCSVSplitSheets(enabled bool)` | `false` | 多表工作簿导出为多个 CSV 而非仅首表 |

保留策略常量（`PreserveBestEffort / PreserveRaw / PreserveSkip`）已在根包再导出，无需额外 `import model`。

---

## 6. 错误模型

所有失败以 `errors` 包内的类型化错误返回，可用 `excelerr.CodeOf(err)` 取码，或用 `errors.Is` 判定哨兵错误。

| 场景 | Code |
| --- | --- |
| 写出/落盘失败、空文件名、空读写端 | `CodeWriteFailed` |
| 格式无法判定 / 驱动未注册 | `CodeUnsupportedFormat` |
| 转换端点缺失、转换目标即来源 | `CodeConvertFailed` |
| 打开来源失败 | `CodeReadFailed` |

原子替换失败时**不留半成品**：临时文件会被清掉，目标保持上一次内容。

---

## 7. 边界与已知限制

1. **就地覆盖失败仍会关闭工作簿。** `writeAtomic` 在 `os.Rename` **之前**释放来源句柄（这是 Windows 上让改名成功的必要条件）。因此若改名失败（最常见是目标被 Excel 等另一进程占用），临时文件虽被清理、目标内容不变，但**该工作簿的来源句柄已被释放**：后续依赖惰读的部件只能退回模型重建，同一工作簿再次就地覆盖会进一步降质。也就是说，就地覆盖的失败**不是完全无副作用的**。若目标可能被其他进程锁定，建议先 `SaveAs` 到一个新文件名再自行替换。

2. **主动 `Close()` 后再写出会静默降质。** 若调用方在写出前自行 `Close()`，尚未进内存的惰读部件（富文本字符格式、`legacyDrawing` 等）失去原字节，只能由模型重建。这类降质会体现在 `Plan(wb).LostContent()` / `ConversionReport` 里，不会隐藏，但需要调用方主动查看。**要就地写回请走 `Save`/`SaveAs`，不要提前 `Close`。**

3. **来源被其他进程占用时改名失败。** 这是操作系统层面的限制，库会清理临时文件并返回 `CodeWriteFailed`，不会破坏目标。

4. **`Convert` 不参与就地覆盖路径。** 它恒拒绝目标即来源；要存回原件用 `Save`。

5. **并发约定。** `Workbook` 及其 `Sheet`、`RowStore` **不是并发安全的**，多个 goroutine 读写同一工作簿（包括并发 `Save` / 并发取 `Plan`）需由调用方自行加锁。库内的分流决策与报告汇总均为单线程纯函数，不存在库内数据竞态。

6. **`WithLazyRows` 目前只是占位。** 行存储暂只有内存实现，开关不改变实际行为，读取会留下一条说明性告警；开关先行就位以免未来实现落地时调用方改配置。
