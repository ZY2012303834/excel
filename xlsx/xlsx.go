// Package xlsx 提供 XLSX 与 XLSM 的格式驱动。
//
// 两种格式共用一套 OOXML 引擎（internal/ooxml）：它们在字节层面的唯一
// 区别是包里有没有 vbaProject.bin，拆成两个包只会让解码逻辑出现两套调用点。
//
// 本包只做三件事：注册驱动、判定归属、把包交给解码引擎。
// 任何 ECMA-376 的解析细节都不该出现在这里。
package xlsx

import (
	"archive/zip"
	"io"
	"strings"

	"github.com/ZY2012303834/excel/driver"
	excelerr "github.com/ZY2012303834/excel/errors"
	"github.com/ZY2012303834/excel/internal/ooxml"
	"github.com/ZY2012303834/excel/internal/opc"
	"github.com/ZY2012303834/excel/model"
	"github.com/ZY2012303834/excel/preserve"
)

func init() {
	driver.Register(New(model.FormatXLSX))
	driver.Register(New(model.FormatXLSM))
}

// Driver 是 XLSX / XLSM 的格式驱动。
type Driver struct {
	format model.Format
}

// New 返回绑定到指定格式的驱动，供调用方替换默认注册项。
//
// 非 OOXML 工作簿格式返回 nil：把一个不相关的 Format 塞进注册表，
// 只会在运行期换来一句 SafeRegister 报错，不如在构造时就拒绝。
func New(f model.Format) *Driver {
	switch f {
	case model.FormatXLSX, model.FormatXLSM:
		return &Driver{format: f}
	default:
		return nil
	}
}

// Format 返回该驱动负责的格式。
func (d *Driver) Format() model.Format { return d.format }

// Probe 判定数据源是否属于自己负责的那一档。
//
// 返回值分三层：
//   - 0.99：确属本档（含宏状态一致）；
//   - 0.5 ：是 OOXML 工作簿，但宏状态与本档不符，留给另一档驱动胜出；
//   - 0   ：不是 ZIP，或包内没有工作簿部件。
//
// 宏状态必须参与判定，否则被改名的 xlsm 会被 xlsx 驱动接管，
// 后续按 xlsx 写出时 vbaProject.bin 就成了模型里没有的孤儿部件。
func (d *Driver) Probe(head []byte, r io.ReaderAt, size int64) float64 {
	parts, ok := packageParts(head, r, size)
	if !ok || !parts["[Content_Types].xml"] || !parts["xl/workbook.xml"] {
		return 0
	}
	if parts["xl/vbaProject.bin"] == (d.format == model.FormatXLSM) {
		return 0.99
	}
	return 0.5
}

// packageParts 列出包内部件名。只读中央目录，不解压任何内容。
func packageParts(head []byte, r io.ReaderAt, size int64) (map[string]bool, bool) {
	if !driver.HasZipMagic(head) || r == nil || size <= 0 {
		return nil, false
	}
	zr, err := zip.NewReader(r, size)
	if err != nil {
		return nil, false
	}
	out := make(map[string]bool, len(zr.File))
	for _, f := range zr.File {
		out[strings.TrimPrefix(strings.ReplaceAll(f.Name, "\\", "/"), "/")] = true
	}
	return out, true
}

// Open 把 OOXML 包解析为统一模型。
//
// 成功后返回的 Workbook 已接管包句柄的释放（Workbook.Close 会关掉它）；
// 失败时本函数负责收尾，调用方拿到的只可能是 nil。
func (d *Driver) Open(r io.ReaderAt, size int64, opt *model.ReadOptions) (*model.Workbook, error) {
	if opt == nil {
		opt = model.NewReadOptions()
	}
	pkg, err := opc.Open(r, size, opc.LimitsOf(opt))
	if err != nil {
		return nil, err
	}
	hasMacros := pkg.Has(vbaProjectPart)

	book, err := ooxml.Read(pkg, opt, d.format)
	if err != nil {
		// Read 只在成功时把 pkg 交给 Workbook，因此这里必须自己关。
		_ = pkg.Close()
		return nil, err
	}
	if hasMacros != (d.format == model.FormatXLSM) {
		// 按用户指定的格式读，但把不一致暴露出来：调用方可能是显式
		// WithFormat(FormatXLSX) 打开一个宏文件的。
		book.WB.AddWarning("the file's macro content does not match the format it was opened as (" +
			d.format.String() + ")")
	}
	// 报告已由 ooxml.Read 挂上工作簿（Driver.Open 的签名只能回传 Workbook，
	// 报告借道 Extensions 交给根包，§16）。
	return book.WB, nil
}

// vbaProjectPart 是宏工程的部件名。它在 xlsx 与 xlsm 里是唯一区别，
// 因此判定要按字节存在与否，不能看扩展名。
const vbaProjectPart = "xl/vbaProject.bin"

// Write 把统一模型序列化为 XLSX / XLSM 包。
//
// 保真口径全部落在 internal/ooxml 的编排层：未改动的部件按原字节回写，
// 改动过的才由模型重建，重建丢掉的内容汇进 preserve.Transfer（§13）。
// 本包不再补任何格式细节 —— OOXML 的写法只该有一处。
func (d *Driver) Write(w io.Writer, wb *model.Workbook, opt *model.WriteOptions) error {
	if wb == nil {
		return excelerr.New(excelerr.CodeWriteFailed, "no workbook to write").WithOp("write")
	}
	if err := ooxml.Write(w, wb, opt); err != nil {
		return err
	}
	if d.format == model.FormatXLSX && hasVBAProject(wb) {
		// 存成 xlsx 不等于宏没了：vbaProject.bin 仍会按原字节带回去。
		// 但那是一份"格式说不清内容"的文件，Excel 打开时按 xlsx 忽略宏，
		// 必须提醒调用方改用 xlsm（§9 的提醒）。
		wb.AddWarning("the source contains a VBA project; save it as xlsm to keep the macros usable")
	}
	return nil
}

// hasVBAProject 报告原包里是否有宏工程。
// 两处都要看：读取报告记的是"文件里有过"，RawParts 记的是"字节还在手上"，
// 包句柄被提前关闭时只有其中一处说得准。
func hasVBAProject(wb *model.Workbook) bool {
	if r := preserve.ReportOf(wb); r != nil {
		if _, ok := r.Get(vbaProjectPart); ok {
			return true
		}
	}
	_, ok := wb.RawParts.Get(vbaProjectPart)
	return ok
}

// 编译期确认接口实现，避免签名漂移要等到注册时才炸。
var _ driver.Driver = (*Driver)(nil)
