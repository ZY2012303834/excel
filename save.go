package excel

import (
	"bytes"
	"io"
	"os"
	"path/filepath"
	"runtime"
	"strings"

	"github.com/ZY2012303834/excel/driver"
	excelerr "github.com/ZY2012303834/excel/errors"
	"github.com/ZY2012303834/excel/model"
	"github.com/ZY2012303834/excel/preserve"
)

// 写出侧的统一入口（docs/architecture.md §7.2、§13）。
//
// 根包只做三件事：定格式、选驱动、落文件。任何"哪些部件按原字节回写、
// 哪些由模型重建"的判断都在格式包里，这里一律不碰 —— 那套口径要能
// 被 preserve.Plan 单测，提到根包就测不动了。

// Plan 返回上一次写出时的部件分流结论。
//
// 还没写过、或该格式的驱动不产出分流计划时返回 nil。
// 想知道"这次保存有多少内容是重建出来的、丢了什么"，看它。
func Plan(wb *Workbook) *preserve.Transfer { return preserve.TransferOf(wb) }

// Write 把工作簿序列化为指定格式写入流。
//
// f 为 FormatUnknown 时按工作簿的来源格式写回同格式。
// 驱动未注册（该格式尚未实现写出）时返回可被 errors.Is 捕获的
// ErrUnsupportedFormat / ErrUnsupportedFeature，绝不 panic。
func Write(wb *Workbook, w io.Writer, f Format, opts ...WriteOption) error {
	if wb == nil {
		return excelerr.New(excelerr.CodeWriteFailed, "no workbook to write").WithOp("write")
	}
	if w == nil {
		return excelerr.New(excelerr.CodeWriteFailed, "no destination for the output").WithOp("write")
	}
	if f == FormatUnknown {
		f = wb.SourceFormat
	}
	if f == FormatUnknown {
		return excelerr.New(excelerr.CodeUnsupportedFormat,
			"target format is unknown and the workbook has no source format; pass a format explicitly").WithOp("write")
	}
	d, ok := driver.ByFormat(f)
	if !ok {
		return excelerr.UnsupportedFormat(f.String()).WithOp("write")
	}
	// 驱动的错误原样透出：未实现写出的格式报的是 ErrUnsupportedFeature，
	// 包装一层会让调用方的 errors.Is 判不出来。
	return d.Write(w, wb, model.NewWriteOptions(opts...))
}

// Marshal 序列化到内存字节。
func Marshal(wb *Workbook, f Format, opts ...WriteOption) ([]byte, error) {
	var buf bytes.Buffer
	if err := Write(wb, &buf, f, opts...); err != nil {
		return nil, err
	}
	return buf.Bytes(), nil
}

// Save 按文件名扩展决定格式并写出。
//
// 落盘是"先写同目录临时文件再改名"：写出中途失败时原文件仍然是上一次
// 的完整内容，不会留下一个打不开的半成品。
// 扩展名无法判定格式时退回工作簿的来源格式；两者都没有则报错，
// 因为猜一个格式写出去，调用方要到打开文件时才会发现选错了。
func Save(wb *Workbook, filename string, opts ...WriteOption) error {
	if filename == "" {
		return excelerr.New(excelerr.CodeWriteFailed, "empty file name").WithOp("save")
	}
	f, ok := model.FormatByExtension(filename)
	if !ok {
		if wb != nil {
			f = wb.SourceFormat
		}
		if f == FormatUnknown {
			return excelerr.Errorf(excelerr.CodeUnsupportedFormat,
				"cannot tell the format from %q; use SaveAs to state it", filename).WithOp("save")
		}
	}
	return SaveAs(wb, filename, f, opts...)
}

// SaveAs 按指定格式落盘，忽略扩展名。
//
// 存回工作簿自己打开的那份文件不需要先行 Close：就地覆盖时，全部字节写完、
// 临时文件已关闭之后才释放来源句柄，紧接着才改名。这个顺序同时照顾到两件事：
// 写侧可以在句柄还开着的时候按需读原字节（"未修改部件按原字节回写"靠的就是它），
// 而 Windows 不让一个仍被本进程打开的文件被改名替掉（实测 Access is denied）。
// 反过来先 Close 再写就不行：惰读当场断开，未修改的表只能退回模型重建。
//
// 来源被其他进程占着时改名仍会失败：临时文件会被清掉，目标保持上一次的内容。
// 但要提醒一句：释放来源句柄排在改名之前（Windows 上少了这一步，rename 就会
// 报访问被拒绝），所以就地覆盖一旦走到 release，无论随后改名成没成都已经把
// 来源关掉了 —— 这条路径的失败不是无副作用的：返回 error 之后，工作簿同样
// 不能再靠惰读回写原字节，未进内存的部件只能退回模型重建。目标可能被别的
// 进程锁住时，宁可先 SaveAs 到另一个名字，再自行替换。
//
// 就地覆盖会把来源句柄释放掉：同一工作簿第二次存回原文件时，
// 还没进内存的原字节已经读不到，那部分只能由模型重建，分流计划会如实报出来。
func SaveAs(wb *Workbook, filename string, f Format, opts ...WriteOption) error {
	if filename == "" {
		return excelerr.New(excelerr.CodeWriteFailed, "empty file name").WithOp("save")
	}
	var release func() error
	if src := SourceFile(wb); src != "" && sameFile(src, filename) {
		release = wb.Close
	}
	return writeAtomic(filename, func(w io.Writer) error {
		return Write(wb, w, f, opts...)
	}, release)
}

// writeAtomic 先写临时文件，成功后改名到位。
// 失败路径负责删掉临时文件，不在目录里留下残渣。
//
// release 在临时文件已写完并关闭之后、改名之前调用，
// 只用来释放"就是目标文件"的那个来源句柄。
func writeAtomic(filename string, fill func(io.Writer) error, release func() error) error {
	dir := filepath.Dir(filename)
	tmp, err := os.CreateTemp(dir, "."+filepath.Base(filename)+".tmp-*")
	if err != nil {
		return excelerr.Wrap(excelerr.CodeWriteFailed, err).WithOp("save")
	}
	tmpName := tmp.Name()
	defer func() {
		if err != nil {
			_ = os.Remove(tmpName)
		}
	}()
	// CreateTemp 一律给 0600，直接改名会把已存在文件的权限改掉。
	if info, statErr := os.Stat(filename); statErr == nil {
		_ = tmp.Chmod(info.Mode().Perm())
	} else {
		_ = tmp.Chmod(0o666)
	}
	if err = fill(tmp); err != nil {
		_ = tmp.Close()
		return err
	}
	if err = tmp.Sync(); err != nil {
		_ = tmp.Close()
		return excelerr.Wrap(excelerr.CodeWriteFailed, err).WithOp("save")
	}
	if err = tmp.Close(); err != nil {
		return excelerr.Wrap(excelerr.CodeWriteFailed, err).WithOp("save")
	}
	if release != nil {
		// 字节已经落盘，来源句柄没用了；不把它释放掉，Windows 上的 rename 就会报访问被拒绝。
		if err = release(); err != nil {
			return excelerr.Wrap(excelerr.CodeWriteFailed, err).WithOp("save")
		}
	}
	if err = os.Rename(tmpName, filename); err != nil {
		return excelerr.Wrap(excelerr.CodeWriteFailed, err).WithOp("save")
	}
	return nil
}

// sourceKey 是根包挂来源文件名的键。
//
// 报告与分流计划用的是格式包的键（preserve 里），这里单独一个键
// 是为了让"这个工作簿是从哪个文件打开的"只由负责打开它的根包记录。
const sourceKey = "excel/source-file"

// attachSourceFile 由 Open 调用，记录来源路径供 Save 判定就地覆盖。
func attachSourceFile(wb *Workbook, filename string) {
	if wb == nil || filename == "" {
		return
	}
	if wb.Extensions == nil {
		wb.Extensions = make(map[string]any)
	}
	wb.Extensions[sourceKey] = filename
}

// SourceFile 返回该工作簿打开时的文件名；不是从文件打开的则返回空串。
func SourceFile(wb *Workbook) string {
	if wb == nil || wb.Extensions == nil {
		return ""
	}
	name, _ := wb.Extensions[sourceKey].(string)
	return name
}

// sameFile 判定两个路径是否指向同一个已存在的文件。
// 任一路径不存在时退回按规范化后的绝对路径比较（Windows 大小写不敏感）。
func sameFile(a, b string) bool {
	if a == "" || b == "" {
		return false
	}
	if ia, ea := os.Stat(a); ea == nil {
		if ib, eb := os.Stat(b); eb == nil {
			return os.SameFile(ia, ib)
		}
	}
	abs := func(p string) string {
		if full, err := filepath.Abs(p); err == nil {
			p = full
		}
		return filepath.Clean(p)
	}
	x, y := abs(a), abs(b)
	if runtime.GOOS == "windows" {
		return strings.EqualFold(x, y)
	}
	return x == y
}
