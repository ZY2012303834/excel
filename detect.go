package excel

import (
	"bytes"
	"io"
	"os"

	excelerr "github.com/ZY2012303834/excel/errors"

	"github.com/ZY2012303834/excel/driver"
	"github.com/ZY2012303834/excel/model"
)

// Detect 识别文件的真实格式。
//
// 识别不依赖扩展名：先判容器魔数，再看容器内部件，最后看内容特征
// （见 docs/architecture.md §8）。因此改名为 .xls 的 xlsx、
// HTML 表格、Excel 2003 SpreadsheetML 都能被正确区分。
//
// 加密文件返回可被 errors.Is(err, excelerr.ErrPasswordProtected) 捕获的错误，
// 而不是"文件损坏"。
func Detect(filename string) (Format, error) {
	f, err := os.Open(filename)
	if err != nil {
		return FormatUnknown, excelerr.Wrap(excelerr.CodeReadFailed, err).WithOp("detect")
	}
	defer f.Close()

	info, err := f.Stat()
	if err != nil {
		return FormatUnknown, excelerr.Wrap(excelerr.CodeReadFailed, err).WithOp("detect")
	}
	return detect(f, info.Size(), filename)
}

// DetectBytes 识别内存中数据的格式。
func DetectBytes(data []byte) (Format, error) {
	return detect(bytes.NewReader(data), int64(len(data)), "")
}

// DetectReader 识别随机读取源的格式。
func DetectReader(r io.ReaderAt, size int64) (Format, error) {
	return detect(r, size, "")
}

// IsSupported 报告该格式当前是否已有可用驱动。
func IsSupported(f Format) bool {
	return driver.Supported(f)
}

// RegisteredFormats 返回已注册驱动的格式列表。
func RegisteredFormats() []Format {
	return driverFormats()
}

func detect(r io.ReaderAt, size int64, hint string) (Format, error) {
	if r == nil {
		return FormatUnknown, excelerr.New(excelerr.CodeInvalidFile, "nil reader")
	}
	if size <= 0 {
		return FormatUnknown, excelerr.New(excelerr.CodeInvalidFile, "empty input")
	}

	n := size
	if n > driver.HeadSize {
		n = driver.HeadSize
	}
	head := make([]byte, n)
	if _, err := r.ReadAt(head, 0); err != nil && !errorsIsEOF(err) {
		return FormatUnknown, excelerr.ReadFailed(err)
	}

	if driver.IsEncrypted(r, size) {
		return FormatUnknown, excelerr.PasswordProtected("")
	}

	cands := driver.Candidates(head, r, size)
	if len(cands) == 0 {
		// 没有候选有两种截然不同的来历：容器完好但不含电子表格部件，
		// 或者容器头部在、目录已经读不出来（截断）。前者是识别问题，
		// 后者必须报损坏，否则用户会去查格式而不是去重新下载。
		if cerr := driver.ContainerError(head, r, size); cerr != nil {
			return FormatUnknown, excelerr.Corrupted(
				"container signature is present but its directory cannot be read; the file is truncated", cerr).WithOp("detect")
		}
		return FormatUnknown, excelerr.UnknownFormat("no container signature matched")
	}
	best := pickCandidate(cands, hint)
	if best.Confidence < driver.MinConfidence {
		return FormatUnknown, excelerr.UnknownFormat(
			"weak match: " + best.Format.String())
	}
	return best.Format, nil
}

// pickCandidate 取置信度最高的候选；并列时用扩展名打破平局。
//
// 扩展名只作为同分裁判，绝不作为唯一依据：
// 若某候选明显更高，即使扩展名与之不符也仍按内容判定。
func pickCandidate(cands []driver.Candidate, hint string) driver.Candidate {
	best := cands[0]
	var tied []driver.Candidate
	for _, c := range cands[1:] {
		switch {
		case c.Confidence > best.Confidence:
			best = c
			tied = tied[:0]
		case c.Confidence == best.Confidence:
			tied = append(tied, c)
		}
	}
	if len(tied) == 0 || hint == "" {
		return best
	}
	if want, ok := model.FormatByExtension(hint); ok {
		if best.Format == want {
			return best
		}
		for _, c := range tied {
			if c.Format == want {
				return c
			}
		}
	}
	return best
}

func errorsIsEOF(err error) bool {
	return err == io.EOF
}

func driverFormats() []Format {
	fs := driver.Formats()
	out := make([]Format, len(fs))
	for i, f := range fs {
		out[i] = f
	}
	return out
}
