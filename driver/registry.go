package driver

import (
	"fmt"
	"io"
	"sort"
	"sync"

	"github.com/ZY2012303834/excel/model"
)

var (
	mu      sync.RWMutex
	drivers = make(map[model.Format]Driver)
)

// Register 登记一个格式驱动，通常在格式包的 init() 中调用。
// 同一格式重复注册会 panic，以尽早暴露打包错误。
func Register(d Driver) {
	if err := SafeRegister(d); err != nil {
		panic(err)
	}
}

// SafeRegister 与 Register 相同，但返回错误而非 panic。
func SafeRegister(d Driver) error {
	if d == nil {
		return fmt.Errorf("excel: nil driver")
	}
	f := d.Format()
	if f == model.FormatUnknown {
		return fmt.Errorf("excel: driver %T reports FormatUnknown", d)
	}
	mu.Lock()
	defer mu.Unlock()
	if _, dup := drivers[f]; dup {
		return fmt.Errorf("excel: driver already registered for format %q", f)
	}
	drivers[f] = d
	return nil
}

// ByFormat 取某格式的驱动。
func ByFormat(f model.Format) (Driver, bool) {
	mu.RLock()
	defer mu.RUnlock()
	d, ok := drivers[f]
	return d, ok
}

// Supported 报告某格式是否已有驱动。
func Supported(f model.Format) bool {
	_, ok := ByFormat(f)
	return ok
}

// Formats 返回已注册格式，按名称字典序排列，便于生成稳定的文档与错误信息。
func Formats() []model.Format {
	mu.RLock()
	defer mu.RUnlock()
	out := make([]model.Format, 0, len(drivers))
	for f := range drivers {
		out = append(out, f)
	}
	sort.Slice(out, func(i, j int) bool { return out[i].String() < out[j].String() })
	return out
}

// Unregister 摘除某格式的驱动，供测试与插件替换使用。
func Unregister(f model.Format) {
	mu.Lock()
	defer mu.Unlock()
	delete(drivers, f)
}

// Candidates 汇总内置嗅探与各驱动自报的置信度，按置信度降序返回。
//
// 内置嗅探保证即使没有任何驱动注册，Detect 也能给出正确格式；
// 驱动的 Probe 结果排在同分内置结果之前，以便接管特殊变体。
func Candidates(head []byte, r io.ReaderAt, size int64) []Candidate {
	out := Sniff(head, r, size)

	mu.RLock()
	registered := make([]Driver, 0, len(drivers))
	for _, d := range drivers {
		registered = append(registered, d)
	}
	mu.RUnlock()

	for _, d := range registered {
		c := d.Probe(head, r, size)
		if c <= 0 {
			continue
		}
		out = append(out, Candidate{Format: d.Format(), Confidence: c, Driver: d})
	}

	sort.SliceStable(out, func(i, j int) bool { return out[i].Confidence > out[j].Confidence })
	return out
}
