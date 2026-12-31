package merger

import (
	"encoding/binary"
	"errors"
	"fmt"
	"math"
	"os"
	"path/filepath"
	"strconv"
	"unicode/utf16"

	"github.com/richardlehane/mscfb"
	"golang.org/x/text/encoding/simplifiedchinese"
)

// 第三方库 extrame/xls 会丢弃数字格式信息，并把数值渲染成日期字符串（例如 0.48 变成 1900-02-16），
// 导致合并后公式/格式全部失真。因此这里直接解析 BIFF8 记录与 OLE 复合文档，
// 完整保留数值类型与数字格式。

// BIFF8 记录编号
const (
	biffBOF        = 0x0809
	biffEOF        = 0x000A
	biffCONTINUE   = 0x003C
	biffSST        = 0x00FC
	biffXF         = 0x00E0
	biffFORMAT     = 0x041E
	biffBOUNDSHEET = 0x0085
	biffCODEPAGE   = 0x00E1
	biffLABELSST   = 0x00FD
	biffLABEL      = 0x0204
	biffNUMBER     = 0x0203
	biffRK         = 0x027E
	biffMULRK      = 0x00BD
	biffBOOLERR    = 0x0205
	biffFORMULA    = 0x0006
	biffSTRING     = 0x0207
	biffRSTRING    = 0x00D6
)

// xlsWorkbook 解析后的 .xls 工作簿
type xlsWorkbook struct {
	codepage  uint16
	xfs       []uint16          // XF 索引 -> FORMAT 索引
	formats   map[uint16]string // FORMAT 索引 -> 格式代码
	sst       []string
	sheets    []*xlsWorkSheet
	sheetByID map[string]*xlsWorkSheet
}

type xlsWorkSheet struct {
	name string
	rows map[uint16]map[uint16]Cell
}

func gbkToString(data []byte) string {
	if s, err := simplifiedchinese.GBK.NewDecoder().String(string(data)); err == nil {
		return s
	}
	return string(data)
}

// openXLS 打开 .xls 文件，读取 OLE 容器中的 Workbook/Book 流并解析
func openXLS(filePath string) (*xlsWorkbook, error) {
	baseName := filepath.Base(filePath)
	f, err := os.Open(filePath)
	if err != nil {
		return nil, fmt.Errorf("打开 XLS 文件失败 [%s]: %w", baseName, err)
	}
	defer f.Close()

	cfb, err := mscfb.New(f)
	if err != nil {
		return nil, fmt.Errorf("解析 XLS 容器失败 [%s]: %w", baseName, err)
	}
	var stream *mscfb.File
	for entry, err := cfb.Next(); err == nil; entry, err = cfb.Next() {
		if entry == nil || entry.Size <= 0 {
			continue
		}
		if entry.Name == "Workbook" || entry.Name == "Book" {
			stream = entry
			break
		}
	}
	if stream == nil {
		return nil, fmt.Errorf("XLS 文件中未找到 Workbook 数据流 [%s]", baseName)
	}
	data := make([]byte, stream.Size)
	if _, err := stream.ReadAt(data, 0); err != nil && len(data) > 0 {
		return nil, fmt.Errorf("读取 XLS 数据流失败 [%s]: %w", baseName, err)
	}
	wb, err := parseWorkbook(data)
	if err != nil {
		return nil, fmt.Errorf("解析 XLS 失败 [%s]: %w", baseName, err)
	}
	return wb, nil
}

// biffRecord 一条 BIFF 记录
type biffRecord struct {
	id   uint16
	data []byte
}

// nextRecord 读取 buf[pos:] 处的一条记录
func nextRecord(buf []byte, pos int) (biffRecord, int, bool) {
	if pos+4 > len(buf) {
		return biffRecord{}, pos, false
	}
	rec := biffRecord{id: binary.LittleEndian.Uint16(buf[pos:])}
	size := int(binary.LittleEndian.Uint16(buf[pos+2:]))
	start := pos + 4
	end := start + size
	if end > len(buf) {
		end = len(buf)
	}
	rec.data = buf[start:end]
	return rec, end, true
}

// parseSST 解析 SST 及其 CONTINUE 续接记录，正确维护每段的字符宽度标志
func parseSST(data []byte, rest [][]byte) []string {
	if len(data) < 8 {
		return nil
	}
	count := int(binary.LittleEndian.Uint32(data[4:]))
	strs := make([]string, 0, count)
	pos := 8
	frag := 0
	for len(strs) < count && pos <= len(data) {
		if pos == len(data) {
			// 字符串恰好在本段末尾结束，切换到下一个 CONTINUE 片段，
			// 段首为新字符串头（cch + grbit）
			if frag >= len(rest) {
				break
			}
			data = rest[frag]
			frag++
			pos = 0
			continue
		}
		if pos+3 > len(data) {
			break
		}
		cch := int(binary.LittleEndian.Uint16(data[pos:]))
		flags := data[pos+2]
		pos += 3
		var runLen, extLen int
		if flags&0x08 != 0 {
			if pos+2 > len(data) {
				break
			}
			runLen = int(binary.LittleEndian.Uint16(data[pos:]))
			pos += 2
		}
		if flags&0x04 != 0 {
			if pos+4 > len(data) {
				break
			}
			extLen = int(binary.LittleEndian.Uint32(data[pos:]))
			pos += 4
		}
		wide := flags&0x01 != 0
		var sb []byte
		remaining := cch
		for {
			avail := len(data) - pos
			if wide {
				need := remaining * 2
				if need <= avail {
					u := make([]uint16, remaining)
					for i := range u {
						u[i] = binary.LittleEndian.Uint16(data[pos+i*2:])
					}
					sb = append(sb, string(utf16.Decode(u))...)
					pos += need
					break
				}
				// 片段耗尽
				n := avail / 2
				u := make([]uint16, n)
				for i := range u {
					u[i] = binary.LittleEndian.Uint16(data[pos+i*2:])
				}
				sb = append(sb, string(utf16.Decode(u))...)
				remaining -= n
				pos = len(data)
			} else {
				need := remaining
				if need <= avail {
					sb = append(sb, gbkToString(data[pos:pos+need])...)
					pos += need
					break
				}
				sb = append(sb, gbkToString(data[pos:])...)
				remaining -= avail
				pos = len(data)
			}
			if frag >= len(rest) {
				break
			}
			data = rest[frag]
			frag++
			pos = 0
			if pos >= len(data) {
				break
			}
			wide = data[pos]&0x01 != 0
			pos++
		}
		strs = append(strs, string(sb))
		pos += runLen * 4
		pos += extLen
	}
	return strs
}

// parseWorkbook 解析整个 BIFF 数据流
func parseWorkbook(buf []byte) (*xlsWorkbook, error) {
	wb := &xlsWorkbook{
		formats:   make(map[uint16]string),
		sheetByID: make(map[string]*xlsWorkSheet),
	}

	// 先定位全局子流中的 CODEPAGE，后续工作表名与 FORMAT 依赖它
	scan := 0
	for {
		rec, next, ok := nextRecord(buf, scan)
		if !ok {
			break
		}
		scan = next
		if rec.id == biffCODEPAGE && len(rec.data) >= 2 {
			wb.codepage = binary.LittleEndian.Uint16(rec.data)
		}
		if rec.id == biffEOF {
			break
		}
	}

	type sheetRef struct {
		name   string
		offset int
	}
	var refs []sheetRef

	pos := 0
	rec, pos, ok := nextRecord(buf, pos)
	if !ok || rec.id != biffBOF {
		return nil, errors.New("非法的 XLS 文件头")
	}
	if len(rec.data) >= 2 {
		version := binary.LittleEndian.Uint16(rec.data)
		if version != 0x0600 {
			return nil, fmt.Errorf("仅支持 Excel 97-2003 (BIFF8) 格式，当前版本标识: 0x%04X", version)
		}
	}

	// 全局区：BOUNDSHEET / FORMAT / XF / SST / CODEPAGE
	for {
		rec, next, ok := nextRecord(buf, pos)
		if !ok {
			break
		}
		pos = next
		switch rec.id {
		case biffEOF:
			pos = next
			goto sheets
		case biffBOUNDSHEET:
			if len(rec.data) >= 8 {
				offset := int(binary.LittleEndian.Uint32(rec.data))
				// BOUNDSHEET: lbPlyPos(4) + grbit(2) + ShortXLUnicodeString（cch 1 字节 + grbit 1 字节 + 字符）
				name, _ := decodeShortString(rec.data[6:], 1)
				refs = append(refs, sheetRef{name: name, offset: offset})
			}
		case biffCODEPAGE:
			if len(rec.data) >= 2 {
				wb.codepage = binary.LittleEndian.Uint16(rec.data)
			}
		case biffFORMAT:
			if len(rec.data) >= 2 {
				idx := binary.LittleEndian.Uint16(rec.data)
				code, _ := decodeShortString(rec.data[2:], 2)
				wb.formats[idx] = code
			}
		case biffXF:
			if len(rec.data) >= 4 {
				wb.xfs = append(wb.xfs, binary.LittleEndian.Uint16(rec.data[2:]))
			}
		case biffSST:
			var cont [][]byte
			scan := pos
			for {
				r, nx, ok := nextRecord(buf, scan)
				if !ok || r.id != biffCONTINUE {
					break
				}
				cont = append(cont, r.data)
				scan = nx
			}
			wb.sst = parseSST(rec.data, cont)
		}
	}
sheets:
	for _, ref := range refs {
		sh := parseWorksheet(buf, ref.offset, wb)
		sh.name = ref.name
		wb.sheets = append(wb.sheets, sh)
		wb.sheetByID[sh.name] = sh
	}
	return wb, nil
}

// decodeShortString 解码 BIFF8 的 XLUnicodeString（长度前缀 1 或 2 字节），
// 返回字符串及消耗的字节数
func decodeShortString(data []byte, lenSize int) (string, int) {
	if lenSize == 1 {
		if len(data) < 2 {
			return "", len(data)
		}
		s, used := decodeStringBody(data[1:], int(data[0]))
		return s, used + 1
	}
	if len(data) < 3 {
		return "", len(data)
	}
	cch := int(binary.LittleEndian.Uint16(data))
	s, used := decodeStringBody(data[2:], cch)
	return s, used + 2
}

// decodeStringBody 解码字符数据主体（不含长度字段）
func decodeStringBody(data []byte, cch int) (string, int) {
	if data == nil {
		return "", 0
	}
	flags := data[0]
	pos := 1
	var runLen, extLen int
	if flags&0x08 != 0 {
		if pos+2 > len(data) {
			return "", pos
		}
		runLen = int(binary.LittleEndian.Uint16(data[pos:]))
		pos += 2
	}
	if flags&0x04 != 0 {
		if pos+4 > len(data) {
			return "", pos
		}
		extLen = int(binary.LittleEndian.Uint32(data[pos:]))
		pos += 4
	}
	// 个别写入端（如 xlwt）生成 UTF-16 文本时并不设置宽字符标志，
	// 此时按字符数换算的压缩字节数会不足以容纳剩余数据，据此纠正
	wide := flags&0x01 != 0
	if !wide {
		rest := len(data) - pos - runLen*4 - extLen
		if rest <= 0 || cch > rest {
			wide = true
		}
	}

	var s string
	if wide {
		need := cch * 2
		if need > len(data)-pos {
			need = len(data) - pos
			need -= need % 2
		}
		u := make([]uint16, need/2)
		for i := range u {
			u[i] = binary.LittleEndian.Uint16(data[pos+i*2:])
		}
		s = string(utf16.Decode(u))
		pos += need
	} else {
		need := cch
		if need > len(data)-pos {
			need = len(data) - pos
		}
		s = gbkToString(data[pos : pos+need])
		pos += need
	}
	pos += runLen * 4
	pos += extLen
	if pos > len(data) {
		pos = len(data)
	}
	return s, pos
}

// parseWorksheet 解析单个工作表子流
func parseWorksheet(buf []byte, offset int, wb *xlsWorkbook) *xlsWorkSheet {
	sh := &xlsWorkSheet{rows: make(map[uint16]map[uint16]Cell)}
	if offset <= 0 || offset+4 > len(buf) {
		return sh
	}
	rec, pos, ok := nextRecord(buf, offset)
	if !ok || rec.id != biffBOF {
		return sh
	}

	put := func(row, col uint16, c Cell) {
		cells, known := sh.rows[row]
		if !known {
			cells = make(map[uint16]Cell)
			sh.rows[row] = cells
		}
		cells[col] = c
	}

	// STRING 记录承接 FORMULA 记录的文本型计算结果
	var (
		pendingSet bool
		pendingRow uint16
		pendingCol uint16
	)

	for {
		rec, next, ok := nextRecord(buf, pos)
		if !ok {
			break
		}
		pos = next
		if rec.id == biffEOF {
			break
		}
		switch rec.id {
		case biffNUMBER:
			if len(rec.data) >= 14 {
				xf := binary.LittleEndian.Uint16(rec.data[4:])
				val := math.Float64frombits(binary.LittleEndian.Uint64(rec.data[6:]))
				put(recRow(rec.data), recCol(rec.data), newNumericCell(val, xf, wb))
			}
		case biffRK:
			if len(rec.data) >= 10 {
				xf := binary.LittleEndian.Uint16(rec.data[4:])
				val := decodeRK(binary.LittleEndian.Uint32(rec.data[6:]))
				put(recRow(rec.data), recCol(rec.data), newNumericCell(val, xf, wb))
			}
		case biffMULRK:
			if len(rec.data) < 6 {
				continue
			}
			row := recRow(rec.data)
			firstCol := recCol(rec.data)
			n := (len(rec.data) - 6) / 6
			for i := 0; i < n; i++ {
				base := 4 + i*6
				xf := binary.LittleEndian.Uint16(rec.data[base:])
				val := decodeRK(binary.LittleEndian.Uint32(rec.data[base+2:]))
				put(row, firstCol+uint16(i), newNumericCell(val, xf, wb))
			}
		case biffLABELSST:
			if len(rec.data) >= 10 {
				idx := binary.LittleEndian.Uint32(rec.data[6:])
				val := ""
				if int(idx) < len(wb.sst) {
					val = wb.sst[idx]
				}
				put(recRow(rec.data), recCol(rec.data), newTextCell(val))
			}
		case biffLABEL, biffRSTRING:
			if len(rec.data) >= 8 {
				val, _ := decodeShortString(rec.data[6:], 2)
				put(recRow(rec.data), recCol(rec.data), newTextCell(val))
			}
		case biffBOOLERR:
			if len(rec.data) >= 8 {
				v := rec.data[6]
				if rec.data[7] == 0 {
					put(recRow(rec.data), recCol(rec.data), Cell{Value: strconv.FormatBool(v != 0), Type: CellTypeBool})
				} else {
					put(recRow(rec.data), recCol(rec.data), newTextCell(errorText(v)))
				}
			}
		case biffFORMULA:
			if len(rec.data) < 14 {
				continue
			}
			row := recRow(rec.data)
			col := recCol(rec.data)
			xf := binary.LittleEndian.Uint16(rec.data[4:])
			res := rec.data[6:14]
			put(row, col, classifyFormulaResult(res, xf, wb))
			if isStringFormulaResult(res) {
				// 文本结果由随后的 STRING 记录填充
				pendingRow, pendingCol = row, col
				pendingSet = true
			}
		case biffSTRING:
			if pendingSet {
				val, _ := decodeShortString(rec.data, 2)
				put(pendingRow, pendingCol, newTextCell(val))
				pendingSet = false
			}
		}
	}
	return sh
}

func isStringFormulaResult(res []byte) bool {
	return res[6] == 0xFF && res[7] == 0xFF && res[0] == 0 &&
		res[1] == 0 && res[2] == 0 && res[3] == 0
}

// recRow、recCol 读取单元格记录头中的行号与列号
func recRow(data []byte) uint16 { return binary.LittleEndian.Uint16(data) }
func recCol(data []byte) uint16 { return binary.LittleEndian.Uint16(data[2:]) }

// decodeRK 解码 RK 压缩数值
func decodeRK(rk uint32) float64 {
	var val float64
	if rk&2 != 0 {
		val = float64(int32(rk) >> 2)
	} else {
		val = math.Float64frombits(uint64(rk&0xFFFFFFFC) << 32)
	}
	if rk&1 != 0 {
		val /= 100
	}
	return val
}

// classifyFormulaResult 依据 FORMULA 记录 8 字节结果判断单元格类型
func classifyFormulaResult(res []byte, xf uint16, wb *xlsWorkbook) Cell {
	switch {
	case isStringFormulaResult(res):
		// 文本结果，等待 STRING 记录
		return Cell{Type: CellTypeEmpty}
	case res[6] == 0xFF && res[7] == 0xFF && res[0] == 0x03 && res[2] == 0:
		return newTextCell(errorText(res[0]))
	case res[6] == 0xFF && res[7] == 0xFF && res[0] == 0x01 && res[2] == 0:
		return Cell{Value: strconv.FormatBool(res[2] != 0), Type: CellTypeBool}
	default:
		val := math.Float64frombits(binary.LittleEndian.Uint64(res))
		return newNumericCell(val, xf, wb)
	}
}

func errorText(code byte) string {
	switch code {
	case 0x00:
		return "#NULL!"
	case 0x07:
		return "#DIV/0!"
	case 0x0F:
		return "#VALUE!"
	case 0x17:
		return "#REF!"
	case 0x1D:
		return "#NAME?"
	case 0x24:
		return "#NUM!"
	case 0x2A:
		return "#N/A"
	}
	return "#ERR"
}

// newNumericCell 构造数值单元格，并按 XF 索引映射数字格式
func newNumericCell(val float64, xf uint16, wb *xlsWorkbook) Cell {
	c := Cell{Value: strconv.FormatFloat(val, 'f', -1, 64), Number: val, Type: CellTypeNumber}
	if int(xf) < len(wb.xfs) {
		fmtIdx := wb.xfs[xf]
		if code, ok := wb.formats[fmtIdx]; ok {
			c.NumFmt = code
		} else if fmtIdx != 0 {
			c.NumFmtID = int(fmtIdx)
		}
	}
	return c
}

func newTextCell(val string) Cell {
	t := CellTypeString
	if val == "" {
		t = CellTypeEmpty
	}
	return Cell{Value: val, Type: t}
}

// builtinNumFmtCode 内置数字格式编号 -> 格式代码；非内置编号返回 false
func builtinNumFmtCode(id int) (string, bool) {
	switch id {
	case 0:
		return "General", true
	case 1:
		return "0", true
	case 2:
		return "0.00", true
	case 3:
		return "#,##0", true
	case 4:
		return "#,##0.00", true
	case 9:
		return "0%", true
	case 10:
		return "0.00%", true
	case 11:
		return "0.00E+00", true
	case 12:
		return "# ?/?", true
	case 13:
		return "# ??/??", true
	case 14:
		return "mm-dd-yy", true
	case 15:
		return "d-mmm-yy", true
	case 16:
		return "d-mmm", true
	case 17:
		return "mmm-yy", true
	case 18:
		return "h:mm AM/PM", true
	case 19:
		return "h:mm:ss AM/PM", true
	case 20:
		return "h:mm", true
	case 21:
		return "h:mm:ss", true
	case 22:
		return "m/d/yy h:mm", true
	case 37:
		return "#,##0 ;(#,##0)", true
	case 38:
		return "#,##0 ;[Red](#,##0)", true
	case 39:
		return "#,##0.00;(#,##0.00)", true
	case 40:
		return "#,##0.00;[Red](#,##0.00)", true
	case 45:
		return "mm:ss", true
	case 46:
		return "[h]:mm:ss", true
	case 47:
		return "mmss.0", true
	case 48:
		return "##0.0E+0", true
	case 49:
		return "@", true
	}
	return "", false
}
