package merger

import (
	"archive/zip"
	"bytes"
	"encoding/csv"
	"encoding/xml"
	"fmt"
	"io"
	"math"
	"os"
	"path/filepath"
	"strconv"
	"strings"
	"unicode/utf8"

	"github.com/xuri/excelize/v2"
	"golang.org/x/text/encoding/simplifiedchinese"
	"golang.org/x/text/transform"
)

// CellType 单元格存储的数据类型
type CellType uint8

const (
	CellTypeString CellType = iota // 文本
	CellTypeNumber                 // 数值
	CellTypeBool                   // 布尔
	CellTypeEmpty                  // 空白
)

// Cell 单元格统一表示，保留原始数据类型与数字格式
type Cell struct {
	Value    string   // 显示用的字符串值（数值保留完整精度）
	Number   float64  // 数值单元格的数值
	Type     CellType // 数据类型
	NumFmtID int      // 内置数字格式编号
	NumFmt   string   // 自定义数字格式代码（优先于 NumFmtID）
}

// SheetData 工作表读取结果，附带每个单元格的类型与格式
type SheetData struct {
	Rows [][]Cell
}

// Text 返回单元格的文本值
func (c *Cell) Text() string { return c.Value }

// TableReader 表格读取器统一抽象
type TableReader interface {
	GetSheets() ([]string, error)
	ReadSheet(sheetName string) ([][]string, error)
	// ReadSheetData 读取带类型与数字格式的工作表数据
	ReadSheetData(sheetName string) (*SheetData, error)
	Close() error
}

// FileFormatType 文件格式类型
type FileFormatType int

const (
	FormatUnknown FileFormatType = iota
	FormatXLSX
	FormatXLS
	FormatCSV
)

// detectFileFormat 通过文件头魔数与内容特征嗅探真实文件类型
func detectFileFormat(filePath string) (FileFormatType, error) {
	f, err := os.Open(filePath)
	if err != nil {
		return FormatUnknown, fmt.Errorf("打开文件失败 [%s]: %w", filepath.Base(filePath), err)
	}
	defer f.Close()

	buf := make([]byte, 512)
	n, err := f.Read(buf)
	if err != nil && err != io.EOF {
		return FormatUnknown, fmt.Errorf("读取文件头失败 [%s]: %w", filepath.Base(filePath), err)
	}
	header := buf[:n]

	// 1. 检查 XLSX / XLSM (ZIP 压缩包格式)
	// 标准 ZIP 头部为 PK\x03\x04 (0x50 0x4B 0x03 0x04) 或空包 PK\x05\x06 / PK\x07\x08
	if len(header) >= 4 {
		if header[0] == 0x50 && header[1] == 0x4B &&
			((header[2] == 0x03 && header[3] == 0x04) ||
				(header[2] == 0x05 && header[3] == 0x06) ||
				(header[2] == 0x07 && header[3] == 0x08)) {
			return FormatXLSX, nil
		}
	}

	// 2. 检查 XLS (Excel 97-2003 BIFF8 / OLE2 复合二进制文档)
	// 魔数固定为 D0 CF 11 E0 A1 B1 1A E1
	if len(header) >= 8 {
		oleHeader := []byte{0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1}
		if bytes.Equal(header[:8], oleHeader) {
			return FormatXLS, nil
		}
	}

	// 3. 检查常见文本 BOM (CSV/TSV/TXT)
	// UTF-8 BOM: EF BB BF
	if len(header) >= 3 && header[0] == 0xEF && header[1] == 0xBB && header[2] == 0xBF {
		return FormatCSV, nil
	}
	// UTF-16 LE: FF FE / UTF-16 BE: FE FF
	if len(header) >= 2 && ((header[0] == 0xFF && header[1] == 0xFE) || (header[0] == 0xFE && header[1] == 0xFF)) {
		return FormatCSV, nil
	}

	// 4. 检查是否为文本表格 (无空控制字符 0x00，且以普通文本/制表符/逗号构成)
	if isTextContent(header) {
		return FormatCSV, nil
	}

	// 5. 兜底策略：按扩展名识别
	ext := strings.ToLower(filepath.Ext(filePath))
	switch ext {
	case ".xlsx", ".xlsm":
		return FormatXLSX, nil
	case ".xls":
		return FormatXLS, nil
	case ".csv":
		return FormatCSV, nil
	}

	return FormatUnknown, nil
}

// isTextContent 粗略判断数据段是否符合文本特征（不含 NUL 二进制控制符）
func isTextContent(data []byte) bool {
	if len(data) == 0 {
		return true
	}
	for _, b := range data {
		if b == 0x00 {
			return false
		}
	}
	return true
}

// detectDelimiter 嗅探 CSV 样本中的主要分隔符（逗号、制表符、分号）
func detectDelimiter(data []byte) rune {
	sample := data
	if len(sample) > 4096 {
		sample = sample[:4096]
	}

	tabs := 0
	commas := 0
	semicolons := 0

	for _, b := range sample {
		switch b {
		case '\t':
			tabs++
		case ',':
			commas++
		case ';':
			semicolons++
		}
	}

	if tabs > commas && tabs > semicolons {
		return '\t'
	}
	if semicolons > commas && semicolons > tabs {
		return ';'
	}
	return ','
}

// NewTableReader 根据文件内容类型与扩展名智能创建对应格式读取器
func NewTableReader(filePath string) (TableReader, error) {
	format, err := detectFileFormat(filePath)
	if err != nil {
		return nil, err
	}

	switch format {
	case FormatXLSX:
		r, err := newExcelizeReader(filePath)
		if err == nil {
			return r, nil
		}
		// 二级容错：尝试 CSV
		if csvR, csvErr := newCsvReader(filePath); csvErr == nil {
			return csvR, nil
		}
		return nil, err

	case FormatXLS:
		r, err := newXlsReader(filePath)
		if err == nil {
			return r, nil
		}
		// 二级容错：若非真正 OLE2 XLS（如老系统伪扩展名），降级尝试 CSV
		if csvR, csvErr := newCsvReader(filePath); csvErr == nil {
			return csvR, nil
		}
		return nil, err

	case FormatCSV:
		r, err := newCsvReader(filePath)
		if err == nil {
			return r, nil
		}
		// 二级容错：尝试 XLS
		if xlsR, xlsErr := newXlsReader(filePath); xlsErr == nil {
			return xlsR, nil
		}
		return nil, err

	default:
		ext := strings.ToLower(filepath.Ext(filePath))
		return nil, fmt.Errorf("不支持的文件格式: %s (扩展名: %s)", filepath.Base(filePath), ext)
	}
}

// ==========================================
// 1. ExcelizeReader (.xlsx / .xlsm)
// ==========================================

type excelizeReader struct {
	f    *excelize.File
	path string
}

func newExcelizeReader(filePath string) (*excelizeReader, error) {
	f, err := excelize.OpenFile(filePath)
	if err != nil {
		return nil, fmt.Errorf("打开 Excel 文件失败 [%s]: %w", filepath.Base(filePath), err)
	}
	return &excelizeReader{f: f, path: filePath}, nil
}

func (r *excelizeReader) GetSheets() ([]string, error) {
	return r.f.GetSheetList(), nil
}

func (r *excelizeReader) ReadSheet(sheetName string) ([][]string, error) {
	// GetRows 获取所有行，并且会自动将数字、日期格式化为可见字符串
	rows, err := r.f.GetRows(sheetName)
	if err != nil {
		return nil, err
	}
	return cleanRows(rows), nil
}

func (r *excelizeReader) ReadSheetData(sheetName string) (*SheetData, error) {
	strRows, err := r.f.GetRows(sheetName, excelize.Options{RawCellValue: true})
	if err != nil {
		return nil, err
	}
	strRows = cleanRows(strRows)

	rows := make([][]Cell, len(strRows))
	for rIdx, row := range strRows {
		rows[rIdx] = make([]Cell, len(row))
		for cIdx, val := range row {
			rows[rIdx][cIdx] = Cell{Value: val, Type: CellTypeString}
		}
	}

	numFmts, xfNumFmtIDs := r.numFmtTable()

	for rIdx, row := range rows {
		for cIdx := range row {
			axis, err := excelize.CoordinatesToCellName(cIdx+1, rIdx+1)
			if err != nil {
				continue
			}
			// excelize 对无 t 属性的数值单元格返回 CellTypeUnset，
			// 因此不能仅凭 GetCellType 判断类型，需要结合原始文本
			dataType, err := r.f.GetCellType(sheetName, axis)
			if err != nil {
				continue
			}
			cell := &rows[rIdx][cIdx]
			switch dataType {
			case excelize.CellTypeBool:
				cell.Type = CellTypeBool
			case excelize.CellTypeInlineString, excelize.CellTypeSharedString,
				excelize.CellTypeError, excelize.CellTypeFormula:
				cell.Type = CellTypeString
			case excelize.CellTypeNumber, excelize.CellTypeDate:
				if v, err := strconv.ParseFloat(cell.Value, 64); err == nil {
					cell.Type = CellTypeNumber
					cell.Number = v
				}
			default:
				// Unset：空白或纯数值，尝试按数值解析
				if cell.Value == "" {
					cell.Type = CellTypeEmpty
				} else if v, err := strconv.ParseFloat(cell.Value, 64); err == nil {
					cell.Type = CellTypeNumber
					cell.Number = v
				}
			}

			styleID, err := r.f.GetCellStyle(sheetName, axis)
			if err != nil || styleID <= 0 || styleID >= len(xfNumFmtIDs) {
				continue
			}
			numFmtID := xfNumFmtIDs[styleID]
			cell.NumFmtID = numFmtID
			if code, ok := numFmts[numFmtID]; ok {
				cell.NumFmt = code
			}
		}
	}

	return &SheetData{Rows: rows}, nil
}

func (r *excelizeReader) Close() error {
	if r.f != nil {
		return r.f.Close()
	}
	return nil
}

// numFmtTable 读取源文件的 styles.xml，返回自定义格式表与 cellXfs 样式编号对应的 numFmtId。
// 不直接使用 excelize.GetStyle：其查找自定义格式时按前缀匹配格式代码，
// 会令 "0.0000" 被 "0.00" 覆盖。
func (r *excelizeReader) numFmtTable() (map[int]string, []int) {
	custom := make(map[int]string)
	var xfIDs []int

	zr, err := zip.OpenReader(r.path)
	if err != nil {
		return custom, xfIDs
	}
	defer zr.Close()

	files := make(map[string]*zip.File, len(zr.File))
	for _, zf := range zr.File {
		files[zf.Name] = zf
	}
	stylesName := "xl/styles.xml"
	if rels, ok := files["xl/_rels/workbook.xml.rels"]; ok {
		if name := stylesPartFromRels(rels); name != "" {
			if _, ok := files[name]; ok {
				stylesName = name
			}
		}
	}
	zf, ok := files[stylesName]
	if !ok {
		return custom, xfIDs
	}
	part, err := zf.Open()
	if err != nil {
		return custom, xfIDs
	}
	defer part.Close()

	type tNumFmt struct {
		ID   int    `xml:"numFmtId,attr"`
		Code string `xml:"formatCode,attr"`
	}
	type tXf struct {
		NumFmtID int `xml:"numFmtId,attr"`
	}
	var styles struct {
		NumFmts struct {
			NumFmt []tNumFmt `xml:"numFmt"`
		} `xml:"numFmts"`
		CellXfs struct {
			Xf []tXf `xml:"xf"`
		} `xml:"cellXfs"`
	}
	if err := xml.NewDecoder(part).Decode(&styles); err != nil {
		return custom, xfIDs
	}

	for _, nf := range styles.NumFmts.NumFmt {
		custom[nf.ID] = nf.Code
	}
	xfIDs = make([]int, len(styles.CellXfs.Xf))
	for i, xf := range styles.CellXfs.Xf {
		xfIDs[i] = xf.NumFmtID
	}
	return custom, xfIDs
}

// stylesPartFromRels 从 workbook.xml.rels 中定位样式部件
func stylesPartFromRels(zf *zip.File) string {
	rc, err := zf.Open()
	if err != nil {
		return ""
	}
	defer rc.Close()

	var rels struct {
		Rel []struct {
			Type   string `xml:"Type,attr"`
			Target string `xml:"Target,attr"`
		} `xml:"Relationship"`
	}
	if err := xml.NewDecoder(rc).Decode(&rels); err != nil {
		return ""
	}
	for _, rel := range rels.Rel {
		if !strings.HasSuffix(rel.Type, "/styles") {
			continue
		}
		target := strings.TrimPrefix(rel.Target, "/")
		if !strings.HasPrefix(target, "xl/") {
			target = "xl/" + target
		}
		return target
	}
	return ""
}

// ==========================================
// 2. XlsReader (.xls 97-2003 BIFF8)
// ==========================================

type xlsReader struct {
	wb   *xlsWorkbook
	path string
}

func newXlsReader(filePath string) (*xlsReader, error) {
	wb, err := openXLS(filePath)
	if err != nil {
		return nil, err
	}
	return &xlsReader{wb: wb, path: filePath}, nil
}

func (r *xlsReader) GetSheets() ([]string, error) {
	names := make([]string, 0, len(r.wb.sheets))
	for _, s := range r.wb.sheets {
		names = append(names, s.name)
	}
	return names, nil
}

func (r *xlsReader) ReadSheet(sheetName string) ([][]string, error) {
	data, err := r.ReadSheetData(sheetName)
	if err != nil {
		return nil, err
	}
	rows := make([][]string, len(data.Rows))
	for rIdx, row := range data.Rows {
		cells := make([]string, len(row))
		for cIdx := range row {
			cells[cIdx] = row[cIdx].Value
		}
		rows[rIdx] = cells
	}
	return rows, nil
}

func (r *xlsReader) ReadSheetData(sheetName string) (*SheetData, error) {
	sheet, ok := r.wb.sheetByID[sheetName]
	if !ok {
		return nil, fmt.Errorf("未找到工作表: %s", sheetName)
	}

	maxRow, maxCol := -1, -1
	for rowIdx, cells := range sheet.rows {
		if int(rowIdx) > maxRow {
			maxRow = int(rowIdx)
		}
		for colIdx := range cells {
			if int(colIdx) > maxCol {
				maxCol = int(colIdx)
			}
		}
	}
	if maxRow < 0 {
		return &SheetData{}, nil
	}

	rows := make([][]Cell, maxRow+1)
	for rowIdx, src := range sheet.rows {
		cells := make([]Cell, maxCol+1)
		for colIdx, cell := range src {
			if cell.Type == CellTypeString && cell.Value == "" {
				cell.Type = CellTypeEmpty
			}
			cells[colIdx] = cell
		}
		rows[rowIdx] = cells
	}

	return &SheetData{Rows: cleanCells(rows)}, nil
}

func (r *xlsReader) Close() error {
	// 数据已在打开时全部读入内存，无需释放句柄
	return nil
}

// ==========================================
// 3. CsvReader (.csv)
// ==========================================

type csvReader struct {
	path string
	rows [][]string
}

func newCsvReader(filePath string) (*csvReader, error) {
	data, err := os.ReadFile(filePath)
	if err != nil {
		return nil, fmt.Errorf("读取 CSV 失败 [%s]: %w", filepath.Base(filePath), err)
	}

	// 智能编码识别与转码：若非 UTF-8，则回退使用 GBK 解码
	var reader io.Reader
	if utf8.Valid(data) {
		reader = bytes.NewReader(data)
	} else {
		reader = transform.NewReader(bytes.NewReader(data), simplifiedchinese.GBK.NewDecoder())
	}

	delimiter := detectDelimiter(data)

	csvR := csv.NewReader(reader)
	csvR.Comma = delimiter
	csvR.FieldsPerRecord = -1 // 允许每行字段数不同
	csvR.LazyQuotes = true

	records, err := csvR.ReadAll()
	if err != nil {
		return nil, fmt.Errorf("解析 CSV 失败 [%s]: %w", filepath.Base(filePath), err)
	}

	return &csvReader{
		path: filePath,
		rows: cleanRows(records),
	}, nil
}

func (r *csvReader) GetSheets() ([]string, error) {
	// CSV 默认视为仅包含一个名为文件名（不含扩展名）的工作表
	base := filepath.Base(r.path)
	ext := filepath.Ext(base)
	name := strings.TrimSuffix(base, ext)
	if name == "" {
		name = "Sheet1"
	}
	return []string{name}, nil
}

func (r *csvReader) ReadSheet(sheetName string) ([][]string, error) {
	return r.rows, nil
}

func (r *csvReader) ReadSheetData(sheetName string) (*SheetData, error) {
	rows := make([][]Cell, len(r.rows))
	for rIdx, row := range r.rows {
		cells := make([]Cell, len(row))
		for cIdx, val := range row {
			cells[cIdx] = inferCell(val)
		}
		rows[rIdx] = cells
	}
	return &SheetData{Rows: rows}, nil
}

func (r *csvReader) Close() error {
	return nil
}

// ==========================================
// 辅助工具：修剪尾部空行与多余空单元格
// ==========================================

func cleanRows(rows [][]string) [][]string {
	// 1. 去除末尾的空白行
	lastNonEmptyRow := -1
	for r := len(rows) - 1; r >= 0; r-- {
		row := rows[r]
		hasContent := false
		for _, cell := range row {
			if strings.TrimSpace(cell) != "" {
				hasContent = true
				break
			}
		}
		if hasContent {
			lastNonEmptyRow = r
			break
		}
	}

	if lastNonEmptyRow == -1 {
		return nil // 全空
	}

	trimmed := rows[:lastNonEmptyRow+1]

	// 2. 统计最大列宽
	maxCols := 0
	for _, row := range trimmed {
		if len(row) > maxCols {
			maxCols = len(row)
		}
	}

	// 3. 补齐每行列数，确保对齐
	result := make([][]string, len(trimmed))
	for r, row := range trimmed {
		newRow := make([]string, maxCols)
		copy(newRow, row)
		result[r] = newRow
	}

	return result
}

// cleanCells 与 cleanRows 逻辑一致，作用于带类型信息的单元格
func cleanCells(rows [][]Cell) [][]Cell {
	lastNonEmptyRow := -1
	for r := len(rows) - 1; r >= 0; r-- {
		hasContent := false
		for _, cell := range rows[r] {
			if strings.TrimSpace(cell.Value) != "" {
				hasContent = true
				break
			}
		}
		if hasContent {
			lastNonEmptyRow = r
			break
		}
	}

	if lastNonEmptyRow == -1 {
		return nil
	}

	trimmed := rows[:lastNonEmptyRow+1]

	maxCols := 0
	for _, row := range trimmed {
		if len(row) > maxCols {
			maxCols = len(row)
		}
	}

	result := make([][]Cell, len(trimmed))
	for r, row := range trimmed {
		if len(row) == maxCols {
			result[r] = row
			continue
		}
		newRow := make([]Cell, maxCols)
		copy(newRow, row)
		for c := len(row); c < maxCols; c++ {
			newRow[c].Type = CellTypeEmpty
		}
		result[r] = newRow
	}

	return result
}

// inferCell 对无类型信息的文本进行数值嗅探（CSV 等纯文本来源）
func inferCell(raw string) Cell {
	cell := Cell{Value: raw, Type: CellTypeString}
	if raw == "" {
		cell.Type = CellTypeEmpty
		return cell
	}
	if v, err := strconv.ParseFloat(strings.TrimSpace(raw), 64); err == nil && !math.IsInf(v, 0) && !math.IsNaN(v) {
		cell.Type = CellTypeNumber
		cell.Number = v
	}
	return cell
}
