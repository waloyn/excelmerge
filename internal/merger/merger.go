package merger

import (
	"context"
	"fmt"
	"os"
	"path/filepath"
	"sort"
	"strconv"
	"strings"
	"time"

	"github.com/xuri/excelize/v2"
)

const (
	// MaxExcelRows Excel 单个工作表最大支持行数
	MaxExcelRows = 1048576
)

// DefaultMerger 默认合并器实现
type DefaultMerger struct{}

func NewDefaultMerger() *DefaultMerger {
	return &DefaultMerger{}
}

// Run 执行合并任务
func (m *DefaultMerger) Run(ctx context.Context, cfg MergeConfig, cb ProgressCallback) (*MergeResult, error) {
	startTime := time.Now()

	// 1. 规范化源目录
	if cfg.InputDir == "" {
		return nil, fmt.Errorf("源目录不能为空")
	}
	absInputDir, err := filepath.Abs(cfg.InputDir)
	if err != nil {
		return nil, fmt.Errorf("无法解析源目录路径: %w", err)
	}
	dirInfo, err := os.Stat(absInputDir)
	if err != nil || !dirInfo.IsDir() {
		return nil, fmt.Errorf("指定路径不存在或不是目录: %s", absInputDir)
	}

	// 2. 规范化输出路径
	outPath := strings.TrimSpace(cfg.OutputPath)
	if outPath == "" {
		outPath = filepath.Join(absInputDir, fmt.Sprintf("合并结果_%s.xlsx", time.Now().Format("20060102_150405")))
	}
	absOutPath, err := filepath.Abs(outPath)
	if err != nil {
		return nil, fmt.Errorf("无法解析输出文件路径: %w", err)
	}
	if strings.ToLower(filepath.Ext(absOutPath)) != ".xlsx" {
		absOutPath += ".xlsx"
	}

	// 3. 规范化参数默认值
	if cfg.HeaderRows < 0 {
		cfg.HeaderRows = 0
	}
	if cfg.SkipTailRows < 0 {
		cfg.SkipTailRows = 0
	}
	if len(cfg.Extensions) == 0 {
		cfg.Extensions = []string{".xlsx", ".xlsm", ".xls", ".csv"}
	}
	targetExts := make(map[string]bool)
	for _, ext := range cfg.Extensions {
		e := strings.ToLower(strings.TrimSpace(ext))
		if !strings.HasPrefix(e, ".") {
			e = "." + e
		}
		targetExts[e] = true
	}

	// 4. 扫描待处理文件
	cbLog(cb, LogLevelInfo, fmt.Sprintf("开始扫描目录: %s", absInputDir))
	matchedFiles, err := scanFiles(absInputDir, cfg.Recurse, targetExts, absOutPath)
	if err != nil {
		return nil, fmt.Errorf("扫描目录出错: %w", err)
	}

	totalFiles := len(matchedFiles)
	if totalFiles == 0 {
		cbLog(cb, LogLevelWarn, fmt.Sprintf("未在目录中找到符合条件的表格文件: %s", absInputDir))
		return &MergeResult{
			OutputPath: absOutPath,
			TotalFiles: 0,
			Duration:   time.Since(startTime),
		}, nil
	}

	cbLog(cb, LogLevelInfo, fmt.Sprintf("找到 %d 个待合并表格文件，表头行数 = %d，跳过表末尾行数 = %d", totalFiles, cfg.HeaderRows, cfg.SkipTailRows))

	// 5. 初始化 Excel 输出文件
	outF := excelize.NewFile()
	defer func() {
		_ = outF.Close()
	}()

	const resultSheetName = "合并结果"
	defaultSheet := outF.GetSheetName(0)

	usedSheetNames := make(map[string]bool)
	var createdSheets []string

	if cfg.OutputMode == OutputModeSingleSheet {
		if defaultSheet != "" {
			_ = outF.SetSheetName(defaultSheet, resultSheetName)
		} else {
			_, _ = outF.NewSheet(resultSheetName)
		}
		usedSheetNames[strings.ToLower(resultSheetName)] = true
	}

	singleNextRow := 1
	singleHeaderWritten := false
	singleBaseCols := 0
	var singlePlan formatPlan

	mergedSheets := 0
	totalRowsWritten := 0
	srcOffset := 0
	if cfg.AddSourceColumns {
		srcOffset = 2
	}

	// 6. 逐个文件合并处理
	for fIndex, fPath := range matchedFiles {
		// 检查上下文取消
		select {
		case <-ctx.Done():
			cbLog(cb, LogLevelWarn, "用户已取消合并操作")
			return nil, ctx.Err()
		default:
		}

		fileName := filepath.Base(fPath)
		cbProgress(cb, MergeStats{
			TotalFiles:   totalFiles,
			CurrentFile:  fileName,
			FileIndex:    fIndex + 1,
			MergedSheets: mergedSheets,
			TotalRows:    totalRowsWritten,
			Duration:     time.Since(startTime),
		})

		reader, err := NewTableReader(fPath)
		if err != nil {
			cbLog(cb, LogLevelWarn, fmt.Sprintf("无法读取文件 [%s]: %v", fileName, err))
			continue
		}

		sheetNames, err := reader.GetSheets()
		if err != nil {
			_ = reader.Close()
			cbLog(cb, LogLevelWarn, fmt.Sprintf("获取工作表列表失败 [%s]: %v", fileName, err))
			continue
		}

		// 挑选目标工作表（严格受工作表选择约束）
		var targetSheets []string
		for sIdx, sName := range sheetNames {
			if isSheetSelected(sName, sIdx, &cfg) {
				targetSheets = append(targetSheets, sName)
			}
		}

		if len(targetSheets) == 0 {
			_ = reader.Close()
			cbLog(cb, LogLevelWarn, fmt.Sprintf("[%s] 未找到符合条件的工作表，已跳过。全部工作表: %s", fileName, strings.Join(sheetNames, ", ")))
			continue
		}

		// 多表输出模式下的每个文件独立控制状态
		var perFileDestSheet string
		perFileNextRow := 1
		perFileHeaderWritten := false
		perFileBaseCols := 0
		var perFilePlan formatPlan

		// 处理每个选中的工作表
		for _, sName := range targetSheets {
			select {
			case <-ctx.Done():
				_ = reader.Close()
				return nil, ctx.Err()
			default:
			}

			data, err := reader.ReadSheetData(sName)
			if err != nil {
				cbLog(cb, LogLevelWarn, fmt.Sprintf("读取工作表失败 [%s/%s]: %v", fileName, sName, err))
				continue
			}
			rows := data.Rows

			totalSheetRows := len(rows)
			if totalSheetRows == 0 {
				cbLog(cb, LogLevelInfo, fmt.Sprintf("[%s/%s] 为空工作表，已跳过", fileName, sName))
				continue
			}
			if cfg.SkipTailRows >= totalSheetRows {
				cbLog(cb, LogLevelInfo, fmt.Sprintf("[%s/%s] 总共 %d 行，跳过表末尾 %d 行后无内容，已跳过", fileName, sName, totalSheetRows, cfg.SkipTailRows))
				continue
			}
			rows = rows[:totalSheetRows-cfg.SkipTailRows]
			totalSheetRows = len(rows)

			totalSheetCols := len(rows[0])

			// 根据模式确定是否已写入表头及跳过行数
			var currentHeaderWritten bool
			var currentNextRow int
			if cfg.OutputMode == OutputModePerFileSheet {
				currentHeaderWritten = perFileHeaderWritten
				currentNextRow = perFileNextRow
			} else {
				currentHeaderWritten = singleHeaderWritten
				currentNextRow = singleNextRow
			}

			// 计算写入计划
			skipRows := 0
			if currentHeaderWritten {
				skipRows = cfg.HeaderRows
			}
			if skipRows >= totalSheetRows {
				cbLog(cb, LogLevelInfo, fmt.Sprintf("[%s/%s] 只有表头（总共 %d 行，表头 %d 行），已跳过", fileName, sName, totalSheetRows, cfg.HeaderRows))
				continue
			}

			// 本次写入的数据行数（若未写入表头，包含表头行与后续数据行）
			rowsToWrite := totalSheetRows - skipRows
			if currentNextRow+rowsToWrite-1 > MaxExcelRows {
				_ = reader.Close()
				return nil, fmt.Errorf("合并后的行数超过 Excel 上限(%d 行)，已在 [%s/%s] 处停止", MaxExcelRows, fileName, sName)
			}

			// 确定目标 Sheet 并进行列数一致性检测
			var destSheet string
			if cfg.OutputMode == OutputModePerFileSheet {
				if perFileDestSheet == "" {
					perFileDestSheet = SanitizeSheetName(fileName, usedSheetNames)
					if len(createdSheets) == 0 && defaultSheet != "" {
						_ = outF.SetSheetName(defaultSheet, perFileDestSheet)
					} else {
						_, _ = outF.NewSheet(perFileDestSheet)
					}
					createdSheets = append(createdSheets, perFileDestSheet)
				}
				destSheet = perFileDestSheet

				if !perFileHeaderWritten {
					perFileBaseCols = totalSheetCols
				} else if totalSheetCols != perFileBaseCols {
					cbLog(cb, LogLevelWarn, fmt.Sprintf("[%s/%s] 列数为 %d，与该文件首个表格的 %d 列不一致，请注意核对！", fileName, sName, totalSheetCols, perFileBaseCols))
				}
			} else {
				destSheet = resultSheetName
				if !singleHeaderWritten {
					singleBaseCols = totalSheetCols
				} else if totalSheetCols != singleBaseCols {
					cbLog(cb, LogLevelWarn, fmt.Sprintf("[%s/%s] 列数为 %d，与首个表格的 %d 列不一致，请注意核对！", fileName, sName, totalSheetCols, singleBaseCols))
				}
			}

			// 写入行数据
			for rOffset := 0; rOffset < rowsToWrite; rOffset++ {
				srcRowIdx := skipRows + rOffset
				srcRow := rows[srcRowIdx]
				curDestRow := currentNextRow + rOffset

				// 构造写入行
				rowVals := make([]interface{}, srcOffset+len(srcRow))

				if cfg.AddSourceColumns {
					if !currentHeaderWritten && srcRowIdx < cfg.HeaderRows {
						// 首个表格的表头行
						if srcRowIdx == cfg.HeaderRows-1 {
							rowVals[0] = "来源文件"
							rowVals[1] = "来源工作表"
						} else {
							rowVals[0] = ""
							rowVals[1] = ""
						}
					} else {
						// 正常数据行
						rowVals[0] = fileName
						rowVals[1] = sName
					}
				}

				for cIdx := range srcRow {
					rowVals[srcOffset+cIdx] = cellWriteValue(&srcRow[cIdx])
				}

				cellCoord, err := excelize.CoordinatesToCellName(1, curDestRow)
				if err == nil {
					_ = outF.SetSheetRow(destSheet, cellCoord, &rowVals)
				}
			}

			// 记录带数字格式的单元格，待整表写入后统一绑定样式
			if cfg.OutputMode == OutputModePerFileSheet {
				perFilePlan.add(destSheet, currentNextRow, rowsToWrite, skipRows, srcOffset, rows)
			} else {
				singlePlan.add(destSheet, currentNextRow, rowsToWrite, skipRows, srcOffset, rows)
			}

			if cfg.OutputMode == OutputModePerFileSheet {
				perFileNextRow += rowsToWrite
				perFileHeaderWritten = true
			} else {
				singleNextRow += rowsToWrite
				singleHeaderWritten = true
			}

			totalRowsWritten += rowsToWrite
			mergedSheets++
			cbLog(cb, LogLevelInfo, fmt.Sprintf("  + [%s] [%s] -> [%s] 成功写入 %d 行", fileName, sName, destSheet, rowsToWrite))
		}

		if cfg.OutputMode == OutputModePerFileSheet && perFileDestSheet != "" {
			perFilePlan.apply(outF)
			adjustColumnWidths(outF, perFileDestSheet, perFileBaseCols+srcOffset)
		}

		_ = reader.Close()
	}

	if mergedSheets == 0 {
		cbLog(cb, LogLevelWarn, "未能从任何文件中提取到有效数据，未生成结果文件。")
		return &MergeResult{
			OutputPath:   absOutPath,
			TotalFiles:   totalFiles,
			MergedSheets: 0,
			TotalRows:    0,
			Duration:     time.Since(startTime),
		}, nil
	}

	// 7. 单表模式下调整列宽
	if cfg.OutputMode == OutputModeSingleSheet {
		singlePlan.apply(outF)
		adjustColumnWidths(outF, resultSheetName, singleBaseCols+srcOffset)
	} else if len(createdSheets) > 0 {
		outF.SetActiveSheet(0)
	}

	// 8. 保存输出文件
	cbLog(cb, LogLevelInfo, fmt.Sprintf("正在保存合并结果至: %s", absOutPath))
	if err := outF.SaveAs(absOutPath); err != nil {
		return nil, fmt.Errorf("保存结果文件失败: %w", err)
	}

	totalRows := totalRowsWritten
	cbLog(cb, LogLevelSuccess, fmt.Sprintf("合并成功！共合并 %d 个工作表，总计 %d 行数据，耗时 %.2f 秒",
		mergedSheets, totalRows, time.Since(startTime).Seconds()))
	cbLog(cb, LogLevelSuccess, fmt.Sprintf("输出文件: %s", absOutPath))

	cbProgress(cb, MergeStats{
		TotalFiles:   totalFiles,
		CurrentFile:  "完成",
		FileIndex:    totalFiles,
		MergedSheets: mergedSheets,
		TotalRows:    totalRows,
		Duration:     time.Since(startTime),
	})

	return &MergeResult{
		OutputPath:   absOutPath,
		TotalFiles:   totalFiles,
		MergedSheets: mergedSheets,
		TotalRows:    totalRows,
		Duration:     time.Since(startTime),
	}, nil
}

// scanFiles 扫描目录文件
func scanFiles(dir string, recurse bool, targetExts map[string]bool, excludePath string) ([]string, error) {
	var results []string
	cleanExclude := filepath.Clean(strings.ToLower(excludePath))

	if !recurse {
		entries, err := os.ReadDir(dir)
		if err != nil {
			return nil, err
		}
		for _, e := range entries {
			if e.IsDir() {
				continue
			}
			fName := e.Name()
			if isTempOrIgnored(fName) {
				continue
			}
			ext := strings.ToLower(filepath.Ext(fName))
			if targetExts[ext] {
				p := filepath.Join(dir, fName)
				if filepath.Clean(strings.ToLower(p)) != cleanExclude {
					results = append(results, p)
				}
			}
		}
	} else {
		err := filepath.Walk(dir, func(p string, info os.FileInfo, err error) error {
			if err != nil {
				return nil
			}
			if info.IsDir() {
				return nil
			}
			fName := info.Name()
			if isTempOrIgnored(fName) {
				return nil
			}
			ext := strings.ToLower(filepath.Ext(fName))
			if targetExts[ext] {
				if filepath.Clean(strings.ToLower(p)) != cleanExclude {
					results = append(results, p)
				}
			}
			return nil
		})
		if err != nil {
			return nil, err
		}
	}

	sort.Strings(results)
	return results, nil
}

func isTempOrIgnored(name string) bool {
	return strings.HasPrefix(name, "~$") || strings.HasPrefix(name, ".~")
}

// isSheetSelected 判断工作表是否匹配规则
func isSheetSelected(sheetName string, index int, cfg *MergeConfig) bool {
	if cfg.SheetFilter == SheetFilterPattern {
		if len(cfg.SheetPatterns) == 0 {
			return true // 模式筛选但未给具体名称，则视为全选
		}
		lowerName := strings.ToLower(strings.TrimSpace(sheetName))
		for _, pattern := range cfg.SheetPatterns {
			p := strings.ToLower(strings.TrimSpace(pattern))
			if p == "" {
				continue
			}
			// 精确匹配
			if lowerName == p {
				return true
			}
			// 通配符匹配
			matched, err := filepath.Match(p, lowerName)
			if err == nil && matched {
				return true
			}
			// 支持常见子串包含
			if strings.Contains(lowerName, p) {
				return true
			}
		}
		return false
	}
	// 默认 SheetFilterFirst：仅首个工作表（index == 0）
	return index == 0
}

func adjustColumnWidths(f *excelize.File, sheet string, maxCols int) {
	for col := 1; col <= maxCols; col++ {
		colName, err := excelize.ColumnNumberToName(col)
		if err == nil {
			_ = f.SetColWidth(sheet, colName, colName, 16)
		}
	}
}

func cbLog(cb ProgressCallback, level LogLevel, msg string) {
	if cb != nil {
		cb.OnLog(level, msg)
	}
}

func cbProgress(cb ProgressCallback, stats MergeStats) {
	if cb != nil {
		cb.OnProgress(stats)
	}
}

// SanitizeSheetName 清洗并规范化 Excel 工作表名称，确保合规且不重复
func SanitizeSheetName(rawName string, usedLowerNames map[string]bool) string {
	// 1. 去除扩展名（如果是文件名）
	name := strings.TrimSuffix(rawName, filepath.Ext(rawName))
	name = strings.TrimSpace(name)

	// 2. 替换非法字符: \ / ? * [ ] : 为下划线 _
	invalidChars := []rune{'\\', '/', '?', '*', '[', ']', ':'}
	rMap := make(map[rune]bool)
	for _, c := range invalidChars {
		rMap[c] = true
	}

	var sb strings.Builder
	for _, r := range name {
		if rMap[r] {
			sb.WriteRune('_')
		} else {
			sb.WriteRune(r)
		}
	}
	clean := strings.TrimSpace(sb.String())
	clean = strings.Trim(clean, "'") // 首尾不能有单引号

	if clean == "" {
		clean = "Sheet"
	}

	// 截取前 31 个 rune
	runes := []rune(clean)
	if len(runes) > 31 {
		runes = runes[:31]
	}
	clean = string(runes)

	// 3. 冲突查重
	lower := strings.ToLower(clean)
	if !usedLowerNames[lower] {
		usedLowerNames[lower] = true
		return clean
	}

	// 存在重名，追加递增序号 (2), (3)...
	counter := 2
	for {
		suffix := fmt.Sprintf(" (%d)", counter)
		suffixRunes := []rune(suffix)
		maxPrefixLen := 31 - len(suffixRunes)
		prefixRunes := runes
		if len(prefixRunes) > maxPrefixLen {
			prefixRunes = prefixRunes[:maxPrefixLen]
		}
		cand := string(prefixRunes) + suffix
		candLower := strings.ToLower(cand)
		if !usedLowerNames[candLower] {
			usedLowerNames[candLower] = true
			return cand
		}
		counter++
	}
}

// cellWriteValue 将单元格转换为 excelize 可写入的原生值，
// 数值保留数值类型（而非文本），以便输出表格可继续参与计算
func cellWriteValue(cell *Cell) interface{} {
	switch cell.Type {
	case CellTypeNumber:
		return cell.Number
	case CellTypeBool:
		return strings.EqualFold(cell.Value, "TRUE") || cell.Value == "1"
	case CellTypeEmpty:
		return nil
	default:
		return cell.Value
	}
}

// formatPlan 记录待绑定数字格式的区域，整表写入后统一应用
type formatPlan struct {
	areas []formatArea
}

type formatArea struct {
	sheet     string
	firstRow  int // 输出表起始行（含）
	rows      int // 行数
	skipRows  int // 源表跳过的表头行数
	srcOffset int // 来源列偏移
	rowsData  [][]Cell
}

// add 登记一段写入区域
func (p *formatPlan) add(sheet string, firstRow, rows, skipRows, srcOffset int, data [][]Cell) {
	p.areas = append(p.areas, formatArea{
		sheet:     sheet,
		firstRow:  firstRow,
		rows:      rows,
		skipRows:  skipRows,
		srcOffset: srcOffset,
		rowsData:  data,
	})
}

// numberFormatKey 生成格式标识，相同标识可复用同一个样式
func numberFormatKey(cell *Cell) string {
	if cell.NumFmt == "" {
		return strconv.Itoa(cell.NumFmtID)
	}
	return "c:" + cell.NumFmt
}

// apply 将各单元格的数字格式绑定到输出表格
func (p *formatPlan) apply(f *excelize.File) {
	if len(p.areas) == 0 {
		return
	}

	// 1. 统计每个输出列上出现过的格式种类，单格式列走列级样式（写入量小）
	type colKey struct {
		sheet string
		col   int
	}
	keysByCol := make(map[colKey]map[string]bool)
	for _, area := range p.areas {
		for r := 0; r < area.rows; r++ {
			srcRow := area.rowsData[area.skipRows+r]
			for cIdx := range srcRow {
				cell := &srcRow[cIdx]
				if cell.Type != CellTypeNumber || (cell.NumFmt == "" && cell.NumFmtID == 0) {
					continue
				}
				ck := colKey{area.sheet, area.srcOffset + cIdx + 1}
				if keysByCol[ck] == nil {
					keysByCol[ck] = make(map[string]bool)
				}
				keysByCol[ck][numberFormatKey(cell)] = true
			}
		}
	}

	styleCache := make(map[string]int)

	// 2. 单格式列：整列区域一次性绑定
	for ck, keys := range keysByCol {
		if len(keys) != 1 {
			continue
		}
		for _, area := range p.areas {
			if area.sheet != ck.sheet || area.rows == 0 {
				continue
			}
			srcCol := ck.col - 1 - area.srcOffset
			for r := 0; r < area.rows; r++ {
				srcRow := area.rowsData[area.skipRows+r]
				if srcCol < 0 || srcCol >= len(srcRow) {
					continue
				}
				cell := &srcRow[srcCol]
				if cell.Type != CellTypeNumber || (cell.NumFmt == "" && cell.NumFmtID == 0) {
					continue
				}
				styleID, ok := styleCache[numberFormatKey(cell)]
				if !ok {
					styleID = newNumberStyle(f, cell)
					styleCache[numberFormatKey(cell)] = styleID
				}
				startCell, err := excelize.CoordinatesToCellName(ck.col, area.firstRow+r)
				if err != nil {
					continue
				}
				endCell, err := excelize.CoordinatesToCellName(ck.col, area.firstRow+area.rows-1)
				if err != nil {
					continue
				}
				_ = f.SetCellStyle(ck.sheet, startCell, endCell, styleID)
				break
			}
		}
	}

	// 3. 多格式列：逐单元格绑定
	for ck, keys := range keysByCol {
		if len(keys) == 1 {
			continue
		}
		for _, area := range p.areas {
			if area.sheet != ck.sheet {
				continue
			}
			srcCol := ck.col - 1 - area.srcOffset
			for r := 0; r < area.rows; r++ {
				srcRow := area.rowsData[area.skipRows+r]
				if srcCol < 0 || srcCol >= len(srcRow) {
					continue
				}
				cell := &srcRow[srcCol]
				if cell.Type != CellTypeNumber || (cell.NumFmt == "" && cell.NumFmtID == 0) {
					continue
				}
				key := numberFormatKey(cell)
				styleID, ok := styleCache[key]
				if !ok {
					styleID = newNumberStyle(f, cell)
					styleCache[key] = styleID
				}
				axis, err := excelize.CoordinatesToCellName(ck.col, area.firstRow+r)
				if err != nil {
					continue
				}
				_ = f.SetCellStyle(ck.sheet, axis, axis, styleID)
			}
		}
	}
}

// newNumberStyle 依据单元格的数字格式创建样式：
// 有自定义格式代码时直接使用，否则仅当编号属于 Excel 内置格式时才沿用编号
func newNumberStyle(f *excelize.File, cell *Cell) int {
	style := &excelize.Style{}
	if cell.NumFmt != "" {
		style.CustomNumFmt = &cell.NumFmt
	} else if _, ok := builtinNumFmtCode(cell.NumFmtID); ok {
		style.NumFmt = cell.NumFmtID
	} else {
		// 源文件中的自定义编号无法跨文件引用，退回到常规显示
		return 0
	}
	id, err := f.NewStyle(style)
	if err != nil {
		return 0
	}
	return id
}
