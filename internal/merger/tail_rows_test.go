package merger

import (
	"context"
	"fmt"
	"os"
	"path/filepath"
	"reflect"
	"testing"

	"github.com/xuri/excelize/v2"
)

func TestMerger_SkipTailRows(t *testing.T) {
	cases := []struct {
		name         string
		tail, header int
		want         []string
	}{
		{"default", 0, 2, []string{"标题", "姓名", "张三", "", "备注", "说明"}},
		{"negative", -1, 2, []string{"标题", "姓名", "张三", "", "备注", "说明"}},
		{"one", 1, 2, []string{"标题", "姓名", "张三", "", "备注"}},
		{"two", 2, 2, []string{"标题", "姓名", "张三", ""}},
		{"including_blank", 3, 2, []string{"标题", "姓名", "张三"}},
		{"header_only", 4, 2, []string{"标题", "姓名"}},
		{"partial_header", 5, 2, []string{"标题"}},
		{"equal", 6, 2, nil},
		{"greater", int(^uint(0) >> 1), 2, nil},
		{"no_header", 2, 0, []string{"标题", "姓名", "张三", ""}},
	}
	for _, mode := range []OutputMode{OutputModeSingleSheet, OutputModePerFileSheet} {
		for _, tc := range cases {
			t.Run(fmt.Sprintf("mode%d/%s", mode, tc.name), func(t *testing.T) {
				dir := t.TempDir()
				f := excelize.NewFile()
				for _, sheet := range []string{"Sheet1", "Sheet2"} {
					if sheet != "Sheet1" {
						if _, err := f.NewSheet(sheet); err != nil {
							t.Fatal(err)
						}
					}
					for i, value := range []string{"标题", "姓名", "张三", "", "备注", "说明", " "} {
						if err := f.SetCellValue(sheet, fmt.Sprintf("A%d", i+1), value); err != nil {
							t.Fatal(err)
						}
					}
				}
				if err := f.SaveAs(filepath.Join(dir, "a.xlsx")); err != nil {
					t.Fatal(err)
				}
				if err := f.Close(); err != nil {
					t.Fatal(err)
				}
				if err := os.WriteFile(filepath.Join(dir, "b.csv"), []byte("标题\n姓名\n张三\n\"\"\n备注\n说明\n \n"), 0644); err != nil {
					t.Fatal(err)
				}

				outPath := filepath.Join(t.TempDir(), "result.xlsx")
				res, err := NewDefaultMerger().Run(context.Background(), MergeConfig{
					InputDir: dir, OutputPath: outPath, HeaderRows: tc.header,
					SkipTailRows: tc.tail, OutputMode: mode, SheetFilter: SheetFilterPattern,
					AddSourceColumns: true,
				}, nil)
				if err != nil {
					t.Fatal(err)
				}
				if tc.want == nil {
					if res.MergedSheets != 0 || res.TotalRows != 0 {
						t.Fatalf("应跳过全部工作表: %+v", res)
					}
					if _, err := os.Stat(outPath); !os.IsNotExist(err) {
						t.Fatalf("不应生成输出文件: %v", err)
					}
					return
				}

				out, err := excelize.OpenFile(outPath)
				if err != nil {
					t.Fatal(err)
				}
				defer out.Close()
				wantSheets := map[string][][]string{}
				merged, total := 0, 0
				for i, source := range []struct{ file, sheet string }{{"a.xlsx", "Sheet1"}, {"a.xlsx", "Sheet2"}, {"b.csv", "b"}} {
					dest := "合并结果"
					if mode == OutputModePerFileSheet {
						dest = source.file[:len(source.file)-len(filepath.Ext(source.file))]
					}
					skip := 0
					if len(wantSheets[dest]) > 0 {
						skip = tc.header
					}
					if skip >= len(tc.want) {
						continue
					}
					for r := skip; r < len(tc.want); r++ {
						prefix := []string{source.file, source.sheet}
						if skip == 0 && (i == 0 || mode == OutputModePerFileSheet && i == 2) && r < tc.header {
							prefix = []string{"", ""}
							if r == tc.header-1 {
								prefix = []string{"来源文件", "来源工作表"}
							}
						}
						row := append(prefix, tc.want[r])
						for len(row) > 0 && row[len(row)-1] == "" {
							row = row[:len(row)-1]
						}
						wantSheets[dest] = append(wantSheets[dest], row)
						total++
					}
					merged++
				}
				if res.MergedSheets != merged || res.TotalRows != total {
					t.Fatalf("统计错误: %+v, 预期 %d 表 %d 行", res, merged, total)
				}
				if len(out.GetSheetList()) != len(wantSheets) {
					t.Fatalf("输出工作表错误: %v", out.GetSheetList())
				}
				for sheet, want := range wantSheets {
					got, err := out.GetRows(sheet)
					if err != nil {
						t.Fatal(err)
					}
					if !reflect.DeepEqual(got, want) {
						t.Fatalf("%s 内容错误\n实际: %#v\n预期: %#v", sheet, got, want)
					}
				}
			})
		}
	}
}

func TestMerger_SkipTailRows_FirstSheetRemoved(t *testing.T) {
	for _, mode := range []OutputMode{OutputModeSingleSheet, OutputModePerFileSheet} {
		t.Run(fmt.Sprintf("mode%d", mode), func(t *testing.T) {
			dir := t.TempDir()
			f := excelize.NewFile()
			if err := f.SetCellValue("Sheet1", "A1", "仅备注"); err != nil {
				t.Fatal(err)
			}
			if _, err := f.NewSheet("数据"); err != nil {
				t.Fatal(err)
			}
			for i, value := range []string{"姓名", "张三", "备注"} {
				if err := f.SetCellValue("数据", fmt.Sprintf("A%d", i+1), value); err != nil {
					t.Fatal(err)
				}
			}
			if err := f.SaveAs(filepath.Join(dir, "input.xlsx")); err != nil {
				t.Fatal(err)
			}
			if err := f.Close(); err != nil {
				t.Fatal(err)
			}
			outPath := filepath.Join(t.TempDir(), "result.xlsx")
			res, err := NewDefaultMerger().Run(context.Background(), MergeConfig{
				InputDir: dir, OutputPath: outPath, HeaderRows: 1,
				SkipTailRows: 1, OutputMode: mode, SheetFilter: SheetFilterPattern,
			}, nil)
			if err != nil {
				t.Fatal(err)
			}
			if res.MergedSheets != 1 || res.TotalRows != 2 {
				t.Fatalf("统计错误: %+v", res)
			}
			out, err := excelize.OpenFile(outPath)
			if err != nil {
				t.Fatal(err)
			}
			defer out.Close()
			rows, err := out.GetRows(out.GetSheetName(0))
			if err != nil {
				t.Fatal(err)
			}
			if !reflect.DeepEqual(rows, [][]string{{"姓名"}, {"张三"}}) {
				t.Fatalf("首表被跳过后未保留下一表表头: %v", rows)
			}
		})
	}
}
