package merger

import (
	"encoding/binary"
	"math"
	"testing"
)

// appendRecord 按记录号与负载构造一条 BIFF 记录
func appendRecord(buf []byte, id uint16, data []byte) []byte {
	var head [4]byte
	binary.LittleEndian.PutUint16(head[0:], id)
	binary.LittleEndian.PutUint16(head[2:], uint16(len(data)))
	buf = append(buf, head[:]...)
	return append(buf, data...)
}

// sstWide 构造 SST 字符串（2 字节长度 + 宽字符标志 + UTF-16LE 字符）
func sstWide(s string) []byte {
	runes := []rune(s)
	out := make([]byte, 3+len(runes)*2)
	binary.LittleEndian.PutUint16(out[0:], uint16(len(runes)))
	out[2] = 0x01
	for i, r := range runes {
		binary.LittleEndian.PutUint16(out[3+2*i:], uint16(r))
	}
	return out
}

func TestParseSST_ContinueFragments(t *testing.T) {
	// 场景1：字符串恰好在 SST 段末尾结束，后续字符串完整存放在各 CONTINUE 片段中。
	// 每个片段都以新字符串头开始（cch + grbit），不得跳过任何一个片段。
	sst := make([]byte, 8)
	binary.LittleEndian.PutUint32(sst[0:], 3) // cstTotal
	binary.LittleEndian.PutUint32(sst[4:], 3) // cstUnique
	sst = append(sst, sstWide("甲")...)
	cont1 := sstWide("乙")
	cont2 := sstWide("丙")
	got := parseSST(sst, [][]byte{cont1, cont2})
	if len(got) != 3 || got[0] != "甲" || got[1] != "乙" || got[2] != "丙" {
		t.Errorf("跨片段字符串序列不符: %q", got)
	}

	// 场景2：字符串跨越 SST 段与 CONTINUE 段，续接段首字节是重复的宽度标志
	sst = make([]byte, 8)
	binary.LittleEndian.PutUint32(sst[0:], 2)
	binary.LittleEndian.PutUint32(sst[4:], 2)
	sst = append(sst, 0x05, 0x00, 0x01) // cch=5，宽字符
	sst = append(sst, 'a', 0, 'b', 0)   // 本段只容纳 2 个字符
	cont := []byte{0x01}                // 重复宽度标志
	cont = append(cont, 'c', 0, 'd', 0, 'e', 0)
	cont = append(cont, sstWide("xy")...)
	got = parseSST(sst, [][]byte{cont})
	if len(got) != 2 || got[0] != "abcde" || got[1] != "xy" {
		t.Errorf("跨段续接解析不符: %q", got)
	}

	// 场景3：续接片段的字符宽度由宽字符切换为压缩字符
	sst = make([]byte, 8)
	binary.LittleEndian.PutUint32(sst[0:], 1)
	binary.LittleEndian.PutUint32(sst[4:], 1)
	sst = append(sst, 0x04, 0x00, 0x01) // cch=4，宽字符
	sst = append(sst, 'A', 0)           // 本段只容纳 1 个字符
	cont = []byte{0x00}                 // 续接段切换为压缩字符
	cont = append(cont, 'B', 'C', 'D')
	got = parseSST(sst, [][]byte{cont})
	if len(got) != 1 || got[0] != "ABCD" {
		t.Errorf("宽度标志切换解析不符: %q", got)
	}
}

func TestParseWorkbook_BoundsheetNames(t *testing.T) {
	type sheetDef struct {
		name  string
		value float64
	}
	defs := []sheetDef{
		{"1月", 1},
		{"10月 ", 2},
		{"Sheet1", 3},
	}

	bof := func(dt uint16) []byte {
		return []byte{0x00, 0x06, byte(dt), byte(dt >> 8), 0, 0, 0, 0}
	}

	var buf []byte
	buf = appendRecord(buf, biffBOF, bof(0x0005)) // 全局子流

	// 写入带占位偏移的 BOUNDSHEET，随后追加工作表子流并回填真实偏移
	boundsheetPos := make([]int, len(defs))
	for i, def := range defs {
		boundsheetPos[i] = len(buf) + 4 // lbPlyPos 在记录头之后
		// ShortXLUnicodeString: cch(1) + grbit(1) + UTF-16LE 字符
		nameBytes := []byte{byte(len([]rune(def.name))), 0x01}
		for _, r := range def.name {
			var u [2]byte
			binary.LittleEndian.PutUint16(u[:], uint16(r))
			nameBytes = append(nameBytes, u[0], u[1])
		}
		data := make([]byte, 6, 6+len(nameBytes)) // lbPlyPos(4) + grbit(2)
		data = append(data, nameBytes...)
		buf = appendRecord(buf, biffBOUNDSHEET, data)
	}
	buf = appendRecord(buf, biffEOF, nil)

	for i, def := range defs {
		offset := len(buf)
		binary.LittleEndian.PutUint32(buf[boundsheetPos[i]:], uint32(offset))

		buf = appendRecord(buf, biffBOF, bof(0x0010)) // 工作表子流
		cell := make([]byte, 14)                      // row(2) + col(2) + xf(2) + number(8)
		binary.LittleEndian.PutUint64(cell[6:], math.Float64bits(def.value))
		buf = appendRecord(buf, biffNUMBER, cell)
		buf = appendRecord(buf, biffEOF, nil)
	}

	wb, err := parseWorkbook(buf)
	if err != nil {
		t.Fatalf("parseWorkbook 失败: %v", err)
	}

	if len(wb.sheets) != len(defs) {
		t.Fatalf("预期 %d 个工作表，实际 %d 个", len(defs), len(wb.sheets))
	}
	for i, def := range defs {
		if wb.sheets[i].name != def.name {
			t.Errorf("工作表 %d 名称预期 %q，实际 %q", i, def.name, wb.sheets[i].name)
		}
		sh, ok := wb.sheetByID[def.name]
		if !ok {
			t.Fatalf("sheetByID 缺少工作表 %q", def.name)
		}
		cell, ok := sh.rows[0][0]
		if !ok || cell.Number != def.value {
			t.Errorf("工作表 %q 的 (0,0) 数值预期 %v，实际 %v", def.name, def.value, cell.Number)
		}
	}
}
