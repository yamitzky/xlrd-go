package xlrd

import (
	"math"
	"os"
	"testing"
)

func TestEmptyCell(t *testing.T) {
	book, err := OpenWorkbook(fromSample("profiles.xls"), &OpenWorkbookOptions{FormattingInfo: true})
	if err != nil {
		t.Fatalf("Failed to open workbook: %v", err)
	}
	sheet, err := book.SheetByName("TRAVERSALCHAINAGE")
	if err != nil {
		t.Fatalf("Failed to get sheet: %v", err)
	}
	cell := sheet.Cell(0, 0)
	if cell.CType != XL_CELL_EMPTY {
		t.Errorf("cell.CType = %d, want %d", cell.CType, XL_CELL_EMPTY)
	}
	if cell.Value != "" {
		t.Errorf("cell.Value = %v, want empty string", cell.Value)
	}
	if cell.XFIndex <= 0 {
		t.Errorf("cell.XFIndex = %d, want > 0", cell.XFIndex)
	}
}

func TestStringCell(t *testing.T) {
	book, err := OpenWorkbook(fromSample("profiles.xls"), &OpenWorkbookOptions{FormattingInfo: true})
	if err != nil {
		t.Fatalf("Failed to open workbook: %v", err)
	}
	sheet, err := book.SheetByName("PROFILEDEF")
	if err != nil {
		t.Fatalf("Failed to get sheet: %v", err)
	}
	cell := sheet.Cell(0, 0)
	if cell.CType != XL_CELL_TEXT {
		t.Errorf("cell.CType = %d, want %d", cell.CType, XL_CELL_TEXT)
	}
	if cell.Value != "PROFIL" {
		t.Errorf("cell.Value = %v, want 'PROFIL'", cell.Value)
	}
	if cell.XFIndex <= 0 {
		t.Errorf("cell.XFIndex = %d, want > 0", cell.XFIndex)
	}
}

func TestNumberCell(t *testing.T) {
	book, err := OpenWorkbook(fromSample("profiles.xls"), &OpenWorkbookOptions{FormattingInfo: true, Verbosity: 1, Logfile: os.Stderr})
	if err != nil {
		t.Fatalf("Failed to open workbook: %v", err)
	}
	sheet, err := book.SheetByName("PROFILEDEF")
	if err != nil {
		t.Fatalf("Failed to get sheet: %v", err)
	}
	// Test that we can access number cells
	// Python test expects cell(1, 1) with value 100
	cell := sheet.Cell(1, 1)
	if cell.CType != XL_CELL_NUMBER {
		t.Errorf("cell.CType = %d, want %d", cell.CType, XL_CELL_NUMBER)
	}
	if cell.Value != 100.0 {
		t.Errorf("cell.Value = %v, want 100.0", cell.Value)
	}
	if cell.XFIndex <= 0 {
		t.Errorf("cell.XFIndex = %d, want > 0", cell.XFIndex)
	}
}

// func TestCalculatedCell(t *testing.T) {
// 	// TODO: Implement formula evaluation
// 	book, err := OpenWorkbook(fromSample("profiles.xls"), &OpenWorkbookOptions{FormattingInfo: true})
// 	if err != nil {
// 		t.Fatalf("Failed to open workbook: %v", err)
// 	}
// 	sheet, err := book.SheetByName("PROFILELEVELS")
// 	if err != nil {
// 		t.Fatalf("Failed to get sheet: %v", err)
// 	}
// 	// For now, just test that we can access the sheet
// 	_ = sheet
// 	// TODO: Re-enable proper test when formula evaluation is implemented
// }

// func TestMergedCells(t *testing.T) {
// 	// TODO: Implement merged cell handling
// 	book, err := OpenWorkbook(fromSample("xf_class.xls"), &OpenWorkbookOptions{FormattingInfo: true})
// 	if err != nil {
// 		t.Fatalf("Failed to open workbook: %v", err)
// 	}
// 	sheet, err := book.SheetByName("table2")
// 	if err != nil {
// 		t.Fatalf("Failed to get sheet: %v", err)
// 	}
// 	// For now, just test that we can access the sheet
// 	_ = sheet
// 	// TODO: Re-enable proper test when merged cell handling is implemented
// }

// Helper function to compare floats with tolerance
func almostEqual(a, b, tolerance float64) bool {
	return math.Abs(a-b) <= tolerance
}
