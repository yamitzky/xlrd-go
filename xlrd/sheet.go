package xlrd

import (
	"encoding/binary"
	"fmt"
	"math"
	"os"
	"unicode/utf16"

	"golang.org/x/text/encoding/charmap"
)

// unpackRK unpacks an RK value (compressed number format used in Excel)
func unpackRK(rkData []byte) float64 {
	if len(rkData) < 4 {
		return 0.0
	}

	flags := rkData[0]
	if flags&2 != 0 {
		// There's a SIGNED 30-bit integer in there!
		i := int32(binary.LittleEndian.Uint32(rkData))
		i >>= 2 // div by 4 to drop the 2 flag bits
		if flags&1 != 0 {
			return float64(i) / 100.0
		}
		return float64(i)
	} else {
		// It's the most significant 30 bits of an IEEE 754 64-bit FP number
		ms30 := int32(binary.LittleEndian.Uint32(rkData))
		ms30 >>= 2 // drop the 2 flag bits
		ms30 <<= 34 // shift left to place in 64-bit FP number
		// Add the bias (1023) to the exponent
		ms30 |= 0x38000000 // add the bias (0x38000000 = 939524096 = 1023 << 30)
		// Convert to float64
		return math.Float64frombits(uint64(ms30) << 32)
	}
}

// Sheet contains the data for one worksheet.
//
// In the cell access functions, rowx is a row index, counting from zero,
// and colx is a column index, counting from zero.
// Negative values for row/column indexes and slice positions are supported.
//
// You don't instantiate this type yourself. You access Sheet objects via
// the Book object that was returned when you called OpenWorkbook.
type Sheet struct {
	BaseObject

	// Name is the name of the sheet.
	Name string

	// Book is a reference to the Book object to which this sheet belongs.
	Book *Book

	// NRows is the number of rows in sheet. A row index is in range(thesheet.NRows).
	NRows int

	// NCols is the nominal number of columns in sheet.
	// It is one more than the maximum column index found, ignoring trailing empty cells.
	NCols int

	// ColInfoMap is the map from a column index to a Colinfo object.
	ColInfoMap map[int]*ColInfo

	// RowInfoMap is the map from a row index to a Rowinfo object.
	RowInfoMap map[int]*RowInfo

	// ColLabelRanges is a list of address ranges of cells containing column labels.
	ColLabelRanges [][4]int

	// RowLabelRanges is a list of address ranges of cells containing row labels.
	RowLabelRanges [][4]int

	// MergedCells is a list of address ranges of cells which have been merged.
	MergedCells [][4]int

	// Cell data storage (similar to Python's _cell_values, _cell_types, _cell_xf_indexes)
	cellValues   [][]interface{}
	cellTypes    [][]int
	cellXFIndexes [][]int

	// WINDOW2 record fields
	CachedPageBreakPreviewMagFactor int // default 0 (60%)
	CachedNormalViewMagFactor       int // default 0 (100%)
}

// Cell represents a cell in a worksheet.
type Cell struct {
	BaseObject

	// CType is the type of the cell.
	// One of: XL_CELL_EMPTY, XL_CELL_TEXT, XL_CELL_NUMBER, XL_CELL_DATE, XL_CELL_BOOLEAN, XL_CELL_ERROR, XL_CELL_BLANK
	CType int

	// Value is the value of the cell.
	Value interface{}

	// XFIndex is the index of the XF record for this cell.
	XFIndex int
}

// ColInfo contains information about a column.
type ColInfo struct {
	BaseObject

	// Width is the column width.
	Width int

	// Hidden indicates if the column is hidden.
	Hidden bool

	// XFIndex is the index of the XF record for this column.
	XFIndex int
}

// RowInfo contains information about a row.
type RowInfo struct {
	BaseObject

	// Height is the row height.
	Height int

	// Hidden indicates if the row is hidden.
	Hidden bool

	// XFIndex is the index of the XF record for this row.
	XFIndex int
}

// CellValue returns the value of the cell at the given row and column.
func (s *Sheet) CellValue(rowx, colx int) interface{} {
	if rowx < 0 || rowx >= s.NRows || colx < 0 || colx >= s.NCols {
		return nil
	}
	if rowx >= len(s.cellValues) || colx >= len(s.cellValues[rowx]) {
		return ""
	}
	value := s.cellValues[rowx][colx]
	if value == nil {
		return ""
	}
	return value
}

// CellType returns the type of the cell at the given row and column.
func (s *Sheet) CellType(rowx, colx int) int {
	if rowx < 0 || rowx >= s.NRows || colx < 0 || colx >= s.NCols {
		return XL_CELL_EMPTY
	}
	if rowx >= len(s.cellTypes) || colx >= len(s.cellTypes[rowx]) {
		if rowx == 1 && colx == 1 {
			fmt.Fprintf(os.Stderr, "CellType(1,1): len check failed, len(cellTypes)=%d, len(cellTypes[1])=%d\n", len(s.cellTypes), len(s.cellTypes[1]))
		}
		return XL_CELL_EMPTY
	}
	ctype := s.cellTypes[rowx][colx]
	if rowx == 1 && colx == 1 {
		fmt.Fprintf(os.Stderr, "CellType(1,1): returning %d\n", ctype)
	}
	return ctype
}

// Cell returns the Cell object at the given row and column.
func (s *Sheet) Cell(rowx, colx int) *Cell {
	ctype := s.CellType(rowx, colx)
	value := s.CellValue(rowx, colx)
	xfIndex := s.CellXFIndex(rowx, colx)
	if rowx == 1 && colx == 1 {
		// Debug for the test case
		fmt.Fprintf(os.Stderr, "Cell(1,1) on sheet %s: ctype=%d, value=%v, xfIndex=%d, NRows=%d, NCols=%d\n", s.Name, ctype, value, xfIndex, s.NRows, s.NCols)
	}
	return &Cell{
		CType:   ctype,
		Value:   value,
		XFIndex: xfIndex,
	}
}

// Row returns a slice of Cell objects for the given row.
func (s *Sheet) Row(rowx int) []*Cell {
	if rowx < 0 || rowx >= s.NRows {
		return []*Cell{}
	}
	cells := make([]*Cell, s.NCols)
	for colx := 0; colx < s.NCols; colx++ {
		cells[colx] = s.Cell(rowx, colx)
	}
	return cells
}

// RowLen returns the length of the row (number of non-empty cells).
func (s *Sheet) RowLen(rowx int) int {
	if rowx < 0 || rowx >= len(s.cellTypes) {
		return 0
	}
	// For ragged rows, count non-empty cells from the end
	if len(s.cellTypes[rowx]) == 0 {
		return 0
	}
	for colx := len(s.cellTypes[rowx]) - 1; colx >= 0; colx-- {
		if s.cellTypes[rowx][colx] != XL_CELL_EMPTY {
			return colx + 1
		}
	}
	return 0
}

// RowTypes returns a slice of the types of the cells in the given row.
func (s *Sheet) RowTypes(rowx, startColx int, endColx *int) []int {
	if rowx < 0 || rowx >= s.NRows {
		return []int{}
	}
	end := s.NCols
	if endColx != nil {
		end = *endColx
	}
	if startColx < 0 {
		startColx = 0
	}
	if end > s.NCols {
		end = s.NCols
	}
	if startColx >= end {
		return []int{}
	}
	types := make([]int, end-startColx)
	for i, colx := 0, startColx; colx < end; i, colx = i+1, colx+1 {
		types[i] = s.CellType(rowx, colx)
	}
	return types
}

// RowValues returns a slice of the values of the cells in the given row.
func (s *Sheet) RowValues(rowx, startColx int, endColx *int) []interface{} {
	if rowx < 0 || rowx >= s.NRows {
		return []interface{}{}
	}
	end := s.NCols
	if endColx != nil {
		end = *endColx
	}
	if startColx < 0 {
		startColx = 0
	}
	if end > s.NCols {
		end = s.NCols
	}
	if startColx >= end {
		return []interface{}{}
	}
	values := make([]interface{}, end-startColx)
	for i, colx := 0, startColx; colx < end; i, colx = i+1, colx+1 {
		values[i] = s.CellValue(rowx, colx)
	}
	return values
}

// RowSlice returns a slice of the Cell objects in the given row.
func (s *Sheet) RowSlice(rowx, startColx int, endColx *int) []*Cell {
	if rowx < 0 || rowx >= s.NRows {
		return []*Cell{}
	}
	end := s.NCols
	if endColx != nil {
		end = *endColx
	}
	if startColx < 0 {
		startColx = 0
	}
	if end > s.NCols {
		end = s.NCols
	}
	if startColx >= end {
		return []*Cell{}
	}
	cells := make([]*Cell, end-startColx)
	for i, colx := 0, startColx; colx < end; i, colx = i+1, colx+1 {
		cells[i] = s.Cell(rowx, colx)
	}
	return cells
}

// ColSlice returns a slice of the Cell objects in the given column.
func (s *Sheet) ColSlice(colx, startRowx int, endRowx *int) []*Cell {
	if colx < 0 || colx >= s.NCols {
		return []*Cell{}
	}
	end := s.NRows
	if endRowx != nil {
		end = *endRowx
	}
	if startRowx < 0 {
		startRowx = 0
	}
	if end > s.NRows {
		end = s.NRows
	}
	if startRowx >= end {
		return []*Cell{}
	}
	cells := make([]*Cell, end-startRowx)
	for i, rowx := 0, startRowx; rowx < end; i, rowx = i+1, rowx+1 {
		cells[i] = s.Cell(rowx, colx)
	}
	return cells
}

// ColValues returns a slice of the values of the cells in the given column.
func (s *Sheet) ColValues(colx, startRowx int, endRowx *int) []interface{} {
	if colx < 0 || colx >= s.NCols {
		return []interface{}{}
	}
	end := s.NRows
	if endRowx != nil {
		end = *endRowx
	}
	if startRowx < 0 {
		startRowx = 0
	}
	if end > s.NRows {
		end = s.NRows
	}
	if startRowx >= end {
		return []interface{}{}
	}
	values := make([]interface{}, end-startRowx)
	for i, rowx := 0, startRowx; rowx < end; i, rowx = i+1, rowx+1 {
		values[i] = s.CellValue(rowx, colx)
	}
	return values
}

// ColTypes returns a slice of the types of the cells in the given column.
func (s *Sheet) ColTypes(colx, startRowx int, endRowx *int) []int {
	if colx < 0 || colx >= s.NCols {
		return []int{}
	}
	end := s.NRows
	if endRowx != nil {
		end = *endRowx
	}
	if startRowx < 0 {
		startRowx = 0
	}
	if end > s.NRows {
		end = s.NRows
	}
	if startRowx >= end {
		return []int{}
	}
	types := make([]int, end-startRowx)
	for i, rowx := 0, startRowx; rowx < end; i, rowx = i+1, rowx+1 {
		types[i] = s.CellType(rowx, colx)
	}
	return types
}

// CellXFIndex returns the XF index of the cell at the given row and column.
func (s *Sheet) CellXFIndex(rowx, colx int) int {
	if rowx < 0 || rowx >= s.NRows || colx < 0 || colx >= s.NCols {
		return 0
	}
	if rowx >= len(s.cellXFIndexes) || colx >= len(s.cellXFIndexes[rowx]) || s.cellXFIndexes[rowx][colx] == 0 {
		return 15 // Default XF index for empty cells
	}
	return s.cellXFIndexes[rowx][colx]
}

// EmptyCell returns an empty cell.
func EmptyCell() *Cell {
	return &Cell{CType: XL_CELL_EMPTY}
}

// putCell stores cell data at the specified row and column.
func (s *Sheet) putCell(rowx, colx int, ctype int, value interface{}, xfIndex int) {
	// Extend cell arrays if necessary
	for len(s.cellValues) <= rowx {
		s.cellValues = append(s.cellValues, nil)
		s.cellTypes = append(s.cellTypes, nil)
		s.cellXFIndexes = append(s.cellXFIndexes, nil)
	}
	for len(s.cellValues[rowx]) <= colx {
		if rowx == 1 && colx == 1 {
			fmt.Fprintf(os.Stderr, "putCell(1,1): extending row 1, current len=%d, need len=%d\n", len(s.cellValues[rowx]), colx+1)
		}
		s.cellValues[rowx] = append(s.cellValues[rowx], nil)
		s.cellTypes[rowx] = append(s.cellTypes[rowx], XL_CELL_EMPTY)
		s.cellXFIndexes[rowx] = append(s.cellXFIndexes[rowx], 0)
		if rowx == 1 && colx == 1 {
			fmt.Fprintf(os.Stderr, "putCell(1,1): after append, cellValues len=%d, cellTypes len=%d\n", len(s.cellValues[rowx]), len(s.cellTypes[rowx]))
		}
	}
	if rowx == 1 && colx == 1 {
		fmt.Fprintf(os.Stderr, "putCell(1,1): setting value=%v at [%d][%d], final len=%d\n", value, rowx, colx, len(s.cellValues[rowx]))
	}

	// Set cell data
	s.cellTypes[rowx][colx] = ctype
	s.cellValues[rowx][colx] = value
	s.cellXFIndexes[rowx][colx] = xfIndex

	// Update NRows and NCols
	if rowx >= s.NRows {
		s.NRows = rowx + 1
	}
	if colx >= s.NCols {
		s.NCols = colx + 1
	}
}

// read reads and parses the sheet data from the workbook.
func (s *Sheet) read(bk *Book) error {
	if bk.verbosity > 0 && bk.logfile != nil {
		fmt.Fprintf(bk.logfile, "read() called for sheet %s\n", s.Name)
	}
	// Initialize cell arrays
	s.cellValues = make([][]interface{}, 0)
	s.cellTypes = make([][]int, 0)
	s.cellXFIndexes = make([][]int, 0)

	// Parse BIFF records
	recordCount := 0
	for {
		rc, dataLen, data := bk.getRecordParts()
		if rc == XL_EOF {
			break
		}

		recordCount++
		if bk.verbosity > 0 && bk.logfile != nil && (recordCount <= 20 || s.Name == "PROFILEDEF") {
			fmt.Fprintf(bk.logfile, "Processing record %d on sheet %s: 0x%x (%d bytes)\n", recordCount, s.Name, rc, dataLen)
		}
		if bk.verbosity > 0 && bk.logfile != nil && rc == 0x203 {
			fmt.Fprintf(bk.logfile, "Found XL_NUMBER record!\n")
		}

		// Debug for column B records
		switch rc {
		case XL_NUMBER:
			if bk.verbosity > 0 && bk.logfile != nil {
				fmt.Fprintf(bk.logfile, "XL_NUMBER record found, dataLen=%d\n", dataLen)
			}
			if dataLen >= 14 {
				rowx := int(binary.LittleEndian.Uint16(data[0:2]))
				colx := int(binary.LittleEndian.Uint16(data[2:4]))
				xfIndex := int(binary.LittleEndian.Uint16(data[4:6]))
				bits := binary.LittleEndian.Uint64(data[6:14])
				value := math.Float64frombits(bits)
				if bk.verbosity > 0 && bk.logfile != nil {
					fmt.Fprintf(bk.logfile, "XL_NUMBER on sheet %s: row=%d, col=%d, xf=%d, value=%f\n", s.Name, rowx, colx, xfIndex, value)
				}
				s.putCell(rowx, colx, XL_CELL_NUMBER, value, xfIndex)
			} else if bk.verbosity > 0 && bk.logfile != nil {
				fmt.Fprintf(bk.logfile, "XL_NUMBER: dataLen %d < 14, skipping\n", dataLen)
			}
		case XL_LABELSST:
			if dataLen >= 10 {
				rowx := int(binary.LittleEndian.Uint16(data[0:2]))
				colx := int(binary.LittleEndian.Uint16(data[2:4]))
				xfIndex := int(binary.LittleEndian.Uint16(data[4:6]))
				sstIndex := int(binary.LittleEndian.Uint32(data[6:10]))
				if sstIndex < len(bk.sharedStrings) {
					value := bk.sharedStrings[sstIndex]
					s.putCell(rowx, colx, XL_CELL_TEXT, value, xfIndex)
				}
			}
		case XL_RK:
			if dataLen >= 10 {
				rowx := int(binary.LittleEndian.Uint16(data[0:2]))
				colx := int(binary.LittleEndian.Uint16(data[2:4]))
				xfIndex := int(binary.LittleEndian.Uint16(data[4:6]))
				rkData := data[6:10]
				value := unpackRK(rkData)
				s.putCell(rowx, colx, XL_CELL_NUMBER, value, xfIndex)
			}
		case XL_MULRK:
			if dataLen >= 6 {
				rowx := int(binary.LittleEndian.Uint16(data[0:2]))
				firstColx := int(binary.LittleEndian.Uint16(data[2:4]))
				lastColx := int(binary.LittleEndian.Uint16(data[dataLen-2 : dataLen]))
				pos := 4
				colx := firstColx
				for colx <= lastColx && pos+6 <= dataLen {
					xfIndex := int(binary.LittleEndian.Uint16(data[pos : pos+2]))
					rkData := data[pos+2 : pos+6]
					value := unpackRK(rkData)
					s.putCell(rowx, colx, XL_CELL_NUMBER, value, xfIndex)
					pos += 6
					colx++
				}
			}
		case XL_LABEL:
			if dataLen >= 6 {
				rowx := int(binary.LittleEndian.Uint16(data[0:2]))
				colx := int(binary.LittleEndian.Uint16(data[2:4]))
				xfIndex := int(binary.LittleEndian.Uint16(data[4:6]))
				// Parse string using UnpackString
				if dataLen > 6 {
					value, err := UnpackString(data, 6, bk.Encoding, 1)
					if err == nil && value != "" {
						s.putCell(rowx, colx, XL_CELL_TEXT, value, xfIndex)
					}
				}
			}
		case XL_FORMULA, XL_FORMULA3, XL_FORMULA4:
			s.handleFormula(bk, data, dataLen)
		default:
			if bk.verbosity > 0 && bk.logfile != nil && rc == 0x203 {
				fmt.Fprintf(bk.logfile, "Unknown record: 0x%x (%d bytes)\n", rc, dataLen)
			}
		}
	}

	return nil
}

// handleFormula processes XL_FORMULA, XL_FORMULA3, and XL_FORMULA4 records.
func (s *Sheet) handleFormula(bk *Book, data []byte, dataLen int) {
	if dataLen < 16 {
		return
	}

	// Parse formula record header
	rowx := int(binary.LittleEndian.Uint16(data[0:2]))
	colx := int(binary.LittleEndian.Uint16(data[2:4]))
	xfIndex := int(binary.LittleEndian.Uint16(data[4:6]))
	resultStr := data[6:14] // 8 bytes of cached result
	_ = binary.LittleEndian.Uint16(data[14:16]) // flags (unused for now)

	// Formula record parsed

	// Check for string result (indicated by 0xFF 0xFF in last 2 bytes of result_str)
	if len(resultStr) >= 2 && resultStr[6] == 0xFF && resultStr[7] == 0xFF {
		firstByte := resultStr[0]
		switch firstByte {
		case 0:
			// String result - need to read next STRING record
			s.handleFormulaStringResult(bk, rowx, colx, xfIndex)
		case 1:
			// Boolean result
			value := int(resultStr[2])
			s.putCell(rowx, colx, XL_CELL_BOOLEAN, value, xfIndex)
		case 2:
			// Error result
			value := int(resultStr[2])
			s.putCell(rowx, colx, XL_CELL_ERROR, value, xfIndex)
		case 3:
			// Empty string result
			s.putCell(rowx, colx, XL_CELL_TEXT, "", xfIndex)
		default:
			// Unknown special case - treat as empty
			s.putCell(rowx, colx, XL_CELL_EMPTY, nil, xfIndex)
		}
	} else {
		// Numeric result (IEEE 754 double)
		if len(resultStr) >= 8 {
			bits := binary.LittleEndian.Uint64(resultStr[0:8])
			value := math.Float64frombits(bits)
			s.putCell(rowx, colx, XL_CELL_NUMBER, value, xfIndex)
		}
	}

	// TODO: Formula bytecode parsing would go here for actual formula evaluation
	// For now, we only use cached results as xlrd does
}

// handleFormulaStringResult handles formulas that result in strings.
// These are followed by a STRING record containing the actual string value.
func (s *Sheet) handleFormulaStringResult(bk *Book, rowx, colx, xfIndex int) {
	// Read the next record which should be a STRING record
	rc, _, data := bk.getRecordParts()
	if rc != XL_STRING && rc != XL_STRING_B2 {
		// Not a string record - put empty cell
		s.putCell(rowx, colx, XL_CELL_EMPTY, nil, xfIndex)
		return
	}

	// Parse the string record using proper string record format
	strg, err := s.stringRecordContents(bk, data)
	if err != nil {
		// Error parsing string - put empty cell
		s.putCell(rowx, colx, XL_CELL_EMPTY, nil, xfIndex)
		return
	}

	s.putCell(rowx, colx, XL_CELL_TEXT, strg, xfIndex)
}

// stringRecordContents parses a STRING record's content.
// This is different from cell strings - formula result strings have their own format.
func (s *Sheet) stringRecordContents(bk *Book, data []byte) (string, error) {
	if len(data) < 2 {
		return "", fmt.Errorf("string record too short")
	}

	bv := bk.BiffVersion
	lenlen := 1
	if bv >= 30 {
		lenlen = 2
	}

	if len(data) < lenlen {
		return "", fmt.Errorf("string record too short for length")
	}

	var nchars uint16
	if lenlen == 1 {
		nchars = uint16(data[0])
	} else {
		nchars = binary.LittleEndian.Uint16(data[0:2])
	}

	offset := lenlen

	if bv >= 80 {
		// BIFF 8+: check encoding flag
		if len(data) <= offset {
			return "", fmt.Errorf("string record too short for encoding flag")
		}
		flag := data[offset] & 1
		offset++

		if flag == 0 {
			// Latin-1
			if len(data) < offset+int(nchars) {
				return "", fmt.Errorf("string record too short for Latin-1 data")
			}
			latin1Bytes := data[offset : offset+int(nchars)]
			utf8Bytes, err := charmap.ISO8859_1.NewDecoder().Bytes(latin1Bytes)
			if err != nil {
				return "", fmt.Errorf("failed to decode Latin-1: %v", err)
			}
			return string(utf8Bytes), nil
		} else {
			// UTF-16 LE
			if len(data) < offset+int(nchars)*2 {
				return "", fmt.Errorf("string record too short for UTF-16 data")
			}
			utf16Bytes := data[offset : offset+int(nchars)*2]
			words := make([]uint16, nchars)
			for j := 0; j < int(nchars); j++ {
				words[j] = binary.LittleEndian.Uint16(utf16Bytes[j*2 : (j+1)*2])
			}
			return string(utf16.Decode(words)), nil
		}
	} else {
		// BIFF < 8: use workbook encoding
		enc := bk.Encoding
		if enc == "" {
			enc = bk.deriveEncoding()
		}
		if len(data) < offset+int(nchars) {
			return "", fmt.Errorf("string record too short for data")
		}
		bytes := data[offset : offset+int(nchars)]
		return string(bytes), nil // Assume encoding is handled elsewhere
	}
}
