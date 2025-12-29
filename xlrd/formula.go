// Package xlrd provides functionality for parsing/evaluating Microsoft Excel formulas.
package xlrd

import (
	"encoding/binary"
	"fmt"
	"io"
	"math"
	"strconv"
	"strings"
)

// Formula type constants
const (
	FMLA_TYPE_CELL      = 1
	FMLA_TYPE_SHARED    = 2
	FMLA_TYPE_ARRAY     = 4
	FMLA_TYPE_COND_FMT  = 8
	FMLA_TYPE_DATA_VAL  = 16
	FMLA_TYPE_NAME      = 32
	ALL_FMLA_TYPES      = 63
)

// Formula type description map
var fmlaTypeDescrMap = map[int]string{
	1:  "CELL",
	2:  "SHARED",
	4:  "ARRAY",
	8:  "COND-FMT",
	16: "DATA-VAL",
	32: "NAME",
}

// Token not allowed mapping
var tokenNotAllowed = map[int]int{
	0x01: ALL_FMLA_TYPES - FMLA_TYPE_CELL, // tExp
	0x02: ALL_FMLA_TYPES - FMLA_TYPE_CELL, // tTbl
	0x0F: FMLA_TYPE_SHARED + FMLA_TYPE_COND_FMT + FMLA_TYPE_DATA_VAL, // tIsect
	0x10: FMLA_TYPE_SHARED + FMLA_TYPE_COND_FMT + FMLA_TYPE_DATA_VAL, // tUnion/List
	0x11: FMLA_TYPE_SHARED + FMLA_TYPE_COND_FMT + FMLA_TYPE_DATA_VAL, // tRange
	0x20: FMLA_TYPE_SHARED + FMLA_TYPE_COND_FMT + FMLA_TYPE_DATA_VAL, // tArray
	0x23: FMLA_TYPE_SHARED, // tName
	0x39: FMLA_TYPE_SHARED + FMLA_TYPE_COND_FMT + FMLA_TYPE_DATA_VAL, // tNameX
	0x3A: FMLA_TYPE_SHARED + FMLA_TYPE_COND_FMT + FMLA_TYPE_DATA_VAL, // tRef3d
	0x3B: FMLA_TYPE_SHARED + FMLA_TYPE_COND_FMT + FMLA_TYPE_DATA_VAL, // tArea3d
	0x2C: FMLA_TYPE_CELL + FMLA_TYPE_ARRAY, // tRefN
	0x2D: FMLA_TYPE_CELL + FMLA_TYPE_ARRAY, // tAreaN
}

// Operand kind constants
const (
	oBOOL  = 3
	oERR   = 4
	oMSNG  = 5 // tMissArg
	oNUM   = 2
	oREF   = -1
	oREL   = -2
	oSTRG  = 1
	oUNK   = 0
)

// Operand kind dictionary
var okindDict = map[int]string{
	-2: "oREL",
	-1: "oREF",
	0:  "oUNK",
	1:  "oSTRG",
	2:  "oNUM",
	3:  "oBOOL",
	4:  "oERR",
	5:  "oMSNG",
}

// List separator (probably should depend on locale)
const listsep = ","

// Size tables for different BIFF versions
var sztab0 = []int{-2, 4, 4, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, -1, -2, -1, 8, 4, 2, 2, 3, 9, 8, 2, 3, 8, 4, 7, 5, 5, 5, 2, 4, 7, 4, 7, 2, 2, -2, -2, -2, -2, -2, -2, -2, -2, 3, -2, -2, -2, -2, -2, -2, -2}
var sztab1 = []int{-2, 5, 5, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, -1, -2, -1, 11, 5, 2, 2, 3, 9, 9, 2, 3, 11, 4, 7, 7, 7, 7, 3, 4, 7, 4, 7, 3, 3, -2, -2, -2, -2, -2, -2, -2, -2, 3, -2, -2, -2, -2, -2, -2, -2}
var sztab2 = []int{-2, 5, 5, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, -1, -2, -1, 11, 5, 2, 2, 3, 9, 9, 3, 4, 11, 4, 7, 7, 7, 7, 3, 4, 7, 4, 7, 3, 3, -2, -2, -2, -2, -2, -2, -2, -2, -2, -2, -2, -2, -2, -2, -2, -2}
var sztab3 = []int{-2, 5, 5, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, -1, -2, -1, -2, -2, 2, 2, 3, 9, 9, 3, 4, 15, 4, 7, 7, 7, 7, 3, 4, 7, 4, 7, 3, 3, -2, -2, -2, -2, -2, -2, -2, -2, -2, 25, 18, 21, 18, 21, -2, -2}
var sztab4 = []int{-2, 5, 5, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, -1, -1, -1, -2, -2, 2, 2, 3, 9, 9, 3, 4, 5, 5, 9, 7, 7, 7, 3, 5, 9, 5, 9, 3, 3, -2, -2, -2, -2, -2, -2, -2, -2, -2, 7, 7, 11, 7, 11, -2, -2}

// Size dictionary mapping BIFF versions to size tables
var szdict = map[int][]int{
	20: sztab0,
	21: sztab0,
	30: sztab1,
	40: sztab2,
	45: sztab2,
	50: sztab3,
	70: sztab3,
	80: sztab4,
}

// Opcode names for debugging
var onames_ = []string{"Unk00", "Exp", "Tbl", "Add", "Sub", "Mul", "Div", "Power", "Concat", "LT", "LE", "EQ", "GE", "GT", "NE", "Isect", "List", "Range", "Uplus", "Uminus", "Percent", "Paren", "MissArg", "Str", "Extended", "Attr", "Sheet", "EndSheet", "Err", "Bool", "Int", "Num", "Array", "Func", "FuncVar", "Name", "Ref", "Area", "MemArea", "MemErr", "MemNoMem", "MemFunc", "RefErr", "AreaErr", "RefN", "AreaN", "MemAreaN", "MemNoMemN", "", "", "", "", "", "", "", "", "FuncCE", "NameX", "Ref3d", "Area3d", "RefErr3d", "AreaErr3d", "", ""}

// Operator constants
const (
	tAdd    = 0x03
	tSub    = 0x04
	tMul    = 0x05
	tDiv    = 0x06
	tPower  = 0x07
	tConcat = 0x08
	tLT     = 0x09
	tLE     = 0x0A
	tEQ     = 0x0B
	tGE     = 0x0C
	tGT     = 0x0D
	tNE     = 0x0E
)

// Operand represents an operand used in evaluating formulas.
// The following table describes the kinds and how their values are represented.
//
// +----------+-----------------+---------------------------------------+
// | Kind     | Kind number     | Value representation                  |
// +==========+=================+=======================================+
// | oBOOL    | 3               | integer: 0 => False; 1 => True        |
// +----------+-----------------+---------------------------------------+
// | oERR     | 4               | None, or an int error code            |
// +----------+-----------------+---------------------------------------+
// | oMSNG    | 5               | Used by Excel as a placeholder for a  |
// |          |                 | missing (not supplied) function arg.  |
// |          |                 | Value is None.                        |
// +----------+-----------------+---------------------------------------+
// | oNUM     | 2               | A float. Note that there is no way of |
// |          |                 | distinguishing dates.                 |
// +----------+-----------------+---------------------------------------+
// | oREF     | -1              | The value is either None or a non-   |
// |          |                 | empty list of absolute Ref3D instances.|
// +----------+-----------------+---------------------------------------+
// | oREL     | -2              | The value is None or a non-empty list |
// |          |                 | of fully or partially relative Ref3D   |
// |          |                 | instances.                             |
// +----------+-----------------+---------------------------------------+
// | oSTRG    | 1               | A Unicode string.                     |
// +----------+-----------------+---------------------------------------+
// | oUNK     | 0               | The kind is unknown or ambiguous.     |
// |          |                 | The value is None                     |
// +----------+-----------------+---------------------------------------+
type Operand struct {
	// Value is None means that the actual value of the operand is a variable
	// (depends on cell data), not a constant.
	Value interface{}

	// Kind means that the kind of operand is not known unambiguously.
	Kind int

	// Rank is an internal gizmo (operator precedence);
	// it's used in reconstructing formula text.
	Rank int

	// Text is the reconstituted text of the original formula. Function names will be
	// in English irrespective of the original language, which doesn't seem
	// to be recorded anywhere. The separator is ",", not ";" or whatever else
	// might be more appropriate for the end-user's locale; patches welcome.
	Text string
}

// NewOperand creates a new Operand with the given parameters.
func NewOperand(kind int, value interface{}, rank int, text string) *Operand {
	op := &Operand{
		Kind: kind,
		Value: value,
		Rank: rank,
		Text: text,
	}
	return op
}

// String returns a string representation of the Operand.
func (o *Operand) String() string {
	kindText := okindDict[o.Kind]
	if kindText == "" {
		kindText = "?Unknown kind?"
	}
	return fmt.Sprintf("Operand(kind=%s, value=%v, text=%q)", kindText, o.Value, o.Text)
}

// Ref3D represents an absolute or relative 3-dimensional reference to a box
// of one or more cells.
//
// The coords attribute is a tuple of the form:
//
//   (shtxlo, shtxhi, rowxlo, rowxhi, colxlo, colxhi)
//
// where 0 <= thingxlo <= thingx < thingxhi.
//
// Note: It is quite possible to have thingx > nthings; for example
// Print_Titles could have colxhi == 256 and/or rowxhi == 65536
// irrespective of how many columns/rows are actually used in the worksheet.
// The caller will need to decide how to handle this situation.
// Keyword: IndexError :-)
//
// The components of the coords attribute are also available as individual
// attributes: shtxlo, shtxhi, rowxlo, rowxhi, colxlo, and colxhi.
//
// The relflags attribute is a 6-tuple of flags which indicate whether
// the corresponding (sheet|row|col)(lo|hi) is relative (1) or absolute (0).
//
// Note: There is necessarily no information available as to what cell(s)
// the reference could possibly be relative to. The caller must decide what
// if any use to make of oREL operands.
//
// Note: A partially relative reference may well be a typo.
// For example, define name A1Z10 as $a$1:$z10 (missing $ after z) while
// the cursor is on cell Sheet3!A27.
//
// The resulting Ref3D instance will have
// coords = (2, 3, 0, -16, 0, 26)
// and relflags = (0, 0, 0, 1, 0, 0).
//
// So far, only one possibility of a sheet-relative component in
// a reference has been noticed: a 2D reference located in the
// "current sheet".
//
// This will appear as coords = (0, 1, ...) and
// relflags = (1, 1, ...).
//
// Version added: 0.6.0
type Ref3D struct {
	Coords   [6]int // (shtxlo, shtxhi, rowxlo, rowxhi, colxlo, colxhi)
	Relflags [6]int // flags indicating relative (1) or absolute (0)

	// Individual coordinate accessors
	Shtxlo int
	Shtxhi int
	Rowxlo int
	Rowxhi int
	Colxlo int
	Colxhi int
}

// NewRef3D creates a new Ref3D from a tuple of 12 values (coords + relflags).
func NewRef3D(atuple []int) *Ref3D {
	if len(atuple) < 6 {
		panic("Ref3D tuple must have at least 6 elements for coords")
	}

	ref := &Ref3D{
		Coords: [6]int{atuple[0], atuple[1], atuple[2], atuple[3], atuple[4], atuple[5]},
	}

	if len(atuple) >= 12 {
		ref.Relflags = [6]int{atuple[6], atuple[7], atuple[8], atuple[9], atuple[10], atuple[11]}
	} else {
		ref.Relflags = [6]int{0, 0, 0, 0, 0, 0}
	}

	// Set individual coordinate accessors
	ref.Shtxlo = ref.Coords[0]
	ref.Shtxhi = ref.Coords[1]
	ref.Rowxlo = ref.Coords[2]
	ref.Rowxhi = ref.Coords[3]
	ref.Colxlo = ref.Coords[4]
	ref.Colxhi = ref.Coords[5]

	return ref
}

// String returns a string representation of the Ref3D.
func (r *Ref3D) String() string {
	if r.Relflags == [6]int{0, 0, 0, 0, 0, 0} {
		return fmt.Sprintf("Ref3D(coords=%v)", r.Coords)
	} else {
		return fmt.Sprintf("Ref3D(coords=%v, relflags=%v)", r.Coords, r.Relflags)
	}
}

// Utility functions

// nop is a no-operation function that returns its argument unchanged.
func nop(x interface{}) interface{} {
	return x
}

// _opr_pow implements exponentiation (x ** y).
func _opr_pow(x, y float64) float64 {
	return math.Pow(x, y)
}

// Comparison operators
func _opr_lt(x, y float64) bool { return x < y }
func _opr_le(x, y float64) bool { return x <= y }
func _opr_eq(x, y interface{}) bool { return x == y }
func _opr_ge(x, y float64) bool { return x >= y }
func _opr_gt(x, y float64) bool { return x > y }
func _opr_ne(x, y interface{}) bool { return x != y }

// num2strg attempts to emulate Excel's default conversion from number to string.
func num2strg(num float64) string {
	s := strconv.FormatFloat(num, 'f', -1, 64)
	if strings.HasSuffix(s, ".0") {
		s = s[:len(s)-2]
	}
	return s
}

// Arithmetic and comparison argument dictionaries
var arithArgdict = map[int]func(interface{}) interface{}{
	oNUM:  nop,
	oSTRG: func(x interface{}) interface{} { return stringToFloat(x.(string)) },
}

var cmpArgdict = map[int]func(interface{}) interface{}{
	oNUM:  nop,
	oSTRG: nop,
}

var strgArgdict = map[int]func(interface{}) interface{}{
	oNUM:  func(x interface{}) interface{} { return num2strg(x.(float64)) },
	oSTRG: nop,
}

// stringToFloat converts a string to float64, panicking on error.
func stringToFloat(s string) float64 {
	f, err := strconv.ParseFloat(s, 64)
	if err != nil {
		panic(err)
	}
	return f
}

// Operator functions (equivalent to Python's operator module)
func opr_add(x, y interface{}) interface{} {
	switch x := x.(type) {
	case float64:
		return x + y.(float64)
	case string:
		return x + y.(string)
	default:
		panic(fmt.Sprintf("unsupported type for addition: %T", x))
	}
}

func opr_sub(x, y float64) float64 { return x - y }
func opr_mul(x, y float64) float64 { return x * y }
func opr_truediv(x, y float64) float64 { return x / y }

// Binary operation rules
type BinopRule struct {
	ArgDict    map[int]func(interface{}) interface{}
	ResultKind int
	Func       func(interface{}, interface{}) interface{}
	Rank       int
	Symbol     string
}

var binopRules = map[int]BinopRule{
	tAdd:    {arithArgdict, oNUM, opr_add, 30, "+"},
	tSub:    {arithArgdict, oNUM, func(x, y interface{}) interface{} { return opr_sub(x.(float64), y.(float64)) }, 30, "-"},
	tMul:    {arithArgdict, oNUM, func(x, y interface{}) interface{} { return opr_mul(x.(float64), y.(float64)) }, 40, "*"},
	tDiv:    {arithArgdict, oNUM, func(x, y interface{}) interface{} { return opr_truediv(x.(float64), y.(float64)) }, 40, "/"},
	tPower:  {arithArgdict, oNUM, func(x, y interface{}) interface{} { return _opr_pow(x.(float64), y.(float64)) }, 50, "^"},
	tConcat: {strgArgdict, oSTRG, opr_add, 20, "&"},
	tLT:     {cmpArgdict, oBOOL, func(x, y interface{}) interface{} { return _opr_lt(x.(float64), y.(float64)) }, 10, "<"},
	tLE:     {cmpArgdict, oBOOL, func(x, y interface{}) interface{} { return _opr_le(x.(float64), y.(float64)) }, 10, "<="},
	tEQ:     {cmpArgdict, oBOOL, func(x, y interface{}) interface{} { return _opr_eq(x, y) }, 10, "="},
	tGE:     {cmpArgdict, oBOOL, func(x, y interface{}) interface{} { return _opr_ge(x.(float64), y.(float64)) }, 10, ">="},
	tGT:     {cmpArgdict, oBOOL, func(x, y interface{}) interface{} { return _opr_gt(x.(float64), y.(float64)) }, 10, ">"},
	tNE:     {cmpArgdict, oBOOL, func(x, y interface{}) interface{} { return _opr_ne(x, y) }, 10, "<>"},
}

// Unary operation rules
type UnopRule struct {
	Func   func(interface{}) interface{}
	Rank   int
	Sym1   string
	Sym2   string
}

var unopRules = map[int]UnopRule{
	0x13: {func(x interface{}) interface{} { return -x.(float64) }, 70, "-", ""},  // unary minus
	0x12: {func(x interface{}) interface{} { return x }, 70, "+", ""},           // unary plus
	0x14: {func(x interface{}) interface{} { return x.(float64) / 100.0 }, 60, "", "%"}, // percent
}

// Ranks
const (
	LEAF_RANK = 90
	FUNC_RANK = 90
)

// Stack limits
const (
	STACK_ALARM_LEVEL = 5
	STACK_PANIC_LEVEL = 10
)

// Function definition structure
type FuncDef struct {
	Name       string // function name
	MinArgs    int    // minimum number of arguments
	MaxArgs    int    // maximum number of arguments
	Flags      int    // flags
	KnownArgs  int    // number of known arguments
	ReturnType string // return type ('V', 'R', 'A')
	ArgTypes   string // argument types string
}

// Function definitions table
// index: (name, min#args, max#args, flags, #known_args, return_type, kargs)
var funcDefs = map[int]FuncDef{
	0:   {"COUNT", 0, 30, 0x04, 1, "V", "R"},
	1:   {"IF", 2, 3, 0x04, 3, "V", "VRR"},
	2:   {"ISNA", 1, 1, 0x02, 1, "V", "V"},
	3:   {"ISERROR", 1, 1, 0x02, 1, "V", "V"},
	4:   {"SUM", 0, 30, 0x04, 1, "V", "R"},
	5:   {"AVERAGE", 1, 30, 0x04, 1, "V", "R"},
	6:   {"MIN", 1, 30, 0x04, 1, "V", "R"},
	7:   {"MAX", 1, 30, 0x04, 1, "V", "R"},
	8:   {"ROW", 0, 1, 0x04, 1, "V", "R"},
	9:   {"COLUMN", 0, 1, 0x04, 1, "V", "R"},
	10:  {"NA", 0, 0, 0x02, 0, "V", ""},
	11:  {"NPV", 2, 30, 0x04, 2, "V", "VR"},
	12:  {"STDEV", 1, 30, 0x04, 1, "V", "R"},
	13:  {"DOLLAR", 1, 2, 0x04, 1, "V", "V"},
	14:  {"FIXED", 2, 3, 0x04, 3, "V", "VVV"},
	15:  {"SIN", 1, 1, 0x02, 1, "V", "V"},
	16:  {"COS", 1, 1, 0x02, 1, "V", "V"},
	17:  {"TAN", 1, 1, 0x02, 1, "V", "V"},
	18:  {"ATAN", 1, 1, 0x02, 1, "V", "V"},
	19:  {"PI", 0, 0, 0x02, 0, "V", ""},
	20:  {"SQRT", 1, 1, 0x02, 1, "V", "V"},
	21:  {"EXP", 1, 1, 0x02, 1, "V", "V"},
	22:  {"LN", 1, 1, 0x02, 1, "V", "V"},
	23:  {"LOG10", 1, 1, 0x02, 1, "V", "V"},
	24:  {"ABS", 1, 1, 0x02, 1, "V", "V"},
	25:  {"INT", 1, 1, 0x02, 1, "V", "V"},
	26:  {"SIGN", 1, 1, 0x02, 1, "V", "V"},
	27:  {"ROUND", 2, 2, 0x02, 2, "V", "VV"},
	28:  {"LOOKUP", 2, 3, 0x04, 2, "V", "VR"},
	29:  {"INDEX", 2, 4, 0x0c, 4, "R", "RVVV"},
	30:  {"REPT", 2, 2, 0x02, 2, "V", "VV"},
	31:  {"MID", 3, 3, 0x02, 3, "V", "VVV"},
	32:  {"LEN", 1, 1, 0x02, 1, "V", "V"},
	33:  {"VALUE", 1, 1, 0x02, 1, "V", "V"},
	34:  {"TRUE", 0, 0, 0x02, 0, "V", ""},
	35:  {"FALSE", 0, 0, 0x02, 0, "V", ""},
	36:  {"AND", 1, 30, 0x04, 1, "V", "R"},
	37:  {"OR", 1, 30, 0x04, 1, "V", "R"},
	38:  {"NOT", 1, 1, 0x02, 1, "V", "V"},
	39:  {"MOD", 2, 2, 0x02, 2, "V", "VV"},
	40:  {"DCOUNT", 3, 3, 0x02, 3, "V", "RRR"},
	41:  {"DSUM", 3, 3, 0x02, 3, "V", "RRR"},
	42:  {"DAVERAGE", 3, 3, 0x02, 3, "V", "RRR"},
	43:  {"DMIN", 3, 3, 0x02, 3, "V", "RRR"},
	44:  {"DMAX", 3, 3, 0x02, 3, "V", "RRR"},
	45:  {"DSTDEV", 3, 3, 0x02, 3, "V", "RRR"},
	46:  {"VAR", 1, 30, 0x04, 1, "V", "R"},
	47:  {"DVAR", 3, 3, 0x02, 3, "V", "RRR"},
	48:  {"TEXT", 2, 2, 0x02, 2, "V", "VV"},
	49:  {"LINEST", 1, 4, 0x04, 4, "A", "RRVV"},
	50:  {"TREND", 1, 4, 0x04, 4, "A", "RRRV"},
	51:  {"LOGEST", 1, 4, 0x04, 4, "A", "RRVV"},
	52:  {"GROWTH", 1, 4, 0x04, 4, "A", "RRRV"},
	56:  {"PV", 3, 5, 0x04, 5, "V", "VVVVV"},
	57:  {"FV", 3, 5, 0x04, 5, "V", "VVVVV"},
	58:  {"NPER", 3, 5, 0x04, 5, "V", "VVVVV"},
	59:  {"PMT", 3, 5, 0x04, 5, "V", "VVVVV"},
	60:  {"RATE", 3, 6, 0x04, 6, "V", "VVVVVV"},
	61:  {"MIRR", 3, 3, 0x02, 3, "V", "RVV"},
	62:  {"IRR", 1, 2, 0x04, 2, "V", "RV"},
	63:  {"RAND", 0, 0, 0x0a, 0, "V", ""},
	64:  {"MATCH", 2, 3, 0x04, 3, "V", "VRR"},
	65:  {"DATE", 3, 3, 0x02, 3, "V", "VVV"},
	66:  {"TIME", 3, 3, 0x02, 3, "V", "VVV"},
	67:  {"DAY", 1, 1, 0x02, 1, "V", "V"},
	68:  {"MONTH", 1, 1, 0x02, 1, "V", "V"},
	69:  {"YEAR", 1, 1, 0x02, 1, "V", "V"},
	70:  {"WEEKDAY", 1, 2, 0x04, 2, "V", "VV"},
	71:  {"HOUR", 1, 1, 0x02, 1, "V", "V"},
	72:  {"MINUTE", 1, 1, 0x02, 1, "V", "V"},
	73:  {"SECOND", 1, 1, 0x02, 1, "V", "V"},
	74:  {"NOW", 0, 0, 0x0a, 0, "V", ""},
	75:  {"AREAS", 1, 1, 0x02, 1, "V", "R"},
	76:  {"ROWS", 1, 1, 0x02, 1, "V", "R"},
	77:  {"COLUMNS", 1, 1, 0x02, 1, "V", "R"},
	78:  {"OFFSET", 3, 5, 0x04, 5, "R", "RVVVV"},
	82:  {"SEARCH", 2, 3, 0x04, 3, "V", "VVV"},
	83:  {"TRANSPOSE", 1, 1, 0x02, 1, "A", "A"},
	86:  {"TYPE", 1, 1, 0x02, 1, "V", "V"},
	92:  {"SERIESSUM", 4, 4, 0x02, 4, "V", "VVVA"},
	97:  {"ATAN2", 2, 2, 0x02, 2, "V", "VV"},
	98:  {"ASIN", 1, 1, 0x02, 1, "V", "V"},
	99:  {"ACOS", 1, 1, 0x02, 1, "V", "V"},
	100: {"CHOOSE", 2, 30, 0x04, 2, "V", "VR"},
	101: {"HLOOKUP", 3, 4, 0x04, 4, "V", "VRRV"},
	102: {"VLOOKUP", 3, 4, 0x04, 4, "V", "VRRV"},
	105: {"ISREF", 1, 1, 0x02, 1, "V", "R"},
	109: {"LOG", 1, 2, 0x04, 2, "V", "VV"},
	111: {"CHAR", 1, 1, 0x02, 1, "V", "V"},
	112: {"LOWER", 1, 1, 0x02, 1, "V", "V"},
	113: {"UPPER", 1, 1, 0x02, 1, "V", "V"},
	114: {"PROPER", 1, 1, 0x02, 1, "V", "V"},
	115: {"LEFT", 1, 2, 0x04, 2, "V", "VV"},
	116: {"RIGHT", 1, 2, 0x04, 2, "V", "VV"},
	117: {"EXACT", 2, 2, 0x02, 2, "V", "VV"},
	118: {"TRIM", 1, 1, 0x02, 1, "V", "V"},
	119: {"REPLACE", 4, 4, 0x02, 4, "V", "VVVV"},
	120: {"SUBSTITUTE", 3, 4, 0x04, 4, "V", "VVVV"},
	121: {"CODE", 1, 1, 0x02, 1, "V", "V"},
	124: {"FIND", 2, 3, 0x04, 3, "V", "VVV"},
	125: {"CELL", 1, 2, 0x0c, 2, "V", "VR"},
	126: {"ISERR", 1, 1, 0x02, 1, "V", "V"},
	127: {"ISTEXT", 1, 1, 0x02, 1, "V", "V"},
	128: {"ISNUMBER", 1, 1, 0x02, 1, "V", "V"},
	129: {"ISBLANK", 1, 1, 0x02, 1, "V", "V"},
	130: {"T", 1, 1, 0x02, 1, "V", "R"},
	131: {"N", 1, 1, 0x02, 1, "V", "R"},
	140: {"DATEVALUE", 1, 1, 0x02, 1, "V", "V"},
	141: {"TIMEVALUE", 1, 1, 0x02, 1, "V", "V"},
	142: {"SLN", 3, 3, 0x02, 3, "V", "VVV"},
	143: {"SYD", 4, 4, 0x02, 4, "V", "VVVV"},
	144: {"DDB", 4, 5, 0x04, 5, "V", "VVVVV"},
	148: {"INDIRECT", 1, 2, 0x0c, 2, "R", "VV"},
	162: {"CLEAN", 1, 1, 0x02, 1, "V", "V"},
	163: {"MDETERM", 1, 1, 0x02, 1, "V", "A"},
	164: {"MINVERSE", 1, 1, 0x02, 1, "A", "A"},
	165: {"MMULT", 2, 2, 0x02, 2, "A", "AA"},
	167: {"IPMT", 4, 6, 0x04, 6, "V", "VVVVVV"},
	168: {"PPMT", 4, 6, 0x04, 6, "V", "VVVVVV"},
	169: {"COUNTA", 0, 30, 0x04, 1, "V", "R"},
	183: {"PRODUCT", 0, 30, 0x04, 1, "V", "R"},
	184: {"FACT", 1, 1, 0x02, 1, "V", "V"},
	189: {"DPRODUCT", 3, 3, 0x02, 3, "V", "RRR"},
	190: {"ISNONTEXT", 1, 1, 0x02, 1, "V", "V"},
	193: {"STDEVP", 1, 30, 0x04, 1, "V", "R"},
	194: {"VARP", 1, 30, 0x04, 1, "V", "R"},
	195: {"DSTDEVP", 3, 3, 0x02, 3, "V", "RRR"},
	196: {"DVARP", 3, 3, 0x02, 3, "V", "RRR"},
	197: {"TRUNC", 1, 2, 0x04, 2, "V", "VV"},
	198: {"ISLOGICAL", 1, 1, 0x02, 1, "V", "V"},
	199: {"DCOUNTA", 3, 3, 0x02, 3, "V", "RRR"},
	204: {"USDOLLAR", 1, 2, 0x04, 2, "V", "VV"},
	205: {"FINDB", 2, 3, 0x04, 3, "V", "VVV"},
	206: {"SEARCHB", 2, 3, 0x04, 3, "V", "VVV"},
	207: {"REPLACEB", 4, 4, 0x02, 4, "V", "VVVV"},
	208: {"LEFTB", 1, 2, 0x04, 2, "V", "VV"},
	209: {"RIGHTB", 1, 2, 0x04, 2, "V", "VV"},
	210: {"MIDB", 3, 3, 0x02, 3, "V", "VVV"},
	211: {"LENB", 1, 1, 0x02, 1, "V", "V"},
	212: {"ROUNDUP", 2, 2, 0x02, 2, "V", "VV"},
	213: {"ROUNDDOWN", 2, 2, 0x02, 2, "V", "VV"},
	214: {"ASC", 1, 1, 0x02, 1, "V", "V"},
	215: {"DBCS", 1, 1, 0x02, 1, "V", "V"},
	216: {"RANK", 2, 3, 0x04, 3, "V", "VRV"},
	219: {"ADDRESS", 2, 5, 0x04, 5, "V", "VVVVV"},
	220: {"DAYS360", 2, 3, 0x04, 3, "V", "VVV"},
	221: {"TODAY", 0, 0, 0x0a, 0, "V", ""},
	222: {"VDB", 5, 7, 0x04, 7, "V", "VVVVVVV"},
	227: {"MEDIAN", 1, 30, 0x04, 1, "V", "R"},
	228: {"SUMPRODUCT", 1, 30, 0x04, 1, "V", "A"},
	229: {"SINH", 1, 1, 0x02, 1, "V", "V"},
	230: {"COSH", 1, 1, 0x02, 1, "V", "V"},
	231: {"TANH", 1, 1, 0x02, 1, "V", "V"},
	232: {"ASINH", 1, 1, 0x02, 1, "V", "V"},
	233: {"ACOSH", 1, 1, 0x02, 1, "V", "V"},
	234: {"ATANH", 1, 1, 0x02, 1, "V", "V"},
	235: {"DGET", 3, 3, 0x02, 3, "V", "RRR"},
	244: {"INFO", 1, 1, 0x02, 1, "V", "V"},
	247: {"DB", 4, 5, 0x04, 5, "V", "VVVVV"},
	252: {"FREQUENCY", 2, 2, 0x02, 2, "A", "RR"},
	261: {"ERROR.TYPE", 1, 1, 0x02, 1, "V", "V"},
	269: {"AVEDEV", 1, 30, 0x04, 1, "V", "R"},
	270: {"BETADIST", 3, 5, 0x04, 1, "V", "V"},
	271: {"GAMMALN", 1, 1, 0x02, 1, "V", "V"},
	272: {"BETAINV", 3, 5, 0x04, 1, "V", "V"},
	273: {"BINOMDIST", 4, 4, 0x02, 4, "V", "VVVV"},
	274: {"CHIDIST", 2, 2, 0x02, 2, "V", "VV"},
	275: {"CHIINV", 2, 2, 0x02, 2, "V", "VV"},
	276: {"COMBIN", 2, 2, 0x02, 2, "V", "VV"},
	277: {"CONFIDENCE", 3, 3, 0x02, 3, "V", "VVV"},
	278: {"CRITBINOM", 3, 3, 0x02, 3, "V", "VVV"},
	279: {"EVEN", 1, 1, 0x02, 1, "V", "V"},
	280: {"EXPONDIST", 3, 3, 0x02, 3, "V", "VVV"},
	281: {"FDIST", 3, 3, 0x02, 3, "V", "VVV"},
	282: {"FINV", 3, 3, 0x02, 3, "V", "VVV"},
	283: {"FISHER", 1, 1, 0x02, 1, "V", "V"},
	284: {"FISHERINV", 1, 1, 0x02, 1, "V", "V"},
	285: {"FLOOR", 2, 2, 0x02, 2, "V", "VV"},
	286: {"GAMMADIST", 4, 4, 0x02, 4, "V", "VVVV"},
	287: {"GAMMAINV", 3, 3, 0x02, 3, "V", "VVV"},
	288: {"CEILING", 2, 2, 0x02, 2, "V", "VV"},
	289: {"HYPGEOMDIST", 4, 4, 0x02, 4, "V", "VVVV"},
	290: {"LOGNORMDIST", 3, 3, 0x02, 3, "V", "VVV"},
	291: {"LOGINV", 3, 3, 0x02, 3, "V", "VVV"},
	292: {"NEGBINOMDIST", 3, 3, 0x02, 3, "V", "VVV"},
	293: {"NORMDIST", 4, 4, 0x02, 4, "V", "VVVV"},
	294: {"NORMSDIST", 1, 1, 0x02, 1, "V", "V"},
	295: {"NORMINV", 3, 3, 0x02, 3, "V", "VVV"},
	296: {"NORMSINV", 1, 1, 0x02, 1, "V", "V"},
	297: {"STANDARDIZE", 3, 3, 0x02, 3, "V", "VVV"},
	298: {"ODD", 1, 1, 0x02, 1, "V", "V"},
	299: {"PERMUT", 2, 2, 0x02, 2, "V", "VV"},
	300: {"POISSON", 3, 3, 0x02, 3, "V", "VVV"},
	301: {"TDIST", 3, 3, 0x02, 3, "V", "VVV"},
	302: {"WEIBULL", 4, 4, 0x02, 4, "V", "VVVV"},
	303: {"SUMXMY2", 2, 2, 0x02, 2, "V", "AA"},
	304: {"SUMX2MY2", 2, 2, 0x02, 2, "V", "AA"},
	305: {"SUMX2PY2", 2, 2, 0x02, 2, "V", "AA"},
	306: {"CHITEST", 2, 2, 0x02, 2, "V", "AA"},
	307: {"CORREL", 2, 2, 0x02, 2, "V", "AA"},
	308: {"COVAR", 2, 2, 0x02, 2, "V", "AA"},
	309: {"FORECAST", 3, 3, 0x02, 3, "V", "VAA"},
	310: {"FTEST", 2, 2, 0x02, 2, "V", "AA"},
	311: {"INTERCEPT", 2, 2, 0x02, 2, "V", "AA"},
	312: {"PEARSON", 2, 2, 0x02, 2, "V", "AA"},
	313: {"RSQ", 2, 2, 0x02, 2, "V", "AA"},
	314: {"STEYX", 2, 2, 0x02, 2, "V", "AA"},
	315: {"SLOPE", 2, 2, 0x02, 2, "V", "AA"},
	316: {"TTEST", 4, 4, 0x02, 4, "V", "AAVV"},
	317: {"PROB", 3, 4, 0x04, 3, "V", "AAV"},
	318: {"DEVSQ", 1, 30, 0x04, 1, "V", "R"},
	319: {"GEOMEAN", 1, 30, 0x04, 1, "V", "R"},
	320: {"HARMEAN", 1, 30, 0x04, 1, "V", "R"},
	321: {"SUMSQ", 0, 30, 0x04, 1, "V", "R"},
	322: {"KURT", 1, 30, 0x04, 1, "V", "R"},
	323: {"SKEW", 1, 30, 0x04, 1, "V", "R"},
	324: {"ZTEST", 2, 3, 0x04, 2, "V", "RV"},
	325: {"LARGE", 2, 2, 0x02, 2, "V", "RV"},
	326: {"SMALL", 2, 2, 0x02, 2, "V", "RV"},
	327: {"QUARTILE", 2, 2, 0x02, 2, "V", "RV"},
	328: {"PERCENTILE", 2, 2, 0x02, 2, "V", "RV"},
	329: {"PERCENTRANK", 2, 3, 0x04, 2, "V", "RV"},
	330: {"MODE", 1, 30, 0x04, 1, "V", "A"},
	331: {"TRIMMEAN", 2, 2, 0x02, 2, "V", "RV"},
	332: {"TINV", 2, 2, 0x02, 2, "V", "VV"},
	336: {"CONCATENATE", 0, 30, 0x04, 1, "V", "V"},
	337: {"POWER", 2, 2, 0x02, 2, "V", "VV"},
	342: {"RADIANS", 1, 1, 0x02, 1, "V", "V"},
	343: {"DEGREES", 1, 1, 0x02, 1, "V", "V"},
	344: {"SUBTOTAL", 2, 30, 0x04, 2, "V", "VR"},
	345: {"SUMIF", 2, 3, 0x04, 3, "V", "RVR"},
	346: {"COUNTIF", 2, 2, 0x02, 2, "V", "RV"},
	347: {"COUNTBLANK", 1, 1, 0x02, 1, "V", "R"},
	350: {"ISPMT", 4, 4, 0x02, 4, "V", "VVVV"},
	351: {"DATEDIF", 3, 3, 0x02, 3, "V", "VVV"},
	352: {"DATESTRING", 1, 1, 0x02, 1, "V", "V"},
	353: {"NUMBERSTRING", 2, 2, 0x02, 2, "V", "VV"},
	354: {"ROMAN", 1, 2, 0x04, 2, "V", "VV"},
	358: {"GETPIVOTDATA", 2, 2, 0x02, 2, "V", "RV"},
	359: {"HYPERLINK", 1, 2, 0x04, 2, "V", "VV"},
	360: {"PHONETIC", 1, 1, 0x02, 1, "V", "V"},
	361: {"AVERAGEA", 1, 30, 0x04, 1, "V", "R"},
	362: {"MAXA", 1, 30, 0x04, 1, "V", "R"},
	363: {"MINA", 1, 30, 0x04, 1, "V", "R"},
	364: {"STDEVPA", 1, 30, 0x04, 1, "V", "R"},
	365: {"VARPA", 1, 30, 0x04, 1, "V", "R"},
	366: {"STDEVA", 1, 30, 0x04, 1, "V", "R"},
	367: {"VARA", 1, 30, 0x04, 1, "V", "R"},
	368: {"BAHTTEXT", 1, 1, 0x02, 1, "V", "V"},
	369: {"THAIDAYOFWEEK", 1, 1, 0x02, 1, "V", "V"},
	370: {"THAIDIGIT", 1, 1, 0x02, 1, "V", "V"},
	371: {"THAIMONTHOFYEAR", 1, 1, 0x02, 1, "V", "V"},
	372: {"THAINUMSOUND", 1, 1, 0x02, 1, "V", "V"},
	373: {"THAINUMSTRING", 1, 1, 0x02, 1, "V", "V"},
	374: {"THAISTRINGLENGTH", 1, 1, 0x02, 1, "V", "V"},
	375: {"ISTHAIDIGIT", 1, 1, 0x02, 1, "V", "V"},
	376: {"ROUNDBAHTDOWN", 1, 1, 0x02, 1, "V", "V"},
	377: {"ROUNDBAHTUP", 1, 1, 0x02, 1, "V", "V"},
	378: {"THAIYEAR", 1, 1, 0x02, 1, "V", "V"},
	379: {"RTD", 2, 5, 0x04, 1, "V", "V"},
}

// tAttrNames maps attribute codes to names
var tAttrNames = map[int]string{
	0x00: "Skip??", // seen in SAMPLES.XLS which shipped with Excel 5.0
	0x01: "Volatile",
	0x02: "If",
	0x04: "Choose",
	0x08: "Skip",
	0x10: "Sum",
	0x20: "Assign",
	0x40: "Space",
	0x41: "SpaceVolatile",
}

// error_opcodes is a set of error opcodes
var errorOpcodes = map[int]bool{
	0x07: true, 0x08: true, 0x0A: true, 0x0B: true, 0x1C: true, 0x1D: true, 0x2F: true,
}

// Range and intersection functions
var tRangeFuncs = []func(float64, float64) float64{math.Min, math.Max, math.Min, math.Max, math.Min, math.Max}
var tIsectFuncs = []func(float64, float64) float64{math.Max, math.Min, math.Max, math.Min, math.Max, math.Min}

// do_box_funcs applies box functions to coordinates
func doBoxFuncs(boxFuncs []func(float64, float64) float64, boxa, boxb *Ref3D) []int {
	result := make([]int, 6)
	for i := 0; i < 6; i++ {
		result[i] = int(boxFuncs[i](float64(boxa.Coords[i]), float64(boxb.Coords[i])))
	}
	return result
}

// adjust_cell_addr_biff8 adjusts cell address for BIFF8
func adjustCellAddrBiff8(rowval, colval int, reldelta bool, browx, bcolx *int) (int, int, bool, bool) {
	rowRel := (colval>>15)&1 != 0
	colRel := (colval>>14)&1 != 0
	rowx := rowval
	colx := colval & 0xff

	if reldelta {
		if rowRel && rowx >= 32768 {
			rowx -= 65536
		}
		if colRel && colx >= 128 {
			colx -= 256
		}
	} else {
		if rowRel && browx != nil {
			rowx -= *browx
		}
		if colRel && bcolx != nil {
			colx -= *bcolx
		}
	}
	return rowx, colx, rowRel, colRel
}

// adjust_cell_addr_biff_le7 adjusts cell address for BIFF <=7
func adjustCellAddrBiffLe7(rowval, colval int, reldelta bool, browx, bcolx *int) (int, int, bool, bool) {
	rowRel := (rowval>>15)&1 != 0
	colRel := (rowval>>14)&1 != 0
	rowx := rowval & 0x3fff
	colx := colval

	if reldelta {
		if rowRel && rowx >= 8192 {
			rowx -= 16384
		}
		if colRel && colx >= 128 {
			colx -= 256
		}
	} else {
		if rowRel && browx != nil {
			rowx -= *browx
		}
		if colRel && bcolx != nil {
			colx -= *bcolx
		}
	}
	return rowx, colx, rowRel, colRel
}

// get_cell_addr gets cell address from data
func getCellAddr(data []byte, pos int, bv int, reldelta bool, browx, bcolx *int) (int, int, bool, bool) {
	if bv >= 80 {
		rowval := int(binary.LittleEndian.Uint16(data[pos : pos+2]))
		colval := int(binary.LittleEndian.Uint16(data[pos+2 : pos+4]))
		return adjustCellAddrBiff8(rowval, colval, reldelta, browx, bcolx)
	} else {
		rowval := int(binary.LittleEndian.Uint16(data[pos : pos+2]))
		colval := int(data[pos+2])
		return adjustCellAddrBiffLe7(rowval, colval, reldelta, browx, bcolx)
	}
}

// get_cell_range_addr gets cell range address from data
func getCellRangeAddr(data []byte, pos int, bv int, reldelta bool, browx, bcolx *int) ([4]int, [4]bool) {
	var result [4]int
	var relflags [4]bool

	if bv >= 80 {
		row1val := int(binary.LittleEndian.Uint16(data[pos : pos+2]))
		row2val := int(binary.LittleEndian.Uint16(data[pos+2 : pos+4]))
		col1val := int(binary.LittleEndian.Uint16(data[pos+4 : pos+6]))
		col2val := int(binary.LittleEndian.Uint16(data[pos+6 : pos+8]))

		r1x, c1x, r1rel, c1rel := adjustCellAddrBiff8(row1val, col1val, reldelta, browx, bcolx)
		r2x, c2x, r2rel, c2rel := adjustCellAddrBiff8(row2val, col2val, reldelta, browx, bcolx)

		result = [4]int{r1x, c1x, r2x, c2x}
		relflags = [4]bool{r1rel, c1rel, r2rel, c2rel}
	} else {
		row1val := int(binary.LittleEndian.Uint16(data[pos : pos+2]))
		row2val := int(binary.LittleEndian.Uint16(data[pos+2 : pos+4]))
		col1val := int(data[pos+4])
		col2val := int(data[pos+5])

		r1x, c1x, r1rel, c1rel := adjustCellAddrBiffLe7(row1val, col1val, reldelta, browx, bcolx)
		r2x, c2x, r2rel, c2rel := adjustCellAddrBiffLe7(row2val, col2val, reldelta, browx, bcolx)

		result = [4]int{r1x, c1x, r2x, c2x}
		relflags = [4]bool{r1rel, c1rel, r2rel, c2rel}
	}

	return result, relflags
}

// decompile_formula parses and decompiles an Excel formula.
func decompile_formula(bk *Book, fmla []byte, fmlalen int,
	fmlatype int, browx *int, bcolx *int,
	blah int, level int, r1c1 int) []*Operand {

	if level > STACK_ALARM_LEVEL {
		blah = 1
	}

	reldelta := fmlatype&(FMLA_TYPE_SHARED|FMLA_TYPE_NAME|FMLA_TYPE_COND_FMT|FMLA_TYPE_DATA_VAL) != 0

	if blah != 0 {
		fmt.Fprintf(bk.logfile, "::: decompile_formula len=%d fmlatype=%d browx=%v bcolx=%v reldelta=%t %v level=%d\n",
			fmlalen, fmlatype, browx, bcolx, reldelta, fmla, level)
		hex_char_dump(fmla, 0, fmlalen, bk.logfile)
	}

	if level > STACK_PANIC_LEVEL {
		panic(NewXLRDError("Excessive indirect references in formula"))
	}

	sztab := szdict[bk.BiffVersion]
	pos := 0
	stack := make([]*Operand, 0)

	unk_opnd := NewOperand(oUNK, nil, LEAF_RANK, "?")

	if fmlalen == 0 {
		return []*Operand{unk_opnd}
	}

	// Main parsing loop
	for pos < fmlalen {
		if pos >= len(fmla) {
			break
		}

		op := int(fmla[pos])
		opcode := op & 0x1f
		optype := (op & 0x60) >> 5

		var opx int
		if optype != 0 {
			opx = opcode + 32
		} else {
			opx = opcode
		}

		oname := onames_[opx]
		sz := sztab[opx]

		if blah != 0 {
			fmt.Fprintf(bk.logfile, "Pos:%d Op:0x%02x opname:t%s Sz:%d opcode:%02xh optype:%02xh\n",
				pos, op, oname, sz, opcode, optype)
			fmt.Fprintf(bk.logfile, "Stack = %v\n", stack)
		}

		if sz == -2 {
			panic(NewXLRDError("ERROR *** Unexpected token 0x%02x (%s); biff_version=%d",
				op, oname, bk.BiffVersion))
		}

		if tokenNotAllowed[opx] != 0 && (tokenNotAllowed[opx]&fmlatype) != 0 {
			fmt.Fprintf(bk.logfile, "ERROR *** Unexpected token 0x%02x (%s) found in formula type %s\n",
				op, oname, fmlaTypeDescrMap[fmlatype])
			// Note: Python version raises FormulaError here, but continues in Go version
		}

		if optype == 0 {
			if opcode <= 0x01 { // tExp
				if bk.BiffVersion >= 30 {
					// fmt is '<x2H' for BV >= 30
					if pos+5 >= len(fmla) {
						break
					}
					rowx := int(binary.LittleEndian.Uint16(fmla[pos+1:pos+3]))
					colx := int(binary.LittleEndian.Uint16(fmla[pos+3:pos+5]))
					text := fmt.Sprintf("SHARED FMLA at rowx=%d colx=%d", rowx, colx)
					stack = append(stack, NewOperand(oUNK, nil, LEAF_RANK, text))
				} else {
					// fmt is '<xHB' for BV < 30
					if pos+4 >= len(fmla) {
						break
					}
					rowx := int(binary.LittleEndian.Uint16(fmla[pos+1:pos+3]))
					colx := int(fmla[pos+3])
					text := fmt.Sprintf("SHARED FMLA at rowx=%d colx=%d", rowx, colx)
					stack = append(stack, NewOperand(oUNK, nil, LEAF_RANK, text))
				}
				if (fmlatype & (FMLA_TYPE_CELL | FMLA_TYPE_ARRAY)) == 0 {
					fmt.Fprintf(bk.logfile, "ERROR *** Unexpected token 0x%02x (%s)\n", op, oname)
				}
			} else if 0x03 <= opcode && opcode <= 0x0E {
				// Binary operations: Add, Sub, Mul, Div, Power, Concat, comparisons
				if len(stack) < 2 {
					panic(NewXLRDError("Stack underflow in binary operation"))
				}
				bop := stack[len(stack)-1]
				stack = stack[:len(stack)-1]
				aop := stack[len(stack)-1]
				stack = stack[:len(stack)-1]

				rule, ok := binopRules[opcode]
				if !ok {
					panic(NewXLRDError("Unknown binary operator: %d", opcode))
				}

				result_kind := rule.ResultKind
				rank := rule.Rank
				sym := rule.Symbol

				otext := fmt.Sprintf("(%s%s%s)", aop.Text, sym, bop.Text)
				if aop.Rank < rank {
					otext = fmt.Sprintf("(%s)%s(%s)", aop.Text, sym, bop.Text)
				}
				resop := NewOperand(result_kind, nil, rank, otext)
				stack = append(stack, resop)
			} else if opcode == 0x0F { // tIsect
				if len(stack) < 2 {
					panic(NewXLRDError("Stack underflow in tIsect"))
				}
				bop := stack[len(stack)-1]
				stack = stack[:len(stack)-1]
				aop := stack[len(stack)-1]
				stack = stack[:len(stack)-1]

				sym := " "
				rank := 80
				otext := fmt.Sprintf("%s%s%s", aop.Text, sym, bop.Text)

				res := NewOperand(oREF, nil, rank, otext)
				if bop.Kind == oERR || aop.Kind == oERR {
					res.Kind = oERR
				} else if bop.Kind == oUNK || aop.Kind == oUNK {
					// This can happen with undefined labels
				} else if bop.Kind == oREF && aop.Kind == oREF {
					// Keep as oREF
				} else if bop.Kind == oREL && aop.Kind == oREL {
					res.Kind = oREL
				}
				stack = append(stack, res)
			} else if opcode == 0x10 { // tList
				if len(stack) < 2 {
					panic(NewXLRDError("Stack underflow in tList"))
				}
				bop := stack[len(stack)-1]
				stack = stack[:len(stack)-1]
				aop := stack[len(stack)-1]
				stack = stack[:len(stack)-1]

				sym := ","
				rank := 80
				otext := fmt.Sprintf("%s%s%s", aop.Text, sym, bop.Text)

				res := NewOperand(oREF, nil, rank, otext)
				if bop.Kind == oERR || aop.Kind == oERR {
					res.Kind = oERR
				} else if (bop.Kind == oREF || bop.Kind == oREL) && (aop.Kind == oREF || aop.Kind == oREL) {
					res.Kind = oREF
					if aop.Kind == oREL || bop.Kind == oREL {
						res.Kind = oREL
					}
				}
				stack = append(stack, res)
			} else if opcode == 0x11 { // tRange
				if len(stack) < 2 {
					panic(NewXLRDError("Stack underflow in tRange"))
				}
				bop := stack[len(stack)-1]
				stack = stack[:len(stack)-1]
				aop := stack[len(stack)-1]
				stack = stack[:len(stack)-1]

				sym := ":"
				rank := 80
				otext := fmt.Sprintf("%s%s%s", aop.Text, sym, bop.Text)

				res := NewOperand(oREF, nil, rank, otext)
				if bop.Kind == oERR || aop.Kind == oERR {
					res.Kind = oERR
				}
				stack = append(stack, res)
			} else if opcode >= 0x12 && opcode <= 0x14 { // tUplus, tUminus, tPercent
				if len(stack) < 1 {
					panic(NewXLRDError("Stack underflow in unary operation"))
				}
				aop := stack[len(stack)-1]
				stack = stack[:len(stack)-1]

				rule, ok := unopRules[opcode]
				if !ok {
					panic(NewXLRDError("Unknown unary operator: %d", opcode))
				}

				resultKind := oNUM
				rank := rule.Rank
				sym1 := rule.Sym1
				sym2 := rule.Sym2

				otext := fmt.Sprintf("%s%s%s", sym1, aop.Text, sym2)
				resop := NewOperand(resultKind, nil, rank, otext)
				stack = append(stack, resop)
			} else if opcode == 0x15 { // tParen
				// source cosmetics - do nothing
			} else if opcode == 0x16 { // tMissArg
				stack = append(stack, NewOperand(oMSNG, nil, LEAF_RANK, ""))
			} else if opcode == 0x17 { // tStr
				// String literal
				var strg string
				var newpos int
				if bk.BiffVersion <= 70 {
					// Use string unpacking - placeholder
					strg = "string"
					newpos = pos + 2
				} else {
					// Use unicode unpacking - placeholder
					strg = "unicode_string"
					newpos = pos + 2
				}
				sz = newpos - pos
				text := fmt.Sprintf("\"%s\"", strings.Replace(strg, "\"", "\"\"", -1))
				stack = append(stack, NewOperand(oSTRG, nil, LEAF_RANK, text))
				// sz should be set by string unpacking functions
			} else if opcode == 0x18 { // tExtended
				// New with BIFF 8 - not implemented in OOo docs
				if bk.BiffVersion < 80 {
					panic(NewXLRDError("tExtended token only valid for BIFF 8+"))
				}
				panic(NewXLRDError("tExtended token not implemented"))
			} else if opcode == 0x19 { // tAttr
				subop := int(binary.LittleEndian.Uint16(fmla[pos+1:pos+3]))
				nc := int(binary.LittleEndian.Uint16(fmla[pos+3:pos+5]))
				subname := tAttrNames[subop]
				if subname == "" {
					subname = "??Unknown??"
				}

				if subop == 0x04 { // Choose
					sz = nc*2 + 6
				} else if subop == 0x10 { // Sum (single arg)
					sz = 4
					if blah != 0 {
						fmt.Fprintf(bk.logfile, "tAttrSum %v\n", stack)
					}
					if len(stack) < 1 {
						panic(NewXLRDError("Stack underflow in tAttrSum"))
					}
					aop := stack[len(stack)-1]
					otext := fmt.Sprintf("SUM(%s)", aop.Text)
					stack[len(stack)-1] = NewOperand(oNUM, nil, FUNC_RANK, otext)
				} else {
					sz = 4
				}

				if blah != 0 {
					fmt.Fprintf(bk.logfile, "   subop=%02xh subname=t%s sz=%d nc=%02xh\n",
						subop, subname, sz, nc)
				}
			} else if opcode >= 0x1A && opcode <= 0x1B { // tSheet, tEndSheet
				if bk.BiffVersion >= 50 {
					panic(NewXLRDError("tSheet & tEndSheet tokens not implemented"))
				}
				panic(NewXLRDError("tSheet & tEndsheet tokens not implemented"))
			} else if opcode >= 0x1C && opcode <= 0x1F { // tErr, tBool, tInt, tNum
				inx := opcode - 0x1C
				nb := []int{1, 1, 2, 8}[inx]
				sz = nb + 1
				kind := []int{oERR, oBOOL, oNUM, oNUM}[inx]

				var value interface{}
				var text string

				switch inx {
				case 0: // tErr
					value = int(fmla[pos+1])
					text = fmt.Sprintf("\"#ERR%d\"", value)
				case 1: // tBool
					value = int(fmla[pos+1])
					if value.(int) != 0 {
						text = "TRUE"
					} else {
						text = "FALSE"
					}
				case 2: // tInt
					value = int(binary.LittleEndian.Uint16(fmla[pos+1:pos+3]))
					text = fmt.Sprintf("%d", value)
				case 3: // tNum
					value = math.Float64frombits(binary.LittleEndian.Uint64(fmla[pos+1:pos+9]))
					text = fmt.Sprintf("%g", value)
				}

				stack = append(stack, NewOperand(kind, value, LEAF_RANK, text))
			} else {
				// Handle other opcodes...
				fmt.Fprintf(bk.logfile, "Unhandled opcode: 0x%02x (%s)\n", op, oname)
				pos += 1 // Skip this byte for now
				continue
			}
		} else {
			if optype == 0 {
				if opcode == 0x00 { // tArray
					stack = append(stack, unk_opnd)
				} else 				if opcode == 0x01 { // tFunc
					nb := 1
					if bk.BiffVersion >= 40 {
						nb = 2
					}
					sz = nb + 1
					var funcx int
					if nb == 1 {
						funcx = int(fmla[pos+1])
					} else {
						funcx = int(binary.LittleEndian.Uint16(fmla[pos+1:pos+3]))
					}

					funcAttrs, ok := funcDefs[funcx]
					if !ok {
						fmt.Fprintf(bk.logfile, "*** formula/tFunc unknown FuncID:%d\n", funcx)
						stack = append(stack, unk_opnd)
					} else {
						funcName := funcAttrs.Name
						nargs := funcAttrs.MinArgs

						if blah != 0 {
							fmt.Fprintf(bk.logfile, "    FuncID=%d name=%s nargs=%d\n", funcx, funcName, nargs)
						}

						if len(stack) < nargs {
							panic(NewXLRDError("Stack underflow in tFunc"))
						}

						var otext string
						if nargs > 0 {
							args := make([]string, nargs)
							for i := 0; i < nargs; i++ {
								args[i] = stack[len(stack)-nargs+i].Text
							}
							otext = fmt.Sprintf("%s(%s)", funcName, strings.Join(args, listsep))
							stack = stack[:len(stack)-nargs]
						} else {
							otext = funcName + "()"
						}

						res := NewOperand(oUNK, nil, FUNC_RANK, otext)
						stack = append(stack, res)
					}
				} else if opcode == 0x02 { // tFuncVar
					nb := 1
					if bk.BiffVersion >= 40 {
						nb = 2
					}
					sz = 2 + nb

					nargs := int(fmla[pos+1])
					var funcx int
					if nb == 1 {
						funcx = int(fmla[pos+2])
					} else {
						funcx = int(binary.LittleEndian.Uint16(fmla[pos+2:pos+4]))
					}

					prompt := nargs / 128
					nargs = nargs % 128
					macro := funcx / 32768
					funcx = funcx % 32768

					if blah != 0 {
						fmt.Fprintf(bk.logfile, "   FuncID=%d nargs=%d macro=%d prompt=%d\n", funcx, nargs, macro, prompt)
					}

					var funcAttrs FuncDef
					var ok bool
					if funcx == 255 {
						funcAttrs = FuncDef{Name: "CALL_ADDIN", MinArgs: 1, MaxArgs: 30}
						ok = true
					} else {
						funcAttrs, ok = funcDefs[funcx]
					}

					if !ok {
						fmt.Fprintf(bk.logfile, "*** formula/tFuncVar unknown FuncID:%d\n", funcx)
						stack = append(stack, unk_opnd)
					} else {
						funcName := funcAttrs.Name

						if blah != 0 {
							fmt.Fprintf(bk.logfile, "    name: %s, min~max args: %d~%d\n", funcName, funcAttrs.MinArgs, funcAttrs.MaxArgs)
						}

						if len(stack) < nargs {
							panic(NewXLRDError("Stack underflow in tFuncVar"))
						}

						var otext string
						if nargs > 0 {
							args := make([]string, nargs)
							for i := 0; i < nargs; i++ {
								args[i] = stack[len(stack)-nargs+i].Text
							}
							otext = fmt.Sprintf("%s(%s)", funcName, strings.Join(args, listsep))
							stack = stack[:len(stack)-nargs]
						} else {
							otext = funcName + "()"
						}

						res := NewOperand(oUNK, nil, FUNC_RANK, otext)
						stack = append(stack, res)
					}
				} else {
					fmt.Fprintf(bk.logfile, "Unhandled opcode: 0x%02x (%s)\n", op, oname)
				}
			} else {
				fmt.Fprintf(bk.logfile, "Unhandled optype: %d for opcode 0x%02x (%s)\n", optype, op, oname)
			}
		}

		pos += sz
		if sz <= 0 {
			pos += 1 // Ensure progress
		}
	}

	if len(stack) == 0 {
		return []*Operand{unk_opnd}
	}

	return stack
}

// dump_formula dumps formula information for debugging.
func dump_formula(bk *Book, data []byte, fmlalen int, bv int, reldelta int, blah int, isname int) {
	if blah != 0 {
		fmt.Fprintf(bk.logfile, "dump_formula %d %d %d\n", fmlalen, bv, len(data))
		hex_char_dump(data, 0, fmlalen, bk.logfile)
	}

	if bv < 80 {
		panic(NewXLRDError("dump_formula needs updating for BIFF version < 80"))
	}

	sztab := szdict[bv]
	pos := 0

	for pos < fmlalen && pos < len(data) {
		op := int(data[pos])
		opcode := op & 0x1f
		optype := (op & 0x60) >> 5

		var opx int
		if optype != 0 {
			opx = opcode + 32
		} else {
			opx = opcode
		}

		oname := onames_[opx]
		sz := sztab[opx]

		if blah != 0 {
			fmt.Fprintf(bk.logfile, "Pos:%d Op:0x%02x Name:t%s Sz:%d opcode:%02xh optype:%02xh\n",
				pos, op, oname, sz, opcode, optype)
		}

		if optype == 0 {
			if opcode >= 0x01 && opcode <= 0x02 { // tExp, tTbl
				if pos+4 < len(data) {
					rowx := int(binary.LittleEndian.Uint16(data[pos+1:pos+3]))
					colx := int(binary.LittleEndian.Uint16(data[pos+3:pos+5]))
					if blah != 0 {
						fmt.Fprintf(bk.logfile, "  (%d, %d)\n", rowx, colx)
					}
				}
			} else {
				// Handle other opcodes...
				if blah != 0 {
					fmt.Fprintf(bk.logfile, "Unhandled opcode: 0x%02x (%s)\n", op, oname)
				}
			}
		}

		pos += sz
		if sz <= 0 {
			pos += 1
		}
	}
}

// colname converts column index to column name: 7 => 'H', 27 => 'AB'
func colname(colx int) string {
	alphabet := "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
	if colx <= 25 {
		return string(alphabet[colx])
	} else {
		xdiv26 := colx / 26
		xmod26 := colx % 26
		return string(alphabet[xdiv26-1]) + string(alphabet[xmod26])
	}
}

// cellname converts row/col indices to cell name: (5, 7) => 'H6'
func cellname(rowx, colx int) string {
	return fmt.Sprintf("%s%d", colname(colx), rowx+1)
}

// cellnameabs converts row/col indices to absolute cell name: (5, 7) => '$H$6'
func cellnameabs(rowx, colx int, r1c1 int) string {
	if r1c1 != 0 {
		return fmt.Sprintf("R%dC%d", rowx+1, colx+1)
	}
	return fmt.Sprintf("$%s$%d", colname(colx), rowx+1)
}

// rownamerel converts row index with relative flag to string
func rownamerel(rowx, rowxrel int, browx *int, r1c1 int) string {
	if r1c1 != 0 {
		if browx != nil && rowxrel != 0 {
			return fmt.Sprintf("R[%d]", rowx-*browx)
		} else {
			return fmt.Sprintf("R%d", rowx+1)
		}
	} else {
		if rowxrel != 0 {
			if browx != nil {
				return fmt.Sprintf("%d", rowx-*browx)
			}
			return fmt.Sprintf("%d", rowx+1)
		} else {
			return fmt.Sprintf("$%d", rowx+1)
		}
	}
}

// colnamerel converts column index with relative flag to string
func colnamerel(colx, colxrel int, bcolx *int, r1c1 int) string {
	if r1c1 != 0 {
		if bcolx != nil && colxrel != 0 {
			return fmt.Sprintf("C[%d]", colx-*bcolx)
		} else {
			return fmt.Sprintf("C%d", colx+1)
		}
	} else {
		if colxrel != 0 {
			if bcolx != nil {
				return colname(colx - *bcolx)
			}
			return colname(colx)
		} else {
			return "$" + colname(colx)
		}
	}
}

// rangename2d converts range coordinates to range name: (5, 20, 7, 10) => '$H$6:$J$20'
func rangename2d(rlo, rhi, clo, chi int, r1c1 int) string {
	if r1c1 != 0 {
		return "" // Not implemented for R1C1
	}
	if rhi == rlo+1 && chi == clo+1 {
		return cellnameabs(rlo, clo, r1c1)
	}
	return fmt.Sprintf("%s:%s", cellnameabs(rlo, clo, r1c1), cellnameabs(rhi-1, chi-1, r1c1))
}

// cellnamerel converts row/col indices with relative flags to cell name
func cellnamerel(rowx, colx int, rowxrel, colxrel int, browx, bcolx *int, r1c1 int) string {
	if rowxrel == 0 && colxrel == 0 {
		return cellnameabs(rowx, colx, r1c1)
	}
	if (rowxrel != 0 && browx == nil) || (colxrel != 0 && bcolx == nil) {
		// must flip the whole cell into R1C1 mode
		r1c1 = 1
	}
	c := colnamerel(colx, colxrel, bcolx, r1c1)
	r := rownamerel(rowx, rowxrel, browx, r1c1)
	if r1c1 != 0 {
		return r + c
	}
	return c + r
}

// rangename2drel converts range coordinates with relative flags to range name
func rangename2drel(rlo_rhi_clo_chi []int, rlorel_rhirel_clorel_chirel []int, browx, bcolx *int, r1c1 int) string {
	rlo, rhi, clo, chi := rlo_rhi_clo_chi[0], rlo_rhi_clo_chi[1], rlo_rhi_clo_chi[2], rlo_rhi_clo_chi[3]
	rlorel, rhirel, clorel, chirel := rlorel_rhirel_clorel_chirel[0], rlorel_rhirel_clorel_chirel[1], rlorel_rhirel_clorel_chirel[2], rlorel_rhirel_clorel_chirel[3]

	if (rlorel != 0 || rhirel != 0) && browx == nil {
		r1c1 = 1
	}
	if (clorel != 0 || chirel != 0) && bcolx == nil {
		r1c1 = 1
	}

	return fmt.Sprintf("%s:%s",
		cellnamerel(rlo, clo, rlorel, clorel, browx, bcolx, r1c1),
		cellnamerel(rhi-1, chi-1, rhirel, chirel, browx, bcolx, r1c1))
}

// rangename3d converts 3D range to range name
func rangename3d(book *Book, ref3d *Ref3D) string {
	// This needs access to sheet names - placeholder for now
	return fmt.Sprintf("rangename3d: %v", ref3d)
}

// rangename3drel converts relative 3D range to range name
func rangename3drel(book *Book, ref3d *Ref3D, browx, bcolx *int, r1c1 int) string {
	// This needs access to sheet names - placeholder for now
	return fmt.Sprintf("rangename3drel: %v", ref3d)
}

// quotedsheetname quotes a sheet name if necessary
func quotedsheetname(shnames []string, shx int) string {
	var shname string
	if shx >= 0 {
		shname = shnames[shx]
	} else {
		switch shx {
		case -1:
			shname = "?internal; any sheet?"
		case -2:
			shname = "internal; deleted sheet"
		case -3:
			shname = "internal; macro sheet"
		case -4:
			shname = "<<external>>"
		default:
			shname = fmt.Sprintf("?error %d?", shx)
		}
	}

	if strings.Contains(shname, "'") {
		return "'" + strings.Replace(shname, "'", "''", -1) + "'"
	}
	if strings.Contains(shname, " ") {
		return "'" + shname + "'"
	}
	return shname
}

// sheetrange creates a sheet range description
func sheetrange(book *Book, slo, shi int) string {
	// This needs access to sheet names - placeholder for now
	shdesc := fmt.Sprintf("Sheet%d", slo)
	if slo != shi-1 {
		shdesc += fmt.Sprintf(":Sheet%d", shi-1)
	}
	return shdesc
}

// sheetrangerel creates a relative sheet range description
func sheetrangerel(book *Book, srange []int, srangerel []int) string {
	slo, shi := srange[0], srange[1]
	slorel, shirel := srangerel[0], srangerel[1]

	if slorel == 0 && shirel == 0 {
		return sheetrange(book, slo, shi)
	}

	if slo == 0 && shi-1 == 0 && slorel != 0 && shirel != 0 {
		return ""
	}

	// Placeholder for other cases
	return fmt.Sprintf("sheetrangerel: %v %v", srange, srangerel)
}

// evaluate_name_formula evaluates a named formula.
func evaluate_name_formula(bk *Book, nobj interface{}, namex interface{}, blah int, level int) []*Operand {
	if level > STACK_ALARM_LEVEL {
		blah = 1
	}

	// Extract data from nobj (this needs proper Name object implementation)
	// For now, use placeholder values
	data := []byte{}     // nobj.raw_formula
	fmlalen := 0         // nobj.basic_formula_len
	bv := bk.BiffVersion

	if blah != 0 {
		fmt.Fprintf(bk.logfile, "::: evaluate_name_formula %v %v %d %d %v level=%d\n",
			namex, "nobj.name", fmlalen, bv, data, level)
		hex_char_dump(data, 0, fmlalen, bk.logfile)
	}

	if level > STACK_PANIC_LEVEL {
		panic(NewXLRDError("Excessive indirect references in NAME formula"))
	}

	unk_opnd := NewOperand(oUNK, nil, LEAF_RANK, "?")

	if fmlalen == 0 {
		return []*Operand{unk_opnd}
	}

	// Placeholder implementation - return unknown operand for now
	return []*Operand{unk_opnd}
}

// FormulaError represents an error that occurred while parsing a formula.
type FormulaError struct {
	Message string
}

func (e *FormulaError) Error() string {
	return e.Message
}

func NewFormulaError(format string, args ...interface{}) *FormulaError {
	return &FormulaError{Message: fmt.Sprintf(format, args...)}
}

// get_externsheet_local_range gets the local sheet range for an externsheet reference.
func get_externsheet_local_range(bk *Book, refx int, blah int) (int, int) {
	// Placeholder implementation - need access to bk._externsheet_info
	// This would require Book struct to have externsheet info
	if blah != 0 {
		fmt.Fprintf(bk.logfile, "!!! get_externsheet_local_range: refx=%d - not implemented\n", refx)
	}
	return -101, -101
}

// get_externsheet_local_range_b57 gets the local sheet range for BIFF 5-7.
func get_externsheet_local_range_b57(bk *Book, raw_extshtx, ref_first_sheetx, ref_last_sheetx int, blah int) (int, int) {
	// Placeholder implementation
	if blah != 0 {
		fmt.Fprintf(bk.logfile, "/// get_externsheet_local_range_b57(%d, %d, %d) - not implemented\n",
			raw_extshtx, ref_first_sheetx, ref_last_sheetx)
	}
	return -103, -103
}

// hex_char_dump dumps data in hex format (placeholder implementation)
func hex_char_dump(data []byte, offset int, length int, outfile io.Writer) {
	fmt.Fprintf(outfile, "Hex dump: %x\n", data[offset:offset+length])
}