package xlrd

import (
	"fmt"
	"math"
	"strings"
)

// Formula types
const (
	FMLA_TYPE_CELL     = 1
	FMLA_TYPE_SHARED   = 2
	FMLA_TYPE_ARRAY    = 4
	FMLA_TYPE_COND_FMT = 8
	FMLA_TYPE_DATA_VAL = 16
	FMLA_TYPE_NAME     = 32
	ALL_FMLA_TYPES     = 63
)

var FMLA_TYPEDESCR_MAP = map[int]string{
	1:  "CELL",
	2:  "SHARED",
	4:  "ARRAY",
	8:  "COND-FMT",
	16: "DATA-VAL",
	32: "NAME",
}

// tokenNotAllowed returns the token restriction for the given token type
func tokenNotAllowed(token int) int {
	tokenMap := map[int]int{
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
		// plus weird stuff like tMem*
	}
	if val, exists := tokenMap[token]; exists {
		return val
	}
	return 0 // Default value when token not found
}

var okind_dict = map[int]string{
	oREL:  "oREL",
	oREF:  "oREF",
	oUNK:  "oUNK",
	oSTRG: "oSTRG",
	oNUM:  "oNUM",
	oBOOL: "oBOOL",
	oERR:  "oERR",
	oMSNG: "oMSNG",
}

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

var func_defs = map[int]FuncDef{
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

var tAttrNames = map[int]string{
	0x00: "Skip??",     // seen in SAMPLES.XLS which shipped with Excel 5.0
	0x01: "Volatile",
	0x02: "If",
	0x04: "Choose",
	0x08: "Skip",
	0x10: "Sum",
	0x20: "Assign",
	0x40: "Space",
	0x41: "SpaceVolatile",
}

var _arith_argdict = map[int]func(interface{}) interface{}{
	oNUM:  nop,
	oSTRG: func(x interface{}) interface{} { return float64(x.(float64)) },
}

var _cmp_argdict = map[int]func(interface{}) interface{}{
	oNUM:  nop,
	oSTRG: nop,
}

var _strg_argdict = map[int]func(interface{}) interface{}{
	oNUM:  num2strg,
	oSTRG: nop,
}

var binop_rules = map[int]BinopRule{
	tAdd:    {_arith_argdict, oNUM, func(a, b interface{}) interface{} { return a.(float64) + b.(float64) }, 30, "+"},
	tSub:    {_arith_argdict, oNUM, func(a, b interface{}) interface{} { return a.(float64) - b.(float64) }, 30, "-"},
	tMul:    {_arith_argdict, oNUM, func(a, b interface{}) interface{} { return a.(float64) * b.(float64) }, 40, "*"},
	tDiv:    {_arith_argdict, oNUM, func(a, b interface{}) interface{} { return a.(float64) / b.(float64) }, 40, "/"},
	tPower:  {_arith_argdict, oNUM, _opr_pow, 50, "^"},
	tConcat: {_strg_argdict, oSTRG, func(a, b interface{}) interface{} { return a.(string) + b.(string) }, 20, "&"},
	tLT:     {_cmp_argdict, oBOOL, _opr_lt, 10, "<"},
	tLE:     {_cmp_argdict, oBOOL, _opr_le, 10, "<="},
	tEQ:     {_cmp_argdict, oBOOL, _opr_eq, 10, "="},
	tGE:     {_cmp_argdict, oBOOL, _opr_ge, 10, ">="},
	tGT:     {_cmp_argdict, oBOOL, _opr_gt, 10, ">"},
	tNE:     {_cmp_argdict, oBOOL, _opr_ne, 10, "<>"},
}

var unop_rules = map[int]UnopRule{
	0x13: {func(x interface{}) interface{} { return -x.(float64) }, 70, "-", ""},    // unary minus
	0x12: {func(x interface{}) interface{} { return x }, 70, "+", ""},               // unary plus
	0x14: {func(x interface{}) interface{} { return x.(float64) / 100.0 }, 60, "", "%"}, // percent
}

var __all__ = []string{
	"oBOOL", "oERR", "oNUM", "oREF", "oREL", "oSTRG", "oUNK",
	"decompile_formula",
	"dump_formula",
	"evaluate_name_formula",
	"okind_dict",
	"rangename3d", "rangename3drel", "cellname", "cellnameabs", "colname",
	"FMLA_TYPE_CELL",
	"FMLA_TYPE_SHARED",
	"FMLA_TYPE_ARRAY",
	"FMLA_TYPE_COND_FMT",
	"FMLA_TYPE_DATA_VAL",
	"FMLA_TYPE_NAME",
	"Operand", "Ref3D",
}

var sztab0 = []int{-2, 4, 4, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, -1, -2, -1, 8, 4, 2, 2, 3, 9, 8, 2, 3, 8, 4, 7, 5, 5, 5, 2, 4, 7, 4, 7, 2, 2, -2, -2, -2, -2, -2, -2, -2, -2, 3, -2, -2, -2, -2, -2, -2, -2}

var sztab1 = []int{-2, 5, 5, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, -1, -2, -1, 11, 5, 2, 2, 3, 9, 9, 2, 3, 11, 4, 7, 7, 7, 7, 3, 4, 7, 4, 7, 3, 3, -2, -2, -2, -2, -2, -2, -2, -2, 3, -2, -2, -2, -2, -2, -2, -2}

var sztab2 = []int{-2, 5, 5, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, -1, -2, -1, 11, 5, 2, 2, 3, 9, 9, 3, 4, 11, 4, 7, 7, 7, 7, 3, 4, 7, 4, 7, 3, 3, -2, -2, -2, -2, -2, -2, -2, -2, -2, -2, -2, -2, -2, -2, -2, -2}

var sztab3 = []int{-2, 5, 5, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, -1, -2, -1, -2, -2, 2, 2, 3, 9, 9, 3, 4, 15, 4, 7, 7, 7, 7, 3, 4, 7, 4, 7, 3, 3, -2, -2, -2, -2, -2, -2, -2, -2, -2, 25, 18, 21, 18, 21, -2, -2}

var sztab4 = []int{-2, 5, 5, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, -1, -1, -1, -2, -2, 2, 2, 3, 9, 9, 3, 4, 5, 5, 9, 7, 7, 7, 3, 5, 9, 5, 9, 3, 3, -2, -2, -2, -2, -2, -2, -2, -2, -2, 7, 7, 11, 7, 11, -2, -2}

var onames = []string{"Unk00", "Exp", "Tbl", "Add", "Sub", "Mul", "Div", "Power", "Concat", "LT", "LE", "EQ", "GE", "GT", "NE", "Isect", "List", "Range", "Uplus", "Uminus", "Percent", "Paren", "MissArg", "Str", "Extended", "Attr", "Sheet", "EndSheet", "Err", "Bool", "Int", "Num", "Array", "Func", "FuncVar", "Name", "Ref", "Area", "MemArea", "MemErr", "MemNoMem", "MemFunc", "RefErr", "AreaErr", "RefN", "AreaN", "MemAreaN", "MemNoMemN", "", "", "", "", "", "", "", "", "FuncCE", "NameX", "Ref3d", "Area3d", "RefErr3d", "AreaErr3d", "", ""}

// Operand kinds
// Token types for operations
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

// Operand kinds
const (
	oBOOL = 3
	oERR  = 4
	oMSNG = 5 // tMissArg
	oNUM  = 2
	oREF  = -1
	oREL  = -2
	oSTRG = 1
	oUNK  = 0
)

const (
	listsep            = "," // probably should depend on locale
	LEAF_RANK         = 90
	FUNC_RANK         = 90
	STACK_ALARM_LEVEL = 5
	STACK_PANIC_LEVEL = 10
)

// FormulaError represents a formula parsing error
type FormulaError struct {
	Message string
}

func (e *FormulaError) Error() string {
	return e.Message
}

// FuncDef represents a function definition
type FuncDef struct {
	Name       string
	MinArgs    int
	MaxArgs    int
	Flags      int
	KnownArgs  int
	ReturnType string
	KArgs      string
}

// BinopRule represents a binary operation rule
type BinopRule struct {
	ArgDict    map[int]func(interface{}) interface{}
	ResultType int
	Operator   func(interface{}, interface{}) interface{}
	Precedence int
	Symbol     string
}

// UnopRule represents a unary operation rule
type UnopRule struct {
	Operator   func(interface{}) interface{}
	Precedence int
	Symbol1    string
	Symbol2    string
}

// Operand represents an operand in a formula
type Operand struct {
	Kind  int         // oUNK means that the kind of operand is not known unambiguously
	Value interface{} // None means that the actual value is a variable
	Rank  int         // operator precedence
	Text  string      // reconstituted text of the original formula
}

// Ref3D represents a 3D reference
type Ref3D struct {
	Coords   [6]int // (shtxlo, shtxhi, rowxlo, rowxhi, colxlo, colxhi)
	Relflags [6]int // flags indicating if corresponding component is relative
	// Individual fields for convenience
	Shtxlo, Shtxhi int
	Rowxlo, Rowxhi int
	Colxlo, Colxhi int
}

// Function definitions (empty implementations)
func do_box_funcs(box_funcs, boxa, boxb interface{}) interface{} {
	// TODO: implement properly
	// Python: return tuple(func(numa, numb) for func, numa, numb in zip(box_funcs, boxa.coords, boxb.coords))
	return nil
}

func adjust_cell_addr_biff8(rowval, colval int, reldelta interface{}, browx, bcolx *int) (int, int, int, int) {
	row_rel := (colval >> 15) & 1
	col_rel := (colval >> 14) & 1
	rowx := rowval
	colx := colval & 0xff
	if reldelta != nil {
		if row_rel == 1 && rowx >= 32768 {
			rowx -= 65536
		}
		if col_rel == 1 && colx >= 128 {
			colx -= 256
		}
	} else {
		if row_rel == 1 && browx != nil {
			rowx -= *browx
		}
		if col_rel == 1 && bcolx != nil {
			colx -= *bcolx
		}
	}
	return rowx, colx, row_rel, col_rel
}

func adjust_cell_addr_biff_le7(rowval, colval int, reldelta interface{}, browx, bcolx *int) (int, int, int, int) {
	row_rel := (rowval >> 15) & 1
	col_rel := (rowval >> 14) & 1
	rowx := rowval & 0x3fff
	colx := colval
	if reldelta != nil {
		if row_rel == 1 && rowx >= 8192 {
			rowx -= 16384
		}
		if col_rel == 1 && colx >= 128 {
			colx -= 256
		}
	} else {
		if row_rel == 1 && browx != nil {
			rowx -= *browx
		}
		if col_rel == 1 && bcolx != nil {
			colx -= *bcolx
		}
	}
	return rowx, colx, row_rel, col_rel
}

func get_cell_addr(data []byte, pos int, bv int, reldelta interface{}, browx, bcolx *int) (int, int, int) {
	// TODO: implement
	return 0, 0, 0
}

func get_cell_range_addr(data []byte, pos int, bv int, reldelta interface{}, browx, bcolx *int) (interface{}, int) {
	// TODO: implement
	return nil, 0
}

func get_externsheet_local_range(bk interface{}, refx int, blah int) interface{} {
	// TODO: implement
	return nil
}

func get_externsheet_local_range_b57(bk interface{}, refx int, blah int) interface{} {
	// TODO: implement
	return nil
}

func nop(x interface{}) interface{} {
	return x
}

func _opr_pow(x, y interface{}) interface{} {
	// Need to import math
	return math.Pow(x.(float64), y.(float64))
}

func _opr_lt(x, y interface{}) interface{} {
	return x.(float64) < y.(float64)
}

func _opr_le(x, y interface{}) interface{} {
	return x.(float64) <= y.(float64)
}

func _opr_eq(x, y interface{}) interface{} {
	return x.(float64) == y.(float64)
}

func _opr_ge(x, y interface{}) interface{} {
	return x.(float64) >= y.(float64)
}

func _opr_gt(x, y interface{}) interface{} {
	return x.(float64) > y.(float64)
}

func _opr_ne(x, y interface{}) interface{} {
	return x.(float64) != y.(float64)
}

func num2strg(num interface{}) interface{} {
	// Attempt to emulate Excel's default conversion from number to string.
	s := fmt.Sprintf("%v", num)
	if strings.HasSuffix(s, ".0") {
		s = s[:len(s)-2]
	}
	return s
}

func evaluate_name_formula(bk interface{}, nobj interface{}, namex int, blah int, level int) interface{} {
	if level > STACK_ALARM_LEVEL {
		blah = 1
	}
	// data := nobj.raw_formula  // TODO: get from nobj
	// fmlalen := nobj.basic_formula_len  // TODO: get from nobj
	data := []byte{} // dummy
	fmlalen := 0    // dummy
	// bv := bk.biff_version  // TODO: get from bk
	bv := 80 // dummy
	reldelta := 1 // All defined name formulas use "Method B"

	if blah != 0 {
		// print debug info
	}
	if level > STACK_PANIC_LEVEL {
		return nil // raise XLRDError
	}
	sztab := szdict[bv]
	pos := 0
	stack := []Operand{}
	unk_opnd := Operand{Kind: oUNK, Value: nil, Rank: 0, Text: "?"}

	// Helper functions
	do_binop := func(opcd int, stk *[]Operand) {
		if len(*stk) < 2 {
			return
		}
		bop := (*stk)[len(*stk)-1]
		*stk = (*stk)[:len(*stk)-1]
		aop := (*stk)[len(*stk)-1]
		*stk = (*stk)[:len(*stk)-1]

		rule := binop_rules[opcd]
		otext := ""
		if aop.Rank < rule.Precedence {
			otext += "(" + aop.Text + ")"
		} else {
			otext += aop.Text
		}
		otext += rule.Symbol
		if bop.Rank < rule.Precedence {
			otext += "(" + bop.Text + ")"
		} else {
			otext += bop.Text
		}

		resop := Operand{Kind: rule.ResultType, Value: nil, Rank: rule.Precedence, Text: otext}

		// Try to evaluate
		if rule.ArgDict != nil {
			bconv := rule.ArgDict[bop.Kind]
			aconv := rule.ArgDict[aop.Kind]
			if bconv != nil && aconv != nil && bop.Value != nil && aop.Value != nil {
				bval := bconv(bop.Value)
				aval := aconv(aop.Value)
				if rule.Operator != nil {
					result := rule.Operator(aval, bval)
					resop.Value = result
				}
			}
		}
		*stk = append(*stk, resop)
	}

	// Main processing loop (similar to decompile_formula)
	for pos >= 0 && pos < fmlalen {
		op := int(data[pos])
		opcode := op & 0x1f
		optype := (op & 0x60) >> 5
		var opx int
		if optype != 0 {
			opx = opcode + 32
		} else {
			opx = opcode
		}
		sz := sztab[opx]

		if sz == -2 {
			return nil // raise FormulaError
		}

		if optype == 0 {
			if opcode >= 0x03 && opcode <= 0x0E {
				// Binary operations
				do_binop(opcode, &stack)
			} else {
				// Other operations - simplified
				stack = append(stack, unk_opnd)
			}
		} else {
			// Other operations
			stack = append(stack, unk_opnd)
		}

		if sz > 0 {
			pos += sz
		} else {
			return nil // raise FormulaError
		}
	}

	// Return result
	if len(stack) > 0 {
		return stack[0].Value
	}
	return nil
}

func decompile_formula(bk interface{}, fmla []byte, fmlalen int, fmlatype *int, browx *int, bcolx *int, blah int, level int, r1c1 int) string {
	if level > STACK_ALARM_LEVEL {
		blah = 1
	}
	data := fmla
	bv := 80 // dummy
	if blah != 0 {
		// print debug info
	}
	if level > STACK_PANIC_LEVEL {
		return "" // raise XLRDError("Excessive indirect references in formula")
	}
	sztab := szdict[bv]
	pos := 0
	stack := []Operand{}
	unk_opnd := Operand{Kind: oUNK, Value: nil, Rank: 0, Text: "?"}

	// Helper functions
	do_binop := func(opcd int, stk *[]Operand) {
		if len(*stk) < 2 {
			return
		}
		bop := (*stk)[len(*stk)-1]
		*stk = (*stk)[:len(*stk)-1]
		aop := (*stk)[len(*stk)-1]
		*stk = (*stk)[:len(*stk)-1]

		rule := binop_rules[opcd]
		otext := ""
		if aop.Rank < rule.Precedence {
			otext += "(" + aop.Text + ")"
		} else {
			otext += aop.Text
		}
		otext += rule.Symbol
		if bop.Rank < rule.Precedence {
			otext += "(" + bop.Text + ")"
		} else {
			otext += bop.Text
		}

		resop := Operand{Kind: rule.ResultType, Value: nil, Rank: rule.Precedence, Text: otext}
		*stk = append(*stk, resop)
	}

	do_unaryop := func(opcode int, result_kind int, stk *[]Operand) {
		if len(*stk) < 1 {
			return
		}
		aop := (*stk)[len(*stk)-1]
		*stk = (*stk)[:len(*stk)-1]

		rule := unop_rules[opcode]
		otext := rule.Symbol1
		if aop.Rank < rule.Precedence {
			otext += "(" + aop.Text + ")" + rule.Symbol2
		} else {
			otext += aop.Text + rule.Symbol2
		}

		*stk = append(*stk, Operand{Kind: result_kind, Value: nil, Rank: rule.Precedence, Text: otext})
	}

	unexpected_opcode := func(op_arg int, oname_arg string) {
		if blah != 0 {
			// print error message
		}
	}

	if fmlalen == 0 {
		stack = []Operand{unk_opnd}
	}

	// Main processing loop
	for pos >= 0 && pos < fmlalen {
		op := int(data[pos])
		opcode := op & 0x1f
		optype := (op & 0x60) >> 5
		var opx int
		if optype != 0 {
			opx = opcode + 32
		} else {
			opx = opcode
		}
		oname := onames[opx]
		sz := sztab[opx]

		if blah != 0 {
			// print debug info
		}

		if sz == -2 {
			return "" // raise FormulaError
		}

		if fmlatype != nil && tokenNotAllowed(opx)&*fmlatype != 0 {
			unexpected_opcode(op, oname)
		}

		if optype == 0 {
			if opcode <= 0x01 { // tExp
				if pos == 0 && fmlalen == sz && len(stack) == 0 {
					// rowx, colx := unpack based on bv
					rowx := 0 // TODO: unpack
					colx := 0
					text := fmt.Sprintf("SHARED FMLA at rowx=%d colx=%d", rowx, colx)
					stack = append(stack, Operand{Kind: oUNK, Value: nil, Rank: LEAF_RANK, Text: text})
					if fmlatype == nil || (*fmlatype&(FMLA_TYPE_CELL|FMLA_TYPE_ARRAY)) == 0 {
						unexpected_opcode(op, oname)
					}
				}
			} else if opcode >= 0x03 && opcode <= 0x0E {
				// Add, Sub, Mul, Div, Power, Concat, LT, LE, EQ, GE, GT, NE
				do_binop(opcode, &stack)
			} else if opcode == 0x0F { // tIsect
				if blah != 0 {
					// print debug
				}
				if len(stack) >= 2 {
					bop := stack[len(stack)-1]
					stack = stack[:len(stack)-1]
					aop := stack[len(stack)-1]
					stack = stack[:len(stack)-1]

					sym := " "
					rank := 80
					otext := ""
					if aop.Rank < rank {
						otext += "(" + aop.Text + ")"
					} else {
						otext += aop.Text
					}
					otext += sym
					if bop.Rank < rank {
						otext += "(" + bop.Text + ")"
					} else {
						otext += bop.Text
					}

					res := Operand{Kind: oREF, Value: nil, Rank: rank, Text: otext}
					if bop.Kind == oERR || aop.Kind == oERR {
						res.Kind = oERR
					} else if bop.Kind == oUNK || aop.Kind == oUNK {
						// pass
					} else if bop.Kind == oREF && aop.Kind == oREF {
						// pass
					} else if bop.Kind == oREL && aop.Kind == oREL {
						res.Kind = oREL
					}
					stack = append(stack, res)
				}
			} else if opcode == 0x10 { // tList
				if blah != 0 {
					// print debug
				}
				if len(stack) >= 2 {
					bop := stack[len(stack)-1]
					stack = stack[:len(stack)-1]
					aop := stack[len(stack)-1]
					stack = stack[:len(stack)-1]

					sym := ","
					rank := 80
					otext := ""
					if aop.Rank < rank {
						otext += "(" + aop.Text + ")"
					} else {
						otext += aop.Text
					}
					otext += sym
					if bop.Rank < rank {
						otext += "(" + bop.Text + ")"
					} else {
						otext += bop.Text
					}

					res := Operand{Kind: oREF, Value: nil, Rank: rank, Text: otext}
					if bop.Kind == oERR || aop.Kind == oERR {
						res.Kind = oERR
					} else if (bop.Kind == oREF || bop.Kind == oREL) && (aop.Kind == oREF || aop.Kind == oREL) {
						res.Kind = oREF
						if aop.Kind == oREL || bop.Kind == oREL {
							res.Kind = oREL
						}
					}
					stack = append(stack, res)
				}
			} else if opcode == 0x11 { // tRange
				if blah != 0 {
					// print debug
				}
				if len(stack) >= 2 {
					bop := stack[len(stack)-1]
					stack = stack[:len(stack)-1]
					aop := stack[len(stack)-1]
					stack = stack[:len(stack)-1]

					sym := ":"
					rank := 80
					otext := ""
					if aop.Rank < rank {
						otext += "(" + aop.Text + ")"
					} else {
						otext += aop.Text
					}
					otext += sym
					if bop.Rank < rank {
						otext += "(" + bop.Text + ")"
					} else {
						otext += bop.Text
					}

					res := Operand{Kind: oREF, Value: nil, Rank: rank, Text: otext}
					if bop.Kind == oERR || aop.Kind == oERR {
						res.Kind = oERR
					}
					stack = append(stack, res)
				}
			} else if opcode >= 0x12 && opcode <= 0x14 { // tUplus, tUminus, tPercent
				do_unaryop(opcode, oNUM, &stack)
			} else if opcode == 0x15 { // tParen
				// pass
			} else if opcode == 0x16 { // tMissArg
				stack = append(stack, Operand{Kind: oMSNG, Value: nil, Rank: LEAF_RANK, Text: ""})
			} else if opcode == 0x17 { // tStr
				// TODO: string unpacking
				strg := "dummy" // TODO
				text := "\"" + strings.Replace(strg, "\"", "\"\"", -1) + "\""
				stack = append(stack, Operand{Kind: oSTRG, Value: nil, Rank: LEAF_RANK, Text: text})
			} else if opcode >= 0x1C && opcode <= 0x1F { // tErr, tBool, tInt, tNum
				inx := opcode - 0x1C
				var kind int
				var value interface{}
				var text string

				switch inx {
				case 0: // tErr
					kind = oERR
					value = 0 // TODO: unpack
					text = "\"#ERROR!\"" // TODO
				case 1: // tBool
					kind = oBOOL
					value = false // TODO: unpack
					if value.(bool) {
						text = "TRUE"
					} else {
						text = "FALSE"
					}
				case 2: // tInt
					kind = oNUM
					value = 0.0 // TODO: unpack and convert to float
					text = fmt.Sprintf("%g", value)
				case 3: // tNum
					kind = oNUM
					value = 0.0 // TODO: unpack
					text = fmt.Sprintf("%g", value)
				}
				stack = append(stack, Operand{Kind: kind, Value: value, Rank: LEAF_RANK, Text: text})
			} else {
				return "" // raise FormulaError
			}
		} else { // optype != 0
			if opcode == 0x00 { // tArray
				stack = append(stack, unk_opnd)
			} else if opcode == 0x01 { // tFunc
				// TODO: function parsing
				stack = append(stack, unk_opnd)
			} else if opcode == 0x02 { // tFuncVar
				// TODO: variable function parsing
				stack = append(stack, unk_opnd)
			} else if opcode == 0x03 { // tName
				// TODO: name parsing
				stack = append(stack, unk_opnd)
			} else if opcode == 0x04 { // tRef
				// TODO: reference parsing
				stack = append(stack, unk_opnd)
			} else if opcode == 0x05 { // tArea
				// TODO: area parsing
				stack = append(stack, unk_opnd)
			} else if opcode == 0x06 { // tMem
				// TODO: memory parsing
				stack = append(stack, unk_opnd)
			}
		}

		if sz > 0 {
			pos += sz
		} else {
			return "" // raise FormulaError
		}
	}

	// Return result
	if len(stack) > 0 {
		return stack[0].Text
	}
	return ""
}

func dump_formula(bk interface{}, data []byte, fmlalen int, bv int, reldelta interface{}, blah int, isname int) interface{} {
	if blah != 0 {
		// print debug info
	}
	// assert bv >= 80
	sztab := szdict[bv]
	pos := 0
	stack := []interface{}{}

	// Main processing loop
	for pos >= 0 && pos < fmlalen {
		op := int(data[pos])
		opcode := op & 0x1f
		optype := (op & 0x60) >> 5
		var opx int
		if optype != 0 {
			opx = opcode + 32
		} else {
			opx = opcode
		}
		sz := sztab[opx]
		if blah != 0 {
			// print debug info
		}

		if optype == 0 {
			if opcode >= 0x01 && opcode <= 0x02 { // tExp, tTbl
				// TODO: unpack rowx, colx
				if blah != 0 {
					// print coordinates
				}
			} else if opcode == 0x10 { // tList
				if blah != 0 {
					// print debug
				}
				if len(stack) >= 2 {
					stack = stack[:len(stack)-1] // pop bop
					stack = stack[:len(stack)-1] // pop aop
					// spush(aop + bop) - simplified
					stack = append(stack, []interface{}{}) // dummy
				}
			} else if opcode == 0x11 { // tRange
				if blah != 0 {
					// print debug
				}
				if len(stack) >= 2 {
					stack = stack[:len(stack)-1] // pop bop
					stack = stack[:len(stack)-1] // pop aop
					// result = do_box_funcs(tRangeFuncs, aop[0], bop[0])
					stack = append(stack, []interface{}{}) // dummy
				}
			} else if opcode == 0x0F { // tIsect
				if blah != 0 {
					// print debug
				}
				if len(stack) >= 2 {
					stack = stack[:len(stack)-1] // pop bop
					stack = stack[:len(stack)-1] // pop aop
					stack = append(stack, []interface{}{}) // dummy
				}
			} else {
				// Other operations
				stack = append(stack, []interface{}{}) // dummy
			}
		} else {
			// Other operations
			stack = append(stack, []interface{}{}) // dummy
		}

		if sz > 0 {
			pos += sz
		} else {
			return nil // raise FormulaError
		}
	}

	return stack
}

func rownamerel(rowx int, rowxrel int, browx *int, r1c1 int) string {
	// TODO: implement
	return ""
}

func colnamerel(colx int, colxrel int, bcolx *int, r1c1 int) string {
	// TODO: implement
	return ""
}

func cellname(rowx int, colx int) string {
	// Utility function: (5, 7) => 'H6'
	return fmt.Sprintf("%s%d", colname(colx), rowx+1)
}

func cellnameabs(rowx int, colx int, r1c1 int) string {
	// Utility function: (5, 7) => '$H$6'
	if r1c1 != 0 {
		return fmt.Sprintf("R%dC%d", rowx+1, colx+1)
	}
	return fmt.Sprintf("$%s$%d", colname(colx), rowx+1)
}

func cellnamerel(rowx int, colx int, rowxrel int, colxrel int, browx *int, bcolx *int, r1c1 int) string {
	// TODO: implement
	return ""
}

func colname(colx int) string {
	// Utility function: 7 => 'H', 27 => 'AB'
	alphabet := "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
	if colx <= 25 {
		return string(alphabet[colx])
	} else {
		xdiv26 := colx / 26
		xmod26 := colx % 26
		return string(alphabet[xdiv26-1]) + string(alphabet[xmod26])
	}
}

func rangename2d(rlo int, rhi int, clo int, chi int, r1c1 int) string {
	// TODO: implement
	return ""
}

func rangename2drel(rlo_rhi_clo_chi interface{}, rlorel_rhirel_clorel_chirel interface{}, browx *int, bcolx *int, r1c1 int) string {
	// TODO: implement
	return ""
}

func rangename3d(book interface{}, ref3d Ref3D) string {
	// TODO: implement
	return ""
}

func rangename3drel(book interface{}, ref3d Ref3D, browx *int, bcolx *int, r1c1 int) string {
	// TODO: implement
	return ""
}

func quotedsheetname(shnames interface{}, shx int) string {
	// TODO: implement
	return ""
}

func sheetrange(book interface{}, slo int, shi int) string {
	// TODO: implement
	return ""
}

func sheetrangerel(book interface{}, srange interface{}, srangerel interface{}) string {
	// TODO: implement
	return ""
}