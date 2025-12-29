package xlrd

import (
	"encoding/binary"
	"fmt"
	"io"
	"strings"
	"unicode/utf16"
)

const (
	EOCSID   = -2 // End of chain
	FREESID  = -1 // Free sector
	SATSID   = -3 // Sector allocation table
	MSATSID  = -4 // Master sector allocation table
	EVILSID  = -5 // Invalid sector
)

// CompDocError represents an error in compound document handling.
type CompDocError struct {
	Message string
}

func (e *CompDocError) Error() string {
	return e.Message
}

// DirNode represents a directory entry in an OLE2 compound document.
type DirNode struct {
	DID      int
	Name     string
	EType    int // 1=storage, 2=stream, 5=root
	FirstSID int
	TotSize  int
	Children []int
	Parent   int
	leftDID  int
	rightDID int
	rootDID  int
}

// CompDoc handles OLE2 compound document files.
type CompDoc struct {
	// Mem is the raw contents of the file.
	Mem []byte

	// Logfile is the file to which messages are written.
	Logfile io.Writer

	// DEBUG is the debug level.
	DEBUG int

	// IgnoreWorkbookCorruption indicates whether to ignore workbook corruption errors.
	IgnoreWorkbookCorruption bool

	// Internal fields
	secSize        int
	shortSecSize   int
	SAT            []int
	SSAT           []int
	SSCS           []byte
	dirList        []*DirNode
	memDataSecs    int
	memDataLen     int
	minSizeStdStream int
	seen           []int
}

// LocateNamedStream locates a named stream in the compound document.
// Returns (mem, base, streamLen, error)
func (cd *CompDoc) LocateNamedStream(qname string) ([]byte, int, int, error) {
	// Search for the stream in the directory
	path := strings.Split(qname, "/")
	d := cd.dirSearch(path, 0)
	if d == nil {
		return nil, 0, 0, nil
	}
	
	if d.TotSize > cd.memDataLen {
		return nil, 0, 0, &CompDocError{
			Message: fmt.Sprintf("%q stream length (%d bytes) > file data size (%d bytes)",
				qname, d.TotSize, cd.memDataLen),
		}
	}
	
	if d.TotSize >= cd.minSizeStdStream {
		// Standard stream
		result, base, streamLen, err := cd.locateStream(
			cd.Mem, 512, cd.SAT, cd.secSize, d.FirstSID,
			d.TotSize, qname, d.DID+6)
		if err != nil {
			return nil, 0, 0, err
		}
		return result, base, streamLen, nil
	} else {
		// Short stream (from SSCS)
		result, err := cd.getStream(
			cd.SSCS, 0, cd.SSAT, cd.shortSecSize, d.FirstSID,
			d.TotSize, qname+" (from SSCS)", -1)
		if err != nil {
			return nil, 0, 0, err
		}
		return result, 0, d.TotSize, nil
	}
}

// dirSearch searches for a directory entry by path.
func (cd *CompDoc) dirSearch(path []string, storageDID int) *DirNode {
	if len(path) == 0 {
		return nil
	}

	head := strings.ToLower(path[0])
	tail := path[1:]
	dl := cd.dirList

	for _, child := range dl[storageDID].Children {
		if strings.ToLower(dl[child].Name) == head {
			et := dl[child].EType
			if et == 2 {
				// Stream found
				if len(tail) == 0 {
					return dl[child]
				}
				return nil
			}
			if et == 1 {
				// Storage - recurse
				if len(tail) == 0 {
					return nil
				}
				return cd.dirSearch(tail, child)
			}
		}
	}
	return nil
}

// locateStream locates a stream and returns (mem, base, streamLen).
func (cd *CompDoc) locateStream(mem []byte, base int, sat []int, secSize int, startSID int, expectedStreamSize int, qname string, seenID int) ([]byte, int, int, error) {
	s := startSID
	if s < 0 {
		return nil, 0, 0, &CompDocError{
			Message: fmt.Sprintf("_locate_stream: start_sid (%d) is -ve", startSID),
		}
	}
	p := -99 // dummy previous SID
	startPos := -9999
	endPos := -8888
	var slices [][]byte
	totFound := 0
	foundLimit := (expectedStreamSize + secSize - 1) / secSize

	for s >= 0 {
		if s >= len(sat) {
			break
		}

		if cd.seen[s] >= 0 {
			if !cd.IgnoreWorkbookCorruption {
				return nil, 0, 0, &CompDocError{
					Message: fmt.Sprintf("%s corruption: seen[%d] == %d", qname, s, cd.seen[s]),
				}
			}
		}
		cd.seen[s] = seenID
		totFound++
		if totFound > foundLimit {
			// Size exceeds expected - corrupt?
			return nil, 0, 0, &CompDocError{
				Message: fmt.Sprintf("%s: size exceeds expected %d bytes; corrupt?", qname, foundLimit*secSize),
			}
		}

		if s == p+1 {
			// contiguous sectors
			endPos += secSize
		} else {
			// start new slice
			if p >= 0 {
				// not first time
				slices = append(slices, mem[startPos:endPos+1])
			}
			startPos = base + s*secSize
			endPos = startPos + secSize - 1
		}
		p = s
		s = sat[s]
		if s == EOCSID {
			break
		}
	}

	if startPos >= 0 {
		slices = append(slices, mem[startPos:endPos+1])
	}

	// Concatenate slices
	totalLen := 0
	for _, slice := range slices {
		totalLen += len(slice)
	}
	result := make([]byte, 0, totalLen)
	for _, slice := range slices {
		result = append(result, slice...)
	}

	// Truncate to expected size
	if len(result) > expectedStreamSize {
		result = result[:expectedStreamSize]
	}

	return result, 0, len(result), nil
}

// getStream gets a stream from the sector allocation table.
func (cd *CompDoc) getStream(mem []byte, base int, sat []int, secSize int, startSID int, size int, name string, seenID int) ([]byte, error) {
	var sectors [][]byte
	s := startSID

	todo := size
	// If size is 0 or negative, read until EOCSID
	readUntilEOC := size <= 0
	for s >= 0 && (readUntilEOC || todo > 0) {
		if s >= len(sat) {
			break
		}
		if seenID >= 0 {
			if seenID >= 0 && cd.seen[s] >= 0 {
				if !cd.IgnoreWorkbookCorruption {
					return nil, &CompDocError{
						Message: fmt.Sprintf("%s corruption: seen[%d] == %d", name, s, cd.seen[s]),
					}
				}
			}
			if seenID >= 0 {
				cd.seen[s] = seenID
			}
		}
		startPos := base + s*secSize
		grab := secSize
		if !readUntilEOC && grab > todo {
			grab = todo
		}
		if startPos+grab > len(mem) {
			break
		}
		sectors = append(sectors, mem[startPos:startPos+grab])
		if !readUntilEOC {
			todo -= grab
		}
		s = sat[s]
		if s == EOCSID {
			break
		}
	}
	
	result := make([]byte, 0, size)
	for _, sector := range sectors {
		result = append(result, sector...)
	}
	return result, nil
}

// NewCompDoc creates a new CompDoc instance.
func NewCompDoc(mem []byte, logfile io.Writer, debug int, ignoreWorkbookCorruption bool) (*CompDoc, error) {
	if len(mem) < 8 {
		return nil, &CompDocError{Message: "File too short to be an OLE2 compound document"}
	}
	
	if string(mem[:8]) != string(XLS_SIGNATURE) {
		return nil, &CompDocError{Message: "Not an OLE2 compound document"}
	}
	
	if len(mem) < 76 {
		return nil, &CompDocError{Message: "File too short"}
	}
	
	if mem[28] != 0xFE || mem[29] != 0xFF {
		return nil, &CompDocError{Message: "Expected little-endian marker"}
	}
	
	cd := &CompDoc{
		Mem:                      mem,
		Logfile:                  logfile,
		DEBUG:                    debug,
		IgnoreWorkbookCorruption: ignoreWorkbookCorruption,
	}
	
	// Parse header
	ssz := int(binary.LittleEndian.Uint16(mem[30:32]))
	sssz := int(binary.LittleEndian.Uint16(mem[32:34]))
	
	if ssz > 20 {
		ssz = 9 // Default to 512 bytes
	}
	if sssz > ssz {
		sssz = 6 // Default to 64 bytes
	}
	
	cd.secSize = 1 << ssz
	cd.shortSecSize = 1 << sssz
	
	// Parse header fields
	_ = int(binary.LittleEndian.Uint32(mem[44:48])) // SATTotSecs - not used yet
	dirFirstSecSID := int(binary.LittleEndian.Uint32(mem[48:52]))
	cd.minSizeStdStream = int(binary.LittleEndian.Uint32(mem[56:60]))
	SSATFirstSecSID := int(binary.LittleEndian.Uint32(mem[60:64]))
	SSATTotSecs := int(binary.LittleEndian.Uint32(mem[64:68]))
	_ = int(binary.LittleEndian.Uint32(mem[68:72])) // MSATXFirstSecSID - not used yet
	_ = int(binary.LittleEndian.Uint32(mem[72:76])) // MSATXTotSecs - not used yet
	
	memDataLen := len(mem) - 512
	memDataSecs := (memDataLen + cd.secSize - 1) / cd.secSize
	cd.memDataSecs = memDataSecs
	cd.memDataLen = memDataLen
	cd.seen = make([]int, memDataSecs)
	for i := range cd.seen {
		cd.seen[i] = -1
	}

	// Build MSAT (Master Sector Allocation Table)
	MSAT := make([]int, 109)
	for i := 0; i < 109; i++ {
		MSAT[i] = int(int32(binary.LittleEndian.Uint32(mem[76+i*4 : 80+i*4])))
	}
	
	// Build SAT (Sector Allocation Table)
	cd.SAT = make([]int, 0)
	nent := cd.secSize / 4 // number of SID entries in a sector
	
	for _, msid := range MSAT {
		if msid == FREESID || msid == EOCSID {
			continue
		}
		if msid < 0 || msid >= memDataSecs {
			continue
		}
		offset := 512 + msid*cd.secSize
		if offset+cd.secSize > len(mem) {
			continue
		}
		sector := make([]int, nent)
		for i := 0; i < nent; i++ {
			sector[i] = int(int32(binary.LittleEndian.Uint32(mem[offset+i*4 : offset+(i+1)*4])))
		}
		cd.SAT = append(cd.SAT, sector...)
	}
	
	// Build directory - need to calculate directory size first
	// Directory is typically multiple sectors, but we'll read until we hit EOCSID
	dirSize := 0
	sid := dirFirstSecSID
	for sid >= 0 && sid < len(cd.SAT) {
		dirSize += cd.secSize
		nextSid := cd.SAT[sid]
		if nextSid == EOCSID {
			break
		}
		sid = nextSid
	}
	dirBytes, err := cd.getStream(mem, 512, cd.SAT, cd.secSize, dirFirstSecSID, dirSize, "directory", 3)
	if err != nil {
		return nil, err
	}
	cd.dirList = make([]*DirNode, 0)
	
	for pos := 0; pos < len(dirBytes); pos += 128 {
		if pos+128 > len(dirBytes) {
			break
		}
		dent := dirBytes[pos : pos+128]
		
		cbufsize := binary.LittleEndian.Uint16(dent[64:66])
		etype := int(dent[66])
		leftDID := int(int32(binary.LittleEndian.Uint32(dent[68:72])))
		rightDID := int(int32(binary.LittleEndian.Uint32(dent[72:76])))
		rootDID := int(int32(binary.LittleEndian.Uint32(dent[76:80])))
		firstSID := int(int32(binary.LittleEndian.Uint32(dent[116:120])))
		totSize := int(int32(binary.LittleEndian.Uint32(dent[120:124])))
		
		var name string
		if cbufsize > 0 && cbufsize <= 64 {
			nameBytes := dent[0 : cbufsize-2]
			// Convert UTF-16LE to string
			if len(nameBytes)%2 == 0 {
				words := make([]uint16, len(nameBytes)/2)
				for i := 0; i < len(words); i++ {
					words[i] = binary.LittleEndian.Uint16(nameBytes[i*2 : (i+1)*2])
				}
				name = string(utf16.Decode(words))
			}
		}
		
		did := len(cd.dirList)
		dn := &DirNode{
			DID:      did,
			Name:     name,
			EType:    etype,
			FirstSID: firstSID,
			TotSize:  totSize,
			Children: make([]int, 0),
			Parent:   -1,
			leftDID:  leftDID,
			rightDID: rightDID,
			rootDID:  rootDID,
		}
		cd.dirList = append(cd.dirList, dn)
	}
	
	// Build family tree
	if len(cd.dirList) > 0 {
		cd.buildFamilyTree(0, cd.dirList[0].rootDID)
	}
	
	// Get SSCS (Short Stream Container Stream)
	if len(cd.dirList) > 0 {
		sscsDir := cd.dirList[0]
		if sscsDir.FirstSID >= 0 && sscsDir.TotSize > 0 {
			sscs, err := cd.getStream(mem, 512, cd.SAT, cd.secSize, sscsDir.FirstSID, 0, "SSCS", 4)
		if err != nil {
			return nil, err
		}
		cd.SSCS = sscs
		} else {
			cd.SSCS = []byte{}
		}
		
		// Build SSAT (Short Sector Allocation Table)
		cd.SSAT = make([]int, 0)
		if SSATTotSecs > 0 && len(cd.SSCS) > 0 {
			sid := SSATFirstSecSID
			nsecs := SSATTotSecs
			for sid >= 0 && nsecs > 0 {
				if sid >= len(cd.SAT) {
					break
				}
				offset := 512 + sid*cd.secSize
				if offset+cd.secSize > len(mem) {
					break
				}
				sector := make([]int, nent)
				for i := 0; i < nent; i++ {
					sector[i] = int(int32(binary.LittleEndian.Uint32(mem[offset+i*4 : offset+(i+1)*4])))
				}
				cd.SSAT = append(cd.SSAT, sector...)
				sid = cd.SAT[sid]
				nsecs--
			}
		}
	}


	return cd, nil
}

// buildFamilyTree builds the directory tree structure.
func (cd *CompDoc) buildFamilyTree(parentDID, childDID int) {
	if childDID < 0 || childDID >= len(cd.dirList) {
		return
	}
	cd.buildFamilyTree(parentDID, cd.dirList[childDID].leftDID)
	cd.dirList[parentDID].Children = append(cd.dirList[parentDID].Children, childDID)
	cd.dirList[childDID].Parent = parentDID
	cd.buildFamilyTree(parentDID, cd.dirList[childDID].rightDID)
	if cd.dirList[childDID].EType == 1 {
		cd.buildFamilyTree(childDID, cd.dirList[childDID].rootDID)
	}
}
