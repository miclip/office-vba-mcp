package ovba

import (
	"encoding/binary"
	"fmt"
)

var le = binary.LittleEndian

// Dir stream record IDs
const (
	RecordSysKind              uint16 = 0x0001
	RecordCompatVersion        uint16 = 0x004A
	RecordLCID                 uint16 = 0x0002
	RecordLCIDInvoke           uint16 = 0x0014
	RecordCodePage             uint16 = 0x0003
	RecordName                 uint16 = 0x0004
	RecordDocString            uint16 = 0x0005
	RecordDocStringUnicode     uint16 = 0x0040
	RecordHelpFile1            uint16 = 0x0006
	RecordHelpFile2            uint16 = 0x003D
	RecordHelpContext          uint16 = 0x0007
	RecordLibFlags             uint16 = 0x0008
	RecordVersion              uint16 = 0x0009
	RecordConstants            uint16 = 0x000C
	RecordConstantsUnicode     uint16 = 0x003C

	RecordRefName              uint16 = 0x0016
	RecordRefNameUnicode       uint16 = 0x0047
	RecordRefOriginal          uint16 = 0x0033
	RecordRefRegistered        uint16 = 0x000D
	RecordRefProject           uint16 = 0x000E
	RecordRefControl           uint16 = 0x002F

	RecordModulesCount         uint16 = 0x000F
	RecordModuleCookie         uint16 = 0x0013
	RecordModuleName           uint16 = 0x0019
	RecordModuleNameUTF16      uint16 = 0x0047
	RecordModuleStreamName     uint16 = 0x001A
	RecordModuleStreamNameUTF16 uint16 = 0x0032
	RecordModuleDocString      uint16 = 0x001C
	RecordModuleDocStringUTF16 uint16 = 0x0048
	RecordModuleOffset         uint16 = 0x0031
	RecordModuleHelpContext    uint16 = 0x001E
	RecordModuleCookie2        uint16 = 0x002C
	RecordModuleTypeProcedural uint16 = 0x0021
	RecordModuleTypeDocument   uint16 = 0x0022
	RecordModuleReadOnly       uint16 = 0x0025
	RecordModulePrivate        uint16 = 0x0028
	RecordModuleTerminator     uint16 = 0x002B
	RecordProjectTerminator    uint16 = 0x0010
)

// ModuleType distinguishes standard modules from class/document modules.
type ModuleType int

const (
	ModuleStandard ModuleType = iota
	ModuleDocument
)

// DirModule holds metadata for one module from the dir stream.
type DirModule struct {
	Name       string
	StreamName string
	Offset     uint32 // MODULEOFFSET: byte position of compressed source
	Type       ModuleType
}

// DirStream represents the parsed contents of the VBA dir stream.
type DirStream struct {
	RawBytes []byte      // Full decompressed dir stream for lossless round-tripping
	Modules  []DirModule // Parsed module info
}

// DirRecord is a single record from the dir stream (used internally).
type DirRecord struct {
	ID   uint16
	Data []byte
}

// ParseDir decompresses and parses the dir stream.
func ParseDir(compressed []byte) (*DirStream, error) {
	data, err := Decompress(compressed)
	if err != nil {
		return nil, fmt.Errorf("decompressing dir stream: %w", err)
	}
	return parseDirData(data)
}

func parseDirData(data []byte) (*DirStream, error) {
	ds := &DirStream{
		RawBytes: append([]byte(nil), data...), // keep a copy
	}
	var currentModule *DirModule

	pos := 0
	for pos+2 <= len(data) {
		id := le.Uint16(data[pos:])

		if id == RecordProjectTerminator {
			break
		}

		if pos+6 > len(data) {
			break
		}
		size := int(le.Uint32(data[pos+2:]))
		recEnd := pos + 6 + size

		// PROJECTVERSION (0x0009) has an extra 2 bytes (MinorVersion) after the data
		if id == RecordVersion {
			// ID(2) + Reserved(4, value=4) + MajorVersion(4) + MinorVersion(2)
			recEnd = pos + 2 + 4 + 4 + 2 // = pos + 12
			if recEnd > len(data) {
				break
			}
			pos = recEnd
			continue
		}

		if recEnd > len(data) {
			break
		}

		recData := data[pos+6 : recEnd]

		switch id {
		case RecordModuleName:
			currentModule = &DirModule{
				Name: string(recData),
			}
			ds.Modules = append(ds.Modules, *currentModule)
			currentModule = &ds.Modules[len(ds.Modules)-1]

		case RecordModuleStreamName:
			if currentModule != nil {
				currentModule.StreamName = string(recData)
			}

		case RecordModuleOffset:
			if currentModule != nil && len(recData) >= 4 {
				currentModule.Offset = le.Uint32(recData)
			}

		case RecordModuleTypeProcedural:
			if currentModule != nil {
				currentModule.Type = ModuleStandard
			}

		case RecordModuleTypeDocument:
			if currentModule != nil {
				currentModule.Type = ModuleDocument
			}

		case RecordModuleTerminator:
			currentModule = nil

		case RecordRefControl:
			// REFERENCECONTROL is complex: after the initial {ID, Size, Data},
			// there may be optional REFERENCENAME (0x0016) and then a second
			// part with ID=0x0030, Size, ... We need to skip those too.
			pos = recEnd
			// Check for optional NameRecordExtended (0x0016)
			if pos+6 <= len(data) && le.Uint16(data[pos:]) == RecordRefName {
				innerSize := int(le.Uint32(data[pos+2:]))
				pos += 6 + innerSize
				// And its unicode pair (0x0047)
				if pos+6 <= len(data) && le.Uint16(data[pos:]) == RecordRefNameUnicode {
					innerSize2 := int(le.Uint32(data[pos+2:]))
					pos += 6 + innerSize2
				}
			}
			// Required remaining record (0x0030)
			if pos+6 <= len(data) {
				rID := le.Uint16(data[pos:])
				if rID == 0x0030 {
					innerSize := int(le.Uint32(data[pos+2:]))
					pos += 6 + innerSize
				}
			}
			continue

		case RecordModuleStreamNameUTF16, RecordModuleDocString, RecordModuleDocStringUTF16:
			// These paired records follow their ANSI counterparts.
			// ModuleStreamName ANSI sets the name; skip the unicode version.
			// Just consume by advancing pos normally.

		case RecordRefName:
			// REFERENCENAME has ANSI part, then unicode part (0x003E)
			pos = recEnd
			if pos+6 <= len(data) {
				nextID := le.Uint16(data[pos:])
				if nextID == 0x003E {
					innerSize := int(le.Uint32(data[pos+2:]))
					pos += 6 + innerSize
				}
			}
			continue
		}

		pos = recEnd
	}

	return ds, nil
}

// SerializeDir patches the raw dir bytes with updated MODULEOFFSETs and compresses.
func SerializeDir(ds *DirStream) []byte {
	return Compress(ds.RawBytes)
}

// UpdateModuleOffset updates the MODULEOFFSET record for a named module
// in both the parsed Modules slice and the raw bytes.
func (ds *DirStream) UpdateModuleOffset(moduleName string, newOffset uint32) {
	// Update parsed module
	for j := range ds.Modules {
		if ds.Modules[j].Name == moduleName {
			ds.Modules[j].Offset = newOffset
			break
		}
	}

	// Patch in raw bytes: find MODULENAME record matching moduleName,
	// then find the next MODULEOFFSET record and patch its data.
	data := ds.RawBytes
	pos := 0
	foundModule := false

	for pos+2 <= len(data) {
		id := le.Uint16(data[pos:])

		if id == RecordProjectTerminator {
			break
		}

		if pos+6 > len(data) {
			break
		}

		// PROJECTVERSION special handling
		if id == RecordVersion {
			pos += 12 // 2+4+4+2
			continue
		}

		size := int(le.Uint32(data[pos+2:]))
		recEnd := pos + 6 + size
		if recEnd > len(data) {
			break
		}

		if id == RecordModuleName {
			recData := data[pos+6 : recEnd]
			if string(recData) == moduleName {
				foundModule = true
			}
		}

		if foundModule && id == RecordModuleOffset && size >= 4 {
			le.PutUint32(data[pos+6:], newOffset)
			return
		}

		if id == RecordModuleTerminator {
			if foundModule {
				return // didn't find offset record, bail
			}
			foundModule = false
		}

		// Handle REFERENCECONTROL and REFERENCENAME skipping
		if id == RecordRefControl {
			pos = recEnd
			if pos+6 <= len(data) && le.Uint16(data[pos:]) == RecordRefName {
				innerSize := int(le.Uint32(data[pos+2:]))
				pos += 6 + innerSize
				if pos+6 <= len(data) && le.Uint16(data[pos:]) == RecordRefNameUnicode {
					innerSize2 := int(le.Uint32(data[pos+2:]))
					pos += 6 + innerSize2
				}
			}
			if pos+6 <= len(data) && le.Uint16(data[pos:]) == 0x0030 {
				innerSize := int(le.Uint32(data[pos+2:]))
				pos += 6 + innerSize
			}
			continue
		}

		if id == RecordRefName {
			pos = recEnd
			if pos+6 <= len(data) && le.Uint16(data[pos:]) == 0x003E {
				innerSize := int(le.Uint32(data[pos+2:]))
				pos += 6 + innerSize
			}
			continue
		}

		pos = recEnd
	}
}
