// Package cfb implements reading and writing of OLE Compound Binary Files (MS-CFB).
//
// This is used to manipulate vbaProject.bin inside Office macro-enabled documents.
// The implementation handles sector allocation, FAT chains, directory entry trees,
// and mini-stream promotion/demotion when stream sizes cross the 4096-byte cutoff.
package cfb

import (
	"encoding/binary"
	"errors"
	"fmt"
)

const (
	HeaderSize     = 512
	SectorSizeV3   = 512
	MiniSectorSize = 64
	MiniCutoff     = 4096

	EndOfChain uint32 = 0xFFFFFFFE
	FreeSect   uint32 = 0xFFFFFFFF
	FATSect    uint32 = 0xFFFFFFFD
	DIFATSect  uint32 = 0xFFFFFFFC
	MaxRegSID  uint32 = 0xFFFFFFFA

	DirEntrySize = 128

	EntryEmpty       byte = 0
	EntryStorage     byte = 1
	EntryStream      byte = 2
	EntryRootStorage byte = 5

	ColorRed   byte = 0
	ColorBlack byte = 1
)

// File represents an open OLE Compound Binary File.
type File struct {
	raw []byte // full file bytes (header + sectors)

	header    Header
	fat       []uint32
	miniFAT   []uint32
	directory []DirEntry
	difat     []uint32 // sector IDs of FAT sectors

	sectorSize uint32

	// childMap tracks parent→children relationships for newly added entries.
	// Key: parent storage index, Value: child entry indices.
	childMap map[int][]int
}

// Open parses an OLE CFB file from bytes.
func Open(data []byte) (*File, error) {
	if len(data) < HeaderSize {
		return nil, errors.New("cfb: data too short for header")
	}

	f := &File{
		raw:        append([]byte(nil), data...), // defensive copy
		sectorSize: SectorSizeV3,
	}

	if err := f.parseHeader(); err != nil {
		return nil, fmt.Errorf("cfb: %w", err)
	}
	if err := f.parseFAT(); err != nil {
		return nil, fmt.Errorf("cfb: %w", err)
	}
	if err := f.parseDirectory(); err != nil {
		return nil, fmt.Errorf("cfb: %w", err)
	}
	if err := f.parseMiniFAT(); err != nil {
		return nil, fmt.Errorf("cfb: %w", err)
	}

	return f, nil
}

// ReadStream reads the full contents of a named stream.
func (f *File) ReadStream(path string) ([]byte, error) {
	entry := f.findEntry(path)
	if entry == nil {
		return nil, fmt.Errorf("cfb: stream %q not found", path)
	}
	if entry.Type != EntryStream {
		return nil, fmt.Errorf("cfb: %q is not a stream", path)
	}

	if entry.Size < MiniCutoff {
		return f.readMiniStream(entry)
	}
	return f.readRegularStream(entry)
}

// WriteStream replaces a stream's contents, handling size changes and
// mini-stream ↔ regular sector promotion/demotion.
func (f *File) WriteStream(path string, data []byte) error {
	entry := f.findEntry(path)
	if entry == nil {
		return fmt.Errorf("cfb: stream %q not found", path)
	}
	if entry.Type != EntryStream {
		return fmt.Errorf("cfb: %q is not a stream", path)
	}

	wasMini := entry.Size < MiniCutoff
	willBeMini := uint64(len(data)) < MiniCutoff

	switch {
	case wasMini && willBeMini:
		return f.writeMiniToMini(entry, data)
	case wasMini && !willBeMini:
		return f.writeMiniToRegular(entry, data)
	case !wasMini && willBeMini:
		return f.writeRegularToMini(entry, data)
	default:
		return f.writeRegularToRegular(entry, data)
	}
}

// Bytes serializes the entire CFB to bytes, rebuilding FAT, DIFAT, directory,
// and mini-FAT sectors.
func (f *File) Bytes() ([]byte, error) {
	f.RebalanceDirectory()
	f.flushDirectory()
	f.flushMiniFAT()
	f.flushFAT()
	f.flushHeader()
	return append([]byte(nil), f.raw...), nil
}

// sectorOffset returns the byte offset of a sector in the raw data.
func (f *File) sectorOffset(sid uint32) int {
	return HeaderSize + int(sid)*int(f.sectorSize)
}

// readSector reads a single sector by ID.
func (f *File) readSector(sid uint32) ([]byte, error) {
	off := f.sectorOffset(sid)
	end := off + int(f.sectorSize)
	if end > len(f.raw) {
		return nil, fmt.Errorf("sector %d out of range", sid)
	}
	return f.raw[off:end], nil
}

// followChain follows a FAT chain from the given start sector.
func (f *File) followChain(start uint32) []uint32 {
	var chain []uint32
	seen := make(map[uint32]bool)
	cur := start
	for cur != EndOfChain && cur <= MaxRegSID && !seen[cur] {
		chain = append(chain, cur)
		seen[cur] = true
		if int(cur) < len(f.fat) {
			cur = f.fat[cur]
		} else {
			break
		}
	}
	return chain
}

// findEntry locates a directory entry by name (simple flat search for now).
func (f *File) findEntry(name string) *DirEntry {
	for i := range f.directory {
		if f.directory[i].Name == name {
			return &f.directory[i]
		}
	}
	return nil
}

// allocateSectors appends n new sectors to the file and returns their IDs.
func (f *File) allocateSectors(n int) []uint32 {
	base := (len(f.raw) - HeaderSize) / int(f.sectorSize)
	ids := make([]uint32, n)
	for i := range n {
		ids[i] = uint32(base + i)
		f.raw = append(f.raw, make([]byte, f.sectorSize)...)
	}
	// Extend FAT
	for len(f.fat) < base+n {
		f.fat = append(f.fat, FreeSect)
	}
	return ids
}

// freeFATChain marks all sectors in a FAT chain as free.
func (f *File) freeFATChain(start uint32) {
	chain := f.followChain(start)
	for _, sid := range chain {
		if int(sid) < len(f.fat) {
			f.fat[sid] = FreeSect
		}
	}
}

// freeMiniFATChain marks all mini-sectors in a mini-FAT chain as free.
func (f *File) freeMiniFATChain(start uint32) {
	cur := start
	for cur != EndOfChain && int(cur) < len(f.miniFAT) {
		next := f.miniFAT[cur]
		f.miniFAT[cur] = FreeSect
		cur = next
	}
}

// DirectoryEntries returns a copy of the directory entries for debugging.
func (f *File) DirectoryEntries() []DirEntry {
	return append([]DirEntry(nil), f.directory...)
}

var le = binary.LittleEndian
