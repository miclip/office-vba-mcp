package cfb

import (
	"fmt"
	"unicode/utf16"
)

// DirEntry is a single 128-byte directory entry in the CFB.
type DirEntry struct {
	Index      int
	Name       string
	Type       byte
	Color      byte
	LeftChild  int32
	RightChild int32
	Child      int32 // first child (for storages)
	StartSect  uint32
	Size       uint64

	// Preserved verbatim for round-trip fidelity
	raw [DirEntrySize]byte
}

func (f *File) parseDirectory() error {
	chain := f.followChain(f.header.FirstDirSect)
	if len(chain) == 0 {
		return fmt.Errorf("empty directory chain")
	}

	var dirBytes []byte
	for _, sid := range chain {
		data, err := f.readSector(sid)
		if err != nil {
			return fmt.Errorf("reading directory sector %d: %w", sid, err)
		}
		dirBytes = append(dirBytes, data...)
	}

	f.directory = nil
	for i := 0; i+DirEntrySize <= len(dirBytes); i += DirEntrySize {
		var entry DirEntry
		entry.Index = i / DirEntrySize
		copy(entry.raw[:], dirBytes[i:i+DirEntrySize])

		e := entry.raw[:]
		nameSize := le.Uint16(e[64:])
		entry.Type = e[66]
		entry.Color = e[67]
		entry.LeftChild = int32(le.Uint32(e[68:]))
		entry.RightChild = int32(le.Uint32(e[72:]))
		entry.Child = int32(le.Uint32(e[76:]))
		entry.StartSect = le.Uint32(e[116:])
		entry.Size = uint64(le.Uint32(e[120:]))

		// Decode UTF-16LE name
		if nameSize > 0 && nameSize <= 64 {
			u16 := make([]uint16, nameSize/2)
			for j := range u16 {
				u16[j] = le.Uint16(e[j*2:])
			}
			// Trim null terminator
			runes := utf16.Decode(u16)
			for len(runes) > 0 && runes[len(runes)-1] == 0 {
				runes = runes[:len(runes)-1]
			}
			entry.Name = string(runes)
		}

		f.directory = append(f.directory, entry)
	}

	return nil
}

func (f *File) flushDirectory() {
	chain := f.followChain(f.header.FirstDirSect)

	// Update raw bytes from mutable fields
	for i := range f.directory {
		e := f.directory[i].raw[:]
		le.PutUint32(e[116:], f.directory[i].StartSect)
		le.PutUint32(e[120:], uint32(f.directory[i].Size))
	}

	// Build directory data
	dirData := make([]byte, 0, len(f.directory)*DirEntrySize)
	for i := range f.directory {
		dirData = append(dirData, f.directory[i].raw[:]...)
	}
	// Pad to fill sectors
	for len(dirData)%int(f.sectorSize) != 0 {
		dirData = append(dirData, make([]byte, DirEntrySize)...)
	}

	// Extend directory chain if we need more sectors
	needed := len(dirData) / int(f.sectorSize)
	for len(chain) < needed {
		sids := f.allocateSectors(1)
		if len(chain) > 0 {
			f.fat[chain[len(chain)-1]] = sids[0]
		}
		f.fat[sids[0]] = EndOfChain
		chain = append(chain, sids[0])
	}

	// Write to directory sectors
	for i, sid := range chain[:needed] {
		off := f.sectorOffset(sid)
		start := i * int(f.sectorSize)
		end := start + int(f.sectorSize)
		if end > len(dirData) {
			end = len(dirData)
		}
		copy(f.raw[off:], dirData[start:end])
	}
}
