package cfb

import "fmt"

// Header is the 512-byte CFB file header.
type Header struct {
	MajorVersion uint16
	MinorVersion uint16
	SectorPow    uint16 // Sector size = 2^SectorPow
	MiniPow      uint16 // Mini sector size = 2^MiniPow
	DirSectors   uint32
	FATSectors   uint32
	FirstDirSect uint32
	MiniCutoff   uint32
	FirstMiniFAT uint32
	MiniFATCount uint32
	FirstDIFAT   uint32
	DIFATCount   uint32
}

var cfbMagic = []byte{0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1}

func (f *File) parseHeader() error {
	h := f.raw[:HeaderSize]

	// Validate magic
	for i, b := range cfbMagic {
		if h[i] != b {
			return fmt.Errorf("invalid magic at byte %d", i)
		}
	}

	f.header.MinorVersion = le.Uint16(h[24:])
	f.header.MajorVersion = le.Uint16(h[26:])

	// Byte order must be little-endian
	if le.Uint16(h[28:]) != 0xFFFE {
		return fmt.Errorf("unsupported byte order")
	}

	f.header.SectorPow = le.Uint16(h[30:])
	f.header.MiniPow = le.Uint16(h[32:])
	f.sectorSize = 1 << f.header.SectorPow

	f.header.DirSectors = le.Uint32(h[40:])
	f.header.FATSectors = le.Uint32(h[44:])
	f.header.FirstDirSect = le.Uint32(h[48:])
	f.header.MiniCutoff = le.Uint32(h[56:])
	f.header.FirstMiniFAT = le.Uint32(h[60:])
	f.header.MiniFATCount = le.Uint32(h[64:])
	f.header.FirstDIFAT = le.Uint32(h[68:])
	f.header.DIFATCount = le.Uint32(h[72:])

	// Read DIFAT entries from header (109 entries at offset 76)
	f.difat = nil
	for i := range 109 {
		sid := le.Uint32(h[76+i*4:])
		if sid != FreeSect {
			f.difat = append(f.difat, sid)
		}
	}

	// TODO: follow DIFAT chain for > 109 FAT sectors

	return nil
}

func (f *File) flushHeader() {
	h := f.raw[:HeaderSize]

	le.PutUint32(h[44:], uint32(len(f.difat))) // FAT sector count
	le.PutUint32(h[48:], f.header.FirstDirSect)
	le.PutUint32(h[60:], f.header.FirstMiniFAT)
	le.PutUint32(h[64:], f.header.MiniFATCount)
	le.PutUint32(h[68:], f.header.FirstDIFAT)
	le.PutUint32(h[72:], f.header.DIFATCount)

	// Write DIFAT
	for i := range 109 {
		if i < len(f.difat) {
			le.PutUint32(h[76+i*4:], f.difat[i])
		} else {
			le.PutUint32(h[76+i*4:], FreeSect)
		}
	}
}
