package cfb

import (
	"unicode/utf16"
)

// New creates a minimal empty CFB v3 file with just a Root Entry.
// Use AddStorage and CreateStream to populate it.
func New() *File {
	// Layout: header (512) + sector 0 (directory) + sector 1 (FAT)
	raw := make([]byte, HeaderSize+SectorSizeV3*2)

	f := &File{
		raw:        raw,
		sectorSize: SectorSizeV3,
	}

	// Write magic
	copy(raw[0:], cfbMagic)
	// CLSID: 16 zero bytes (already zero)
	le.PutUint16(raw[24:], 0x003E) // Minor version
	le.PutUint16(raw[26:], 0x0003) // Major version (v3)
	le.PutUint16(raw[28:], 0xFFFE) // Little-endian
	le.PutUint16(raw[30:], 0x0009) // Sector size power (512)
	le.PutUint16(raw[32:], 0x0006) // Mini sector size power (64)
	// reserved 6 bytes at 34: zero
	le.PutUint32(raw[40:], 0)          // Dir sectors (unused in v3)
	le.PutUint32(raw[44:], 1)          // FAT sector count
	le.PutUint32(raw[48:], 0)          // First dir sector = sector 0
	le.PutUint32(raw[52:], 0)          // Transaction signature
	le.PutUint32(raw[56:], MiniCutoff) // Mini-stream cutoff (4096)
	le.PutUint32(raw[60:], EndOfChain) // First mini FAT = none
	le.PutUint32(raw[64:], 0)          // Mini FAT sector count
	le.PutUint32(raw[68:], EndOfChain) // First DIFAT sector = none
	le.PutUint32(raw[72:], 0)          // DIFAT sector count

	// DIFAT array in header: entry 0 = sector 1 (the FAT sector), rest = FreeSect
	le.PutUint32(raw[76:], 1) // DIFAT[0] = sector 1
	for i := 1; i < 109; i++ {
		le.PutUint32(raw[76+i*4:], FreeSect)
	}

	// Sector 0 (offset 512): Directory sector
	// Entry 0: Root Entry
	dirOff := HeaderSize
	writeRootEntry(raw[dirOff:])
	// Entries 1-3: empty (already zero, type=0)

	// Sector 1 (offset 1024): FAT sector
	fatOff := HeaderSize + SectorSizeV3
	le.PutUint32(raw[fatOff+0*4:], EndOfChain) // sector 0 = dir, end of chain
	le.PutUint32(raw[fatOff+1*4:], FATSect)    // sector 1 = FAT sector
	for i := 2; i < 128; i++ {
		le.PutUint32(raw[fatOff+i*4:], FreeSect)
	}

	// Set up parsed state
	f.header = Header{
		MajorVersion: 3,
		MinorVersion: 0x003E,
		SectorPow:    9,
		MiniPow:      6,
		FATSectors:   1,
		FirstDirSect: 0,
		MiniCutoff:   MiniCutoff,
		FirstMiniFAT: EndOfChain,
		MiniFATCount:  0,
		FirstDIFAT:   EndOfChain,
		DIFATCount:   0,
	}
	f.difat = []uint32{1}
	f.fat = make([]uint32, 2)
	f.fat[0] = EndOfChain
	f.fat[1] = FATSect

	// Parse the directory we just wrote
	f.directory = []DirEntry{makeRootEntry()}

	return f
}

// AddStorage adds a new storage entry under the given parent storage name.
// For the root, use "Root Entry" as parentName.
func (f *File) AddStorage(parentName, storageName string) error {
	entry := makeDirEntry(storageName, EntryStorage)
	entry.Index = len(f.directory)
	f.directory = append(f.directory, entry)
	f.linkChild(parentName, entry.Index)
	return nil
}

// CreateStream adds a new stream entry under the given parent storage name
// and writes the provided data. For small streams (< 4096 bytes), data goes
// to the mini-stream. For larger streams, regular sectors are used.
func (f *File) CreateStream(parentName, streamName string, data []byte) error {
	entry := makeDirEntry(streamName, EntryStream)
	entry.Index = len(f.directory)
	entry.StartSect = EndOfChain
	entry.Size = 0
	f.directory = append(f.directory, entry)
	f.linkChild(parentName, entry.Index)

	// Now write data using the existing write machinery
	e := &f.directory[entry.Index]
	if len(data) == 0 {
		return nil
	}

	if uint64(len(data)) < MiniCutoff {
		return f.writeToMiniStream(e, data)
	}
	return f.writeToRegularSectors(e, data)
}

// linkChild records childIdx as a child of parentName.
// The actual tree structure is rebuilt by RebalanceDirectory before serialization.
func (f *File) linkChild(parentName string, childIdx int) {
	for i := range f.directory {
		if f.directory[i].Name == parentName {
			if f.childMap == nil {
				f.childMap = make(map[int][]int)
			}
			f.childMap[i] = append(f.childMap[i], childIdx)
			// Set child pointer to first child (will be overwritten by rebalance)
			if f.directory[i].Child < 0 || int(f.directory[i].Child) >= len(f.directory) {
				f.directory[i].Child = int32(childIdx)
				le.PutUint32(f.directory[i].raw[76:], uint32(childIdx))
			}
			return
		}
	}
}

// RebalanceDirectory rebuilds all sibling red-black trees in the directory
// so that they are balanced and valid per the MS-CFB specification.
// Must be called before Bytes().
func (f *File) RebalanceDirectory() {
	// For each storage entry, collect its children and rebuild the tree
	for i := range f.directory {
		if f.directory[i].Type != EntryStorage && f.directory[i].Type != EntryRootStorage {
			continue
		}
		children := f.collectChildren(i)
		if len(children) == 0 {
			continue
		}

		// Sort children by CFB name comparison
		sortDirIndices(f, children)

		// Build balanced BST and color as red-black tree
		root := f.buildBalancedRBTree(children, 0)
		f.colorRBTree(children)
		f.directory[i].Child = int32(root)
		le.PutUint32(f.directory[i].raw[76:], uint32(root))
	}
}

// collectChildren finds all directory entry indices that are children of storageIdx.
func (f *File) collectChildren(storageIdx int) []int {
	// First check the childMap (for newly created CFBs)
	if children, ok := f.childMap[storageIdx]; ok && len(children) > 0 {
		return children
	}

	// Fall back to walking the existing tree (for CFBs opened from disk)
	var children []int
	childIdx := int(f.directory[storageIdx].Child)
	if childIdx >= 0 && childIdx < len(f.directory) {
		f.walkTree(childIdx, &children)
	}
	return children
}

// walkTree does an in-order traversal of the existing sibling tree.
func (f *File) walkTree(idx int, result *[]int) {
	if idx < 0 || idx >= len(f.directory) || f.directory[idx].Type == EntryEmpty {
		return
	}
	*result = append(*result, idx)
	left := int(f.directory[idx].LeftChild)
	right := int(f.directory[idx].RightChild)
	f.walkTree(left, result)
	f.walkTree(right, result)
}

// sortDirIndices sorts directory indices by CFB name comparison.
func sortDirIndices(f *File, indices []int) {
	// Simple insertion sort (small n)
	for i := 1; i < len(indices); i++ {
		key := indices[i]
		j := i - 1
		for j >= 0 && compareDirNames(f.directory[key].Name, f.directory[indices[j]].Name) < 0 {
			indices[j+1] = indices[j]
			j--
		}
		indices[j+1] = key
	}
}

// buildBalancedRBTree builds a balanced BST from sorted indices and colors it
// as a valid red-black tree. Returns the root index.
// depth is the current depth (0 for root).
func (f *File) buildBalancedRBTree(sorted []int, depth int) int {
	if len(sorted) == 0 {
		return -1
	}

	mid := len(sorted) / 2
	idx := sorted[mid]

	left := f.buildBalancedRBTree(sorted[:mid], depth+1)
	right := f.buildBalancedRBTree(sorted[mid+1:], depth+1)

	f.directory[idx].LeftChild = int32(left)
	f.directory[idx].RightChild = int32(right)

	// Update raw bytes
	if left >= 0 {
		le.PutUint32(f.directory[idx].raw[68:], uint32(left))
	} else {
		le.PutUint32(f.directory[idx].raw[68:], 0xFFFFFFFF)
	}
	if right >= 0 {
		le.PutUint32(f.directory[idx].raw[72:], uint32(right))
	} else {
		le.PutUint32(f.directory[idx].raw[72:], 0xFFFFFFFF)
	}

	// Color: root of each sibling tree is black.
	// Use the "black-balanced" coloring: compute the ideal black height
	// and color deeper nodes red.
	// For simplicity: nodes at depth < idealBlackHeight are black, deeper ones are red.
	f.directory[idx].Color = ColorBlack // default; corrected below
	f.directory[idx].raw[67] = ColorBlack

	return idx
}

// colorRBTree assigns red-black colors to a balanced BST.
// The tree rooted at idx with the given sorted indices.
func (f *File) colorRBTree(sorted []int) {
	if len(sorted) == 0 {
		return
	}

	// Compute the minimum black height needed
	// For n nodes, black height = floor(log2(n+1))
	n := len(sorted)
	blackHeight := 0
	for v := n + 1; v > 1; v >>= 1 {
		blackHeight++
	}

	// Assign colors based on depth in the balanced tree
	f.assignColors(sorted, 0, blackHeight)
}

func (f *File) assignColors(sorted []int, depth, maxBlackDepth int) {
	if len(sorted) == 0 {
		return
	}
	mid := len(sorted) / 2
	idx := sorted[mid]

	if depth < maxBlackDepth {
		f.directory[idx].Color = ColorBlack
		f.directory[idx].raw[67] = ColorBlack
	} else {
		f.directory[idx].Color = ColorRed
		f.directory[idx].raw[67] = ColorRed
	}

	f.assignColors(sorted[:mid], depth+1, maxBlackDepth)
	f.assignColors(sorted[mid+1:], depth+1, maxBlackDepth)
}

// compareDirNames compares two directory entry names using the MS-CFB
// case-insensitive ordering (by length first, then uppercase code points).
func compareDirNames(a, b string) int {
	if len(a) != len(b) {
		if len(a) < len(b) {
			return -1
		}
		return 1
	}
	ua := []rune(toUpperRunes(a))
	ub := []rune(toUpperRunes(b))
	for i := range ua {
		if i >= len(ub) {
			return 1
		}
		if ua[i] < ub[i] {
			return -1
		}
		if ua[i] > ub[i] {
			return 1
		}
	}
	return 0
}

func toUpperRunes(s string) string {
	runes := []rune(s)
	for i, r := range runes {
		if r >= 'a' && r <= 'z' {
			runes[i] = r - 32
		}
	}
	return string(runes)
}

func writeRootEntry(buf []byte) {
	name := "Root Entry"
	writeUTF16Name(buf, name)
	buf[66] = EntryRootStorage
	buf[67] = ColorBlack // color
	// left/right/child = NOSTREAM (0xFFFFFFFF)
	le.PutUint32(buf[68:], 0xFFFFFFFF)
	le.PutUint32(buf[72:], 0xFFFFFFFF)
	le.PutUint32(buf[76:], 0xFFFFFFFF)
	// Start sector = EndOfChain
	le.PutUint32(buf[116:], EndOfChain)
	// Size = 0
	le.PutUint32(buf[120:], 0)
}

func makeRootEntry() DirEntry {
	var e DirEntry
	e.Index = 0
	e.Name = "Root Entry"
	e.Type = EntryRootStorage
	e.Color = ColorBlack
	e.LeftChild = -1
	e.RightChild = -1
	e.Child = -1
	e.StartSect = EndOfChain
	e.Size = 0
	writeRootEntry(e.raw[:])
	return e
}

func makeDirEntry(name string, entryType byte) DirEntry {
	var e DirEntry
	e.Name = name
	e.Type = entryType
	e.Color = ColorBlack
	e.LeftChild = -1
	e.RightChild = -1
	e.Child = -1
	e.StartSect = EndOfChain
	e.Size = 0

	// Build raw bytes
	writeUTF16Name(e.raw[:], name)
	e.raw[66] = entryType
	e.raw[67] = ColorBlack
	le.PutUint32(e.raw[68:], 0xFFFFFFFF) // left
	le.PutUint32(e.raw[72:], 0xFFFFFFFF) // right
	le.PutUint32(e.raw[76:], 0xFFFFFFFF) // child
	le.PutUint32(e.raw[116:], EndOfChain)
	le.PutUint32(e.raw[120:], 0)

	return e
}

func writeUTF16Name(buf []byte, name string) {
	runes := []rune(name)
	encoded := utf16.Encode(append(runes, 0)) // null-terminated
	for i, u := range encoded {
		if i*2+1 >= 64 {
			break
		}
		le.PutUint16(buf[i*2:], u)
	}
	le.PutUint16(buf[64:], uint16(len(encoded)*2)) // name size in bytes
}
