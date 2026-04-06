package cfb

import "fmt"

func (f *File) parseFAT() error {
	f.fat = nil
	entriesPerSector := int(f.sectorSize) / 4

	for _, sid := range f.difat {
		data, err := f.readSector(sid)
		if err != nil {
			return fmt.Errorf("reading FAT sector %d: %w", sid, err)
		}
		for i := range entriesPerSector {
			f.fat = append(f.fat, le.Uint32(data[i*4:]))
		}
	}
	return nil
}

func (f *File) flushFAT() {
	entriesPerSector := int(f.sectorSize) / 4

	// Ensure we have enough FAT sectors
	neededFATSectors := (len(f.fat) + entriesPerSector - 1) / entriesPerSector
	for neededFATSectors > len(f.difat) {
		sids := f.allocateSectors(1)
		f.fat[sids[0]] = FATSect
		f.difat = append(f.difat, sids[0])
		// Recalculate in case the new sector extended the FAT
		for len(f.fat) < (len(f.raw)-HeaderSize)/int(f.sectorSize) {
			f.fat = append(f.fat, FreeSect)
		}
		neededFATSectors = (len(f.fat) + entriesPerSector - 1) / entriesPerSector
	}

	// Mark all FAT sectors
	for _, sid := range f.difat {
		if int(sid) < len(f.fat) {
			f.fat[sid] = FATSect
		}
	}

	// Write FAT data to sectors
	for i, sid := range f.difat {
		off := f.sectorOffset(sid)
		for j := range entriesPerSector {
			idx := i*entriesPerSector + j
			var val uint32 = FreeSect
			if idx < len(f.fat) {
				val = f.fat[idx]
			}
			le.PutUint32(f.raw[off+j*4:], val)
		}
	}
}

func (f *File) parseMiniFAT() error {
	f.miniFAT = nil
	if f.header.FirstMiniFAT == EndOfChain {
		return nil
	}

	entriesPerSector := int(f.sectorSize) / 4
	chain := f.followChain(f.header.FirstMiniFAT)

	for _, sid := range chain {
		data, err := f.readSector(sid)
		if err != nil {
			return fmt.Errorf("reading mini FAT sector %d: %w", sid, err)
		}
		for i := range entriesPerSector {
			f.miniFAT = append(f.miniFAT, le.Uint32(data[i*4:]))
		}
	}
	return nil
}

func (f *File) flushMiniFAT() {
	if len(f.miniFAT) == 0 {
		return
	}

	entriesPerSector := int(f.sectorSize) / 4
	chain := f.followChain(f.header.FirstMiniFAT)

	// Extend chain if needed
	needed := (len(f.miniFAT) + entriesPerSector - 1) / entriesPerSector
	for len(chain) < needed {
		sids := f.allocateSectors(1)
		if len(chain) > 0 {
			f.fat[chain[len(chain)-1]] = sids[0]
		} else {
			f.header.FirstMiniFAT = sids[0]
		}
		f.fat[sids[0]] = EndOfChain
		chain = append(chain, sids[0])
	}
	f.header.MiniFATCount = uint32(len(chain))

	// Write mini FAT data
	for i, sid := range chain {
		off := f.sectorOffset(sid)
		for j := range entriesPerSector {
			idx := i*entriesPerSector + j
			var val uint32 = FreeSect
			if idx < len(f.miniFAT) {
				val = f.miniFAT[idx]
			}
			le.PutUint32(f.raw[off+j*4:], val)
		}
	}
}
