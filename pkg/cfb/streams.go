package cfb

// readRegularStream reads a stream stored in regular sectors.
func (f *File) readRegularStream(entry *DirEntry) ([]byte, error) {
	chain := f.followChain(entry.StartSect)
	data := make([]byte, 0, entry.Size)
	for _, sid := range chain {
		sector, err := f.readSector(sid)
		if err != nil {
			return nil, err
		}
		data = append(data, sector...)
	}
	if uint64(len(data)) > entry.Size {
		data = data[:entry.Size]
	}
	return data, nil
}

// readMiniStream reads a stream stored in the mini-stream.
func (f *File) readMiniStream(entry *DirEntry) ([]byte, error) {
	miniData, err := f.getMiniStreamData()
	if err != nil {
		return nil, err
	}

	var result []byte
	cur := entry.StartSect
	remaining := entry.Size
	for cur != EndOfChain && remaining > 0 {
		off := int(cur) * MiniSectorSize
		end := off + MiniSectorSize
		if end > len(miniData) {
			end = len(miniData)
		}
		chunk := miniData[off:end]
		if uint64(len(chunk)) > remaining {
			chunk = chunk[:remaining]
		}
		result = append(result, chunk...)
		remaining -= uint64(len(chunk))
		if int(cur) < len(f.miniFAT) {
			cur = f.miniFAT[cur]
		} else {
			break
		}
	}
	return result, nil
}

// getMiniStreamData reads the entire mini-stream container from the root entry.
func (f *File) getMiniStreamData() ([]byte, error) {
	root := &f.directory[0]
	if root.Size == 0 {
		return nil, nil
	}
	chain := f.followChain(root.StartSect)
	data := make([]byte, 0, root.Size)
	for _, sid := range chain {
		sector, err := f.readSector(sid)
		if err != nil {
			return nil, err
		}
		data = append(data, sector...)
	}
	return data, nil
}

// writeMiniToMini replaces a mini-stream entry with new data that stays in mini-stream.
func (f *File) writeMiniToMini(entry *DirEntry, data []byte) error {
	// Free old mini-FAT chain
	f.freeMiniFATChain(entry.StartSect)

	return f.writeToMiniStream(entry, data)
}

// writeMiniToRegular promotes a stream from mini-stream to regular sectors.
func (f *File) writeMiniToRegular(entry *DirEntry, data []byte) error {
	f.freeMiniFATChain(entry.StartSect)
	return f.writeToRegularSectors(entry, data)
}

// writeRegularToMini demotes a stream from regular sectors to mini-stream.
func (f *File) writeRegularToMini(entry *DirEntry, data []byte) error {
	f.freeFATChain(entry.StartSect)
	return f.writeToMiniStream(entry, data)
}

// writeRegularToRegular replaces a regular-sector stream with new data.
func (f *File) writeRegularToRegular(entry *DirEntry, data []byte) error {
	f.freeFATChain(entry.StartSect)
	return f.writeToRegularSectors(entry, data)
}

// writeToRegularSectors allocates regular sectors, writes data, sets up FAT chain.
func (f *File) writeToRegularSectors(entry *DirEntry, data []byte) error {
	nSectors := (len(data) + int(f.sectorSize) - 1) / int(f.sectorSize)
	sids := f.allocateSectors(nSectors)

	// Build chain
	for i := range len(sids) - 1 {
		f.fat[sids[i]] = sids[i+1]
	}
	f.fat[sids[len(sids)-1]] = EndOfChain

	// Write data
	padded := make([]byte, nSectors*int(f.sectorSize))
	copy(padded, data)
	for i, sid := range sids {
		off := f.sectorOffset(sid)
		start := i * int(f.sectorSize)
		copy(f.raw[off:off+int(f.sectorSize)], padded[start:start+int(f.sectorSize)])
	}

	entry.StartSect = sids[0]
	entry.Size = uint64(len(data))
	return nil
}

// writeToMiniStream appends data to the mini-stream container.
func (f *File) writeToMiniStream(entry *DirEntry, data []byte) error {
	miniData, err := f.getMiniStreamData()
	if err != nil {
		return err
	}

	// Append at end of mini-stream
	startMiniSector := uint32(len(miniData) / MiniSectorSize)
	padded := make([]byte, 0, len(data))
	padded = append(padded, data...)
	for len(padded)%MiniSectorSize != 0 {
		padded = append(padded, 0)
	}
	miniData = append(miniData, padded...)
	nMiniSectors := uint32(len(padded) / MiniSectorSize)

	// Update mini-FAT
	for len(f.miniFAT) < int(startMiniSector+nMiniSectors) {
		f.miniFAT = append(f.miniFAT, FreeSect)
	}
	for i := range nMiniSectors - 1 {
		f.miniFAT[startMiniSector+i] = startMiniSector + i + 1
	}
	f.miniFAT[startMiniSector+nMiniSectors-1] = EndOfChain

	// Write mini-stream back to root entry's sector chain
	if err := f.writeMiniStreamData(miniData); err != nil {
		return err
	}

	entry.StartSect = startMiniSector
	entry.Size = uint64(len(data))
	return nil
}

// writeMiniStreamData writes the full mini-stream container back to the root entry's chain.
func (f *File) writeMiniStreamData(miniData []byte) error {
	root := &f.directory[0]
	chain := f.followChain(root.StartSect)

	// Pad to sector boundary
	for len(miniData)%int(f.sectorSize) != 0 {
		miniData = append(miniData, 0)
	}
	needed := len(miniData) / int(f.sectorSize)

	// Extend chain if needed
	for len(chain) < needed {
		sids := f.allocateSectors(1)
		if len(chain) > 0 {
			f.fat[chain[len(chain)-1]] = sids[0]
		} else {
			// First sector of the mini-stream container: update root entry
			root.StartSect = sids[0]
		}
		f.fat[sids[0]] = EndOfChain
		chain = append(chain, sids[0])
	}

	// Write data to sectors
	for i, sid := range chain[:needed] {
		off := f.sectorOffset(sid)
		start := i * int(f.sectorSize)
		copy(f.raw[off:off+int(f.sectorSize)], miniData[start:start+int(f.sectorSize)])
	}

	root.Size = uint64(len(miniData))
	return nil
}
