// Package ovba implements MS-OVBA compression and decompression (MS-OVBA 2.4.1)
// and VBA project stream parsing/serialization.
package ovba

import (
	"encoding/binary"
	"errors"
	"fmt"
)

// Compress compresses data using the MS-OVBA 2.4.1 compression algorithm.
// This produces properly compressed output (not uncompressed chunks).
func Compress(data []byte) []byte {
	if len(data) == 0 {
		return []byte{0x01}
	}

	result := []byte{0x01} // CompressedContainer signature
	pos := 0

	for pos < len(data) {
		chunkStart := pos
		chunkEnd := min(pos+4096, len(data))

		compressed := compressChunk(data, chunkStart, chunkEnd)

		// Check if compression actually saved space.
		// Only use uncompressed chunks for full 4096-byte chunks.
		// For partial chunks (last chunk with < 4096 bytes), always use
		// compressed format to avoid zero-padding that corrupts source.
		rawSize := chunkEnd - chunkStart
		isFullChunk := rawSize == 4096
		if isFullChunk && len(compressed) >= rawSize {
			// Store uncompressed (only for full 4096-byte chunks)
			header := uint16(4095) | (3 << 12) // size=4095, sig=3, compressed=0
			result = binary.LittleEndian.AppendUint16(result, header)
			result = append(result, data[chunkStart:chunkEnd]...)
		} else {
			header := uint16(len(compressed)-1) | (3 << 12) | (1 << 15) // compressed=1
			result = binary.LittleEndian.AppendUint16(result, header)
			result = append(result, compressed...)
		}

		pos = chunkEnd
	}

	return result
}

func compressChunk(data []byte, chunkStart, chunkEnd int) []byte {
	var compressed []byte
	pos := chunkStart

	for pos < chunkEnd {
		flagByteIdx := len(compressed)
		compressed = append(compressed, 0) // placeholder
		var flagByte byte

		for bitIdx := 0; bitIdx < 8 && pos < chunkEnd; bitIdx++ {
			decompressedSoFar := pos - chunkStart

			// Calculate bit widths based on decompressed position
			lengthBits := maxLengthBits(decompressedSoFar)
			offsetBits := 16 - lengthBits
			maxOffset := 1 << offsetBits
			maxLength := (1 << lengthBits) + 2 // +2 because minimum match length is 3

			// Search for best match in window
			bestLen, bestOff := 0, 0
			searchStart := max(chunkStart, pos-maxOffset)

			for candidate := searchStart; candidate < pos; candidate++ {
				matchLen := 0
				for matchLen < maxLength &&
					pos+matchLen < chunkEnd &&
					data[candidate+matchLen] == data[pos+matchLen] {
					matchLen++
				}
				if matchLen >= 3 && matchLen > bestLen {
					bestLen = matchLen
					bestOff = pos - candidate
				}
			}

			if bestLen >= 3 {
				// Copy token
				flagByte |= 1 << bitIdx
				offsetEnc := uint16(bestOff - 1)
				lengthEnc := uint16(bestLen - 3)
				token := (offsetEnc << uint16(lengthBits)) | lengthEnc
				compressed = binary.LittleEndian.AppendUint16(compressed, token)
				pos += bestLen
			} else {
				// Literal byte
				compressed = append(compressed, data[pos])
				pos++
			}
		}

		compressed[flagByteIdx] = flagByte
	}

	return compressed
}

func maxLengthBits(decompressedSoFar int) int {
	switch {
	case decompressedSoFar <= 0x10:
		return 12
	case decompressedSoFar <= 0x20:
		return 11
	case decompressedSoFar <= 0x40:
		return 10
	case decompressedSoFar <= 0x80:
		return 9
	case decompressedSoFar <= 0x100:
		return 8
	case decompressedSoFar <= 0x200:
		return 7
	case decompressedSoFar <= 0x400:
		return 6
	case decompressedSoFar <= 0x800:
		return 5
	default:
		return 4
	}
}

// Decompress decompresses MS-OVBA 2.4.1 compressed data.
func Decompress(data []byte) ([]byte, error) {
	if len(data) == 0 {
		return nil, errors.New("ovba: empty input")
	}
	if data[0] != 0x01 {
		return nil, fmt.Errorf("ovba: invalid signature byte %#02x", data[0])
	}

	var result []byte
	pos := 1

	for pos < len(data) {
		if pos+2 > len(data) {
			break
		}
		header := binary.LittleEndian.Uint16(data[pos:])
		pos += 2

		chunkSize := int(header&0x0FFF) + 3
		isCompressed := (header >> 15) & 1

		if isCompressed == 0 {
			// Uncompressed chunk: 4096 bytes of raw data
			if pos+4096 > len(data) {
				result = append(result, data[pos:]...)
				break
			}
			result = append(result, data[pos:pos+4096]...)
			pos += 4096
		} else {
			// Compressed chunk
			chunkEnd := pos + chunkSize - 2
			if chunkEnd > len(data) {
				chunkEnd = len(data)
			}
			chunkDecompStart := len(result)

			for pos < chunkEnd {
				if pos >= len(data) {
					break
				}
				flagByte := data[pos]
				pos++

				for bitIdx := 0; bitIdx < 8 && pos < chunkEnd; bitIdx++ {
					if flagByte&(1<<bitIdx) == 0 {
						// Literal
						if pos < len(data) {
							result = append(result, data[pos])
							pos++
						}
					} else {
						// Copy token
						if pos+2 > len(data) {
							break
						}
						token := binary.LittleEndian.Uint16(data[pos:])
						pos += 2

						decompSoFar := len(result) - chunkDecompStart
						lengthBits := maxLengthBits(decompSoFar)

						length := int(token&((1<<lengthBits)-1)) + 3
						offset := int(token>>lengthBits) + 1

						srcStart := len(result) - offset
						for i := range length {
							if srcStart+i < len(result) {
								result = append(result, result[srcStart+i])
							}
						}
					}
				}
			}
		}
	}

	return result, nil
}
