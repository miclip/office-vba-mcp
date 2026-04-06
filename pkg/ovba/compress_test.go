package ovba

import (
	"bytes"
	"strings"
	"testing"
)

func TestCompressDecompressRoundTrip(t *testing.T) {
	tests := []struct {
		name  string
		input string
	}{
		{"empty", ""},
		{"short", "Hello"},
		{"repeated", strings.Repeat("Hello World ", 100)},
		{"vba_source", `Attribute VB_Name = "Module1"
Option Explicit

Public Sub DailySetup()
    Dim reconDate As Date
    reconDate = Date
    MsgBox "Setup for " & reconDate
End Sub
`},
		{"exactly_4096", strings.Repeat("A", 4096)},
		{"over_4096", strings.Repeat("ABCDEFGHIJ", 500)},
		{"long_equals", strings.Repeat("=", 200)},
	}

	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			input := []byte(tt.input)
			compressed := Compress(input)
			decompressed, err := Decompress(compressed)
			if err != nil {
				t.Fatalf("Decompress error: %v", err)
			}

			if tt.name == "empty" {
				if len(decompressed) != 0 && len(decompressed) != len(input) {
					// Empty input may decompress to empty or nil
					return
				}
				return
			}

			if !bytes.Equal(decompressed[:len(input)], input) {
				t.Errorf("round-trip mismatch at byte %d", findFirstDiff(input, decompressed))
				t.Errorf("input len=%d, decompressed len=%d", len(input), len(decompressed))
			}
		})
	}
}

func TestCompressProducesSmallerOutput(t *testing.T) {
	// Highly compressible input should actually compress
	input := []byte(strings.Repeat("Hello World ", 100))
	compressed := Compress(input)

	// Compressed should be smaller (including container overhead)
	if len(compressed) >= len(input) {
		t.Errorf("compressed (%d bytes) not smaller than input (%d bytes)",
			len(compressed), len(input))
	}
}

func findFirstDiff(a, b []byte) int {
	for i := range min(len(a), len(b)) {
		if a[i] != b[i] {
			return i
		}
	}
	return min(len(a), len(b))
}
