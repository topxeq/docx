// Package docx provides a simple API for reading and writing Microsoft Word (.docx) files.
// It uses only Go standard library with no external dependencies.
package docx

import (
	"bytes"
	"fmt"
	"os"
)

// Open opens a docx file from the given path.
func Open(path string) (*Document, error) {
	data, err := os.ReadFile(path)
	if err != nil {
		return nil, fmt.Errorf("docx: failed to read file: %w", err)
	}
	return OpenFromBytes(data)
}

// OpenFromBytes opens a docx file from a byte slice.
func OpenFromBytes(data []byte) (*Document, error) {
	doc := &Document{
		data: make(map[string][]byte),
	}
	if err := doc.load(bytes.NewReader(data)); err != nil {
		return nil, fmt.Errorf("docx: failed to parse document: %w", err)
	}
	return doc, nil
}

// ToText converts a docx file to plain text.
func ToText(path string) (string, error) {
	doc, err := Open(path)
	if err != nil {
		return "", err
	}
	return doc.Text(), nil
}

// New creates a new empty document.
func New() *Document {
	return &Document{
		data: make(map[string][]byte),
	}
}
