package docx

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"os"
)

// Save saves the document to the specified path.
func (d *Document) Save(path string) error {
	return d.SaveAs(path)
}

// SaveAs saves the document as a new file.
func (d *Document) SaveAs(path string) error {
	data, err := d.Bytes()
	if err != nil {
		return err
	}
	return os.WriteFile(path, data, 0644)
}

// Bytes returns the byte representation of the document as a valid docx file.
func (d *Document) Bytes() ([]byte, error) {
	var buf bytes.Buffer

	w := zip.NewWriter(&buf)

	if d.document == nil {
		d.document = &DocumentXML{
			Xmlns: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
			Body:  Body{},
		}
	}

	contentTypes := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`
	f, _ := w.Create("[Content_Types].xml")
	f.Write([]byte(contentTypes))

	rels := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`
	f, _ = w.Create("_rels/.rels")
	f.Write([]byte(rels))

	docData, err := xml.MarshalIndent(d.document, "", "  ")
	if err != nil {
		return nil, fmt.Errorf("failed to marshal document: %w", err)
	}
	f, _ = w.Create("word/document.xml")
	f.Write(docData)

	if err := w.Close(); err != nil {
		return nil, err
	}

	return buf.Bytes(), nil
}
