package docx

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"strings"
)

// Document represents a Word document.
type Document struct {
	data      map[string][]byte
	document  *DocumentXML
	comments  *CommentsXML
	coreProps *CorePropsXML
	appProps  *AppPropsXML
	modified  bool
}

// DocumentXML represents the structure of word/document.xml.
type DocumentXML struct {
	XMLName xml.Name `xml:"document"`
	Xmlns   string   `xml:"xmlns:w,attr"`
	Body    Body     `xml:"body"`
}

// Body represents the document body.
type Body struct {
	Paragraphs []ParagraphXML `xml:"p"`
	Tables     []TableXML     `xml:"tbl"`
}

// ParagraphXML represents a paragraph in the document.
type ParagraphXML struct {
	XMLName xml.Name `xml:"p"`
	Runs    []RunXML `xml:"r"`
}

// RunXML represents a text run within a paragraph.
type RunXML struct {
	XMLName xml.Name `xml:"r"`
	Text    TextXML  `xml:"t"`
}

// TextXML represents text content.
type TextXML struct {
	XMLName xml.Name `xml:"t"`
	Content string   `xml:",chardata"`
}

// TableXML represents a table in the document.
type TableXML struct {
	XMLName xml.Name `xml:"tbl"`
	Rows    []RowXML `xml:"tr"`
}

// RowXML represents a table row.
type RowXML struct {
	XMLName xml.Name  `xml:"tr"`
	Cells   []CellXML `xml:"tc"`
}

// CellXML represents a table cell.
type CellXML struct {
	XMLName    xml.Name       `xml:"tc"`
	Paragraphs []ParagraphXML `xml:"p"`
}

// load loads a document from a ZIP reader.
func (d *Document) load(r io.Reader) error {
	data, err := io.ReadAll(r)
	if err != nil {
		return err
	}

	zipReader, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return fmt.Errorf("failed to open zip: %w", err)
	}

	for _, f := range zipReader.File {
		rc, err := f.Open()
		if err != nil {
			continue
		}
		content, err := io.ReadAll(rc)
		rc.Close()
		if err != nil {
			continue
		}
		d.data[f.Name] = content
	}

	if content, ok := d.data["word/document.xml"]; ok {
		d.document = &DocumentXML{}
		if err := xml.Unmarshal(content, d.document); err != nil {
			return fmt.Errorf("failed to parse document.xml: %w", err)
		}
	}

	if content, ok := d.data["word/comments.xml"]; ok {
		d.comments = &CommentsXML{}
		xml.Unmarshal(content, d.comments)
	}

	if content, ok := d.data["docProps/core.xml"]; ok {
		d.coreProps = &CorePropsXML{}
		xml.Unmarshal(content, d.coreProps)
	}

	if content, ok := d.data["docProps/app.xml"]; ok {
		d.appProps = &AppPropsXML{}
		xml.Unmarshal(content, d.appProps)
	}

	return nil
}

// Text returns the plain text content of the document.
func (d *Document) Text() string {
	if d.document == nil {
		return ""
	}

	var buf bytes.Buffer
	for _, p := range d.document.Body.Paragraphs {
		for _, r := range p.Runs {
			buf.WriteString(r.Text.Content)
		}
		buf.WriteString("\n")
	}
	return strings.TrimSuffix(buf.String(), "\n")
}

// AddParagraph adds a new paragraph to the document.
func (d *Document) AddParagraph(text string) *Paragraph {
	d.modified = true

	if d.document == nil {
		d.document = &DocumentXML{
			Xmlns: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
			Body:  Body{},
		}
	}

	para := ParagraphXML{
		Runs: []RunXML{
			{
				Text: TextXML{
					Content: text,
				},
			},
		},
	}

	d.document.Body.Paragraphs = append(d.document.Body.Paragraphs, para)
	return &Paragraph{doc: d, xml: &para}
}

// Paragraph represents a paragraph in the document.
type Paragraph struct {
	doc *Document
	xml *ParagraphXML
}

// AddTable adds a new table with the specified number of rows and columns.
func (d *Document) AddTable(rows, cols int) *Table {
	d.modified = true

	if d.document == nil {
		d.document = &DocumentXML{
			Xmlns: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
			Body:  Body{},
		}
	}

	table := TableXML{}
	for i := 0; i < rows; i++ {
		row := RowXML{}
		for j := 0; j < cols; j++ {
			cell := CellXML{
				Paragraphs: []ParagraphXML{
					{Runs: []RunXML{{Text: TextXML{Content: ""}}}},
				},
			}
			row.Cells = append(row.Cells, cell)
		}
		table.Rows = append(table.Rows, row)
	}

	d.document.Body.Tables = append(d.document.Body.Tables, table)
	return &Table{doc: d, xml: &table}
}

// Table represents a table in the document.
type Table struct {
	doc *Document
	xml *TableXML
}

// SetCell sets the content of a table cell.
func (t *Table) SetCell(row, col int, text string) {
	if row < 0 || row >= len(t.xml.Rows) {
		return
	}
	if col < 0 || col >= len(t.xml.Rows[row].Cells) {
		return
	}
	cell := &t.xml.Rows[row].Cells[col]
	if len(cell.Paragraphs) > 0 && len(cell.Paragraphs[0].Runs) > 0 {
		cell.Paragraphs[0].Runs[0].Text.Content = text
	}
}
