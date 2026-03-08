package docx

import (
	"strings"
)

// ToTextBytes returns the plain text content of the document as bytes.
func (d *Document) ToTextBytes() []byte {
	return []byte(d.Text())
}

// extractText extracts plain text from XML paragraphs (internal use).
func extractText(paragraphs []ParagraphXML) string {
	var buf strings.Builder
	for _, p := range paragraphs {
		for _, r := range p.Runs {
			buf.WriteString(r.Text.Content)
		}
		buf.WriteString("\n")
	}
	return strings.TrimSuffix(buf.String(), "\n")
}
