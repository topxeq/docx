package docx

import (
	"encoding/xml"
	"time"
)

// CorePropsXML represents the structure of docProps/core.xml.
type CorePropsXML struct {
	XMLName      xml.Name `xml:"cp:coreProperties"`
	XmlnsCp      string   `xml:"xmlns:cp,attr"`
	XmlnsDc      string   `xml:"xmlns:dc,attr"`
	XmlnsDcterms string   `xml:"xmlns:dcterms,attr"`
	Title        string   `xml:"dc:title"`
	Author       string   `xml:"dc:creator"`
	Subject      string   `xml:"dc:subject"`
	Keywords     string   `xml:"cp:keywords"`
	Created      string   `xml:"dcterms:created"`
	Modified     string   `xml:"dcterms:modified"`
}

// AppPropsXML represents the structure of docProps/app.xml.
type AppPropsXML struct {
	XMLName    xml.Name `xml:"Properties"`
	Xmlns      string   `xml:"xmlns,attr"`
	Company    string   `xml:"Company"`
	Template   string   `xml:"Template"`
	TotalTime  int      `xml:"TotalTime"`
	Pages      int      `xml:"Pages"`
	Words      int      `xml:"Words"`
	Characters int      `xml:"Characters"`
}

// Metadata represents document metadata.
type Metadata struct {
	Title    string
	Author   string
	Subject  string
	Keywords string
	Created  time.Time
	Modified time.Time
}

// Metadata returns the document metadata.
func (d *Document) Metadata() Metadata {
	var meta Metadata
	if d.coreProps != nil {
		meta.Title = d.coreProps.Title
		meta.Author = d.coreProps.Author
		meta.Subject = d.coreProps.Subject
		meta.Keywords = d.coreProps.Keywords
		if d.coreProps.Created != "" {
			meta.Created, _ = time.Parse(time.RFC3339, d.coreProps.Created)
		}
		if d.coreProps.Modified != "" {
			meta.Modified, _ = time.Parse(time.RFC3339, d.coreProps.Modified)
		}
	}
	return meta
}

// SetMetadata sets the document metadata.
func (d *Document) SetMetadata(m Metadata) error {
	d.modified = true

	if d.coreProps == nil {
		d.coreProps = &CorePropsXML{
			XmlnsCp:      "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
			XmlnsDc:      "http://purl.org/dc/elements/1.1/",
			XmlnsDcterms: "http://purl.org/dc/terms/",
		}
	}

	d.coreProps.Title = m.Title
	d.coreProps.Author = m.Author
	d.coreProps.Subject = m.Subject
	d.coreProps.Keywords = m.Keywords
	d.coreProps.Created = m.Created.Format(time.RFC3339)
	d.coreProps.Modified = time.Now().Format(time.RFC3339)

	return nil
}
