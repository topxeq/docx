package docx

import (
	"encoding/xml"
	"fmt"
)

// CommentsXML represents the structure of word/comments.xml.
type CommentsXML struct {
	XMLName  xml.Name     `xml:"w:comments"`
	Xmlns    string       `xml:"xmlns:w,attr"`
	Comments []CommentXML `xml:"w:comment"`
}

// CommentXML represents a single comment.
type CommentXML struct {
	XMLName xml.Name `xml:"w:comment"`
	ID      string   `xml:"w:id,attr"`
	Author  string   `xml:"w:author,attr"`
	Runs    []RunXML `xml:"w:p/w:r"`
}

// Comment represents a comment in the document.
type Comment struct {
	ID     string
	Author string
	Text   string
}

// AddComment adds a new comment to the document.
func (d *Document) AddComment(author, text string) error {
	d.modified = true

	if d.comments == nil {
		d.comments = &CommentsXML{
			Xmlns: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
		}
	}

	comment := CommentXML{
		ID:     fmt.Sprintf("%d", len(d.comments.Comments)),
		Author: author,
		Runs: []RunXML{
			{
				Text: TextXML{Content: text},
			},
		},
	}

	d.comments.Comments = append(d.comments.Comments, comment)
	return nil
}

// Comments returns all comments in the document.
func (d *Document) Comments() []Comment {
	if d.comments == nil {
		return nil
	}

	result := make([]Comment, 0, len(d.comments.Comments))
	for _, c := range d.comments.Comments {
		var text string
		for _, r := range c.Runs {
			text += r.Text.Content
		}
		result = append(result, Comment{
			ID:     c.ID,
			Author: c.Author,
			Text:   text,
		})
	}
	return result
}
