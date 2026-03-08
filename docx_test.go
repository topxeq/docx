package docx

import (
	"strings"
	"testing"
	"time"
)

func TestOpenFromBytes(t *testing.T) {
	doc := New()
	doc.AddParagraph("Hello World")
	data, err := doc.Bytes()
	if err != nil {
		t.Fatalf("Bytes failed: %v", err)
	}

	result, err := OpenFromBytes(data)
	if err != nil {
		t.Fatalf("OpenFromBytes failed: %v", err)
	}

	text := result.Text()
	if text != "Hello World" {
		t.Errorf("Expected 'Hello World', got %q", text)
	}
}

func TestAddParagraph(t *testing.T) {
	doc := New()
	doc.AddParagraph("First paragraph")
	doc.AddParagraph("Second paragraph")

	text := doc.Text()
	expected := "First paragraph\nSecond paragraph"
	if text != expected {
		t.Errorf("Expected %q, got %q", expected, text)
	}
}

func TestSave(t *testing.T) {
	doc := New()
	doc.AddParagraph("Test content")

	data, err := doc.Bytes()
	if err != nil {
		t.Fatalf("Bytes failed: %v", err)
	}

	result, err := OpenFromBytes(data)
	if err != nil {
		t.Fatalf("Re-open failed: %v", err)
	}

	text := result.Text()
	if text != "Test content" {
		t.Errorf("Expected 'Test content', got %q", text)
	}
}

func TestComments(t *testing.T) {
	doc := New()
	doc.AddParagraph("Some text")

	err := doc.AddComment("John", "This is a comment")
	if err != nil {
		t.Fatalf("AddComment failed: %v", err)
	}

	comments := doc.Comments()
	if len(comments) != 1 {
		t.Fatalf("Expected 1 comment, got %d", len(comments))
	}

	if comments[0].Author != "John" {
		t.Errorf("Expected author 'John', got %q", comments[0].Author)
	}

	if comments[0].Text != "This is a comment" {
		t.Errorf("Expected text 'This is a comment', got %q", comments[0].Text)
	}
}

func TestMetadata(t *testing.T) {
	doc := New()

	now := time.Now()
	meta := Metadata{
		Title:    "Test Document",
		Author:   "Test Author",
		Subject:  "Test Subject",
		Keywords: "test,docx",
		Created:  now,
	}

	err := doc.SetMetadata(meta)
	if err != nil {
		t.Fatalf("SetMetadata failed: %v", err)
	}

	result := doc.Metadata()
	if result.Title != "Test Document" {
		t.Errorf("Expected title 'Test Document', got %q", result.Title)
	}
	if result.Author != "Test Author" {
		t.Errorf("Expected author 'Test Author', got %q", result.Author)
	}
	if result.Subject != "Test Subject" {
		t.Errorf("Expected subject 'Test Subject', got %q", result.Subject)
	}
	if result.Keywords != "test,docx" {
		t.Errorf("Expected keywords 'test,docx', got %q", result.Keywords)
	}
}

func TestToText(t *testing.T) {
	doc := New()
	doc.AddParagraph("Line 1")
	doc.AddParagraph("Line 2")

	text := doc.Text()
	expected := "Line 1\nLine 2"
	if text != expected {
		t.Errorf("Expected %q, got %q", expected, text)
	}

	bytes := doc.ToTextBytes()
	if string(bytes) != expected {
		t.Errorf("Expected %q, got %q", expected, string(bytes))
	}
}

func TestTable(t *testing.T) {
	doc := New()
	table := doc.AddTable(2, 3)
	table.SetCell(0, 0, "A1")
	table.SetCell(0, 1, "B1")
	table.SetCell(1, 0, "A2")

	if len(doc.document.Body.Tables) != 1 {
		t.Errorf("Expected 1 table, got %d", len(doc.document.Body.Tables))
	}

	if len(doc.document.Body.Tables[0].Rows) != 2 {
		t.Errorf("Expected 2 rows, got %d", len(doc.document.Body.Tables[0].Rows))
	}

	if len(doc.document.Body.Tables[0].Rows[0].Cells) != 3 {
		t.Errorf("Expected 3 columns, got %d", len(doc.document.Body.Tables[0].Rows[0].Cells))
	}

	cellText := doc.document.Body.Tables[0].Rows[0].Cells[0].Paragraphs[0].Runs[0].Text.Content
	if cellText != "A1" {
		t.Errorf("Expected cell A1 to contain 'A1', got %q", cellText)
	}
}

func TestToTextFunction(t *testing.T) {
	doc := New()
	doc.AddParagraph("Test line")

	tmpfile := t.TempDir() + "/test.docx"
	if err := doc.Save(tmpfile); err != nil {
		t.Fatalf("Save failed: %v", err)
	}

	text, err := ToText(tmpfile)
	if err != nil {
		t.Fatalf("ToText failed: %v", err)
	}

	if text != "Test line" {
		t.Errorf("Expected 'Test line', got %q", text)
	}
}

func TestOpenNotFound(t *testing.T) {
	_, err := Open("/nonexistent/file.docx")
	if err == nil {
		t.Error("Expected error for nonexistent file, got nil")
	}
}

func TestMultipleParagraphs(t *testing.T) {
	doc := New()
	for i := 1; i <= 5; i++ {
		doc.AddParagraph("Paragraph " + string(rune('0'+i)))
	}

	lines := strings.Split(doc.Text(), "\n")
	if len(lines) != 5 {
		t.Errorf("Expected 5 lines, got %d", len(lines))
	}
}

func TestMultipleComments(t *testing.T) {
	doc := New()
	doc.AddComment("Author1", "Comment 1")
	doc.AddComment("Author2", "Comment 2")
	doc.AddComment("Author3", "Comment 3")

	comments := doc.Comments()
	if len(comments) != 3 {
		t.Errorf("Expected 3 comments, got %d", len(comments))
	}

	if comments[0].Author != "Author1" || comments[1].Author != "Author2" || comments[2].Author != "Author3" {
		t.Error("Comment authors mismatch")
	}
}
