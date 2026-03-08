# Docx

[中文](README_CN.md) | **English**

A lightweight, zero-dependency Go library for reading and writing Microsoft Word (.docx) files using only the standard library.

## Features

- ✅ Read docx file content
- ✅ Convert to plain text
- ✅ Add and modify paragraphs
- ✅ Add and modify tables
- ✅ Add comments
- ✅ Modify document metadata
- ✅ Save as new file

## Installation

```bash
go get github.com/topxeq/docx
```

## Quick Start

### Open a Document

```go
doc, err := docx.Open("document.docx")
if err != nil {
    log.Fatal(err)
}
```

### Read Text Content

```go
text := doc.Text()
fmt.Println(text)

// Or convert file directly
text, err := docx.ToText("document.docx")
```

### Create a New Document

```go
doc := docx.New()
doc.AddParagraph("Hello, World!")
doc.Save("output.docx")
```

### Add a Table

```go
table := doc.AddTable(3, 3)
table.SetCell(0, 0, "Header 1")
table.SetCell(0, 1, "Header 2")
table.SetCell(1, 0, "Data 1")
```

### Add Comments

```go
doc.AddComment("Author", "This is a comment")
comments := doc.Comments()
```

### Modify Metadata

```go
doc.SetMetadata(docx.Metadata{
    Title:    "My Document",
    Author:   "John Doe",
    Subject:  "Test",
    Keywords: "go,docx",
})

meta := doc.Metadata()
fmt.Println(meta.Title)
```

## API Reference

### Functions

| Function | Description |
|----------|-------------|
| `Open(path string) (*Document, error)` | Open a docx file |
| `OpenFromBytes(data []byte) (*Document, error)` | Open from byte slice |
| `ToText(path string) (string, error)` | Convert to plain text |
| `New() *Document` | Create a new document |

### Document Methods

| Method | Description |
|--------|-------------|
| `Save(path string) error` | Save document |
| `SaveAs(path string) error` | Save as new file |
| `Bytes() ([]byte, error)` | Get byte data |
| `Text() string` | Get plain text |
| `ToTextBytes() []byte` | Get plain text bytes |
| `AddParagraph(text string) *Paragraph` | Add paragraph |
| `AddTable(rows, cols int) *Table` | Add table |
| `SetCell(row, col int, text string)` | Set cell content |
| `AddComment(author, text string) error` | Add comment |
| `Comments() []Comment` | Get all comments |
| `Metadata() Metadata` | Get metadata |
| `SetMetadata(m Metadata) error` | Set metadata |

### Data Structures

```go
type Metadata struct {
    Title    string
    Author   string
    Subject  string
    Keywords string
    Created  time.Time
    Modified time.Time
}

type Comment struct {
    ID     string
    Author string
    Text   string
}
```

## Example

See `example/` directory for complete examples.

Run the example:

```bash
cd example
go run main.go
```

## Project Structure

```
docx/
├── docx.go          # Package entry point
├── document.go      # Document structure
├── writer.go        # Save functionality
├── comment.go       # Comment handling
├── metadata.go      # Metadata handling
├── converter.go     # Conversion functionality
├── docx_test.go     # Unit tests
├── example/         # Example code
└── README.md        # This file
```

## License

MIT
