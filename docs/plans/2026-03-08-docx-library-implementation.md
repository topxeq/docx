# Docx Go 库实现计划

> **For Claude:** REQUIRED SUB-SKILL: Use superpowers:executing-plans to implement this plan task-by-task.

**Goal:** 用 Go 标准库实现 docx 文件处理库，提供简洁的函数式 API

**Architecture:** 基于 archive/zip 和 encoding/xml 解析 docx 内部结构，通过 Document 结构体管理状态

**Tech Stack:** Go 1.21+, 标准库 (archive/zip, encoding/xml, io, bytes)

---

## 阶段 1: 项目初始化

### Task 1: 初始化 Go 模块

**Files:**
- Create: `/mnt1/aiprjs/docx/go.mod`

**Step 1: 创建 go.mod 文件**

```bash
cd /mnt1/aiprjs/docx && go mod init github.com/topxeq/docx
```

**Step 2: 验证模块初始化**

```bash
cat /mnt1/aiprjs/docx/go.mod
```

Expected: 包含 `module github.com/topxeq/docx` 和 `go 1.21`

**Step 3: 提交**

```bash
git init && git add go.mod && git commit -m "feat: initialize go module"
```

---

## 阶段 2: 核心结构定义

### Task 2: 创建 docx.go 入口文件

**Files:**
- Create: `/mnt1/aiprjs/docx/docx.go`

**Step 1: 编写包声明和导出函数**

```go
package docx

import (
	"bytes"
	"fmt"
	"io"
	"os"
)

// Open 打开一个 docx 文件
func Open(path string) (*Document, error) {
	data, err := os.ReadFile(path)
	if err != nil {
		return nil, fmt.Errorf("docx: failed to read file: %w", err)
	}
	return OpenFromBytes(data)
}

// OpenFromBytes 从字节切片打开 docx
func OpenFromBytes(data []byte) (*Document, error) {
	doc := &Document{
		data: make(map[string][]byte),
	}
	if err := doc.load(bytes.NewReader(data)); err != nil {
		return nil, fmt.Errorf("docx: failed to parse document: %w", err)
	}
	return doc, nil
}

// ToText 将 docx 文件转换为纯文本
func ToText(path string) (string, error) {
	doc, err := Open(path)
	if err != nil {
		return "", err
	}
	return doc.Text(), nil
}

// New 创建新文档
func New() *Document {
	return &Document{
		data: make(map[string][]byte),
	}
}
```

**Step 2: 提交**

```bash
git add docx.go && git commit -m "feat: add package entry point with Open, OpenFromBytes, ToText, New functions"
```

---

### Task 3: 创建 Document 结构体

**Files:**
- Create: `/mnt1/aiprjs/docx/document.go`

**Step 1: 定义 Document 结构体和相关类型**

```go
package docx

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
)

// Document 表示一个 docx 文档
type Document struct {
	data       map[string][]byte
	document   *DocumentXML
	comments   *CommentsXML
	coreProps  *CorePropsXML
	appProps   *AppPropsXML
	modified   bool
}

// DocumentXML 表示 word/document.xml 的结构
type DocumentXML struct {
	XMLName xml.Name `xml:"w:document"`
	Xmlns   string   `xml:"xmlns:w,attr"`
	Body    Body     `xml:"w:body"`
}

// Body 表示文档主体
type Body struct {
	Paragraphs []ParagraphXML `xml:"w:p"`
	Tables     []TableXML     `xml:"w:tbl"`
}

// ParagraphXML 表示段落
type ParagraphXML struct {
	XMLName xml.Name `xml:"w:p"`
	Runs    []RunXML `xml:"w:r"`
}

// RunXML 表示文本运行
type RunXML struct {
	XMLName xml.Name `xml:"w:r"`
	Text    TextXML  `xml:"w:t"`
}

// TextXML 表示文本内容
type TextXML struct {
	XMLName xml.Name `xml:"w:t"`
	Content string   `xml:",chardata"`
}

// TableXML 表示表格
type TableXML struct {
	XMLName xml.Name `xml:"w:tbl"`
	Rows    []RowXML `xml:"w:tr"`
}

// RowXML 表示表格行
type RowXML struct {
	XMLName xml.Name `xml:"w:tr"`
	Cells   []CellXML `xml:"w:tc"`
}

// CellXML 表示表格单元格
type CellXML struct {
	XMLName    xml.Name    `xml:"w:tc"`
	Paragraphs []ParagraphXML `xml:"w:p"`
}
```

**Step 2: 提交**

```bash
git add document.go && git commit -m "feat: define Document and XML structures"
```

---

## 阶段 3: 读取功能实现

### Task 4: 实现 ZIP 加载功能

**Files:**
- Modify: `/mnt1/aiprjs/docx/document.go`
- Test: `/mnt1/aiprjs/docx/docx_test.go`

**Step 1: 添加 load 方法到 Document**

```go
// load 从 ZIP 读取加载文档
func (d *Document) load(r io.Reader) error {
	// 读取全部数据
	data, err := io.ReadAll(r)
	if err != nil {
		return err
	}

	// 打开 ZIP
	zipReader, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return fmt.Errorf("failed to open zip: %w", err)
	}

	// 读取所有文件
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

	// 解析主文档
	if content, ok := d.data["word/document.xml"]; ok {
		d.document = &DocumentXML{}
		if err := xml.Unmarshal(content, d.document); err != nil {
			return fmt.Errorf("failed to parse document.xml: %w", err)
		}
	}

	// 解析批注
	if content, ok := d.data["word/comments.xml"]; ok {
		d.comments = &CommentsXML{}
		xml.Unmarshal(content, d.comments)
	}

	// 解析元数据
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
```

**Step 2: 编写测试**

```go
func TestOpen(t *testing.T) {
	// 创建测试文件
	doc := New()
	doc.AddParagraph("Hello World")
	data, _ := doc.Bytes()
	
	// 从字节打开
	result, err := OpenFromBytes(data)
	if err != nil {
		t.Fatalf("OpenFromBytes failed: %v", err)
	}
	
	text := result.Text()
	if text != "Hello World" {
		t.Errorf("Expected 'Hello World', got %q", text)
	}
}
```

**Step 3: 运行测试验证失败**

```bash
go test -v -run TestOpen
```

Expected: FAIL (因为 AddParagraph 和 Bytes 还未实现)

**Step 4: 提交**

```bash
git add document.go && git commit -m "feat: implement ZIP loading and XML parsing"
```

---

### Task 5: 实现 Text() 方法

**Files:**
- Modify: `/mnt1/aiprjs/docx/document.go`

**Step 1: 添加 Text 方法**

```go
// Text 返回文档的纯文本内容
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
```

**Step 2: 添加必要导入**

```go
import "strings"
```

**Step 3: 运行测试**

```bash
go test -v -run TestOpen
```

Expected: PASS

**Step 4: 提交**

```bash
git add document.go && git commit -m "feat: implement Text() method for extracting plain text"
```

---

## 阶段 4: 写入功能实现

### Task 6: 实现 AddParagraph 方法

**Files:**
- Modify: `/mnt1/aiprjs/docx/document.go`

**Step 1: 添加 AddParagraph 方法**

```go
// AddParagraph 添加一个新段落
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

// Paragraph 表示文档中的段落
type Paragraph struct {
	doc *Document
	xml *ParagraphXML
}
```

**Step 2: 编写测试**

```go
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
```

**Step 3: 运行测试**

```bash
go test -v -run TestAddParagraph
```

Expected: PASS

**Step 4: 提交**

```bash
git add document.go && git commit -m "feat: implement AddParagraph method"
```

---

### Task 7: 实现 Save 和 SaveAs 方法

**Files:**
- Modify: `/mnt1/aiprjs/docx/document.go`
- Create: `/mnt1/aiprjs/docx/writer.go`

**Step 1: 创建 writer.go**

```go
package docx

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"os"
)

// Save 保存文档到指定路径
func (d *Document) Save(path string) error {
	return d.SaveAs(path)
}

// SaveAs 将文档另存为新文件
func (d *Document) SaveAs(path string) error {
	data, err := d.Bytes()
	if err != nil {
		return err
	}
	return os.WriteFile(path, data, 0644)
}

// Bytes 返回文档的字节表示
func (d *Document) Bytes() ([]byte, error) {
	var buf bytes.Buffer
	
	// 创建 ZIP 写入器
	w := zip.NewWriter(&buf)
	
	// 确保有默认文档结构
	if d.document == nil {
		d.document = &DocumentXML{
			Xmlns: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
			Body:  Body{},
		}
	}
	
	// 写入 [Content_Types].xml
	contentTypes := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`
	f, _ := w.Create("[Content_Types].xml")
	f.Write([]byte(contentTypes))
	
	// 写入 _rels/.rels
	rels := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`
	f, _ = w.Create("_rels/.rels")
	f.Write([]byte(rels))
	
	// 写入 word/document.xml
	docData, err := xml.MarshalIndent(d.document, "", "  ")
	if err != nil {
		return nil, fmt.Errorf("failed to marshal document: %w", err)
	}
	f, _ = w.Create("word/document.xml")
	f.Write(docData)
	
	// 关闭 ZIP
	if err := w.Close(); err != nil {
		return nil, err
	}
	
	return buf.Bytes(), nil
}
```

**Step 2: 编写测试**

```go
func TestSave(t *testing.T) {
	doc := New()
	doc.AddParagraph("Test content")
	
	// 测试 Bytes
	data, err := doc.Bytes()
	if err != nil {
		t.Fatalf("Bytes failed: %v", err)
	}
	
	// 验证可以重新打开
	result, err := OpenFromBytes(data)
	if err != nil {
		t.Fatalf("Re-open failed: %v", err)
	}
	
	text := result.Text()
	if text != "Test content" {
		t.Errorf("Expected 'Test content', got %q", text)
	}
}
```

**Step 3: 运行测试**

```bash
go test -v -run TestSave
```

Expected: PASS

**Step 4: 提交**

```bash
git add writer.go && git commit -m "feat: implement Save, SaveAs, and Bytes methods"
```

---

## 阶段 5: 批注功能实现

### Task 8: 实现批注功能

**Files:**
- Create: `/mnt1/aiprjs/docx/comment.go`
- Modify: `/mnt1/aiprjs/docx/document.go`

**Step 1: 创建 comment.go**

```go
package docx

import (
	"encoding/xml"
	"fmt"
)

// CommentsXML 表示 comments.xml 的结构
type CommentsXML struct {
	XMLName  xml.Name  `xml:"w:comments"`
	Xmlns    string    `xml:"xmlns:w,attr"`
	Comments []CommentXML `xml:"w:comment"`
}

// CommentXML 表示单个批注
type CommentXML struct {
	XMLName xml.Name `xml:"w:comment"`
	ID      string   `xml:"w:id,attr"`
	Author  string   `xml:"w:author,attr"`
	Runs    []RunXML `xml:"w:p/w:r"`
}

// Comment 表示文档中的批注
type Comment struct {
	ID     string
	Author string
	Text   string
}

// AddComment 添加一个批注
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

// Comments 返回所有批注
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
```

**Step 2: 编写测试**

```go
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
}
```

**Step 3: 运行测试**

```bash
go test -v -run TestComments
```

Expected: PASS

**Step 4: 提交**

```bash
git add comment.go && git commit -m "feat: implement AddComment and Comments methods"
```

---

## 阶段 6: 元数据功能实现

### Task 9: 实现元数据功能

**Files:**
- Create: `/mnt1/aiprjs/docx/metadata.go`
- Modify: `/mnt1/aiprjs/docx/document.go`

**Step 1: 创建 metadata.go**

```go
package docx

import (
	"encoding/xml"
	"time"
)

// CorePropsXML 表示 docProps/core.xml 的结构
type CorePropsXML struct {
	XMLName     xml.Name `xml:"cp:coreProperties"`
	XmlnsCp     string   `xml:"xmlns:cp,attr"`
	XmlnsDc     string   `xml:"xmlns:dc,attr"`
	XmlnsDcterms string  `xml:"xmlns:dcterms,attr"`
	Title       string   `xml:"dc:title"`
	Author      string   `xml:"dc:creator"`
	Subject     string   `xml:"dc:subject"`
	Keywords    string   `xml:"cp:keywords"`
	Created     string   `xml:"dcterms:created"`
	Modified    string   `xml:"dcterms:modified"`
}

// AppPropsXML 表示 docProps/app.xml 的结构
type AppPropsXML struct {
	XMLName      xml.Name `xml:"Properties"`
	Xmlns        string   `xml:"xmlns,attr"`
	Company      string   `xml:"Company"`
	Template     string   `xml:"Template"`
	TotalTime    int      `xml:"TotalTime"`
	Pages        int      `xml:"Pages"`
	Words        int      `xml:"Words"`
	Characters   int      `xml:"Characters"`
}

// Metadata 表示文档元数据
type Metadata struct {
	Title    string
	Author   string
	Subject  string
	Keywords string
	Created  time.Time
	Modified time.Time
}

// Metadata 返回文档元数据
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

// SetMetadata 设置文档元数据
func (d *Document) SetMetadata(m Metadata) error {
	d.modified = true
	
	if d.coreProps == nil {
		d.coreProps = &CorePropsXML{
			XmlnsCp:    "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
			XmlnsDc:    "http://purl.org/dc/elements/1.1/",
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
```

**Step 2: 编写测试**

```go
func TestMetadata(t *testing.T) {
	doc := New()
	
	meta := Metadata{
		Title:    "Test Document",
		Author:   "Test Author",
		Subject:  "Test Subject",
		Keywords: "test,docx",
		Created:  time.Now(),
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
}
```

**Step 3: 运行测试**

```bash
go test -v -run TestMetadata
```

Expected: PASS

**Step 4: 提交**

```bash
git add metadata.go && git commit -m "feat: implement Metadata and SetMetadata methods"
```

---

## 阶段 7: 转换功能实现

### Task 10: 实现 ToText 转换功能

**Files:**
- Create: `/mnt1/aiprjs/docx/converter.go`

**Step 1: 创建 converter.go**

```go
package docx

import (
	"strings"
)

// converter 提供文档转换功能

// ToTextBytes 返回文档的纯文本字节
func (d *Document) ToTextBytes() []byte {
	return []byte(d.Text())
}

// extractText 从 XML 中提取纯文本（内部使用）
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
```

**Step 2: 编写测试**

```go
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
```

**Step 3: 运行测试**

```bash
go test -v -run TestToText
```

Expected: PASS

**Step 4: 提交**

```bash
git add converter.go && git commit -m "feat: implement ToTextBytes converter method"
```

---

## 阶段 8: 完善和测试

### Task 11: 添加表格支持

**Files:**
- Modify: `/mnt1/aiprjs/docx/document.go`

**Step 1: 添加 AddTable 方法**

```go
// AddTable 添加一个新表格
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

// Table 表示文档中的表格
type Table struct {
	doc *Document
	xml *TableXML
}

// SetCell 设置单元格内容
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
```

**Step 2: 编写测试**

```go
func TestTable(t *testing.T) {
	doc := New()
	table := doc.AddTable(2, 3)
	table.SetCell(0, 0, "A1")
	table.SetCell(0, 1, "B1")
	table.SetCell(1, 0, "A2")
	
	// 验证表格已添加
	if len(doc.document.Body.Tables) != 1 {
		t.Errorf("Expected 1 table, got %d", len(doc.document.Body.Tables))
	}
}
```

**Step 3: 运行测试**

```bash
go test -v -run TestTable
```

Expected: PASS

**Step 4: 提交**

```bash
git add document.go && git commit -m "feat: implement AddTable and SetCell methods"
```

---

### Task 12: 运行完整测试套件

**Step 1: 运行所有测试**

```bash
go test -v ./...
```

Expected: 所有测试 PASS

**Step 2: 检查测试覆盖率**

```bash
go test -cover ./...
```

Expected: 覆盖率 ≥ 80%

**Step 3: 生成覆盖率报告**

```bash
go test -coverprofile=coverage.out ./... && go tool cover -html=coverage.out
```

---

### Task 13: 创建示例代码

**Files:**
- Create: `/mnt1/aiprjs/docx/example/main.go`

**Step 1: 创建示例文件**

```go
package main

import (
	"fmt"
	"log"
	
	"github.com/topxeq/docx"
)

func main() {
	// 创建新文档
	doc := docx.New()
	
	// 添加段落
	doc.AddParagraph("Hello, World!")
	doc.AddParagraph("This is a test document.")
	
	// 添加批注
	doc.AddComment("Author", "This is a sample comment")
	
	// 设置元数据
	doc.SetMetadata(docx.Metadata{
		Title:  "Sample Document",
		Author: "Test User",
	})
	
	// 保存文档
	err := doc.Save("output.docx")
	if err != nil {
		log.Fatal(err)
	}
	
	// 读取文档
	doc2, err := docx.Open("output.docx")
	if err != nil {
		log.Fatal(err)
	}
	
	// 输出文本内容
	fmt.Println("Document content:")
	fmt.Println(doc2.Text())
	
	// 输出元数据
	meta := doc2.Metadata()
	fmt.Printf("Title: %s\n", meta.Title)
	fmt.Printf("Author: %s\n", meta.Author)
	
	// 输出批注
	fmt.Println("Comments:")
	for _, c := range doc2.Comments() {
		fmt.Printf("  [%s] %s\n", c.Author, c.Text)
	}
	
	// 转换为纯文本
	text, err := docx.ToText("output.docx")
	if err != nil {
		log.Fatal(err)
	}
	fmt.Println("Plain text:", text)
}
```

**Step 2: 运行示例**

```bash
cd example && go run main.go
```

Expected: 成功创建 output.docx 并输出内容

**Step 3: 提交**

```bash
git add example/ && git commit -m "docs: add example code demonstrating library usage"
```

---

## 阶段 9: 文档编写

### Task 14: 创建 README.md

**Files:**
- Create: `/mnt1/aiprjs/docx/README.md`

**Step 1: 创建 README**

```markdown
# Docx

Go 语言编写的 Word (.docx) 文件处理库，仅使用标准库，无外部依赖。

## 特性

- ✅ 读取 docx 文件内容
- ✅ 转换为纯文本
- ✅ 添加和修改段落
- ✅ 添加和修改表格
- ✅ 添加批注
- ✅ 修改文档元数据
- ✅ 保存为新文件

## 安装

```bash
go get github.com/topxeq/docx
```

## 快速开始

### 打开文档

```go
doc, err := docx.Open("document.docx")
if err != nil {
    log.Fatal(err)
}
```

### 读取文本内容

```go
text := doc.Text()
fmt.Println(text)

// 或直接转换文件
text, err := docx.ToText("document.docx")
```

### 创建新文档

```go
doc := docx.New()
doc.AddParagraph("Hello, World!")
doc.Save("output.docx")
```

### 添加表格

```go
table := doc.AddTable(3, 3)
table.SetCell(0, 0, "Header 1")
table.SetCell(0, 1, "Header 2")
```

### 添加批注

```go
doc.AddComment("Author", "This is a comment")
comments := doc.Comments()
```

### 修改元数据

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

## API 参考

### 函数

- `Open(path string) (*Document, error)` - 打开 docx 文件
- `OpenFromBytes(data []byte) (*Document, error)` - 从字节打开
- `ToText(path string) (string, error)` - 转换为纯文本
- `New() *Document` - 创建新文档

### Document 方法

- `Save(path string) error` - 保存文档
- `SaveAs(path string) error` - 另存为
- `Bytes() ([]byte, error)` - 获取字节数据
- `Text() string` - 获取纯文本
- `AddParagraph(text string) *Paragraph` - 添加段落
- `AddTable(rows, cols int) *Table` - 添加表格
- `AddComment(author, text string) error` - 添加批注
- `Comments() []Comment` - 获取所有批注
- `Metadata() Metadata` - 获取元数据
- `SetMetadata(m Metadata) error` - 设置元数据

## 示例

查看 `example/` 目录获取完整示例。

## License

MIT
```

**Step 2: 提交**

```bash
git add README.md && git commit -m "docs: add comprehensive README with usage examples"
```

---

### Task 15: 添加 Godoc 注释

**Files:**
- Modify: `/mnt1/aiprjs/docx/*.go`

**Step 1: 确保所有导出函数和类型有完整注释**

检查以下文件：
- `docx.go` - 包声明和导出函数
- `document.go` - Document 结构体和方法
- `writer.go` - 保存相关函数
- `comment.go` - 批注相关类型和函数
- `metadata.go` - 元数据相关类型和函数
- `converter.go` - 转换相关函数

**Step 2: 验证 Godoc**

```bash
go doc github.com/topxeq/docx
```

**Step 3: 提交**

```bash
git add *.go && git commit -m "docs: add comprehensive Godoc comments"
```

---

## 阶段 10: 最终验证

### Task 16: 运行最终验证

**Step 1: 运行所有测试**

```bash
go test -v -race ./...
```

Expected: 所有测试通过，无竞态条件

**Step 2: 检查代码格式**

```bash
gofmt -l .
```

Expected: 无输出（所有文件格式正确）

**Step 3: 运行 go vet**

```bash
go vet ./...
```

Expected: 无警告

**Step 4: 验证构建**

```bash
go build ./...
```

Expected: 成功构建

---

## 完成检查清单

- [ ] 所有核心功能实现
- [ ] 单元测试覆盖率 ≥ 80%
- [ ] README 文档完整
- [ ] Godoc 注释完整
- [ ] 示例代码可用
- [ ] 代码格式正确
- [ ] go vet 无警告
- [ ] 可以成功构建
