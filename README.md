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
table.SetCell(1, 0, "Data 1")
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

| 函数 | 说明 |
|------|------|
| `Open(path string) (*Document, error)` | 打开 docx 文件 |
| `OpenFromBytes(data []byte) (*Document, error)` | 从字节打开 |
| `ToText(path string) (string, error)` | 转换为纯文本 |
| `New() *Document` | 创建新文档 |

### Document 方法

| 方法 | 说明 |
|------|------|
| `Save(path string) error` | 保存文档 |
| `SaveAs(path string) error` | 另存为 |
| `Bytes() ([]byte, error)` | 获取字节数据 |
| `Text() string` | 获取纯文本 |
| `ToTextBytes() []byte` | 获取纯文本字节 |
| `AddParagraph(text string) *Paragraph` | 添加段落 |
| `AddTable(rows, cols int) *Table` | 添加表格 |
| `SetCell(row, col int, text string)` | 设置单元格内容 |
| `AddComment(author, text string) error` | 添加批注 |
| `Comments() []Comment` | 获取所有批注 |
| `Metadata() Metadata` | 获取元数据 |
| `SetMetadata(m Metadata) error` | 设置元数据 |

### 数据结构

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

## 示例

查看 `example/` 目录获取完整示例。

运行示例：

```bash
cd example
go run main.go
```

## 项目结构

```
docx/
├── docx.go          # 包入口
├── document.go      # Document 结构体
├── writer.go        # 保存功能
├── reader.go        # 读取功能（集成在 document.go）
├── comment.go       # 批注处理
├── metadata.go      # 元数据处理
├── converter.go     # 转换功能
├── docx_test.go     # 单元测试
├── example/         # 示例代码
└── README.md        # 本文档
```

## License

MIT
