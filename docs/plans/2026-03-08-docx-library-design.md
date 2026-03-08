# Docx Go 库设计文档

**日期**: 2026-03-08  
**目标**: 用 Go 标准库实现 docx 文件处理库

---

## 1. 概述

本库提供简洁的函数式 API，用于处理 Microsoft Word (.docx) 文件。完全使用 Go 标准库实现，无外部依赖。

## 2. API 设计

### 2.1 核心函数

```go
// 打开文档
func Open(path string) (*Document, error)

// 从字节切片打开
func OpenFromBytes(data []byte) (*Document, error)

// 转换为纯文本
func ToText(path string) (string, error)

// 创建新文档
func New() *Document
```

### 2.2 Document 结构体方法

```go
type Document struct {
    // 内部字段
}

func (d *Document) Save(path string) error
func (d *Document) SaveAs(path string) error
func (d *Document) Bytes() ([]byte, error)

// 内容读取
func (d *Document) Text() string
func (d *Document) Paragraphs() []Paragraph

// 内容修改
func (d *Document) AddParagraph(text string) *Paragraph
func (d *Document) AddTable(rows, cols int) *Table

// 批注
func (d *Document) AddComment(author, text string) error
func (d *Document) Comments() []Comment

// 元数据
func (d *Document) Metadata() Metadata
func (d *Document) SetMetadata(m Metadata) error
```

## 3. 架构设计

### 3.1 文件结构

```
/mnt1/aiprjs/docx/
├── docx.go          # 包入口，导出核心函数
├── document.go      # Document 结构体及核心方法
├── reader.go        # 解析 docx 内部 XML
├── writer.go        # 生成 docx 文件
├── converter.go     # 文本转换功能
├── comment.go       # 批注处理
├── metadata.go      # 元数据处理
├── paragraph.go     # 段落结构
├── table.go         # 表格结构
├── testdata/        # 测试用 docx 文件
├── example/         # 示例代码
└── *_test.go        # 单元测试
```

### 3.2 docx 内部结构

docx 文件是 ZIP 压缩包，包含：

```
[Content_Types].xml
_rels/.rels
word/
    document.xml      # 主文档内容
    styles.xml        # 样式定义
    comments.xml      # 批注
    header.xml        # 页眉
    footer.xml        # 页脚
docProps/
    core.xml          # 核心元数据
    app.xml           # 应用元数据
```

### 3.3 数据流

```
读取流程:
ZIP → 解压 → 解析 XML → Document 结构体

写入流程:
Document 结构体 → 生成 XML → 打包为 ZIP
```

## 4. 核心实现要点

### 4.1 XML 处理

使用 `encoding/xml` 的 `Marshal`/`Unmarshal` 进行序列化：

```go
type DocumentXml struct {
    XMLName xml.Name `xml:"w:document"`
    Body    Body     `xml:"w:body"`
}

type Body struct {
    Paragraphs []ParagraphXml `xml:"w:p"`
    Tables     []TableXml     `xml:"w:tbl"`
}
```

### 4.2 ZIP 处理

使用 `archive/zip`：

```go
// 读取
r, _ := zip.OpenReader(path)
for _, f := range r.File {
    rc, _ := f.Open()
    // 读取文件内容
}

// 写入
w := zip.NewWriter(buf)
fw, _ := w.Create("word/document.xml")
// 写入内容
w.Close()
```

### 4.3 命名空间处理

Word XML 使用多个命名空间，需要正确声明：

```xml
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
```

## 5. 错误处理

所有函数返回 `(T, error)`，错误类型包括：

- `ErrInvalidDocx` - 无效的 docx 文件
- `ErrFileNotFound` - 文件不存在
- `ErrXMLParse` - XML 解析失败
- `ErrZIP` - ZIP 处理失败

## 6. 测试策略

### 6.1 单元测试

- 每个核心函数独立测试
- 使用 `testdata/` 中的真实 docx 文件

### 6.2 测试用例

1. 打开有效/无效 docx 文件
2. 读取文本内容
3. 添加段落并保存
4. 添加/读取批注
5. 修改元数据
6. 转换为纯文本

### 6.3 覆盖率目标

- 行覆盖率 ≥ 80%
- 核心功能 100% 覆盖

## 7. 验收标准

- [ ] Open/Save 基本功能正常
- [ ] 文本读取正确
- [ ] 添加段落功能正常
- [ ] 批注功能正常
- [ ] 元数据读写正常
- [ ] ToText 转换正常
- [ ] 单元测试通过
- [ ] README 文档完整

## 8. 后续扩展

- 样式管理
- 图片处理
- 表格高级操作
- 页眉页脚处理
- 文档合并/拆分
