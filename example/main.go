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

	// 添加表格
	table := doc.AddTable(2, 3)
	table.SetCell(0, 0, "Name")
	table.SetCell(0, 1, "Age")
	table.SetCell(0, 2, "City")
	table.SetCell(1, 0, "John")
	table.SetCell(1, 1, "30")
	table.SetCell(1, 2, "New York")

	// 添加批注
	doc.AddComment("Author", "This is a sample comment")

	// 设置元数据
	doc.SetMetadata(docx.Metadata{
		Title:    "Sample Document",
		Author:   "Test User",
		Subject:  "Testing",
		Keywords: "go,docx,test",
	})

	// 保存文档
	err := doc.Save("output.docx")
	if err != nil {
		log.Fatal(err)
	}
	fmt.Println("Document saved to output.docx")

	// 读取文档
	doc2, err := docx.Open("output.docx")
	if err != nil {
		log.Fatal(err)
	}

	// 输出文本内容
	fmt.Println("\nDocument content:")
	fmt.Println(doc2.Text())

	// 输出元数据
	meta := doc2.Metadata()
	fmt.Printf("Title: %s\n", meta.Title)
	fmt.Printf("Author: %s\n", meta.Author)
	fmt.Printf("Subject: %s\n", meta.Subject)
	fmt.Printf("Keywords: %s\n", meta.Keywords)

	// 输出批注
	fmt.Println("\nComments:")
	for _, c := range doc2.Comments() {
		fmt.Printf("  [%s] %s\n", c.Author, c.Text)
	}

	// 转换为纯文本
	text, err := docx.ToText("output.docx")
	if err != nil {
		log.Fatal(err)
	}
	fmt.Println("\nPlain text:", text)
}
