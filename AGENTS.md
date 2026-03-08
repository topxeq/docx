# 项目根目录说明

本项目所有文件或子目录都必须在 `/mnt1/aiprjs/docx` 根目录下创建。

## 目录结构

```
/mnt1/aiprjs/docx/          # 项目根目录
├── AGENTS.md               # 代理配置文件
├── task.md                 # 任务说明
├── go.mod                  # Go 模块定义
├── *.go                    # Go 源代码文件
├── testdata/               # 测试数据目录
├── example/                # 示例代码目录
└── ...                     # 其他文件或子目录
```

## 重要规则

1. 所有新创建的文件必须位于 `/mnt1/aiprjs/docx` 目录下
2. 所有新的子目录必须在 `/mnt1/aiprjs/docx` 下创建
3. 不得在项目根目录之外创建任何文件或目录
