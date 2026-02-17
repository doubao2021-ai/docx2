# Docx2 - 轻量化 DOCX 复杂表格解析工具

## 项目背景

在处理 DOCX 文件时，Docling 等通用文档解析库在面对**复杂表格结构**（嵌套表格、合并单元格、跨行跨列）时，往往会丢失原始逻辑关系。本项目旨在提供一个**轻量化、保留原始表格结构**的 DOCX 解析方案。

## 核心功能

- ✅ 完整解析 DOCX 中的文本和表格
- ✅ 保留合并单元格的逻辑结构
- ✅ 支持嵌套表格
- ✅ 输出结构化 JSON，保留原始位置信息
- ✅ 轻量级依赖（仅 `python-docx`）

## 与 Docling 的对比

| 特性 | Docling | Docx2 |
|------|---------|-------|
| 依赖大小 | 大（多模型） | 轻量（单库） |
| 表格结构 | 部分保留 | 完整保留 |
| 合并单元格 | 可能丢失 | 精确记录 |
| 嵌套表格 | 不支持 | 支持 |
| 输出格式 | DoclingDocument | 自定义 JSON |

## 安装

```bash
pip install python-docx
```

## 快速开始

```python
from docx2 import DocxParser

parser = DocxParser("example.docx")
result = parser.parse()

# 输出 JSON
import json
print(json.dumps(result, ensure_ascii=False, indent=2))
```

## CLI 使用

```bash
python -m docx2 example.docx -o output.json
```

## 输出格式说明

### 文档结构

```json
{
  "metadata": {
    "file_path": "example.docx",
    "paragraphs_count": 10,
    "tables_count": 3
  },
  "body": [
    {
      "type": "paragraph",
      "text": "段落文本内容",
      "style": "Normal"
    },
    {
      "type": "table",
      "rows": 5,
      "cols": 3,
      "cells": [
        {
          "row": 0,
          "col": 0,
          "text": "单元格文本",
          "rowspan": 1,
          "colspan": 1,
          "is_merged": false,
          "is_merging": false
        }
      ]
    }
  ]
}
```

### 表格单元格属性

- `row`: 行索引（从 0 开始）
- `col`: 列索引（从 0 开始）
- `rowspan`: 跨行数
- `colspan`: 跨列数
- `is_merging`: 是否是合并源的单元格
- `is_merged`: 是否是被合并的单元格

## 复杂表格示例

### 合并单元格

```
| A1 | B1 | C1 |
| A2 |    | C2 |
|    | B3 | C3 |
```

解析后会精确记录每个单元格的位置和跨越范围。

### 嵌套表格

支持解析表格内的嵌套表格，递归记录其结构。

## 开发相关

### 运行测试

```bash
python test_parse.py
```

### 代码规范

- 使用 Ruff 作为 linter 和 formatter
- 遵循 PEP 8

## 参考资料

- [Docling 项目](https://github.com/docling-project/docling)
- [python-docx 文档](https://python-docx.readthedocs.io/)
- [Word XML 结构](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml)

## License

MIT License
