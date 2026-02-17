#!/usr/bin/env python3
"""
测试脚本 - 演示 Docx2 的使用方法
"""

import json
from pathlib import Path
from docx2 import DocxParser


def test_parse():
    """测试解析功能"""
    print("=" * 50)
    print("Docx2 测试")
    print("=" * 50)
    
    # 检查是否有测试文件
    test_file = Path(__file__).parent / "test_sample.docx"
    
    if not test_file.exists():
        print(f"\n未找到测试文件: {test_file}")
        print("\n请创建一个包含复杂表格的 DOCX 文件进行测试")
        print("\n示例代码:")
        print("-" * 30)
        example_code = '''
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH

# 创建文档
doc = Document()

# 添加标题
doc.add_heading('复杂表格测试', 0)

# 添加普通段落
doc.add_paragraph('这是一个测试文档，包含复杂的表格结构。')

# 添加表格（3行3列）
table = doc.add_table(rows=3, cols=3)
table.style = 'Light Grid Accent 1'

# 第一行（普通）
table.rows[0].cells[0].text = 'A1'
table.rows[0].cells[1].text = 'B1'
table.rows[0].cells[2].text = 'C1'

# 第二行 - 合并单元格
# 合并 A2 和 B2
A2 = table.rows[1].cells[0]
B2 = table.rows[1].cells[1]
A2.merge(B2)
A2.text = 'A2+B2 (合并)'
table.rows[1].cells[2].text = 'C2'

# 第三行 - 复杂的跨行
table.rows[2].cells[0].text = 'A3'
table.rows[2].cells[1].text = 'B3'
table.rows[2].cells[2].text = 'C3'

# 添加另一个段落
doc.add_paragraph('文档结束。')

# 保存
doc.save('test_sample.docx')
print("测试文件已创建: test_sample.docx")
'''
        print(example_code)
        return
    
    # 解析文档
    print(f"\n解析文件: {test_file}\n")
    parser = DocxParser(str(test_file))
    result = parser.parse()
    
    # 输出 JSON
    print("解析结果 (JSON):")
    print("-" * 30)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    
    # 输出 Markdown
    print("\n" + "=" * 50)
    print("转换为 Markdown:")
    print("=" * 50)
    md = parser.to_markdown(result)
    print(md)


if __name__ == "__main__":
    test_parse()
