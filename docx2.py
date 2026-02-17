#!/usr/bin/env python3
"""
Docx2 - 轻量化 DOCX 复杂表格解析工具
保留合并单元格、嵌套表格等复杂结构的原始逻辑
"""

import json
import argparse
from pathlib import Path
from typing import Any
from docx import Document
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph


class DocxParser:
    """DOCX 文件解析器，保留复杂表格结构"""
    
    def __init__(self, file_path: str):
        self.file_path = Path(file_path)
        self.doc = Document(str(self.file_path))
        
    def parse(self) -> dict[str, Any]:
        """解析整个文档"""
        body_elements = []
        
        # 遍历文档主体元素（段落和表格交替出现）
        for element in self.doc.element.body:
            # 根据元素类型判断是段落还是表格
            if element.tag.endswith('p'):  # paragraph
                para = self._get_paragraph_by_element(element)
                if para:
                    para_data = self._parse_paragraph(para)
                    if para_data['text'].strip():
                        body_elements.append(para_data)
            elif element.tag.endswith('tbl'):  # table
                table = self._get_table_by_element(element)
                if table:
                    body_elements.append(self._parse_table(table))
        
        # 如果上面的方法丢失元素，用备选方案
        if not body_elements:
            body_elements = self._fallback_parse()
        
        return {
            "metadata": {
                "file_path": str(self.file_path),
                "file_name": self.file_path.name,
                "paragraphs_count": len(self.doc.paragraphs),
                "tables_count": len(self.doc.tables),
            },
            "body": body_elements
        }
    
    def _fallback_parse(self) -> list:
        """备选解析方案：按顺序遍历所有段落和表格"""
        body_elements = []
        
        # 获取所有段落
        for para in self.doc.paragraphs:
            para_data = self._parse_paragraph(para)
            if para_data['text'].strip():
                body_elements.append(para_data)
        
        # 获取所有表格
        for table in self.doc.tables:
            body_elements.append(self._parse_table(table))
        
        return body_elements
    
    def _get_paragraph_by_element(self, element) -> Paragraph | None:
        """通过 element 获取对应的 Paragraph 对象"""
        for para in self.doc.paragraphs:
            if para._element == element:
                return para
        return None
    
    def _get_table_by_element(self, element) -> Table | None:
        """通过 element 获取对应的 Table 对象"""
        for table in self.doc.tables:
            if table._element == element:
                return table
        return None
    
    def _parse_paragraph(self, para: Paragraph) -> dict[str, Any]:
        """解析段落"""
        # 获取文本（包含所有 runs）
        text = ""
        for run in para.runs:
            text += run.text
        
        # 也获取嵌入式对象（如嵌入式表格）的文本
        # 遍历段落中的内联元素
        for child in para._element.iter():
            if child.tag.endswith('tbl'):  # 嵌入式表格
                # 处理嵌入式表格
                pass
        
        return {
            "type": "paragraph",
            "text": text,
            "style": para.style.name if para.style else "Normal",
            "alignment": str(para.alignment) if para.alignment else None
        }
    
    def _parse_table(self, table: Table) -> dict[str, Any]:
        """解析表格，保留合并单元格信息"""
        rows = len(table.rows)
        cols = max(len(row.cells) for row in table.rows) if table.rows else 0
        
        cells_data = []
        
        # 构建单元格映射表
        cell_map = {}  # (row, col) -> cell info
        
        for row_idx, row in enumerate(table.rows):
            for col_idx, cell in enumerate(row.cells):
                # 获取合并信息
                merge_info = self._get_cell_merge_info(cell, row_idx, col_idx, table)
                
                cell_data = {
                    "row": row_idx,
                    "col": col_idx,
                    "text": self._get_cell_text(cell),
                    "rowspan": merge_info["rowspan"],
                    "colspan": merge_info["colspan"],
                    "is_merged": merge_info["is_merged"],
                    "is_merging": merge_info["is_merging"],
                    "xml": merge_info["xml"]  # 保留原始 XML 便于调试
                }
                cells_data.append(cell_data)
                
                # 填充 cell_map（考虑跨列跨行）
                for r in range(row_idx, row_idx + merge_info["rowspan"]):
                    for c in range(col_idx, col_idx + merge_info["colspan"]):
                        cell_map[(r, c)] = cell_data
        
        return {
            "type": "table",
            "rows": rows,
            "cols": cols,
            "cells": cells_data,
            "nested_tables": self._find_nested_tables(table)
        }
    
    def _get_cell_merge_info(self, cell: _Cell, row_idx: int, col_idx: int, table: Table) -> dict:
        """获取单元格的合并信息"""
        # 访问底层 XML
        tc = cell._element
        tcPr = tc.find('.//{*}tcPr')  # table cell properties
        
        info = {
            "rowspan": 1,
            "colspan": 1,
            "is_merged": False,
            "is_merging": False,
            "xml": {}
        }
        
        if tcPr is not None:
            # 获取跨列信息 (gridSpan)
            gridSpan = tcPr.find('.//{*}gridSpan')
            if gridSpan is not None:
                val = gridSpan.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val')
                if val:
                    info["colspan"] = int(val)
                    info["xml"]["gridSpan"] = val
            
            # 获取跨行信息 (vMerge)
            vMerge = tcPr.find('.//{*}vMerge')
            if vMerge is not None:
                val = vMerge.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val')
                if val == 'merge':
                    info["is_merging"] = True  # 这是一个合并起始单元格
                else:
                    info["is_merged"] = True  # 这是一个被合并的单元格
                info["xml"]["vMerge"] = val
            
            # 转换为字典便于 JSON 序列化
            info["xml"] = {k: v for k, v in info["xml"].items()}
        
        # 计算实际的 rowspan（通过检查后续行中是否有相同 gridSpan 的单元格）
        if info["is_merging"]:
            # 找到当前单元格在表格中的位置
            table_grid = self._build_table_grid(table)
            info["rowspan"] = self._calculate_rowspan(row_idx, col_idx, table_grid)
        
        return info
    
    def _build_table_grid(self, table: Table) -> list[list]:
        """构建表格网格，用于计算跨行"""
        rows = len(table.rows)
        cols = max(len(row.cells) for row in table.rows) if table.rows else 0
        
        grid = [[None for _ in range(cols)] for _ in range(rows)]
        
        for row_idx, row in enumerate(table.rows):
            col_idx = 0
            for cell in row.cells:
                # 找到下一个空位
                while col_idx < cols and grid[row_idx][col_idx] is not None:
                    col_idx += 1
                
                if col_idx >= cols:
                    break
                
                # 获取 colspan
                colspan = self._get_cell_colspan(cell)
                
                # 放置单元格
                for c in range(col_idx, min(col_idx + colspan, cols)):
                    grid[row_idx][c] = {
                        "cell": cell,
                        "colspan": colspan,
                        "row_idx": row_idx,
                        "col_idx": col_idx
                    }
                
                col_idx += colspan
        
        return grid
    
    def _get_cell_colspan(self, cell: _Cell) -> int:
        """获取单元格的跨列数"""
        tcPr = cell._element.find('.//{*}tcPr')
        if tcPr is not None:
            gridSpan = tcPr.find('.//{*}gridSpan')
            if gridSpan is not None:
                val = gridSpan.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val')
                if val:
                    return int(val)
        return 1
    
    def _calculate_rowspan(self, row_idx: int, col_idx: int, table_grid: list) -> int:
        """计算单元格的跨行数"""
        if row_idx >= len(table_grid):
            return 1
        
        rows = len(table_grid)
        rowspan = 1
        
        # 检查当前单元格是否是 vMerge='merge'（合并起始）
        current_cell = table_grid[row_idx][col_idx]
        if current_cell is None:
            return 1
        
        cell_elem = current_cell["cell"]._element
        tcPr = cell_elem.find('.//{*}tcPr')
        is_merging = False
        
        if tcPr is not None:
            vMerge = tcPr.find('.//{*}vMerge')
            if vMerge is not None:
                val = vMerge.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val')
                if val == 'merge':
                    is_merging = True
        
        if not is_merging:
            return 1
        
        # 计算跨行数
        for r in range(row_idx + 1, rows):
            if table_grid[r][col_idx] is None:
                rowspan += 1
            else:
                # 检查该位置是否是连续的 vMerge
                cell_elem = table_grid[r][col_idx]["cell"]._element
                tcPr = cell_elem.find('.//{*}tcPr')
                if tcPr is not None:
                    vMerge = tcPr.find('.//{*}vMerge')
                    if vMerge is None:
                        break
                rowspan += 1
        
        return rowspan
    
    def _get_cell_text(self, cell: _Cell) -> str:
        """获取单元格的完整文本（包括嵌套表格）"""
        text_parts = []
        
        # 获取直接文本
        for para in cell.paragraphs:
            para_text = ""
            for run in para.runs:
                para_text += run.text
            if para_text:
                text_parts.append(para_text)
        
        # 检查是否有嵌套表格
        nested = self._extract_nested_tables(cell)
        if nested:
            text_parts.append(f"[嵌套表格: {len(nested)}个]")
        
        return "\n".join(text_parts)
    
    def _find_nested_tables(self, table: Table) -> list:
        """查找表格中的嵌套表格"""
        nested = []
        for row in table.rows:
            for cell in row.cells:
                nested.extend(self._extract_nested_tables(cell))
        return nested
    
    def _extract_nested_tables(self, cell: _Cell) -> list:
        """从单元格中提取嵌套表格"""
        nested = []
        # 通过 XML 查找嵌套表格
        for element in cell._element.iter():
            if element.tag.endswith('tbl'):
                # 这是一个嵌套表格
                nested.append({
                    "type": "nested_table",
                    "note": "需要通过 table 元素重建"
                })
        return nested
    
    def to_markdown(self, parsed: dict | None = None) -> str:
        """将解析结果转换为 Markdown"""
        if parsed is None:
            parsed = self.parse()
        
        md_parts = []
        
        for item in parsed.get("body", []):
            if item["type"] == "paragraph":
                md_parts.append(item["text"])
                md_parts.append("")
            elif item["type"] == "table":
                md_parts.append(self._table_to_markdown(item))
                md_parts.append("")
        
        return "\n".join(md_parts)
    
    def _table_to_markdown(self, table_data: dict) -> str:
        """将表格数据转换为 Markdown"""
        rows = table_data["rows"]
        cols = table_data["cols"]
        
        # 构建网格
        grid = [["" for _ in range(cols)] for _ in range(rows)]
        
        for cell in table_data["cells"]:
            r, c = cell["row"], cell["col"]
            text = cell["text"].replace("\n", "<br>")
            grid[r][c] = text
            
            # 处理跨列跨行（仅用于 Markdown 渲染，不完全准确）
            # Markdown 表格不支持真正的合并单元格，这里仅作参考
        
        # 生成 Markdown 表格
        lines = []
        
        # 表头（第一行）
        if rows > 0:
            header = "|" + "|".join(grid[0]) + "|"
            lines.append(header)
            
            # 分隔行
            sep = "|" + "|".join(["---"] * cols) + "|"
            lines.append(sep)
            
            # 数据行
            for r in range(1, rows):
                row = "|" + "|".join(grid[r]) + "|"
                lines.append(row)
        
        return "\n".join(lines)


def main():
    parser = argparse.ArgumentParser(description="DOCX 复杂表格解析工具")
    parser.add_argument("input", help="输入的 DOCX 文件路径")
    parser.add_argument("-o", "--output", help="输出 JSON 文件路径")
    parser.add_argument("-m", "--markdown", action="store_true", help="输出 Markdown 格式")
    parser.add_argument("--pretty", action="store_true", default=True, help="美化 JSON 输出")
    
    args = parser.parse_args()
    
    # 解析文档
    doc_parser = DocxParser(args.input)
    result = doc_parser.parse()
    
    # 输出
    if args.markdown:
        output = doc_parser.to_markdown(result)
        print(output)
    else:
        indent = 2 if args.pretty else None
        output = json.dumps(result, ensure_ascii=False, indent=indent)
        
        if args.output:
            Path(args.output).write_text(output, encoding='utf-8')
            print(f"已保存到: {args.output}")
        else:
            print(output)


if __name__ == "__main__":
    main()
