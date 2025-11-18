#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
DOC/DOCX 转 Markdown 脚本
支持表格转换和标题层级识别
"""

import re
import sys
import os
from pathlib import Path

try:
    from docx import Document
    from docx.shared import Inches
    from docx.oxml.text.paragraph import CT_P
    from docx.oxml.table import CT_Tbl
except ImportError:
    print("错误: 请先安装 python-docx 库")
    print("安装命令: pip install python-docx")
    sys.exit(1)


def detect_heading_level(text):
    """
    检测标题层级（只处理一级、二级）
    规则：
    - "1.设计依据：" -> 一级标题 (#)
    - "2. 标题" -> 一级标题 (#)
    - "2.3 标题" -> 二级标题 (##)
    - "2.3.1 标题" -> 不处理（返回 None）
    """
    text = text.strip()
    
    # 匹配完整的数字序号模式（包括所有可能的点号）
    # 匹配格式：数字序号（可能包含多个点号）+ 最后一个点号 + 空格或直接跟非数字非点号字符
    # 例如："1."、"1.1."、"1.1.1." 等，但也要支持 "1.1 "（没有最后的点号）
    
    # 先尝试匹配带最后点号的格式：如 "1."、"1.1."、"1.1.1."
    pattern_with_dot = r'^(\d+(?:\.\d+)*)\.(\s|$|[^\d.])'
    match_with_dot = re.match(pattern_with_dot, text)
    if match_with_dot:
        number_part = match_with_dot.group(1)
        dot_count = number_part.count('.')
        if dot_count == 0:  # "1" - 一级标题
            return 1
        elif dot_count == 1:  # "1.1" - 二级标题
            return 2
        else:  # "1.1.1" 及以上，不处理
            return None
    
    # 再尝试匹配不带最后点号的二级标题格式：如 "3.1 建筑定位："
    # 格式：数字.数字 + 空格或直接跟非数字非点号字符（注意没有最后的点号）
    pattern2_no_dot = r'^(\d+\.\d+)(\s|$|[^\d.])'
    match2_no_dot = re.match(pattern2_no_dot, text)
    if match2_no_dot:
        number_part = match2_no_dot.group(1)
        # 确保是二级标题（只有一个点号），且后面不是数字（避免匹配到 "4.1.1" 中的 "4.1"）
        if number_part.count('.') == 1:
            # 检查后面是否还有数字（如果是 "4.1.1"，不应该匹配）
            remaining = text[len(match2_no_dot.group(0)):]
            if not remaining.startswith(('.', '0', '1', '2', '3', '4', '5', '6', '7', '8', '9')):
                return 2  # 二级标题，返回 2 个 ##
    
    # 再匹配一级标题（不带最后点号）：如 "1.设计依据："
    # 格式：数字 + 点号 + 直接跟非数字非点号字符
    pattern1_no_dot = r'^(\d+)\.([^\d.\s])'
    match1_no_dot = re.match(pattern1_no_dot, text)
    if match1_no_dot:
        return 1  # 一级标题，返回 1 个 #
    
    # 三级及以上不处理
    return None


def table_to_markdown(table):
    """将 Word 表格转换为 Markdown 表格"""
    markdown_rows = []
    
    # 处理表头
    header_row = table.rows[0]
    headers = [cell.text.strip().replace('\n', ' ') for cell in header_row.cells]
    markdown_rows.append('| ' + ' | '.join(headers) + ' |')
    markdown_rows.append('| ' + ' | '.join(['---'] * len(headers)) + ' |')
    
    # 处理数据行
    for row in table.rows[1:]:
        cells = [cell.text.strip().replace('\n', ' ') for cell in row.cells]
        # 确保列数一致
        while len(cells) < len(headers):
            cells.append('')
        markdown_rows.append('| ' + ' | '.join(cells[:len(headers)]) + ' |')
    
    return '\n'.join(markdown_rows)


def convert_docx_to_markdown(docx_path, output_path=None):
    """
    将 DOCX 文件转换为 Markdown
    """
    try:
        doc = Document(docx_path)
    except Exception as e:
        print(f"错误: 无法打开文件 {docx_path}")
        print(f"详细信息: {str(e)}")
        return False
    
    markdown_lines = []
    
    # 按照文档中的顺序处理所有元素（段落和表格）
    # 使用 element.body 来保持正确的顺序
    for element in doc.element.body:
        # 处理段落
        if isinstance(element, CT_P):
            # 找到对应的段落对象
            para = None
            for p in doc.paragraphs:
                if p._element == element:
                    para = p
                    break
            
            if para is not None:
                text = para.text.strip()
                
                # 跳过空段落
                if not text:
                    markdown_lines.append('')
                else:
                    # 检查是否是标题样式
                    if para.style.name.startswith('Heading'):
                        # 提取标题级别
                        heading_num = para.style.name.replace('Heading ', '')
                        try:
                            level = int(heading_num)
                            markdown_lines.append('#' * level + ' ' + text)
                        except:
                            markdown_lines.append('## ' + text)
                    else:
                        # 检查是否匹配序号模式（只处理一级、二级）
                        heading_level = detect_heading_level(text)
                        if heading_level:
                            # 检查是否包含"："，如果包含则分割
                            if '：' in text:
                                parts = text.split('：', 1)  # 只分割第一个"："
                                title_part = parts[0].strip()
                                content_part = parts[1].strip() if len(parts) > 1 else ''
                                
                                # 标题行
                                markdown_lines.append('#' * heading_level + ' ' + title_part + '：')
                                
                                # 内容行（如果有内容）
                                if content_part:
                                    markdown_lines.append(content_part)
                            else:
                                # 不包含"："，正常处理
                                markdown_lines.append('#' * heading_level + ' ' + text)
                        else:
                            # 普通段落
                            markdown_lines.append(text)
        
        # 处理表格
        elif isinstance(element, CT_Tbl):
            # 找到对应的表格对象
            table = None
            for t in doc.tables:
                if t._element == element:
                    table = t
                    break
            
            if table is not None:
                markdown_lines.append('')  # 表格前空行
                markdown_lines.append(table_to_markdown(table))
                markdown_lines.append('')  # 表格后空行
    
    # 写入文件
    if output_path is None:
        output_path = str(Path(docx_path).with_suffix('.md'))
    
    try:
        with open(output_path, 'w', encoding='utf-8') as f:
            f.write('\n'.join(markdown_lines))
        print(f"成功转换: {docx_path} -> {output_path}")
        return True
    except Exception as e:
        print(f"错误: 无法写入文件 {output_path}")
        print(f"详细信息: {str(e)}")
        return False


def convert_doc_to_docx(doc_path):
    """
    将 .doc 文件转换为 .docx（需要 Windows 和 win32com）
    """
    try:
        import win32com.client
    except ImportError:
        print("错误: 处理 .doc 文件需要安装 pywin32")
        print("安装命令: pip install pywin32")
        return None
    
    try:
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        
        doc_path_abs = os.path.abspath(doc_path)
        doc = word.Documents.Open(doc_path_abs)
        
        # 生成临时 .docx 文件路径
        docx_path = doc_path_abs.replace('.doc', '.docx')
        if os.path.exists(docx_path):
            os.remove(docx_path)
        
        doc.SaveAs(docx_path, FileFormat=16)  # 16 = wdFormatXMLDocument (.docx)
        doc.Close()
        word.Quit()
        
        return docx_path
    except Exception as e:
        print(f"错误: 无法转换 .doc 文件")
        print(f"详细信息: {str(e)}")
        return None


def main():
    """主函数"""
    if len(sys.argv) < 2:
        print("用法: python doc_to_markdown.py <输入文件> [输出文件]")
        print("示例: python doc_to_markdown.py 设计说明示例.doc")
        print("示例: python doc_to_markdown.py 设计说明示例.doc output.md")
        sys.exit(1)
    
    input_path = sys.argv[1]
    output_path = sys.argv[2] if len(sys.argv) > 2 else None
    
    if not os.path.exists(input_path):
        print(f"错误: 文件不存在: {input_path}")
        sys.exit(1)
    
    file_ext = Path(input_path).suffix.lower()
    
    # 处理 .doc 文件
    if file_ext == '.doc':
        print("检测到 .doc 文件，正在转换为 .docx...")
        docx_path = convert_doc_to_docx(input_path)
        if docx_path is None:
            print("转换失败，请确保已安装 Microsoft Word 和 pywin32")
            sys.exit(1)
        
        # 转换完成后删除临时文件
        try:
            convert_docx_to_markdown(docx_path, output_path)
            os.remove(docx_path)
        except Exception as e:
            print(f"警告: 无法删除临时文件: {str(e)}")
    
    # 处理 .docx 文件
    elif file_ext == '.docx':
        convert_docx_to_markdown(input_path, output_path)
    
    else:
        print(f"错误: 不支持的文件格式: {file_ext}")
        print("支持的格式: .doc, .docx")
        sys.exit(1)


if __name__ == '__main__':
    main()

