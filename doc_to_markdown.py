#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
doc2markdown - DOC/DOCX 转 Markdown 工具
支持表格转换和标题层级识别
"""

import re
import sys
import os
from pathlib import Path
import base64
from io import BytesIO

try:
    from docx import Document
    from docx.shared import Inches
    from docx.oxml.text.paragraph import CT_P
    from docx.oxml.table import CT_Tbl
    from docx.oxml.ns import qn
except ImportError:
    print("错误: 请先安装 python-docx 库")
    print("安装命令: pip install python-docx")
    sys.exit(1)

try:
    from PIL import Image
except ImportError:
    print("警告: 未安装 Pillow 库，图片转换功能可能受限")
    print("安装命令: pip install Pillow")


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


def extract_images_from_paragraph(para, doc, image_folder, image_counter):
    """
    从段落中提取图片并保存
    返回: (markdown_text, new_image_counter)
    """
    images_markdown = []
    
    # 遍历段落中的所有run
    for run in para.runs:
        # 检查run中是否有图片
        if hasattr(run, '_element'):
            for drawing in run._element.findall('.//'+qn('w:drawing')):
                # 尝试获取图片的关系ID
                blip_elements = drawing.findall('.//'+qn('a:blip'))
                for blip in blip_elements:
                    rId = blip.get(qn('r:embed'))
                    if rId:
                        try:
                            # 获取图片数据
                            image_part = doc.part.related_parts[rId]
                            image_bytes = image_part.blob
                            
                            # 确定图片格式
                            image_ext = image_part.content_type.split('/')[-1]
                            if image_ext == 'jpeg':
                                image_ext = 'jpg'
                            
                            # 生成图片文件名
                            image_filename = f"image_{image_counter:03d}.{image_ext}"
                            image_path = os.path.join(image_folder, image_filename)
                            
                            # 保存图片
                            with open(image_path, 'wb') as img_file:
                                img_file.write(image_bytes)
                            
                            # 生成Markdown图片引用
                            images_markdown.append(f"![图片{image_counter}]({os.path.basename(image_folder)}/{image_filename})")
                            image_counter += 1
                            
                        except Exception as e:
                            print(f"警告: 无法提取图片 {rId}: {str(e)}")
    
    return images_markdown, image_counter


def table_to_markdown(table):
    """将 Word 表格转换为 Markdown 表格"""
    markdown_rows = []
    
    if not table.rows:
        return ''
    
    # 处理表头
    header_row = table.rows[0]
    headers = []
    for cell in header_row.cells:
        # 处理单元格文本，替换换行符和多余空格
        cell_text = cell.text.strip().replace('\r\n', ' ').replace('\n', ' ').replace('\r', ' ')
        cell_text = ' '.join(cell_text.split())  # 合并多个连续空格
        headers.append(cell_text)
    
    # 确定表格的最大列数（处理合并单元格的情况）
    max_cols = len(headers)
    for row in table.rows:
        if len(row.cells) > max_cols:
            max_cols = len(row.cells)
    
    # 确保表头列数与最大列数一致
    while len(headers) < max_cols:
        headers.append('')
    
    # 生成表头行
    markdown_rows.append('| ' + ' | '.join(headers) + ' |')
    markdown_rows.append('| ' + ' | '.join(['---'] * max_cols) + ' |')
    
    # 处理数据行
    for row in table.rows[1:]:
        cells = []
        for cell in row.cells:
            # 处理单元格文本
            cell_text = cell.text.strip().replace('\r\n', ' ').replace('\n', ' ').replace('\r', ' ')
            cell_text = ' '.join(cell_text.split())  # 合并多个连续空格
            cells.append(cell_text)
        
        # 确保列数与最大列数一致
        while len(cells) < max_cols:
            cells.append('')
        
        # 只取最大列数的单元格
        cells = cells[:max_cols]
        markdown_rows.append('| ' + ' | '.join(cells) + ' |')
    
    return '\n'.join(markdown_rows)


def convert_docx_to_markdown(docx_path, output_path=None, extract_images=True):
    """
    将 DOCX 文件转换为 Markdown
    参数:
        docx_path: 输入的DOCX文件路径
        output_path: 输出的Markdown文件路径
        extract_images: 是否提取图片（默认True）
    """
    try:
        doc = Document(docx_path)
    except Exception as e:
        print(f"错误: 无法打开文件 {docx_path}")
        print(f"详细信息: {str(e)}")
        return False
    
    # 创建图片文件夹
    image_folder = None
    image_counter = 1
    if extract_images:
        if output_path is None:
            output_path = str(Path(docx_path).with_suffix('.md'))
        # 图片文件夹名称为 markdown文件名_images
        image_folder_name = Path(output_path).stem + "_images"
        image_folder = os.path.join(os.path.dirname(output_path) or '.', image_folder_name)
        if not os.path.exists(image_folder):
            os.makedirs(image_folder)
    
    markdown_lines = []
    prev_was_table = False  # 跟踪前一个元素是否是表格
    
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
                # 提取段落中的图片
                images_markdown = []
                if extract_images and image_folder:
                    images_markdown, image_counter = extract_images_from_paragraph(
                        para, doc, image_folder, image_counter
                    )
                
                # 获取段落文本，保留原始换行结构
                text = para.text
                
                # 处理段落内的换行符：将段落内的换行符替换为空格，但保持段落之间的独立
                # 这样确保每个 Word 段落对应 markdown 中的一行
                text = text.replace('\r\n', ' ').replace('\n', ' ').replace('\r', ' ')
                text = ' '.join(text.split())  # 合并多个连续空格为单个空格
                text = text.strip()
                
                # 如果有图片，先添加图片
                if images_markdown:
                    for img_md in images_markdown:
                        markdown_lines.append(img_md)
                        markdown_lines.append('')  # 图片后空行
                
                # 跳过空段落
                if not text:
                    # 如果前一个元素是表格，跳过空段落，不添加 <br>
                    if prev_was_table:
                        prev_was_table = False  # 重置标志
                        continue
                    # 其他空段落也添加 <br> 以保持换行
                    markdown_lines.append('<br>')
                else:
                    prev_was_table = False  # 重置标志
                    # 检查是否是标题样式
                    if para.style.name.startswith('Heading'):
                        # 提取标题级别
                        heading_num = para.style.name.replace('Heading ', '')
                        try:
                            level = int(heading_num)
                            # 标题后不添加 <br>
                            markdown_lines.append('#' * level + ' ' + text)
                        except:
                            # 标题后不添加 <br>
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
                                
                                # 标题行，标题后不添加 <br>
                                markdown_lines.append('#' * heading_level + ' ' + title_part + '：')
                                
                                # 内容行（如果有内容）
                                if content_part:
                                    markdown_lines.append(content_part + ' <br>')
                            else:
                                # 不包含"："，正常处理，标题后不添加 <br>
                                markdown_lines.append('#' * heading_level + ' ' + text)
                        else:
                            # 普通段落，保持独立行，末尾添加 <br>
                            markdown_lines.append(text + ' <br>')
        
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
                prev_was_table = True  # 标记前一个元素是表格
    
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
        print("用法: python doc2markdown.py <输入文件> [输出文件]")
        print("示例: python doc2markdown.py 设计说明示例.doc")
        print("示例: python doc2markdown.py 设计说明示例.doc output.md")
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

