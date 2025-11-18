# doc2markdown

[English](README.md) | [中文](README_CN.md)

DOC/DOCX 转 Markdown 工具

这是一个 Python 脚本，可以将 Word 文档（.doc 和 .docx）转换为 Markdown 格式。

## 功能特性

1. **表格转换**: 自动将 Word 表格转换为 Markdown 表格格式
2. **标题层级识别**: 自动识别序号格式的标题并转换为对应的 Markdown 标题层级，只转换一二级标题
   - `2. 工程概况` → `# 2. 工程概况`
   - `2.3 工程规模` → `## 2.3 工程规模`
   - `2.3.1 详细说明` → `2.3.1 详细说明`（保持原样）

## 安装依赖

### 使用 Conda 创建独立环境（推荐）

```bash
# 1. 创建新的 conda 环境（Python 3.10+）
conda create -n doc2md python=3.10

# 2. 激活环境
conda activate doc2md

# 3. 安装依赖
pip install -r requirements.txt
```

**使用完成后退出环境：**
```bash
conda deactivate
```

**下次使用时重新激活环境：**
```bash
conda activate doc2md
```

### 使用 pip 直接安装

```bash
pip install -r requirements.txt
```

或者手动安装：

```bash
pip install python-docx
# Windows 系统还需要安装（用于处理 .doc 文件）
pip install pywin32
```

## 使用方法

### 基本用法

```bash
python doc2markdown.py <输入文件> [输出文件]
```

### 示例

```bash
# 转换 .docx 文件，输出文件名自动生成（同名的 .md 文件）
python doc2markdown.py 设计说明示例.docx

# 转换 .doc 文件，指定输出文件名
python doc2markdown.py 设计说明示例.doc output.md

# 转换 .docx 文件，指定输出文件名
python doc2markdown.py 设计说明示例.docx 输出.md
```

## 标题层级规则

脚本会自动识别以下格式的标题：

- `数字.` → 一级标题 (`#`)
- `数字.数字` → 二级标题 (`##`)
- `数字.数字.数字` → 不处理（保持原样）
- 以此类推...

例如：
- `2. 工程概况` → `# 2. 工程概况`
- `2.3 工程规模` → `## 2.3 工程规模`
- `2.3.1 详细说明` → `2.3.1 详细说明`（保持原样）

## 特殊功能

1. **冒号分割**: 包含冒号（`：`）的标题会自动分割：
   - 输入：`3.1 建筑定位：本工程采用2000国家大地坐标系统...`
   - 输出：
     ```
     ## 3.1 建筑定位：
     本工程采用2000国家大地坐标系统...
     ```

2. **换行处理**: 每个段落保持独立行，末尾添加 `<br>` 标签（标题和表格除外）。

## 注意事项

1. **.doc 文件处理**: 在 Windows 系统上，处理 .doc 文件需要安装 Microsoft Word 和 pywin32。脚本会自动将 .doc 转换为临时的 .docx 文件进行处理。

2. **表格格式**: 确保 Word 文档中的表格格式正确，第一行为表头。

3. **编码**: 输出文件使用 UTF-8 编码。

## 故障排除

### 问题: 无法处理 .doc 文件

**解决方案**: 
- 确保已安装 Microsoft Word
- 安装 pywin32: `pip install pywin32`
- 或者先将 .doc 文件手动转换为 .docx 格式

### 问题: 提示缺少 python-docx

**解决方案**: 
```bash
pip install python-docx
```

## 许可证

本项目为开源项目，可自由使用。

