# DOC/DOCX 转 Markdown 工具

这是一个 Python 脚本，可以将 Word 文档（.doc 和 .docx）转换为 Markdown 格式。

## 功能特性

1. **表格转换**: 自动将 Word 表格转换为 Markdown 表格格式
2. **标题层级识别**: 自动识别序号格式的标题并转换为对应的 Markdown 标题层级， 只转换一二级标题
   - `2. 工程概况` → `## 2. 工程概况`
   - `2.3 工程规模` → `## 2.3 工程规模`
   - `2.3.1 详细说明` → `2.3.1 详细说明`

## 安装依赖

### 方式一：使用 Conda 创建独立环境（推荐）

```bash
# 1. 创建新的 conda 环境（Python 3.8+）
conda create -n doc2md python=3.8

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

**⚠️ PowerShell 用户注意事项：**

如果在 PowerShell 中遇到 `conda activate` 错误，可以使用以下方法解决：

**方法 1：初始化 conda for PowerShell（推荐）**
```powershell
# 首次使用时执行一次
conda init powershell

# 关闭并重新打开 PowerShell，然后激活环境
conda activate doc2md
```

**方法 2：使用 CMD 代替 PowerShell**
```cmd
# 在命令提示符（CMD）中执行
conda activate doc2md
```

**方法 3：使用 conda run（无需激活环境）**
```powershell
# 直接使用 conda run 执行命令，无需激活环境
conda run -n doc2md python doc_to_markdown.py 设计说明示例.doc
```

### 方式二：使用 pip 直接安装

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
python doc_to_markdown.py <输入文件> [输出文件]
```

### 示例

```bash
# 转换 .docx 文件，输出文件名自动生成（同名的 .md 文件）
python doc_to_markdown.py 设计说明示例.docx

# 转换 .doc 文件，指定输出文件名
python doc_to_markdown.py 设计说明示例.doc output.md

# 转换 .docx 文件，指定输出文件名
python doc_to_markdown.py 设计说明示例.docx 输出.md
```

## 标题层级规则

脚本会自动识别以下格式的标题：

- `数字.` → 一级标题 (`##`)
- `数字.数字` → 二级标题 (`##`)
- `数字.数字.数字` → 三级标题 (`###`)
- `数字.数字.数字.数字` → 四级标题 (`####`)
- 以此类推...

例如：
- `2. 工程概况` → `## 2. 工程概况`
- `2.3 工程规模` → `## 2.3 工程规模`
- `2.3.1 详细说明` → `### 2.3.1 详细说明`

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

