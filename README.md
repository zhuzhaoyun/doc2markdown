# doc2markdown

[English](README.md) | [中文](README_CN.md)

A Python tool to convert Word documents (.doc and .docx) to Markdown format.

## Features

1. **Table Conversion**: Automatically converts Word tables to Markdown table format
2. **Heading Level Recognition**: Automatically recognizes numbered headings and converts them to corresponding Markdown heading levels (only processes level 1 and level 2)
   - `2. Project Overview` → `# 2. Project Overview`
   - `2.3 Project Scale` → `## 2.3 Project Scale`
   - `2.3.1 Detailed Description` → `2.3.1 Detailed Description` (kept as plain text)

## Installation

### Using Conda (Recommended)

```bash
# 1. Create a new conda environment (Python 3.10+)
conda create -n doc2md python=3.10

# 2. Activate the environment
conda activate doc2md

# 3. Install dependencies
pip install -r requirements.txt
```

**Deactivate the environment after use:**
```bash
conda deactivate
```

**Reactivate the environment next time:**
```bash
conda activate doc2md
```

### Using pip

```bash
pip install -r requirements.txt
```

Or install manually:

```bash
pip install python-docx
# Windows users also need to install (for .doc file processing)
pip install pywin32
```

## Usage

### Basic Usage

```bash
python doc2markdown.py <input_file> [output_file]
```

### Examples

```bash
# Convert .docx file, output filename auto-generated (same name with .md extension)
python doc2markdown.py example.docx

# Convert .doc file, specify output filename
python doc2markdown.py example.doc output.md

# Convert .docx file, specify output filename
python doc2markdown.py example.docx output.md
```

## Heading Level Rules

The script automatically recognizes the following heading formats:

- `number.` → Level 1 heading (`#`)
- `number.number` → Level 2 heading (`##`)
- `number.number.number` → Not processed (kept as plain text)
- And so on...

Examples:
- `2. Project Overview` → `# 2. Project Overview`
- `2.3 Project Scale` → `## 2.3 Project Scale`
- `2.3.1 Detailed Description` → `2.3.1 Detailed Description` (unchanged)

## Special Features

1. **Colon Splitting**: Headings containing a colon (`：`) are automatically split:
   - Input: `3.1 Building Location：This project uses...`
   - Output:
     ```
     ## 3.1 Building Location：
     This project uses...
     ```

2. **Line Breaks**: Each paragraph is kept on a separate line with `<br>` tags (except headings and tables).

## Notes

1. **.doc File Processing**: On Windows, processing .doc files requires Microsoft Word and pywin32. The script automatically converts .doc to a temporary .docx file for processing.

2. **Table Format**: Ensure that Word document tables are properly formatted with the first row as headers.

3. **Encoding**: Output files use UTF-8 encoding.

## Troubleshooting

### Issue: Cannot process .doc files

**Solution**: 
- Ensure Microsoft Word is installed
- Install pywin32: `pip install pywin32`
- Or manually convert .doc files to .docx format first

### Issue: Missing python-docx

**Solution**: 
```bash
pip install python-docx
```

## License

This project is open source and available for use.
