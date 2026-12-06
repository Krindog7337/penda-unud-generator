# Penda Unud Generator

This tool converts Markdown documents with Pandoc-style metadata into formatted Word documents, based on Report template used by Department of Information Technology, Udayana University.

## Features

- **Standard Compliance**: Follows the Report template used by Department of Information Technology, Udayana University.
- **Automatic Formatting**: Handles title page, and cross-references. (More features will be added in the future.)
- **Scripted Automation**: Uses `script.sh` (Linux) or `script.bat` (Windows) for easy execution.

## Prerequisites

- Pandoc
- Lua
- Python

## Usage

### Linux / macOS

```bash
chmod +x script.sh
./script.sh -i input.md -o output.docx
```

### Windows

```bat
script.bat -i input.md -o output.docx
```

### Options

| Option              | Description                        |
| ------------------- | ---------------------------------- |
| `-i`, `--input`     | Input Markdown file (required)     |
| `-o`, `--output`    | Output Word document (required)    |
| `-r`, `--reference` | Reference Word document (optional) |

## What works now

- Generate title page
- Heading with proper style (Heading 1-6)
- Paragraph with proper style
- Table with proper style
- Image with proper style
- Code Block with proper style
- Caption (label and counter) for table, image, and code block

## Things to do

- Unnumbered heading
- Cross-reference for table, image, and code block
- Equation with proper style
- Cross-reference
- Bibliography with proper style
- etc.
