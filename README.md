# Word to Markdown Converter

A lightweight Python tool that converts `.docx` files to Markdown with both GUI and CLI modes.

## Features

- Graphical interface for choosing input and output files
- Convert `.docx` to `.md`
- Basic support for headings, paragraphs, lists, hyperlinks, and tables
- Optional image extraction with `--media-dir`
- Uses only Python standard library

## Quick Start

Open the graphical interface:

```powershell
python main.py
```

You can also force GUI mode explicitly:

```powershell
python main.py --gui
```

Use the command line directly:

```powershell
python main.py "D:\path\to\input.docx"
```

Custom output path:

```powershell
python main.py "D:\path\to\input.docx" -o "D:\path\to\output.md"
```

Export images:

```powershell
python main.py "D:\path\to\input.docx" --media-dir "D:\path\to\media"
```

Overwrite output:

```powershell
python main.py "D:\path\to\input.docx" -o "D:\path\to\output.md" --overwrite
```

## Run Smoke Test

```powershell
python tests\smoke_test.py
```

## Notes

- Current implementation supports `.docx` (OOXML) only.
- Complex Word formatting may be simplified in Markdown output.

