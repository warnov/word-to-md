# word-to-md

A Python CLI tool that converts Word (`.docx`) files to clean Markdown (`.md`), extracting embedded images to a local `img/` folder with properly referenced paths. Supports both single-file and batch conversion of all `.docx` files in a directory.

## Features

- **Headings** — Converts Word heading styles (`Heading 1` through `Heading 9`) to Markdown `#` syntax.
- **Inline formatting** — Preserves **bold**, *italic*, <u>underline</u>, ~~strikethrough~~, superscript, and subscript.
- **Lists** — Detects bullet and numbered list styles, including nested items.
- **Tables** — Converts Word tables to Markdown pipe tables with header separators.
- **Images** — Extracts all embedded images to an `img/` folder and references them correctly in the output Markdown.
- **Image format conversion** — Automatically converts non-web formats (EMF, WMF, BMP, TIFF) to PNG when [Pillow](https://pypi.org/project/Pillow/) is installed.
- **Unique image naming** — Appends a configurable suffix (or auto-generated one) to image filenames to prevent collisions, especially useful in batch mode.
- **Batch mode** — Point the tool at a directory to convert every `.docx` inside it in one run. All images go to a shared `img/` folder with per-document suffixes to avoid name clashes.
- **Document order preserved** — Paragraphs, tables, and images are emitted in the exact order they appear in the source document.

## Requirements

- Python 3.10+
- [python-docx](https://pypi.org/project/python-docx/)
- [Pillow](https://pypi.org/project/Pillow/) *(optional — needed only for EMF/WMF/BMP/TIFF to PNG conversion)*

## Installation

```bash
pip install python-docx Pillow
```

## Usage

### Convert a single file

```bash
python convert.py "path/to/document.docx"
```

This will create:

```
path/to/
├── document.md
└── img/
    ├── image1_a3f7b2c1.png
    └── image2_a3f7b2c1.jpg
```

### Convert all `.docx` files in a directory

```bash
python convert.py "path/to/folder"
```

Output:

```
path/to/folder/
├── report.md
├── summary.md
└── img/
    ├── image1_report.png
    ├── image1_summary.png
    └── image2_report.jpg
```

Each document's images are suffixed with the document name to avoid collisions.

### Interactive mode

```bash
python convert.py
# Prompts: Ruta del archivo .docx o carpeta:
```

### Custom image suffix

```bash
# Use a specific suffix for all images
python convert.py document.docx --image-suffix sprint42

# No suffix at all
python convert.py document.docx --image-suffix ""
```

## How it works

1. Opens the `.docx` file using `python-docx`.
2. Iterates through all body elements (paragraphs and tables) in document order.
3. Converts each element to its Markdown equivalent, preserving formatting.
4. Extracts embedded images from the document's relationship parts and saves them to `img/`.
5. References extracted images in the Markdown output using relative paths (`img/filename.png`).
6. Writes the final `.md` file alongside the source document.

## License

MIT
