# AnthologyGenerator

AnthologyGenerator is a desktop tool for combining multiple Word manuscripts into a single anthology-style `.docx` file.

It is designed for editors who need to collect manuscripts from several authors, confirm metadata, reorder works by drag and drop, and generate a finished Word document with a table of contents.

## Screenshot

![AnthologyGenerator application screen](assets/appimage.jpg)

## Features

- Combine multiple `.docx` manuscripts into one anthology document.
- Read manuscript metadata from a simple table at the top of each Word file.
- Reorder works directly in the GUI by drag and drop.
- Generate a Word table of contents that can be updated in Microsoft Word.
- Use `Heading 1` for work titles so exported PDFs can keep table-of-contents links.
- Choose body layout: template default, single column, two columns, or three columns.
- Include optional afterwords.
- Keep the original manuscript files unchanged.

## Repository Contents

```text
AnthologyGenerator/
├── anthology_gui.py              # GUI application
├── anthology_generator.py        # DOCX generation logic
├── anthology_gui.spec            # PyInstaller build settings
├── requirements.txt              # Runtime dependencies
├── requirements-dev.txt          # Build/test dependencies
├── assets/
│   └── appimage.jpg              # Application screenshot
├── template.docx                 # Output style template
├── matubi.docx                   # Optional final-page template
├── manuscript_template.docx      # Blank manuscript input template
├── Input/                        # Sample input manuscripts
└── tools/
    └── verify_toc_heading.py     # Structural DOCX verification helper
```

## Requirements

- Python 3.10 or later
- Microsoft Word is recommended for updating fields and exporting the generated document to PDF.

Install dependencies:

```powershell
pip install -r requirements.txt
```

## Run

```powershell
python anthology_gui.py
```

Default paths:

- Input folder: `Input`
- Style template: `template.docx`
- Output file name: `Anthology_Complete.docx`

## Manuscript Format

Each input `.docx` file should start with a two-column table:

```text
タイトル | Work title
作者     | Author name
後書き   | Optional afterword
```

After the metadata table, add this marker:

```text
──以下本文──
```

All paragraphs below the marker are treated as the manuscript body.

Work order is not written inside the manuscript file. The GUI list order is the generation order. Drag rows in the manuscript list to reorder works.

## Basic Workflow

1. Put manuscript `.docx` files into `Input`, or drag files/folders into the GUI.
2. Confirm title, author, body marker, afterword status, and read errors in the manuscript list.
3. Drag rows to set the work order.
4. Choose the output title, style template, output folder, and layout.
5. Click `アンソロジーを生成`.
6. Open the generated `.docx` in Microsoft Word and update fields if the table of contents needs refresh.
7. Export to PDF from Word if needed.

## Build a Windows EXE

Install development dependencies:

```powershell
pip install -r requirements-dev.txt
```

Build:

```powershell
pyinstaller --clean anthology_gui.spec
```

The built executable is generated under `dist/`.

## Verification

Run a basic syntax check:

```powershell
python -m py_compile anthology_gui.py anthology_generator.py tools/verify_toc_heading.py
```

After generating an anthology document, verify TOC and heading structure:

```powershell
python tools/verify_toc_heading.py Anthology_Complete.docx --input-dir Input
```

## Notes

- The generated `.docx` may show a Word prompt to update fields. Choose update to refresh page numbers and the table of contents.
- PDF table-of-contents links depend on the PDF export method. Microsoft Word's PDF export usually preserves heading-based links.
- `anthology_gui_settings.json` is a local user settings file and should not be committed.

## License

MIT License. See [LICENSE](LICENSE).
