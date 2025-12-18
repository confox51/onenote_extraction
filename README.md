## OneNote section export to PDF

Lightweight helper to export OneNote sections (.one files) to PDFs using the OneNote desktop COM API.

### Background
I created this because there is no easy way to export each page in a OneNote section as a PDF. I wanted to move away from OneNote to Notion and/or Obsidian and needed a good way to convert all my notes to PDF and eventually to markdown.

### What you run
- Exporter: [onenote_to_pdf.py](onenote_to_pdf.py) (converts every .one file in a folder into per-section PDF folders)
- Preflight: [check_onenote.py](check_onenote.py) (verifies OneNote COM availability)

### Prerequisites
- Windows with OneNote desktop installed (and the notebook/sections open in OneNote)
- Python 3.11+
- Install deps from this repo root: `uv sync` (or `uv pip install .`)

### Configure
Edit the configuration block near the bottom of [onenote_to_pdf.py](onenote_to_pdf.py):
- Set `input_folder` to the folder containing the .one section files you want to export.
- Set `output_base_folder` to where you want PDFs written; the script will create a subfolder per section.

### Run
- Optional preflight: `python check_onenote.py`
- Export: `python onenote_to_pdf.py`

### What to expect
- A `_debug_hierarchy.xml` is written alongside each section’s PDFs so you can inspect the OneNote hierarchy that was parsed.
- Pages in the recycle bin are skipped; name collisions get a numeric suffix.

### Notes
- OneNote must have the relevant notebook open so the COM hierarchy can be read.
- If you hit COM/interop import errors, ensure `pythonnet` and `pywin32` are installed and you’re using a 64-bit Python matching OneNote’s bitness.
### Known Issues
- Ruler/gridlines may still show in the exported PDFs if they were visible during export.
- Only the first "column" of pages will be printed. Because OneNote has an infinite canvas, notes outside the printing region will be cropped from the export.