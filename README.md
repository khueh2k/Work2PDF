# Work2PDF

Convert **an entire folder** of Word, Excel, PowerPoint, draw.io and other files to PDF. The subfolder structure is kept, and you can also merge everything into a single PDF with bookmarks.

| File type | Extensions | Converted with |
|---|---|---|
| Word | doc, docx, docm, dot, dotx, odt, rtf, txt | LibreOffice / MS Office |
| Excel | xls, xlsx, xlsm, xlsb, ods, csv (**all sheets**) | LibreOffice / MS Office |
| PowerPoint | ppt, pptx, pptm, pps, ppsx, odp | LibreOffice / MS Office |
| Visio / Draw | vsd, vsdx, odg | LibreOffice |
| draw.io | .drawio, .dio, .drawio.xml/.svg/.png (**all pages**) | draw.io Desktop |
| Images (optional) | png, jpg, bmp, gif, tiff, webp | Pillow |
| PDF (optional) | pdf | copied as is |

## 1. Installation

1. **Python 3.9+**: https://www.python.org/downloads/ (on Windows, tick *Add Python to PATH*)
2. **LibreOffice** (free, for Word/Excel/PowerPoint): https://www.libreoffice.org/download
   *On Windows with Microsoft Office installed, you can use Office instead of LibreOffice (see section 4).*
3. **draw.io Desktop** (for .drawio files): https://github.com/jgraph/drawio-desktop/releases
4. Python libraries:
   ```bash
   pip install -r requirements.txt
   ```

Check that the required programs are found:
```bash
python run.py --check
```

## 2. Using the GUI

- **Windows**: double-click `Work2PDF.bat`
- **macOS / Linux**: `python3 run.py`

Choose the source folder, then click **Bắt đầu chuyển đổi** (Start conversion). By default, PDFs are saved to `<folder>_pdf` next to the source folder.

## 3. Using the command line

```bash
python run.py "D:\Documents" -o "D:\Documents_PDF"
```

Common examples:

```bash
# Merge everything into one file (one bookmark per source file)
python run.py "D:\Documents" --merge "D:\Documents_ALL.pdf"

# Reconvert everything, 4 parallel workers, including images and existing PDFs
python run.py "D:\Documents" --force -j 4 --images --copy-pdf

# Top-level folder only, skip draw.io
python run.py "D:\Documents" --no-recursive --no-drawio
```

| Option | Meaning |
|---|---|
| `-o, --output` | Output folder (default `<source>_pdf`) |
| `--merge FILE.pdf` | Merge all PDFs into one file with bookmarks |
| `--force` | Reconvert files even if a newer PDF already exists (skipped by default) |
| `-j N` | Number of files processed in parallel |
| `--engine auto\|libreoffice\|msoffice` | Engine for Office files |
| `--images`, `--copy-pdf` | Also convert images / copy existing PDFs |
| `--no-recursive`, `--no-office`, `--no-drawio` | Limit the scope |
| `--crop` | Crop to content when exporting draw.io |
| `--soffice PATH`, `--drawio PATH` | Program paths if they are not detected automatically |
| `--timeout S` | Maximum time per file (default 300 seconds) |

The exit code is `0` when every file succeeds and `1` when any file fails (the list of failures is printed at the end).

## 4. Using Microsoft Office (Windows)

For documents with complex layouts, Office gives the most faithful result:
```bash
pip install pywin32
python run.py "D:\Documents" --engine msoffice
```
With `--engine auto`, the program uses LibreOffice if it is installed and falls back to Office only when LibreOffice is not found. Office converts one file at a time, because it is unstable when run in parallel.

## 5. Building an .exe

Double-click `build_exe.bat` to create `dist\Work2PDF.exe`. Computers running the exe do not need Python, but they still need LibreOffice or Office, and draw.io Desktop.

## Notes

- Two files with the same name but different extensions in the same folder (e.g. `report.docx` and `report.xlsx`) become `report_docx.pdf` and `report_xlsx.pdf`.
- Office lock files (`~$...`, `.~lock...`) and the `.git`, `node_modules` and `__pycache__` folders are skipped.
- For Excel, the print area and page setup saved in the file are used. If a table is split across pages, set *Fit to page width* in Excel before converting.
- On Linux without a display, draw.io is run through `xvfb-run` if it is installed.
- The GUI and the program messages are currently in Vietnamese.
