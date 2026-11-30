# Merge to PDF

A simple Windows app with two tools:

- **Merge**: drag in PDF files and images, and it saves them as a single PDF in the order you added them. Every file (and every page of a PDF) gets its own A4 page.
- **Compare** (beta): check whether a document that came back (for example a signed contract, scanned or photographed) still says the same as the original you sent.

![App window](docs/screenshot-v1.5.png)

## Download

Get the ready-to-run `MergeToPDF.exe` from the **Releases** page. It is a single standalone file: no installation, no Python required (Windows 10/11, 64-bit).

The executable is not code-signed, so Windows SmartScreen may warn about an unknown publisher on first launch. Click **More info**, then **Run anyway**.

## Features

- drag and drop onto the window, onto the `.exe` icon, or whole folders
- supported formats: PDF, JPG, PNG, BMP, GIF, TIFF (including multi-page), WEBP
- a preview of each file as it will land on its A4 page, with its type, size or page count
- drag rows to reorder them (Ctrl+click and Shift+click select several), or use ▲/▼
- remove (button or `Delete` key), select all (`Ctrl+A`), clear the list
- optional **Compress**: images are kept at about 150 dpi on A4 (JPEG quality 75), including the images inside added PDFs; the saved file's size is shown after saving
- optional **Page numbers** at the bottom center of every page ("3 / 12"), starting from any number you choose; the content is scaled down slightly so the number never covers it
- hover over an option to see what it does
- content is scaled with its aspect ratio preserved and centered on A4
- A4 orientation is chosen automatically (landscape content gets a landscape page)
- photos are rotated according to EXIF, transparency becomes a white background
- the interface is in English, or in Polish when Windows is set to Polish

## Compare documents (beta)

![Compare tab](docs/compare-v2.0.png)

Open the **Compare** tab. Drop the original files into **Reference** and the returned ones into **To compare**. Each column accepts PDF, Word (DOCX), TXT and images, and the files in a column are read one after another as one document, in the order shown. Then click **Compare**.

![Comparison result](docs/compare-result-v2.0.png)

The result shows:

- the **match percentage** (by words) and how many differences were found
- every difference as a word diff, like in a merge request: the reference line (`−`) and the compared line (`+`) with the changed words highlighted, the nearest `§` and the file and page where it is
- **Copy report** puts the result on the clipboard as text

How it reads the files:

- PDF pages with a text layer are read directly; scanned pages and photos go through **text recognition (OCR)** built into Windows, so nothing leaves your computer
- typical OCR misreads (`§` read as `S`, `1` as `I`, `0` as `O`), punctuation-only differences, list numbering and page numbers are not counted as changes; **Show minor differences** lists them anyway
- letter case and Polish diacritics are ignored when matching words

Limitations:

- handwriting is not read reliably: a handwritten note on the margin may go unnoticed, while signatures and stamps are filtered out as noise
- in Word documents, accept tracked changes before comparing; headers, footers and comments are skipped
- OCR uses Polish when the Polish language is installed in Windows, otherwise the system language

## Add to the Start menu

```powershell
New-Item -ItemType Directory -Force "$env:LOCALAPPDATA\Programs\MergeToPDF" | Out-Null
Copy-Item .\MergeToPDF.exe "$env:LOCALAPPDATA\Programs\MergeToPDF\"
$s = (New-Object -ComObject WScript.Shell).CreateShortcut("$env:APPDATA\Microsoft\Windows\Start Menu\Programs\Merge to PDF.lnk")
$s.TargetPath = "$env:LOCALAPPDATA\Programs\MergeToPDF\MergeToPDF.exe"
$s.Save()
```

After a few seconds the app shows up in Start menu search as "Merge to PDF". No administrator rights needed.

## Building from source

Requires Python 3.12+.

```powershell
py -m venv .venv
.\.venv\Scripts\python -m pip install -r requirements.txt
.\.venv\Scripts\pyinstaller --noconfirm MergeToPDF.spec
```

The result is `dist\MergeToPDF.exe`. To run without building: `.\.venv\Scripts\python merge_to_pdf.py`.

To force the interface language, set the `MERGETOPDF_LANG` environment variable to `en` or `pl`.

## License

[GNU AGPL v3](LICENSE). This project uses [PyMuPDF](https://github.com/pymupdf/PyMuPDF), which is licensed under the AGPL, so the same license applies to the whole application.
