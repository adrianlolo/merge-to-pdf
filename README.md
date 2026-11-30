# Merge to PDF

Prosta aplikacja na Windows: przeciągasz pliki PDF i obrazy, a ona zapisuje je jako jeden PDF w kolejności wrzucania. Każdy plik (i każda strona PDF-a) trafia na osobną stronę A4.

![Okno aplikacji](docs/screenshot.png)

## Pobieranie

Gotowy plik `MergeToPDF.exe` znajdziesz w zakładce **Releases**. To jeden samodzielny plik, bez instalacji i bez Pythona.

## Funkcje

- przeciąganie plików na okno, na ikonę `.exe` albo całych folderów
- obsługiwane formaty: PDF, JPG, PNG, BMP, GIF, TIFF (także wielostronicowy), WEBP
- zmiana kolejności (▲/▼), usuwanie (przycisk lub `Delete`), czyszczenie listy
- treść skalowana z zachowaniem proporcji i wyśrodkowana na A4
- orientacja A4 dobierana automatycznie (poziome treści na poziomej stronie)
- obrót zdjęć zgodnie z EXIF, przezroczystość zamieniana na białe tło

## Dodanie do menu Start

```powershell
New-Item -ItemType Directory -Force "$env:LOCALAPPDATA\Programs\MergeToPDF" | Out-Null
Copy-Item .\MergeToPDF.exe "$env:LOCALAPPDATA\Programs\MergeToPDF\"
$s = (New-Object -ComObject WScript.Shell).CreateShortcut("$env:APPDATA\Microsoft\Windows\Start Menu\Programs\Merge to PDF.lnk")
$s.TargetPath = "$env:LOCALAPPDATA\Programs\MergeToPDF\MergeToPDF.exe"
$s.Save()
```

## Budowanie ze źródeł

Wymagany Python 3.12+.

```powershell
py -m venv .venv
.\.venv\Scripts\python -m pip install -r requirements.txt
.\.venv\Scripts\pyinstaller --noconfirm MergeToPDF.spec
```

Wynik: `dist\MergeToPDF.exe`. Uruchomienie bez budowania: `.\.venv\Scripts\python merge_to_pdf.py`.

## Licencja

[GNU AGPL v3](LICENSE). Projekt korzysta z [PyMuPDF](https://github.com/pymupdf/PyMuPDF), który jest udostępniany na licencji AGPL, więc ta sama licencja obejmuje całą aplikację.
