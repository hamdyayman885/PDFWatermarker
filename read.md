# PDF Watermarker

Desktop application written in Go.

## Features

- Select PDF / DOC / DOCX files
- Convert Word documents to PDF
- Add watermark with current date
- Detect installed printers
- Print directly from the application
- Fyne GUI

## Requirements

- Windows
- Microsoft Word (for DOC/DOCX conversion)
- SumatraPDF.exe placed beside the executable

## Build

```bash
go build -ldflags="-H windowsgui" -o PDFWatermarker.exe
