package main

import (
	"bytes"
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"time"

	"fyne.io/fyne/v2"
	"fyne.io/fyne/v2/app"
	"fyne.io/fyne/v2/container"
	"fyne.io/fyne/v2/widget"
	"github.com/pdfcpu/pdfcpu/pkg/api"
	"github.com/pdfcpu/pdfcpu/pkg/pdfcpu/types"
	"github.com/sqweek/dialog"
)

var selectedFile string
var selectedPrinter string

func main() {

	a := app.New()

	w := a.NewWindow("PDF Watermarker")
	w.Resize(fyne.NewSize(600, 300))

	fileLabel := widget.NewLabel("No PDF selected")
	statusLabel := widget.NewLabel("Ready")

	printerSelect := widget.NewSelect([]string{}, func(value string) {
		selectedPrinter = value
	})

	printers, err := GetPrinters()
	if err != nil {
		statusLabel.SetText(err.Error())
	} else {
		printerSelect.Options = printers
		printerSelect.Refresh()
	}

	browseBtn := widget.NewButton("Browse PDF", func() {

		file, err := BrowsingPdf()
		if err != nil {
			statusLabel.SetText(err.Error())
			return
		}

		selectedFile = file
		fileLabel.SetText(filepath.Base(file))
		statusLabel.SetText("PDF selected")
	})

	printBtn := widget.NewButton("Add Watermark & Print", func() {

		go func() {

			if selectedFile == "" {
				fyne.Do(func() {
					statusLabel.SetText("Validating PDF...")
				})
				return
			}

			if selectedPrinter == "" {
				fyne.Do(func() {
					statusLabel.SetText("Please select a printer")
				})
				return
			}

			fmt.Println("STEP 1 - Validate")
			fyne.Do(func() {
				statusLabel.SetText("Preparing file...")
			})

			pdfFile, err := EnsurePDF(selectedFile)
			if err != nil {
				fyne.Do(func() {
					statusLabel.SetText(err.Error())
				})
				return
			}

			fmt.Println("PDF Ready:", pdfFile)

			fyne.Do(func() {
				statusLabel.SetText("Validating PDF...")
			})

			err = Validate_file(pdfFile)
			if err != nil {
				fyne.Do(func() {
					statusLabel.SetText("Invalid PDF: " + err.Error())
				})
				return
			}

			fmt.Println("STEP 2 - Watermark")
			fyne.Do(func() {
				statusLabel.SetText("Adding watermark...")
			})

			watermarkedFile, err := AddwaterMark(pdfFile)
			if err != nil {
				fyne.Do(func() {
					statusLabel.SetText(err.Error())
				})
				return
			}

			fmt.Println("STEP 3 - Print")
			fyne.Do(func() {
				statusLabel.SetText("Printing...")
			})

			err = PrintPDF(watermarkedFile, selectedPrinter)
			if err != nil {
				fyne.Do(func() {
					statusLabel.SetText(err.Error())
				})
				return
			}

			fmt.Println("STEP 4 - Done")

			fyne.Do(func() {
				statusLabel.SetText(
					"Done! Saved: " + filepath.Base(watermarkedFile),
				)
			})
		}()
	})

	content := container.NewVBox(
		widget.NewLabel("Selected File"),
		fileLabel,

		widget.NewSeparator(),

		widget.NewLabel("Printer"),
		printerSelect,

		widget.NewSeparator(),

		browseBtn,
		printBtn,

		widget.NewSeparator(),

		statusLabel,
	)

	w.SetContent(content)
	w.ShowAndRun()
}

func Validate_file(path string) error {

	f, err := os.Open(path)
	if err != nil {
		return err
	}
	defer f.Close()

	err = api.Validate(f, nil)
	if err != nil {
		return err
	}

	return nil
}
func AddwaterMark(path string) (string, error) {

	inputFile := path

	ext := filepath.Ext(path)
	base := strings.TrimSuffix(path, ext)

	outPutfile := base + "_watermarked" + ext

	today := time.Now().Format("2006-01-02")

	waterMark, err := api.TextWatermark(
		today,
		"opacity:0.5",
		true,
		false,
		types.POINTS,
	)
	if err != nil {
		return "", err
	}

	err = api.AddWatermarksFile(
		inputFile,
		outPutfile,
		nil,
		waterMark,
		nil,
	)
	if err != nil {
		return "", err
	}

	return outPutfile, nil
}
func BrowsingPdf() (string, error) {

	path, err := dialog.File().
		Filter(
			"Documents",
			"pdf",
			"doc",
			"docx",
		).
		Load()

	if err != nil {
		fmt.Println("No file selected:", err)
		return "", err
	}

	return path, nil
}
func GetPrinters() ([]string, error) {
	cmd := exec.Command(
		"powershell",
		"-Command",
		"Get-Printer | Select-Object -ExpandProperty Name",
	)

	var out bytes.Buffer
	cmd.Stdout = &out

	if err := cmd.Run(); err != nil {
		return nil, err
	}

	lines := strings.Split(strings.TrimSpace(out.String()), "\n")

	var printers []string
	for _, p := range lines {
		printers = append(printers, strings.TrimSpace(p))
	}

	return printers, nil
}

func PrintPDF(pdfPath string, printerName string) error {

	sumatraPath := filepath.Join(
		filepath.Dir(os.Args[0]),
		"SumatraPDF.exe",
	)

	cmd := exec.Command(
		sumatraPath,
		"-print-to",
		printerName,
		pdfPath,
	)

	return cmd.Start()
}

func ConvertWordToPDF(inputFile string) (string, error) {

	pdfPath := strings.TrimSuffix(
		inputFile,
		filepath.Ext(inputFile),
	) + ".pdf"

	script := fmt.Sprintf(`
$word = New-Object -ComObject Word.Application
$word.Visible = $false

$doc = $word.Documents.Open("%s")
$doc.SaveAs([ref] "%s", [ref] 17)

$doc.Close()
$word.Quit()
`,
		strings.ReplaceAll(inputFile, `\`, `\\`),
		strings.ReplaceAll(pdfPath, `\`, `\\`),
	)

	cmd := exec.Command(
		"powershell",
		"-ExecutionPolicy", "Bypass",
		"-Command", script,
	)

	output, err := cmd.CombinedOutput()
	if err != nil {
		return "", fmt.Errorf(
			"word conversion failed: %v\n%s",
			err,
			string(output),
		)
	}

	return pdfPath, nil
}

func EnsurePDF(filePath string) (string, error) {

	ext := strings.ToLower(filepath.Ext(filePath))

	switch ext {

	case ".pdf":
		return filePath, nil

	case ".doc", ".docx":
		return ConvertWordToPDF(filePath)

	default:
		return "", fmt.Errorf(
			"unsupported file type: %s",
			ext,
		)
	}
}
