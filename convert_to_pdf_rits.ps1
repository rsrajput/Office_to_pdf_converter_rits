Write-Host "===== Office to PDF Batch Converter =====" -ForegroundColor Cyan
Write-Host ""

# Ask user for folder
$folder = Read-Host "Enter folder path containing files"

if (!(Test-Path $folder)) {
    Write-Host "Folder not found." -ForegroundColor Red
    exit
}

# Ask extensions
Write-Host ""
Write-Host "Examples: docx, doc, xlsx, pptx"
$extInput = Read-Host "Enter extensions to convert (comma separated)"

$extensions = $extInput.Split(",") | ForEach-Object { $_.Trim().ToLower() }

# Output folder
$pdfFolder = Join-Path $folder "PDF"

if (!(Test-Path $pdfFolder)) {
    New-Item -ItemType Directory -Path $pdfFolder | Out-Null
}

Write-Host ""
Write-Host "Scanning files..."
Write-Host ""

$files = Get-ChildItem $folder -File | Where-Object {
    $extensions -contains $_.Extension.Replace(".", "").ToLower()
}

if ($files.Count -eq 0) {
    Write-Host "No matching files found."
    exit
}

# Start Office apps only if needed
$word = $null
$excel = $null
$powerpoint = $null

$i = 0
$total = $files.Count

foreach ($file in $files) {

    $i++
    Write-Progress -Activity "Converting files" -Status $file.Name -PercentComplete (($i/$total)*100)

    $ext = $file.Extension.ToLower()
    $output = Join-Path $pdfFolder ($file.BaseName + ".pdf")

    try {

        # WORD
        if ($ext -in ".doc",".docx") {

            if (!$word) {
                $word = New-Object -ComObject Word.Application
                $word.Visible = $false
            }

            $doc = $word.Documents.Open($file.FullName)
            $doc.ExportAsFixedFormat($output, 17)
            $doc.Close()
        }

        # EXCEL
        elseif ($ext -in ".xls",".xlsx") {

            if (!$excel) {
                $excel = New-Object -ComObject Excel.Application
                $excel.Visible = $false
            }

            $wb = $excel.Workbooks.Open($file.FullName)
            $wb.ExportAsFixedFormat(0, $output)
            $wb.Close($false)
        }

        # POWERPOINT
        elseif ($ext -in ".ppt",".pptx") {

            if (!$powerpoint) {
                $powerpoint = New-Object -ComObject PowerPoint.Application
            }

            $pres = $powerpoint.Presentations.Open($file.FullName, $true, $false, $false)
            $pres.SaveAs($output, 32)
            $pres.Close()
        }

        Write-Host "Converted:" $file.Name
    }
    catch {
        Write-Host "Failed:" $file.Name -ForegroundColor Red
    }
}

# Close apps
if ($word) { $word.Quit() }
if ($excel) { $excel.Quit() }
if ($powerpoint) { $powerpoint.Quit() }

Write-Host ""
Write-Host "Conversion complete." -ForegroundColor Green
Write-Host "PDF files saved to: $pdfFolder"