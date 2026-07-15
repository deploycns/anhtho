$word = New-Object -ComObject Word.Application
$word.Visible = $false

$cwd = (Get-Location).Path
$files = Get-ChildItem -Path $cwd -Filter "*.docx"

foreach ($file in $files) {
    $docPath = $file.FullName
    $pdfPath = Join-Path $cwd ($file.Name.Replace(".docx", ".pdf"))
    
    Write-Host "Converting $($file.Name) to PDF..."
    $doc = $word.Documents.Open($docPath)
    $doc.SaveAs([ref] $pdfPath, [ref] 17) # 17 = wdFormatPDF
    $doc.Close()
    Write-Host "Done: $pdfPath"
}

$word.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
