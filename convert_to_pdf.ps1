$word = New-Object -ComObject Word.Application
$word.Visible = $false

$files = @(
    "BÁO CÁO BÀI 2.docx",
    "BÁO CÁO BÀI 3.docx",
    "BÁO CÁO BÀI 4.docx",
    "BÁO CÁO BÀI 5.docx",
    "BÁO CÁO BÀI 6.docx"
)

$cwd = (Get-Location).Path

foreach ($file in $files) {
    $docPath = Join-Path $cwd $file
    $pdfPath = Join-Path $cwd ($file.Replace(".docx", ".pdf"))
    
    if (Test-Path $docPath) {
        Write-Host "Converting $file to PDF..."
        $doc = $word.Documents.Open($docPath)
        $doc.SaveAs([ref] $pdfPath, [ref] 17) # 17 = wdFormatPDF
        $doc.Close()
        Write-Host "Done: $pdfPath"
    } else {
        Write-Host "File not found: $docPath"
    }
}

$word.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
