# Word 파일을 PDF 로 저장하고 쪽수를 알려 준다
# 실행: powershell -NoProfile -File pdf로.ps1 "D:\...\질문지.docx"
param([Parameter(Mandatory = $true)][string]$Docx)
$src = (Resolve-Path $Docx).Path
$pdf = [System.IO.Path]::ChangeExtension($src, '.pdf')
$w = New-Object -ComObject Word.Application
$w.Visible = $false
try {
    $doc = $w.Documents.Open($src, $false, $true)
    $doc.SaveAs([ref]$pdf, [ref]17)
    $n = $doc.ComputeStatistics(2)
    $doc.Close($false)
    Write-Output "PDF 저장: $pdf ($n 쪽)"
}
finally { $w.Quit() }
