# Buka folder tempat file PPTX berada di PowerShell, lalu jalankan:
$ppt = New-Object -ComObject PowerPoint.Application
Get-ChildItem -Filter *.pptx | ForEach-Object {
    $deck = $ppt.Presentations.Open($_.FullName, $true, $false, $false)
    $pdfPath = [System.IO.Path]::ChangeExtension($_.FullName, ".pdf")
    $deck.SaveAs($pdfPath, 32) # 32 = Format PDF
    $deck.Close()
    Write-Host "Converted: $($_.Name) -> PDF"
}
$ppt.Quit()
