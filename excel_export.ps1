# Bir Excel kopyasını laptoptaki Excel'e açtırır: formülleri hesaplatıp kaydeder ve tek sayfa PDF çıkarır.
# Telefon önizlemeleri formül hesaplamadığı için gönderilecek dosyada sonuçların kayıtlı olması gerekir.
param([string]$Xlsx, [string]$Pdf)
$ErrorActionPreference = "Stop"
$x = New-Object -ComObject Excel.Application
try {
    $x.Visible = $false; $x.DisplayAlerts = $false
    $w = $x.Workbooks.Open($Xlsx)
    $x.CalculateFull()
    $s = $w.Worksheets.Item(1)
    $s.PageSetup.Zoom = $false; $s.PageSetup.FitToPagesWide = 1; $s.PageSetup.FitToPagesTall = 1
    $s.PageSetup.Orientation = 2  # yatay
    $w.Save()
    $w.ExportAsFixedFormat(0, $Pdf)
    $w.Close($false)
} finally {
    $x.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($x) | Out-Null
}
