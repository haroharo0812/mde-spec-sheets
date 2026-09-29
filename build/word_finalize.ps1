param(
  [Parameter(Mandatory=$true)][string]$DocPath,
  [string]$PdfPath = ""
)
$ErrorActionPreference = 'Stop'
$word = $null; $doc = $null
try {
  $word = New-Object -ComObject Word.Application
  $word.Visible = $false
  $word.DisplayAlerts = 0
  $doc = $word.Documents.Open($DocPath)

  # 目次フィールドの更新（ページ番号を実値に）
  if ($doc.TablesOfContents.Count -gt 0) {
    for ($i = 1; $i -le $doc.TablesOfContents.Count; $i++) {
      $doc.TablesOfContents.Item($i).Update() | Out-Null
    }
  }
  $doc.Repaginate()
  $pages = $doc.ComputeStatistics(2)
  $words = $doc.ComputeStatistics(0)
  $doc.Save()
  if ($PdfPath -ne "") { $doc.ExportAsFixedFormat($PdfPath, 17) }
  $doc.Close(0); $doc = $null
  $word.Quit(); $word = $null
  Write-Output ("OK pages=$pages words=$words")
}
catch {
  Write-Output ("ERROR: " + $_.Exception.Message)
}
finally {
  if ($doc -ne $null) { try { $doc.Close(0) } catch {} }
  if ($word -ne $null) { try { $word.Quit() } catch {} }
  [System.GC]::Collect(); [System.GC]::WaitForPendingFinalizers()
  Start-Sleep -Milliseconds 800
  Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -eq 0 } | Stop-Process -Force -ErrorAction SilentlyContinue
}
