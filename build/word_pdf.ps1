param(
  [Parameter(Mandatory=$true)][string]$DocPath,
  [Parameter(Mandatory=$true)][string]$PdfPath
)
# OneDrive 配下では headless Word が落ちるため、TEMP へ複製してから処理する
$ErrorActionPreference = 'Continue'

function Stop-HeadlessWord {
  Get-Process WINWORD -ErrorAction SilentlyContinue |
    Where-Object { $_.MainWindowHandle -eq 0 } |
    Stop-Process -Force -ErrorAction SilentlyContinue
  Start-Sleep -Seconds 2
}

$work = Join-Path $env:TEMP ("wordconv_" + [guid]::NewGuid().ToString("N").Substring(0,8))
New-Item -ItemType Directory -Force -Path $work | Out-Null
$localDoc = Join-Path $work ([IO.Path]::GetFileName($DocPath))
$localPdf = Join-Path $work "out.pdf"
Copy-Item $DocPath $localDoc -Force

$result = "NOT RUN"
for ($attempt = 1; $attempt -le 3; $attempt++) {
  Stop-HeadlessWord
  $word = $null; $doc = $null
  try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3          # msoAutomationSecurityForceDisable
    $doc = $word.Documents.Open($localDoc, $false, $false, $false)   # ConfirmConversions, ReadOnly, AddToRecentFiles
    $tables = $doc.Tables.Count
    $tocs = $doc.TablesOfContents.Count
    if ($tocs -gt 0) { $doc.TablesOfContents.Item(1).Update() | Out-Null }
    $doc.Repaginate()
    $pages = $doc.ComputeStatistics(2)
    $doc.SaveAs2($localDoc, 16)           # wdFormatDocumentDefault（目次の実ページ番号を保存）
    $doc.ExportAsFixedFormat($localPdf, 17)
    $doc.Close(0); $doc = $null
    $word.Quit(); $word = $null
    Copy-Item $localPdf $PdfPath -Force
    Copy-Item $localDoc $DocPath -Force
    $result = "OK pages=$pages tables=$tables toc=$tocs attempt=$attempt"
    break
  }
  catch {
    $result = "ERROR(attempt $attempt): " + $_.Exception.Message
  }
  finally {
    if ($doc -ne $null) { try { $doc.Close(0) } catch {} }
    if ($word -ne $null) { try { $word.Quit() } catch {} }
    [System.GC]::Collect(); [System.GC]::WaitForPendingFinalizers()
  }
}
Stop-HeadlessWord
Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue
Write-Output $result
