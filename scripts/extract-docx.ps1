param(
  [Parameter(ValueFromRemainingArguments=$true)]
  [string[]]$Paths
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Write-Info {
  param([string]$Message)
  Write-Host "[word2txt] $Message"
}

function Get-UniquePath {
  param(
    [Parameter(Mandatory=$true)][string]$Path
  )
  if (-not (Test-Path -LiteralPath $Path)) { return $Path }
  $dir = [System.IO.Path]::GetDirectoryName($Path)
  $name = [System.IO.Path]::GetFileName($Path)
  $base = [System.IO.Path]::GetFileNameWithoutExtension($name)
  $ext = [System.IO.Path]::GetExtension($name)
  $i = 1
  while ($true) {
    $candidate = Join-Path $dir ("{0} ({1}){2}" -f $base,$i,$ext)
    if (-not (Test-Path -LiteralPath $candidate)) { return $candidate }
    $i++
  }
}

function Get-DocxTextFromXml {
  param(
    [Parameter(Mandatory=$true)][xml]$Xml
  )
  $nsUrl = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  $nsmgr = New-Object System.Xml.XmlNamespaceManager($Xml.NameTable)
  $nsmgr.AddNamespace('w',$nsUrl)

  $paragraphs = $Xml.SelectNodes('//w:body/w:p',$nsmgr)
  $sbAll = New-Object System.Text.StringBuilder
  $firstPara = $true
  foreach ($p in $paragraphs) {
    if (-not $firstPara) { [void]$sbAll.Append("`r`n") } else { $firstPara = $false }
    $sbPara = New-Object System.Text.StringBuilder
    $runs = $p.SelectNodes('.//w:r',$nsmgr)
    foreach ($r in $runs) {
      foreach ($child in $r.ChildNodes) {
        switch ($child.LocalName) {
          't'   { [void]$sbPara.Append($child.InnerText) }
          'br'  { [void]$sbPara.Append("`r`n") }
          'tab' { [void]$sbPara.Append("`t") }
          Default { }
        }
      }
    }
    [void]$sbAll.Append($sbPara.ToString())
  }
  return $sbAll.ToString()
}

function Copy-ZipEntryToPath {
  param(
    [Parameter(Mandatory=$true)]$ZipEntry,
    [Parameter(Mandatory=$true)][string]$TargetPath
  )
  $finalPath = Get-UniquePath -Path $TargetPath
  $parent = [System.IO.Path]::GetDirectoryName($finalPath)
  if (-not (Test-Path -LiteralPath $parent)) { New-Item -ItemType Directory -Force -Path $parent | Out-Null }
  $inStream = $null
  $outStream = $null
  try {
    $inStream = $ZipEntry.Open()
    $outStream = [System.IO.File]::Open($finalPath,[System.IO.FileMode]::CreateNew,[System.IO.FileAccess]::Write,[System.IO.FileShare]::None)
    $inStream.CopyTo($outStream)
  }
  finally {
    if ($outStream) { $outStream.Dispose() }
    if ($inStream) { $inStream.Dispose() }
  }
  return $finalPath
}

function Extract-Docx {
  param([Parameter(Mandatory=$true)][string]$FilePath)
  $full = (Resolve-Path -LiteralPath $FilePath -ErrorAction Stop).Path
  $ext = ([System.IO.Path]::GetExtension($full)).ToLowerInvariant()
  if (@('.docx','.docm') -notcontains $ext) {
    Write-Warning "Skip unsupported file: $full"
    return
  }
  $dir = [System.IO.Path]::GetDirectoryName($full)
  $name = [System.IO.Path]::GetFileNameWithoutExtension($full)

  try { Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue } catch {}
  $zip = $null
  try {
    $zip = [System.IO.Compression.ZipFile]::OpenRead($full)

    # Text extraction
    $docEntry = $zip.Entries | Where-Object { $_.FullName -eq 'word/document.xml' } | Select-Object -First 1
    if (-not $docEntry) { throw "document.xml not found in: $full" }
    $reader = New-Object System.IO.StreamReader($docEntry.Open(), [System.Text.Encoding]::UTF8, $true)
    $docXml = $null
    try { $docXml = $reader.ReadToEnd() } finally { $reader.Dispose() }
    $xml = New-Object System.Xml.XmlDocument
    $xml.PreserveWhitespace = $true
    $xml.LoadXml($docXml)
    $text = Get-DocxTextFromXml -Xml $xml
    $txtPath = Join-Path $dir ("{0}.txt" -f $name)
    $txtPath = Get-UniquePath -Path $txtPath
    Set-Content -LiteralPath $txtPath -Value $text -Encoding utf8
    Write-Info "Saved text: $txtPath"

    # Images
    $mediaEntries = $zip.Entries | Where-Object { $_.FullName -like 'word/media/*' }
    $count = 0
    foreach ($entry in $mediaEntries) {
      $outPath = Join-Path $dir ("{0}_{1}" -f $name, $entry.Name)
      $saved = Copy-ZipEntryToPath -ZipEntry $entry -TargetPath $outPath
      $count++
    }
    if ($count -gt 0) {
      Write-Info "Saved images: $count file(s)"
    } else {
      Write-Info "No embedded images found"
    }
  }
  finally {
    if ($zip) { $zip.Dispose() }
  }
}

if (-not $Paths -or $Paths.Count -eq 0) {
  Write-Host "Usage: powershell -ExecutionPolicy Bypass -File `"$PSCommandPath`" <file.docx> [more files...]"
  exit 1
}

foreach ($p in $Paths) {
  try {
    Extract-Docx -FilePath $p
  }
  catch {
    Write-Host "[word2txt] Error: $($_.Exception.Message)" -ForegroundColor Red
    try { $_.Exception | Format-List * -Force | Out-String | Write-Host } catch {}
  }
}
