param(
  [string]$ScriptPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if (-not $ScriptPath -or -not (Test-Path -LiteralPath $ScriptPath)) {
  $ScriptPath = Join-Path $PSScriptRoot 'extract-docx.ps1'
}
if (-not (Test-Path -LiteralPath $ScriptPath)) {
  throw "Extractor script not found: $ScriptPath"
}
$scriptFull = (Resolve-Path -LiteralPath $ScriptPath).ProviderPath

$newVerbName = 'テキスト+画像を抽出'

function Add-ForExtension {
  param([Parameter(Mandatory=$true)][string]$Extension)
  $oldVerbNames = @('Extract Text+Images', 'テキスト+画像を抽出')
  foreach ($vn in $oldVerbNames) {
    $oldBase = "HKCU:\Software\Classes\SystemFileAssociations\$Extension\shell\$vn"
    if (Test-Path -LiteralPath $oldBase) {
      Remove-Item -LiteralPath $oldBase -Recurse -Force -ErrorAction SilentlyContinue
    }
  }
  $base = "HKCU:\Software\Classes\SystemFileAssociations\$Extension\shell\$newVerbName"
  $cmdKey = Join-Path $base 'command'
  New-Item -Path $base -Force | Out-Null
  New-Item -Path $cmdKey -Force | Out-Null
  Set-ItemProperty -Path $base -Name 'MUIVerb' -Value $newVerbName -Force
  Set-ItemProperty -Path $base -Name 'Icon' -Value 'powershell.exe' -Force
  $psExe = 'powershell.exe'
  $command = '"{0}" -NoProfile -ExecutionPolicy Bypass -File "{1}" "%1"' -f $psExe,$scriptFull
  Set-Item -Path $cmdKey -Value $command
}

Add-ForExtension -Extension '.docx'
Add-ForExtension -Extension '.docm'

Write-Host "コンテキストメニューを日本語で登録しました（.docx/.docm）：$newVerbName"
