Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Remove-ForExtension {
  param([Parameter(Mandatory=$true)][string]$Extension)
  $names = @('テキスト+画像を抽出', 'Extract Text+Images')
  $removed = $false
  foreach ($n in $names) {
    $base = "HKCU:\Software\Classes\SystemFileAssociations\$Extension\shell\$n"
    if (Test-Path -LiteralPath $base) {
      Remove-Item -LiteralPath $base -Recurse -Force -ErrorAction SilentlyContinue
      $removed = $true
    }
  }
  if ($removed) { Write-Host "Removed context menu for $Extension" } else { Write-Host "No context menu found for $Extension" }
}

Remove-ForExtension -Extension '.docx'
Remove-ForExtension -Extension '.docm'
