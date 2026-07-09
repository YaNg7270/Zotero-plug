param(
  [string]$ShareName = "CitationMapAddin"
)

$ErrorActionPreference = "Stop"
$projectPath = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$manifestPath = Join-Path $projectPath "manifest.xml"

if (-not (Test-Path $manifestPath)) {
  throw "manifest.xml was not found at $manifestPath"
}

$identity = "$env:USERDOMAIN\$env:USERNAME"
$share = Get-SmbShare -Name $ShareName -ErrorAction SilentlyContinue

if (-not $share) {
  New-SmbShare -Name $ShareName -Path $projectPath -ReadAccess $identity | Out-Null
} elseif ($share.Path -ne $projectPath) {
  throw "A share named $ShareName already exists at $($share.Path). Use another share name."
} else {
  Grant-SmbShareAccess -Name $ShareName -AccountName $identity -AccessRight Read -Force | Out-Null
}

$catalogUrl = "\\$env:COMPUTERNAME\$ShareName"
$base = "HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs"
New-Item -Path $base -Force | Out-Null

$oldCatalogs = Get-ChildItem $base -ErrorAction SilentlyContinue |
  Where-Object {
    $url = (Get-ItemProperty $_.PsPath).Url
    $url -eq $projectPath -or
      $url -eq "\\$env:COMPUTERNAME\Zotero plug" -or
      $url -eq "\\$env:COMPUTERNAME\ZoteroPlug" -or
      $url -eq $catalogUrl
  }

foreach ($catalog in $oldCatalogs) {
  Remove-Item $catalog.PsPath -Recurse -Force
}

$existing = Get-ChildItem $base -ErrorAction SilentlyContinue |
  Where-Object { (Get-ItemProperty $_.PsPath).Url -eq $catalogUrl } |
  Select-Object -First 1

if (-not $existing) {
  $id = "{" + [guid]::NewGuid().ToString() + "}"
  $key = Join-Path $base $id
  New-Item -Path $key -Force | Out-Null
  New-ItemProperty -Path $key -Name "Id" -Value $id -PropertyType String -Force | Out-Null
  New-ItemProperty -Path $key -Name "Url" -Value $catalogUrl -PropertyType String -Force | Out-Null
  New-ItemProperty -Path $key -Name "Flags" -Value 1 -PropertyType DWord -Force | Out-Null
}

Write-Host "Word add-in catalog registered:"
Write-Host "  $catalogUrl"
Write-Host ""
Write-Host "Next:"
Write-Host "  1. Close all Word windows."
Write-Host "  2. Reopen Word."
Write-Host "  3. Insert > My Add-ins > Shared Folder > Citation Map > Add."
