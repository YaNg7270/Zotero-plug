param(
  [switch]$SkipTests
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)

$root = Split-Path -Parent $PSScriptRoot
$dist = Join-Path $root "dist"
$native = Join-Path $root "native"
$release = Join-Path $root "release"
$build = Join-Path $root ".cache\portable-build"
$sdkCache = Join-Path $root ".cache\webview2\1.0.2365.46"
$webViewVersion = "1.0.2365.46"
$resourcePrefix = "CitationMap.Resources"

function Invoke-Step([string]$Command, [string[]]$Arguments) {
  & $Command @Arguments
  if ($LASTEXITCODE -ne 0) {
    throw "Command failed: $Command $($Arguments -join ' ')"
  }
}

function Find-WebView2Sdk {
  $cachedCore = Join-Path $sdkCache "Microsoft.Web.WebView2.Core.dll"
  $cachedWinForms = Join-Path $sdkCache "Microsoft.Web.WebView2.WinForms.dll"
  $cachedLoader = Join-Path $sdkCache "WebView2Loader.dll"
  if ((Test-Path $cachedCore) -and (Test-Path $cachedWinForms) -and (Test-Path $cachedLoader)) {
    return $sdkCache
  }

  $officeCandidates = @(
    "C:\Program Files\Microsoft Office\root\Office16\ADDINS\Microsoft Power Query for Excel Integrated\bin",
    "C:\Program Files (x86)\Microsoft Office\root\Office16\ADDINS\Microsoft Power Query for Excel Integrated\bin"
  )
  foreach ($candidate in $officeCandidates) {
    if ((Test-Path (Join-Path $candidate "Microsoft.Web.WebView2.Core.dll")) -and
        (Test-Path (Join-Path $candidate "Microsoft.Web.WebView2.WinForms.dll")) -and
        (Test-Path (Join-Path $candidate "WebView2Loader.dll"))) {
      New-Item -ItemType Directory -Force -Path $sdkCache | Out-Null
      Copy-Item (Join-Path $candidate "Microsoft.Web.WebView2.Core.dll") $cachedCore -Force
      Copy-Item (Join-Path $candidate "Microsoft.Web.WebView2.WinForms.dll") $cachedWinForms -Force
      Copy-Item (Join-Path $candidate "WebView2Loader.dll") $cachedLoader -Force
      return $sdkCache
    }
  }

  New-Item -ItemType Directory -Force -Path $sdkCache | Out-Null
  $packagePath = Join-Path $build "Microsoft.Web.WebView2.$webViewVersion.nupkg"
  $packageDirectory = Join-Path $build "webview2-package"
  Invoke-WebRequest `
    -Uri "https://www.nuget.org/api/v2/package/Microsoft.Web.WebView2/$webViewVersion" `
    -OutFile $packagePath `
    -UseBasicParsing
  if (Test-Path $packageDirectory) { Remove-Item $packageDirectory -Recurse -Force }
  Expand-Archive -Path $packagePath -DestinationPath $packageDirectory
  Copy-Item (Join-Path $packageDirectory "lib\net462\Microsoft.Web.WebView2.Core.dll") $cachedCore
  Copy-Item (Join-Path $packageDirectory "lib\net462\Microsoft.Web.WebView2.WinForms.dll") $cachedWinForms
  Copy-Item (Join-Path $packageDirectory "runtimes\win-x64\native\WebView2Loader.dll") $cachedLoader
  return $sdkCache
}

function New-AppIcon([string]$PngPath, [string]$IcoPath) {
  Add-Type -AssemblyName System.Drawing
  $bitmap = [System.Drawing.Bitmap]::FromFile($PngPath)
  try {
    $handle = $bitmap.GetHicon()
    try {
      $icon = [System.Drawing.Icon]::FromHandle($handle)
      $stream = [System.IO.File]::Create($IcoPath)
      try { $icon.Save($stream) } finally { $stream.Dispose() }
    } finally {
      Add-Type -Namespace NativeMethods -Name User32 -MemberDefinition '[DllImport("user32.dll")] public static extern bool DestroyIcon(IntPtr hIcon);'
      [NativeMethods.User32]::DestroyIcon($handle) | Out-Null
    }
  } finally {
    $bitmap.Dispose()
  }
}

Push-Location $root
try {
  if (-not $SkipTests) {
    Invoke-Step "npm.cmd" @("test")
  }
  Invoke-Step "npm.cmd" @("run", "build:portable:web")

  New-Item -ItemType Directory -Force -Path $release, $build | Out-Null
  Get-ChildItem $dist -Recurse -Filter "*.map" | Remove-Item -Force

  $webArchive = Join-Path $build "WebApp.zip"
  if (Test-Path $webArchive) { Remove-Item $webArchive -Force }
  Compress-Archive -Path (Join-Path $dist "*") -DestinationPath $webArchive -CompressionLevel Optimal

  $sdk = Find-WebView2Sdk
  $coreDll = Join-Path $sdk "Microsoft.Web.WebView2.Core.dll"
  $winFormsDll = Join-Path $sdk "Microsoft.Web.WebView2.WinForms.dll"
  $loaderDll = Join-Path $sdk "WebView2Loader.dll"
  $iconPng = Join-Path $root "public\assets\icon-80.png"
  $iconIco = Join-Path $build "CitationMap.ico"
  New-AppIcon $iconPng $iconIco

  $framework = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319"
  $csc = Join-Path $framework "csc.exe"
  if (-not (Test-Path $csc)) {
    throw ".NET Framework x64 compiler was not found."
  }

  $output = Join-Path $release "CitationMap.exe"
  $source = Join-Path $native "CitationMapHost.cs"
  $references = @(
    "System.dll",
    "System.Core.dll",
    "System.Drawing.dll",
    "System.Windows.Forms.dll",
    "System.Web.Extensions.dll",
    "System.IO.Compression.dll",
    "System.IO.Compression.FileSystem.dll",
    "System.Net.Http.dll",
    "Microsoft.CSharp.dll",
    $coreDll,
    $winFormsDll
  )
  $arguments = @(
    "/nologo",
    "/target:winexe",
    "/platform:x64",
    "/optimize+",
    "/debug-",
    "/codepage:65001",
    "/out:$output",
    "/win32icon:$iconIco",
    "/resource:$webArchive,$resourcePrefix.WebApp.zip",
    "/resource:$coreDll,$resourcePrefix.Microsoft.Web.WebView2.Core.dll",
    "/resource:$winFormsDll,$resourcePrefix.Microsoft.Web.WebView2.WinForms.dll",
    "/resource:$loaderDll,$resourcePrefix.WebView2Loader.dll",
    "/resource:$iconPng,$resourcePrefix.AppIcon.png"
  )
  $arguments += $references | ForEach-Object { "/reference:$_" }
  $arguments += $source
  Invoke-Step $csc $arguments

  $size = (Get-Item $output).Length
  if ($size -gt 8MB) {
    throw "CitationMap.exe is $([Math]::Round($size / 1MB, 2)) MB, above the 8 MB limit."
  }
  if (Get-ChildItem $dist -Recurse -Filter "*.map") {
    throw "Portable dist still contains source maps."
  }

  $hash = (Get-FileHash $output -Algorithm SHA256).Hash.ToLowerInvariant()
  Write-Host ""
  Write-Host "Created: $output"
  Write-Host "Size: $([Math]::Round($size / 1MB, 2)) MB"
  Write-Host "SHA-256: $hash"
} finally {
  Pop-Location
}
