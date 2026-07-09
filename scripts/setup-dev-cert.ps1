$ErrorActionPreference = "Stop"

$certDir = Join-Path $PSScriptRoot "..\certs"
$pfxPath = Join-Path $certDir "localhost.pfx"
$cerPath = Join-Path $certDir "localhost.cer"
$passwordText = "citation-map"
$password = ConvertTo-SecureString $passwordText -AsPlainText -Force

New-Item -ItemType Directory -Path $certDir -Force | Out-Null

$cert = New-SelfSignedCertificate `
  -DnsName "localhost" `
  -CertStoreLocation "Cert:\CurrentUser\My" `
  -FriendlyName "Citation Map localhost dev certificate" `
  -KeyAlgorithm RSA `
  -KeyLength 2048 `
  -KeyUsage DigitalSignature, KeyEncipherment `
  -TextExtension @("2.5.29.37={text}1.3.6.1.5.5.7.3.1") `
  -KeyExportPolicy Exportable `
  -NotAfter (Get-Date).AddYears(2)

Export-PfxCertificate -Cert $cert -FilePath $pfxPath -Password $password -Force | Out-Null
Export-Certificate -Cert $cert -FilePath $cerPath -Force | Out-Null
Import-Certificate -FilePath $cerPath -CertStoreLocation "Cert:\CurrentUser\Root" | Out-Null

Write-Host "Created and trusted Citation Map localhost certificate."
Write-Host "PFX: $pfxPath"
Write-Host "The Vite dev server will now use https://localhost:3000."
