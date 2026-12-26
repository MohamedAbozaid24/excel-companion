# Creates a self-signed localhost certificate and trusts it in the current user's
# Root store so the Excel task pane can call the local HTTPS proxy without errors.
$ErrorActionPreference = "Stop"
$dir = "F:\excel-companion\local-proxy"
New-Item -ItemType Directory -Force $dir | Out-Null
$pfx = Join-Path $dir "localhost.pfx"
if (Test-Path $pfx) { Remove-Item $pfx -Force }

$cert = New-SelfSignedCertificate `
  -Subject "CN=localhost" `
  -DnsName "localhost", "127.0.0.1" `
  -CertStoreLocation "Cert:\CurrentUser\My" `
  -KeyUsage DigitalSignature, KeyEncipherment `
  -NotAfter (Get-Date).AddYears(3)

$pwd = ConvertTo-SecureString -String "excel-companion" -Force -AsPlainText
Export-PfxCertificate -Cert $cert -FilePath $pfx -Password $pwd | Out-Null

$store = New-Object System.Security.Cryptography.X509Certificates.X509Store("Root", "CurrentUser")
$store.Open("ReadWrite")
$store.Add($cert)
$store.Close()
Write-Host "Trusted cert created: $pfx (thumbprint $($cert.Thumbprint))"
