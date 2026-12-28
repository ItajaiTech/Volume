param([switch]$AllUsers)

$ErrorActionPreference = 'Stop'
$serverIp = '192.168.1.10'
$domains = @(
    'financeiro.test',
    'volume.test',
    
    'ponto.test',
    'util.test',
    'kdt.test',
    'rma.test'
)
$expectedSha256 = '936C95A14CA89A691607DF42A37BA2B6E3E41EBDFAB7587F65FB2185191BA4EA'
$expectedThumbprint = '7F8AA55A4DA02300E983A9E86205EEDF7E5CCA84'
$certPath = Join-Path $PSScriptRoot 'caddy-local-root.cer'

$principal = [Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    throw 'Execute este instalador como Administrador para atualizar o arquivo hosts.'
}

$actualSha256 = (Get-FileHash -Algorithm SHA256 -LiteralPath $certPath).Hash
if ($actualSha256 -ne $expectedSha256) {
    throw 'SHA-256 divergente: certificado nao instalado.'
}

$cert = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($certPath)
if ($cert.Subject -ne 'CN=Caddy Local Authority - 2026 ECC Root' -or
    $cert.Thumbprint -ne $expectedThumbprint -or $cert.HasPrivateKey) {
    throw 'Certificado inesperado ou arquivo contem chave privada.'
}

$store = if ($AllUsers) { 'Cert:\LocalMachine\Root' } else { 'Cert:\CurrentUser\Root' }
if (-not (Get-ChildItem $store | Where-Object Thumbprint -EQ $cert.Thumbprint)) {
    Import-Certificate -FilePath $certPath -CertStoreLocation $store | Out-Null
}

$hostsPath = Join-Path $env:SystemRoot 'System32\drivers\etc\hosts'
$markerStart = '# BEGIN SITES INTERNOS .TEST'
$markerEnd = '# END SITES INTERNOS .TEST'
$existing = [IO.File]::ReadAllText($hostsPath)
$pattern = '(?ms)^' + [regex]::Escape($markerStart) + '.*?^' + [regex]::Escape($markerEnd) + '\r?\n?'
$clean = [regex]::Replace($existing, $pattern, '').TrimEnd()
$entries = ($domains | ForEach-Object { "$serverIp`t$_" }) -join [Environment]::NewLine
$block = "$markerStart`r`n$entries`r`n$markerEnd"
$backupPath = "$hostsPath.backup-$(Get-Date -Format 'yyyyMMdd-HHmmss')"
Copy-Item -LiteralPath $hostsPath -Destination $backupPath -Force
[IO.File]::WriteAllText($hostsPath, "$clean`r`n`r`n$block`r`n", [Text.UTF8Encoding]::new($false))
Clear-DnsClientCache

Write-Host "Certificado instalado em $store." -ForegroundColor Green
Write-Host "Hosts atualizado para ${serverIp}: $($domains -join ', ')." -ForegroundColor Green
Write-Host "Backup criado em $backupPath." -ForegroundColor Yellow

