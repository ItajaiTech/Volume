# Instala somente o certificado publico raiz Caddy, sem chave privada.
# Padrao: CurrentUser\Root (sem elevacao). Use -AllUsers em PowerShell Administrador
# para instalar no LocalMachine\Root e disponibilizar a todos os usuarios.
param([switch]$AllUsers)
$ErrorActionPreference = 'Stop'
$expectedSha256 = '936C95A14CA89A691607DF42A37BA2B6E3E41EBDFAB7587F65FB2185191BA4EA'
$certPath = Join-Path $PSScriptRoot 'caddy-local-root.cer'
$actualSha256 = (Get-FileHash -Algorithm SHA256 -LiteralPath $certPath).Hash
if ($actualSha256 -ne $expectedSha256) { throw 'SHA-256 divergente: certificado nao instalado.' }
$cert = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($certPath)
if ($cert.Subject -ne 'CN=Caddy Local Authority - 2026 ECC Root' -or $cert.Thumbprint -ne '7F8AA55A4DA02300E983A9E86205EEDF7E5CCA84' -or $cert.HasPrivateKey) { throw 'Identidade/arquivo inesperado ou contem chave privada.' }
if ($AllUsers) {
    $principal = [Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()
    if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) { throw 'Abra PowerShell como Administrador para usar -AllUsers.' }
    $store = 'Cert:\LocalMachine\Root'
} else { $store = 'Cert:\CurrentUser\Root' }
if (Get-ChildItem $store | Where-Object Thumbprint -EQ $cert.Thumbprint) { "A raiz Caddy ja esta instalada em $store."; exit 0 }
Import-Certificate -FilePath $certPath -CertStoreLocation $store | Out-Null
"Raiz Caddy instalada em $store. Feche e reabra o navegador para atualizar a confianca." 
