# Instala somente o certificado publico raiz Caddy, sem chave privada.
# Padrao: CurrentUser\Root (sem elevacao). Use -AllUsers em PowerShell Administrador
# para instalar no LocalMachine\Root e disponibilizar a todos os usuarios.
param([switch]$AllUsers)
$ErrorActionPreference = 'Stop'
$expectedSha256 = 'D762A4B03D6AC3295772FFCD8EA434996F7E600475F82E34EB13E610A86EE225'
$certPath = Join-Path $PSScriptRoot 'caddy-local-root.cer'
$actualSha256 = (Get-FileHash -Algorithm SHA256 -LiteralPath $certPath).Hash
if ($actualSha256 -ne $expectedSha256) { throw 'SHA-256 divergente: certificado nao instalado.' }
$cert = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($certPath)
if ($cert.Subject -ne 'CN=Caddy Local Authority - 2026 ECC Root' -or $cert.Thumbprint -ne 'E8BBCD76277E4FB2DD5B595888E35FE3E7B6F571' -or $cert.HasPrivateKey) { throw 'Identidade/arquivo inesperado ou contem chave privada.' }
if ($AllUsers) {
    $principal = [Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()
    if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) { throw 'Abra PowerShell como Administrador para usar -AllUsers.' }
    $store = 'Cert:\LocalMachine\Root'
} else { $store = 'Cert:\CurrentUser\Root' }
if (Get-ChildItem $store | Where-Object Thumbprint -EQ $cert.Thumbprint) { "A raiz Caddy ja esta instalada em $store."; exit 0 }
Import-Certificate -FilePath $certPath -CertStoreLocation $store | Out-Null
"Raiz Caddy instalada em $store. Feche e reabra o navegador para atualizar a confianca." 
