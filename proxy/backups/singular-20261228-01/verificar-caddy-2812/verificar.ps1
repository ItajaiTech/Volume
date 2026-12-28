param([switch]$SomenteTeste)
$ErrorActionPreference='Stop'
$p=Join-Path $PSScriptRoot 'caddy-local-root.cer'
if((Get-FileHash -LiteralPath $p).Hash -ne '936C95A14CA89A691607DF42A37BA2B6E3E41EBDFAB7587F65FB2185191BA4EA'){throw 'Raiz incorreta. Operacao cancelada.'}
$id='7F8AA55A4DA02300E983A9E86205EEDF7E5CCA84'
function Show-RootState {
 foreach($scope in 'CurrentUser','LocalMachine'){
  foreach($store in 'Root','Disallowed'){
   Write-Host "$scope $store = $(Test-Path "Cert:\$scope\$store\$id")"
  }
 }
}
Show-RootState
if(!$SomenteTeste -and !(Test-Path "Cert:\CurrentUser\Root\$id")){
 if((Test-Path "Cert:\CurrentUser\Disallowed\$id") -or (Test-Path "Cert:\LocalMachine\Disallowed\$id")){throw 'Raiz bloqueada. Consulte o administrador.'}
 Write-Host 'Raiz ausente. Confira a impressao digital 7F8AA55A4DA02300E983A9E86205EEDF7E5CCA84 antes de aceitar.'
 Import-Certificate -FilePath $p -CertStoreLocation Cert:\CurrentUser\Root | Out-Null
 Show-RootState
}
foreach($site in 'ponto.test','volume.test'){
 $tcp=New-Object Net.Sockets.TcpClient
 $ssl=$null
 try{
  $tcp.Connect($site,443)
  Write-Host "$site $($tcp.Client.RemoteEndPoint)"
  $ssl=[Net.Security.SslStream]::new($tcp.GetStream(),$false)
  $ssl.AuthenticateAsClient($site)
  $chain=New-Object Security.Cryptography.X509Certificates.X509Chain
  $chain.ChainPolicy.RevocationMode='NoCheck'
  [void]$chain.ChainPolicy.ExtraStore.Add([Security.Cryptography.X509Certificates.X509Certificate2]::new("$PSScriptRoot\intermediate.cer"))
  $ok=$chain.Build([Security.Cryptography.X509Certificates.X509Certificate2]::new($ssl.RemoteCertificate))
  if(!$ok -or $chain.ChainElements[$chain.ChainElements.Count-1].Certificate.Thumbprint -ne $id){throw 'Cadeia diferente da esperada'}
  Write-Host 'OK - Windows confia na raiz correta' -ForegroundColor Green
 }catch{Write-Host "FALHA $site $($_.Exception.GetBaseException().Message)" -ForegroundColor Red}
 finally{if($ssl){$ssl.Dispose()};$tcp.Dispose()}
}


