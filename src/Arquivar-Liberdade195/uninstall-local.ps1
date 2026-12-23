$ErrorActionPreference='Stop'
$appDir=$PSScriptRoot;$runtime=[IO.Path]::GetFullPath((Join-Path $appDir '../../work/outlook-runtime'))
$serverPath=Join-Path $appDir 'server.cjs'
Get-CimInstance Win32_Process -Filter "name='node.exe'" | Where-Object {$_.CommandLine -and $_.CommandLine.Contains($serverPath)} | ForEach-Object {Stop-Process -Id $_.ProcessId}
$shortcut=Join-Path ([Environment]::GetFolderPath('Startup')) 'Arquivar Liberdade195.lnk';if(Test-Path -LiteralPath $shortcut){Remove-Item -LiteralPath $shortcut}
$configPath=Join-Path $runtime 'config.json';if(Test-Path -LiteralPath $configPath){$config=Get-Content -LiteralPath $configPath -Raw | ConvertFrom-Json;foreach($store in @('Root','My')){$certPath='Cert:\CurrentUser\'+$store+'\'+$config.thumbprint;if(Test-Path -LiteralPath $certPath){Remove-Item -LiteralPath $certPath}}}
Write-Output 'Serviço parado; arranque automático e certificado local removidos. Remova também o suplemento em Os meus suplementos no Outlook.'
