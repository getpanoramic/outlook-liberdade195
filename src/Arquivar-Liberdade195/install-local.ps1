$ErrorActionPreference='Stop'
$appDir=$PSScriptRoot
$runtime=[IO.Path]::GetFullPath((Join-Path $appDir '../../work/outlook-runtime'))
New-Item -ItemType Directory -Force -Path $runtime | Out-Null
# Credentials and message scratch files are restricted to this Windows account and SYSTEM.
$acl=Get-Acl $runtime;$acl.SetAccessRuleProtection($true,$false)
foreach($sid in @([Security.Principal.WindowsIdentity]::GetCurrent().User.Value,'S-1-5-18')){$identity=New-Object Security.Principal.SecurityIdentifier($sid);$rule=New-Object Security.AccessControl.FileSystemAccessRule($identity,'FullControl','ContainerInherit,ObjectInherit','None','Allow');$acl.AddAccessRule($rule)};Set-Acl -LiteralPath $runtime -AclObject $acl
$configFile=Join-Path $runtime 'config.json'
if(-not(Test-Path -LiteralPath $configFile)){
 $cert=New-SelfSignedCertificate -DnsName 'localhost' -CertStoreLocation 'Cert:\CurrentUser\My' -FriendlyName 'Arquivar Liberdade195 — localhost' -NotAfter (Get-Date).AddYears(2) -KeyExportPolicy Exportable -KeyAlgorithm RSA -KeyLength 2048 -HashAlgorithm SHA256 -Type SSLServerAuthentication
 $password=[Guid]::NewGuid().ToString('N')+[Guid]::NewGuid().ToString('N')
 $secure=ConvertTo-SecureString $password -AsPlainText -Force
 Export-PfxCertificate -Cert $cert -FilePath (Join-Path $runtime 'localhost.pfx') -Password $secure | Out-Null
 Export-Certificate -Cert $cert -FilePath (Join-Path $runtime 'localhost.cer') | Out-Null
 Import-Certificate -FilePath (Join-Path $runtime 'localhost.cer') -CertStoreLocation 'Cert:\CurrentUser\Root' | Out-Null
 @{pfxPassword=$password;thumbprint=$cert.Thumbprint;node=(Get-Command node.exe).Source;codex=(Get-Command codex.exe).Source;powershell=(Join-Path $env:WINDIR 'System32/WindowsPowerShell/v1.0/powershell.exe')} | ConvertTo-Json | Set-Content -LiteralPath $configFile -Encoding UTF8
}
$config=Get-Content -LiteralPath $configFile -Raw | ConvertFrom-Json
$launcher=Join-Path $runtime 'start.vbs'
$nodePath=$config.node.Replace('"','""');$serverPath=(Join-Path $appDir 'server.cjs').Replace('"','""')
@"
Set shell = CreateObject("WScript.Shell")
shell.Run """$nodePath"" ""$serverPath""", 0, False
"@ | Set-Content -LiteralPath $launcher -Encoding Unicode
$shortcutPath=Join-Path ([Environment]::GetFolderPath('Startup')) 'Arquivar Liberdade195.lnk'
$shell=New-Object -ComObject WScript.Shell;$shortcut=$shell.CreateShortcut($shortcutPath);$shortcut.TargetPath=Join-Path $env:WINDIR 'System32/wscript.exe';$shortcut.Arguments='"'+$launcher+'"';$shortcut.WorkingDirectory=$appDir;$shortcut.WindowStyle=7;$shortcut.Save()
Start-Process -FilePath (Join-Path $env:WINDIR 'System32/wscript.exe') -ArgumentList ('"'+$launcher+'"') -WindowStyle Hidden
Write-Output 'Serviço local instalado. Manifesto: '
Write-Output (Join-Path $appDir 'manifest.xml')
