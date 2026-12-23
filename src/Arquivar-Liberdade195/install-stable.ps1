param([string]$SourceDirectory=$PSScriptRoot,[string]$MigrateRuntime)
$ErrorActionPreference='Stop'
$source=(Resolve-Path -LiteralPath $SourceDirectory).Path
$root=Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Liberdade195'
$data=Join-Path $root 'data';$apps=Join-Path $root 'app'
$version=[regex]::Match((Get-Content (Join-Path $source 'ContextAddin.cs') -Raw),'AssemblyVersion\("([0-9.]+)"\)').Groups[1].Value
if($version -notmatch '^\d+\.\d+\.\d+\.\d+$'){throw 'Versão inválida.'}
$target=Join-Path $apps $version;$metadata=Join-Path $root 'installation.json';$pending=Join-Path $root 'pending-update.json'
$existing=$null;if(Test-Path $metadata){$existing=Get-Content $metadata -Raw|ConvertFrom-Json}
New-Item -ItemType Directory -Force $root,$data,$apps | Out-Null
$acl=Get-Acl -LiteralPath $data
$expectedSids=@([Security.Principal.WindowsIdentity]::GetCurrent().User.Value,'S-1-5-18')
$rules=@($acl.GetAccessRules($true,$true,[Security.Principal.SecurityIdentifier]))
$matching=@($rules|Where-Object {$_.IdentityReference.Value -in $expectedSids -and $_.AccessControlType -eq 'Allow' -and $_.FileSystemRights -eq 'FullControl' -and -not $_.IsInherited -and $_.InheritanceFlags -eq 'ContainerInherit, ObjectInherit' -and $_.PropagationFlags -eq 'None'})
# An already protected data directory needs no permission rewrite during updates.
if(-not($acl.AreAccessRulesProtected -and $rules.Count -eq 2 -and $matching.Count -eq 2 -and @($matching.IdentityReference.Value|Select-Object -Unique).Count -eq 2)){
$acl.SetAccessRuleProtection($true,$false)
foreach($sid in $expectedSids){
 $identity=New-Object Security.Principal.SecurityIdentifier($sid)
 $acl.AddAccessRule((New-Object Security.AccessControl.FileSystemAccessRule($identity,'FullControl','ContainerInherit,ObjectInherit','None','Allow')))
};Set-Acl $data $acl
}
$session=(Get-Process -Id $PID).SessionId
$outlookRunning=@(Get-Process OUTLOOK -ErrorAction SilentlyContinue|Where-Object SessionId -eq $session).Count -gt 0
$registered=Test-Path 'HKCU:\Software\Microsoft\Office\Outlook\Addins\Lib195.Archive'
if($existing -and $existing.version -eq $version -and $outlookRunning -and $registered){'Esta versão já está instalada. Uma nova compilação exige um novo número de versão.';exit 0}
New-Item -ItemType Directory -Force $target | Out-Null
if([IO.Path]::GetFullPath($target) -ne [IO.Path]::GetFullPath($source)){
 foreach($file in Get-ChildItem -LiteralPath $source -File){
  if($file.Extension -in @('.cjs','.js','.ps1','.cs','.xml','.json','.html','.css','.png','.txt') -and $file.Name -notin @('install-context-menu.ps1','uninstall-context-menu.ps1','install-local.ps1','uninstall-local.ps1')){Copy-Item -LiteralPath $file.FullName -Destination (Join-Path $target $file.Name) -Force}
 }
}
$compiler=Join-Path $env:WINDIR 'Microsoft.NET/Framework64/v4.0.30319/csc.exe'
if(-not(Test-Path $compiler)){$compiler=Join-Path $env:WINDIR 'Microsoft.NET/Framework/v4.0.30319/csc.exe'}
$dll=Join-Path $target 'Liberdade195.Native.dll'
if(-not(Test-Path $dll) -or (Get-Item (Join-Path $target 'ContextAddin.cs')).LastWriteTimeUtc -gt (Get-Item $dll).LastWriteTimeUtc -or (Get-Item (Join-Path $target 'ArchiveManager.cs')).LastWriteTimeUtc -gt (Get-Item $dll).LastWriteTimeUtc){
& $compiler /nologo /target:library /platform:anycpu /optimize+ /codepage:65001 /reference:System.dll /reference:System.Core.dll /reference:System.Drawing.dll /reference:System.Windows.Forms.dll /reference:System.Web.Extensions.dll /reference:Microsoft.CSharp.dll "/out:$dll" (Join-Path $target 'ContextAddin.cs') (Join-Path $target 'ArchiveManager.cs')
if($LASTEXITCODE -ne 0){throw 'Compilação falhou.'}
}
@{product='Liberdade195';version=$version}|ConvertTo-Json|Set-Content (Join-Path $target 'package.json') -Encoding UTF8
if($existing -and $existing.version -ne $version -and $outlookRunning){
 @{version=$version;source=$target}|ConvertTo-Json|Set-Content $pending -Encoding UTF8
 'Atualização preparada. Feche o Outlook e execute Atualizar.ps1 na pasta Liberdade195. A instalação ativa foi mantida.';exit 0
}
if(-not $MigrateRuntime){$legacy=[IO.Path]::GetFullPath((Join-Path $source '../../work/outlook-runtime'));if(Test-Path (Join-Path $legacy 'config.json')){$MigrateRuntime=$legacy}}
if(-not(Test-Path (Join-Path $data 'config.json')) -and (-not $MigrateRuntime -or -not(Test-Path (Join-Path $MigrateRuntime 'config.json')))){throw 'É necessária uma configuração local existente para migrar.'}
try{$health=Invoke-RestMethod 'https://localhost:38479/health' -TimeoutSec 3;if($health.busy -eq $true){throw 'Aguarde a operação atual antes de atualizar.'}}catch{if($_.Exception.Message -like 'Aguarde*'){throw}}
if($MigrateRuntime){$activeRequests=@(Get-ChildItem -LiteralPath $MigrateRuntime -File -Filter '*.json'|Where-Object {$_.Name -match '^[a-f0-9-]{36}\.json$' -and $_.LastWriteTimeUtc -gt [DateTime]::UtcNow.AddMinutes(-2)});if($activeRequests.Count){throw 'Aguarde o pedido atual do Outlook antes de migrar.'}}
$configurationPath=if(Test-Path (Join-Path $data 'config.json')){Join-Path $data 'config.json'}else{Join-Path $MigrateRuntime 'config.json'}
$preflight=Get-Content $configurationPath -Raw|ConvertFrom-Json
if(-not(Test-Path -LiteralPath $preflight.node) -or -not(Test-Path -LiteralPath $preflight.powershell)){throw 'Dependências locais não encontradas.'}
$certSource=if(Test-Path (Join-Path $data 'localhost.pfx')){Join-Path $data 'localhost.pfx'}else{Join-Path $MigrateRuntime 'localhost.pfx'}
if(-not(Test-Path -LiteralPath $certSource)){throw 'Certificado local não encontrado.'}
$oldLauncher=if($existing){Join-Path $root 'start.vbs'}elseif($MigrateRuntime){Join-Path $MigrateRuntime 'start.vbs'}else{$null}
$oldLauncherText=if($oldLauncher -and (Test-Path $oldLauncher)){Get-Content $oldLauncher -Raw}else{$null}
$stopped=$false
trap{
 if($stopped -and $oldLauncherText){try{$rescue=Join-Path $data 'rescue-start.vbs';$oldLauncherText|Set-Content $rescue -Encoding Unicode;Start-Process -FilePath (Join-Path $env:WINDIR 'System32/wscript.exe') -ArgumentList ('"'+$rescue+'"') -WindowStyle Hidden}catch{}}
 throw $_
}
$listener=Get-NetTCPConnection -LocalPort 38479 -State Listen -ErrorAction SilentlyContinue
if($listener){
 $process=Get-CimInstance Win32_Process -Filter ('ProcessId='+$listener.OwningProcess)
 if($process.Name -ne 'node.exe' -or ($process.CommandLine -notlike ('*'+$source+'*server.cjs*') -and $process.CommandLine -notlike ('*'+$root+'*server.cjs*'))){throw 'A porta está ocupada por outro processo.'}
 Stop-Process -Id $listener.OwningProcess;$stopped=$true
}
if($MigrateRuntime -and (Resolve-Path $MigrateRuntime).Path -ne $data){
 foreach($file in Get-ChildItem -LiteralPath $MigrateRuntime -File){
  if($file.Name -in @('config.json','localhost.pfx','localhost.cer','catalog-cache.json','suggestions-memory.json','archive-examples.json','movement-metrics.jsonl','performance.jsonl','context-addin.log','startup-diagnostics.jsonl') -or $file.Name -like '*.journal.jsonl'){Copy-Item -LiteralPath $file.FullName -Destination (Join-Path $data $file.Name) -Force}
 }
 $oldHistory=Join-Path $MigrateRuntime 'history'
 if(Test-Path $oldHistory){New-Item -ItemType Directory -Force (Join-Path $data 'history')|Out-Null;Get-ChildItem $oldHistory -File -Filter '*.json'|ForEach-Object {Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $data ('history/'+$_.Name)) -Force}}
}
$config=Get-Content (Join-Path $data 'config.json') -Raw|ConvertFrom-Json
if(-not(Test-Path -LiteralPath $config.node)){throw 'Node.js não encontrado.'}
$prog='Lib195.Archive';$clsid='{A97D6351-4A15-4C8D-9AC2-9A2CDA6FC190}';$assembly=[Reflection.AssemblyName]::GetAssemblyName($dll)
$platform=(Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue).Platform
$view=if($platform -eq 'x86'){[Microsoft.Win32.RegistryView]::Registry32}else{[Microsoft.Win32.RegistryView]::Registry64}
$base=[Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser,$view)
try{
 $addinRoot=$base.CreateSubKey('Software\Microsoft\Office\Outlook\Addins');$oldNames=@($addinRoot.GetSubKeyNames()|Where-Object {$_ -like 'Lib195.ContextArchive*'});$addinRoot.Dispose()
 foreach($old in $oldNames){try{$ol=[Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application');$ol.COMAddIns.Item($old).Connect=$false}catch{};$base.DeleteSubKeyTree(('Software\Microsoft\Office\Outlook\Addins\'+$old),$false)}
 function Key($name,$values){$key=$base.CreateSubKey($name);try{foreach($field in $values.Keys){if($values[$field] -is [int]){$key.SetValue($field,$values[$field],[Microsoft.Win32.RegistryValueKind]::DWord)}else{$key.SetValue($field,[string]$values[$field])}}}finally{$key.Dispose()}}
 $com='Software\Classes\CLSID\'+$clsid
 Key $com @{''='Arquivar Liberdade195'};Key ($com+'\ProgId') @{''=$prog};Key ('Software\Classes\'+$prog+'\CLSID') @{''=$clsid}
 $fields=@{''='mscoree.dll';Class='Lib195.ContextAddin';Assembly=$assembly.FullName;RuntimeVersion='v4.0.30319';CodeBase=[Uri]::UnescapeDataString(([Uri]$dll).AbsoluteUri);ThreadingModel='Both'}
 Key ($com+'\InprocServer32') $fields;Key ($com+'\InprocServer32\'+$version) $fields;Key ($com+'\Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}') @{}
 Key ('Software\Microsoft\Office\Outlook\Addins\'+$prog) @{FriendlyName='Arquivar Liberdade195';Description='Arquivo assistido de mensagens';LoadBehavior=3}
 Key 'Software\Liberdade195' @{RuntimeDirectory=$data;InstallDirectory=$target;Version=$version}
}finally{$base.Dispose()}
$launcher=Join-Path $root 'start.vbs';$nodePath=$config.node.Replace('"','""');$serverPath=(Join-Path $target 'server.cjs').Replace('"','""');$runtimePath=$data.Replace('"','""')
@"
Set shell = CreateObject("WScript.Shell")
shell.Environment("PROCESS")("LIB195_RUNTIME") = "$runtimePath"
shell.Run """$nodePath"" ""$serverPath""", 0, False
"@ | Set-Content $launcher -Encoding Unicode
$shortcutPath=Join-Path ([Environment]::GetFolderPath('Startup')) 'Arquivar Liberdade195.lnk'
$shell=New-Object -ComObject WScript.Shell;$shortcut=$shell.CreateShortcut($shortcutPath);$shortcut.TargetPath=Join-Path $env:WINDIR 'System32/wscript.exe';$shortcut.Arguments='"'+$launcher+'"';$shortcut.WorkingDirectory=$root;$shortcut.WindowStyle=7;$shortcut.Save()
@{version=$version;previousVersion=$(if($existing){$existing.version}else{''});appDirectory=$target;dataDirectory=$data;progId=$prog;installed=(Get-Date).ToString('o')}|ConvertTo-Json|Set-Content $metadata -Encoding UTF8
if(Test-Path $pending){Remove-Item -LiteralPath $pending -Force}
Copy-Item (Join-Path $target 'apply-update.ps1') (Join-Path $root 'Atualizar.ps1') -Force
Copy-Item (Join-Path $target 'uninstall-stable.ps1') (Join-Path $root 'Desinstalar.ps1') -Force
Start-Process -FilePath (Join-Path $env:WINDIR 'System32/wscript.exe') -ArgumentList ('"'+$launcher+'"') -WindowStyle Hidden
try{$ol=[Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application');$ol.COMAddIns.Update();$addin=$ol.COMAddIns.Item($prog);$addin.Connect=$true;'Ligado ao Outlook: '+$addin.Connect}catch{'O suplemento será carregado ao abrir o Outlook.'}
if(-not $outlookRunning){
 $allowedRoot=[IO.Path]::GetFullPath($apps).TrimEnd('\')+'\'
 foreach($folder in Get-ChildItem -LiteralPath $apps -Directory){
  if($folder.Name -eq $version -or ($existing -and $folder.Name -eq $existing.version) -or ($folder.Attributes -band [IO.FileAttributes]::ReparsePoint)){continue}
  $absolute=[IO.Path]::GetFullPath($folder.FullName);$marker=Join-Path $absolute 'package.json'
  if(-not $absolute.StartsWith($allowedRoot,[StringComparison]::OrdinalIgnoreCase) -or -not(Test-Path $marker)){continue}
  try{$owned=Get-Content $marker -Raw|ConvertFrom-Json;if($owned.product -eq 'Liberdade195' -and $owned.version -eq $folder.Name){Remove-Item -LiteralPath $absolute -Recurse -Force}}catch{}
 }
}
'Instalação estável concluída: '+$target
'Dados preservados: '+$data
