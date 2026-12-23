$ErrorActionPreference='Stop'
$root=Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Liberdade195'
$prog='Lib195.Archive';$clsid='{A97D6351-4A15-4C8D-9AC2-9A2CDA6FC190}'
try{$ol=[Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application');$ol.COMAddIns.Item($prog).Connect=$false}catch{}
foreach($view in @([Microsoft.Win32.RegistryView]::Registry32,[Microsoft.Win32.RegistryView]::Registry64)){
 $base=[Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser,$view)
 try{foreach($key in @(('Software\Microsoft\Office\Outlook\Addins\'+$prog),('Software\Classes\'+$prog),('Software\Classes\CLSID\'+$clsid))){$base.DeleteSubKeyTree($key,$false)}}finally{$base.Dispose()}
}
$shortcut=Join-Path ([Environment]::GetFolderPath('Startup')) 'Arquivar Liberdade195.lnk'
if(Test-Path $shortcut){$shell=New-Object -ComObject WScript.Shell;$link=$shell.CreateShortcut($shortcut);if($link.Arguments -like ('*'+$root+'*')){Remove-Item -LiteralPath $shortcut -Force}}
$listener=Get-NetTCPConnection -LocalPort 38479 -State Listen -ErrorAction SilentlyContinue
if($listener){$process=Get-CimInstance Win32_Process -Filter ('ProcessId='+$listener.OwningProcess);if($process.Name -eq 'node.exe' -and $process.CommandLine -like ('*'+$root+'*server.cjs*')){Stop-Process -Id $listener.OwningProcess}}
'Integração desativada. Os dados e o histórico foram preservados em '+(Join-Path $root 'data')
