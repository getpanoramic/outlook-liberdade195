param([Parameter(Mandatory=$true)][string]$RuntimeDirectory)
$ErrorActionPreference='Stop'
[Console]::InputEncoding=New-Object System.Text.UTF8Encoding($false)
[Console]::OutputEncoding=New-Object System.Text.UTF8Encoding($false)
$engine=Join-Path $PSScriptRoot 'outlook.ps1'
$runtimeRoot=[IO.Path]::GetFullPath($RuntimeDirectory).TrimEnd('\')+'\'
[Console]::WriteLine('{"ready":true}')
while($null -ne ($line=[Console]::ReadLine())){
 $request=$null
 try{
  $request=$line|ConvertFrom-Json
  if(-not $request.id -or -not $request.file){throw 'Pedido de execução inválido.'}
  $file=[IO.Path]::GetFullPath([string]$request.file)
  if(-not $file.StartsWith($runtimeRoot,[StringComparison]::OrdinalIgnoreCase) -or [IO.Path]::GetExtension($file) -ne '.json'){throw 'Ficheiro de pedido fora da pasta de execução.'}
  $global:LASTEXITCODE=0
  $output=@(& $engine -RequestFile $file)
  $reply=@{id=[string]$request.id;code=[int]$global:LASTEXITCODE;out=($output -join "`n")}
 }catch{
  $reply=@{id=$(if($request){[string]$request.id}else{''});code=1;out=(@{error='Falha no executor local do Outlook.'}|ConvertTo-Json -Compress)}
 }
 [Console]::WriteLine(($reply|ConvertTo-Json -Depth 4 -Compress))
}
