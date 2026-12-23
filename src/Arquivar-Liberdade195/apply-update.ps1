$ErrorActionPreference='Stop'
$pending=Join-Path $PSScriptRoot 'pending-update.json'
if(-not(Test-Path $pending)){'Não há atualização preparada.';exit}
$update=Get-Content $pending -Raw|ConvertFrom-Json
$root=[IO.Path]::GetFullPath((Join-Path $PSScriptRoot 'app')).TrimEnd('\')+'\'
$source=[IO.Path]::GetFullPath([string]$update.source)
if(-not $source.StartsWith($root,[StringComparison]::OrdinalIgnoreCase)){throw 'Pasta de atualização inválida.'}
& (Join-Path $source 'install-stable.ps1') -SourceDirectory $source
