$ErrorActionPreference='Stop'
$runtime=[IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../../work/outlook-runtime'))
& (Join-Path $PSScriptRoot 'install-stable.ps1') -SourceDirectory $PSScriptRoot -MigrateRuntime $runtime
