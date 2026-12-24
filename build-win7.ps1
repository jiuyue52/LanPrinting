# Backward-compatible entry point for the former Win7-specific script name.
param(
    [string]$OfflineDir,
    [string]$OutputDir = "$PSScriptRoot\dist"
)
& (Join-Path $PSScriptRoot 'build-windows.ps1') -Architecture x64 -OfflineDir $OfflineDir -OutputDir $OutputDir
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
