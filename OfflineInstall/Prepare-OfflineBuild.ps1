<#
.SYNOPSIS
    Stages the offline NuGet packages into VSTO2\packages\ so MSBuild /
    Visual Studio can compile OutlookAI completely offline without NuGet restore.
#>
$ErrorActionPreference = "Stop"
$offlineDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$repoRoot   = Split-Path -Parent $offlineDir
$srcPkgs    = Join-Path $offlineDir "packages"
$dstPkgs    = Join-Path $repoRoot "VSTO2\packages"

if (-not (Test-Path -LiteralPath $srcPkgs)) {
    throw "Missing '$srcPkgs'. Ensure OfflineInstall\packages exists."
}

New-Item -ItemType Directory -Path $dstPkgs -Force | Out-Null
Write-Host "Copying offline packages to $dstPkgs ..." -ForegroundColor Cyan
Copy-Item -Path (Join-Path $srcPkgs "*") -Destination $dstPkgs -Recurse -Force
Write-Host "Done. You can now compile offline (without /restore):" -ForegroundColor Green
Write-Host '  msbuild VSTO2\OutlookAI\OutlookAI.csproj /p:Configuration=Release /p:Platform="Any CPU" /p:SignManifests=false'
