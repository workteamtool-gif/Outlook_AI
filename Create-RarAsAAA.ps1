<#
.SYNOPSIS
    Archives C:\temp\OutlookAI to a RAR file, overwrites its first 4 bytes
    with ASCII "AAAA", and saves it as C:\temp\AAA (no extension). Only
    after all of that succeeds, it moves the finished file to O:\.
    No parameters - just double-click Make-AAA.bat.

.DESCRIPTION
    1. Finds WinRAR's rar.exe (required to create a real .rar archive).
    2. Creates a temporary .rar containing C:\temp\OutlookAI.
    3. Moves it to C:\temp\AAA.
    4. Overwrites the first 4 bytes with 41 41 41 41 ("AAAA").
    5. Only after steps 1-4 succeed, moves the finished file to O:\AAA.

    WARNING: A RAR file starts with the signature 52 61 72 21 ("Rar!").
    Replacing the first 4 bytes corrupts that signature, so the result
    will NOT open as a RAR archive until the first 4 bytes are restored
    to 52 61 72 21.
#>

# --- Static paths (no parameters) -------------------------------------------
$FolderPath = 'C:\temp\OutlookAI'
$OutputFile = 'C:\temp\AAA'
$FinalDir   = 'O:\'
$FinalFile  = Join-Path $FinalDir 'AAA'

$ErrorActionPreference = 'Stop'

if (-not (Test-Path $FolderPath -PathType Container)) {
    throw "Folder not found: $FolderPath"
}

# --- 1. Locate rar.exe -------------------------------------------------------
$candidates = @(
    (Join-Path $env:ProgramFiles 'WinRAR\Rar.exe'),
    (Join-Path ${env:ProgramFiles(x86)} 'WinRAR\Rar.exe'),
    (Join-Path $env:LOCALAPPDATA 'WinRAR\Rar.exe')
)
$rarExe = $candidates | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $rarExe) {
    $cmd = Get-Command rar.exe -ErrorAction SilentlyContinue
    if ($cmd) { $rarExe = $cmd.Source }
}
if (-not $rarExe) {
    throw "rar.exe not found. Install WinRAR (https://www.rarlab.com/) or add rar.exe to PATH, then re-run."
}
Write-Host "Using rar.exe: $rarExe"
Write-Host "Archiving:     $FolderPath"
Write-Host "Output:        $OutputFile"
Write-Host ""

# --- 2. Create a temporary .rar of the folder --------------------------------
$tempRar = Join-Path $env:TEMP ("rar_" + [Guid]::NewGuid().ToString('N') + '.rar')
try {
    if (Test-Path $tempRar) { Remove-Item $tempRar -Force }
    & $rarExe a -r -y $tempRar $FolderPath | Out-Host
    if ($LASTEXITCODE -gt 1) { throw "rar.exe failed with exit code $LASTEXITCODE" }
    if (-not (Test-Path $tempRar)) { throw "rar.exe did not create the archive." }

    # --- 3. Move it to the output path (name AAA, no extension) ---------------
    $destDir = Split-Path -Parent $OutputFile
    if ($destDir -and -not (Test-Path $destDir)) {
        New-Item -ItemType Directory -Path $destDir -Force | Out-Null
    }
    if (Test-Path $OutputFile) { Remove-Item $OutputFile -Force }
    Move-Item -LiteralPath $tempRar -Destination $OutputFile

    # --- 4. Overwrite the first 4 bytes with ASCII "AAAA" --------------------
    $bytes  = [System.Text.Encoding]::ASCII.GetBytes('AAAA')
    $stream = [System.IO.File]::Open($OutputFile, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite)
    try {
        [void]$stream.Seek(0, [System.IO.SeekOrigin]::Begin)
        $stream.Write($bytes, 0, $bytes.Length)
        $stream.Flush()
    }
    finally {
        $stream.Dispose()
    }

    Write-Host ""
    Write-Host "Created: $OutputFile"
    Write-Host "First 4 bytes are now: 41 41 41 41 (AAAA)"

    # --- 5. Only now that everything above succeeded: move AAA to O:\ --------
    if (-not (Test-Path $FinalDir -PathType Container)) {
        throw "Drive/folder not found: $FinalDir (the finished file was left at $OutputFile)"
    }
    if (Test-Path $FinalFile) { Remove-Item $FinalFile -Force }
    Move-Item -LiteralPath $OutputFile -Destination $FinalFile
    Write-Host "Moved to: $FinalFile"

    Write-Host "WARNING: The RAR signature was overwritten, so this file will not open as RAR until the first 4 bytes are restored to 52 61 72 21 (Rar!)." -ForegroundColor Yellow
}
finally {
    if (Test-Path $tempRar) { Remove-Item $tempRar -Force -ErrorAction SilentlyContinue }
}
