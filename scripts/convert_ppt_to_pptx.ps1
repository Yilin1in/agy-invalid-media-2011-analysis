<#
.SYNOPSIS
    Batch-convert legacy Office 97-2003 .ppt files to .pptx using local Microsoft PowerPoint COM,
    then verify every generated .pptx archive.
.PARAMETER Path
    Root directory to scan recursively for .ppt files.
.PARAMETER DeleteOriginals
    Optional switch to delete original .ppt files after verifying the generated .pptx file.
#>
param(
    [Parameter(Mandatory = $true)]
    [string]$Path,

    [switch]$DeleteOriginals
)

$ErrorActionPreference = 'Stop'

$pptFiles = Get-ChildItem -Path $Path -Recurse -File |
    Where-Object { $_.Extension -ieq '.ppt' } |
    Sort-Object FullName

if ($pptFiles.Count -eq 0) {
    Write-Host "No .ppt files found under: $Path"
    exit 0
}

Write-Host "Found $($pptFiles.Count) .ppt file(s)."

$hadPptRunning = @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
$app = New-Object -ComObject PowerPoint.Application
try { $app.DisplayAlerts = 1 } catch {}

Add-Type -AssemblyName System.IO.Compression.FileSystem

$converted = 0
$failed = 0

try {
    foreach ($f in $pptFiles) {
        $outPath = [System.IO.Path]::ChangeExtension($f.FullName, '.pptx')
        Write-Host "Converting: $($f.FullName) -> $outPath"
        $pres = $null
        try {
            # Open(FileName, ReadOnly=msoTrue(-1), Untitled=msoFalse(0), WithWindow=msoFalse(0))
            $pres = $app.Presentations.Open($f.FullName, -1, 0, 0)
            $slides = $pres.Slides.Count
            # 24 = ppSaveAsOpenXMLPresentation (.pptx)
            $pres.SaveAs($outPath, 24)

            # Verify valid ZIP container
            $zip = [System.IO.Compression.ZipFile]::OpenRead($outPath)
            $entryCount = $zip.Entries.Count
            $zip.Dispose()

            Write-Host "  OK ($slides slides, $entryCount ZIP entries)"
            $converted++

            if ($DeleteOriginals) {
                Remove-Item -LiteralPath $f.FullName
                Write-Host "  Deleted original: $($f.FullName)"
            }
        } catch {
            Write-Host "  ERROR: $_"
            $failed++
        } finally {
            if ($null -ne $pres) {
                try { $pres.Close() } catch {}
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres)
            }
        }
    }
} finally {
    if (-not $hadPptRunning) {
        try { $app.Quit() } catch {}
    }
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app)
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

Write-Host "`nDone: converted=$converted, failed=$failed"
if ($failed -gt 0) { exit 1 }
