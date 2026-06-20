<#
.SYNOPSIS
    Import .bas/.cls files from src/ into a baseline .xlsm workbook.
    All default paths are auto-detected from the current working directory,
    falling back to the script's own directory.

.PARAMETER BaselinePath
    Path to the baseline .xlsm file. Auto-detected if omitted.

.PARAMETER SrcDir
    Path to the src/ directory containing VBA export files.
    Default: <ProjectRoot>\src

.PARAMETER OutputPath
    Path for the built .xlsm output. Default: <ProjectRoot>\build\<ProjectName>.xlsm
#>

param(
    [string]$BaselinePath,
    [string]$SrcDir,
    [string]$OutputPath
)

# Auto-detect .xlsm: search current directory first, then script directory
function Find-ProjectXlsm {
    $searchDirs = @((Get-Location).Path, $PSScriptRoot) | Select-Object -Unique
    foreach ($dir in $searchDirs) {
        $found = Get-ChildItem -Path $dir -Filter "*.xlsm" -File -ErrorAction SilentlyContinue
        if ($found.Count -eq 1) { return $found[0].FullName }
        if ($found.Count -gt 1) { return $null }  # ambiguous
    }
    return $null
}

if (-not $BaselinePath) {
    $BaselinePath = Find-ProjectXlsm
    if (-not $BaselinePath) {
        Write-Error "Cannot auto-detect .xlsm file. Specify -BaselinePath or ensure exactly one .xlsm exists in the current directory."
        exit 1
    }
}

$projectRoot = Split-Path $BaselinePath -Parent
$projectName = [System.IO.Path]::GetFileNameWithoutExtension($BaselinePath)

if (-not $SrcDir)   { $SrcDir = Join-Path $projectRoot "src" }
if (-not $OutputPath) { $OutputPath = Join-Path $projectRoot "build\$projectName.xlsm" }

$ErrorActionPreference = "Continue"

$VBCOMP_STANDARD = 1
$VBCOMP_CLASS = 2
$VBCOMP_SHEET = 100
$VBCOMP_WORKBOOK = 200

Write-Host "=========================================="
Write-Host "  $projectName Builder"
Write-Host "=========================================="
Write-Host "Baseline : $BaselinePath"
Write-Host "Source   : $SrcDir"
Write-Host "Output   : $OutputPath"
Write-Host ""

# Ensure build dir exists
$buildDir = Split-Path $OutputPath -Parent
if (-not (Test-Path $buildDir)) {
    New-Item -ItemType Directory -Force -Path $buildDir | Out-Null
}

# Release any stale locks on the output file (leftover from previous runs)
if (Test-Path $OutputPath) {
    try {
        $staleBook = $null
        $staleExcel = New-Object -ComObject Excel.Application
        $staleExcel.Visible = $false
        $staleExcel.DisplayAlerts = $false
        try {
            $staleBook = $staleExcel.Workbooks.Open($OutputPath)
            $staleBook.Close($false)
        } catch { }
        $staleExcel.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($staleExcel) | Out-Null
    } catch { }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    Start-Sleep -Milliseconds 500
}

# Copy baseline to output
Write-Host "[1/4] Copying baseline..."
try {
    Copy-Item $BaselinePath $OutputPath -Force -ErrorAction Stop
    Write-Host "  OK: baseline copied"
} catch {
    Write-Error "Cannot copy baseline to '$OutputPath'. The file may be open in Excel. Close Excel and retry."
    exit 1
}

# Open with Excel COM
Write-Host "[2/4] Opening workbook..."
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$excel.EnableEvents = $false

try {
    $book = $excel.Workbooks.Open($OutputPath)
    $project = $book.VBProject

    # Remove existing standard and class modules (keep sheet objects and ThisWorkbook)
    Write-Host "[3/4] Removing old VBA modules..."
    $removed = 0
    $toRemove = @()
    foreach ($comp in $project.VBComponents) {
        if ($comp.Type -ne $VBCOMP_SHEET -and 
            $comp.Type -ne $VBCOMP_WORKBOOK -and
            $comp.Name -ne "ThisWorkbook") {
            $toRemove += $comp
        }
    }
    foreach ($comp in $toRemove) {
        Write-Host "  Remove: $($comp.Name)"
        $project.VBComponents.Remove($comp)
        $removed++
    }
    Write-Host "  Removed $removed old modules"

    # Import new modules from src/
    Write-Host "[4/4] Importing new VBA modules..."
    $imported = 0

    # Helper: strip VBA export header lines from top of file.
    # Header consists of: VERSION line, BEGIN..END block (indented lines),
    # and all Attribute lines. Check raw (untrimmed) line for indent;
    # check trimmed line for keyword prefixes.
    function Strip-VBAHeader($lines) {
        while ($lines.Count -gt 0) {
            $raw = $lines[0]
            $first = $raw.Trim()
            if ($first.StartsWith("VERSION") -or
                $first.StartsWith("BEGIN") -or
                $raw.StartsWith("  ") -or
                $raw.StartsWith("`t") -or
                $first.StartsWith("END") -or
                $first.StartsWith("Attribute") -or
                $first.Length -eq 0) {
                $lines.RemoveAt(0)
            } else {
                break
            }
        }
    }

    function Import-VBAModule($file, $component) {
        $lines = [System.Collections.ArrayList][System.IO.File]::ReadAllLines($file, [System.Text.Encoding]::GetEncoding(936))
        Strip-VBAHeader $lines
        $code = [string]::Join("`r`n", $lines.ToArray())
        if ([string]::IsNullOrWhiteSpace($code)) { $code = "" }

        # Write to temp file and import
        $tmp = [System.IO.Path]::GetTempFileName() + ".vba"
        [System.IO.File]::WriteAllText($tmp, $code, [System.Text.Encoding]::GetEncoding(936))
        $component.CodeModule.DeleteLines(1, $component.CodeModule.CountOfLines)
        if ($code.Length -gt 0) {
            $component.CodeModule.AddFromFile($tmp)
        }
        Remove-Item $tmp -Force
    }

    function Add-NewVBAModule($file, $moduleType) {
        $module = $project.VBComponents.Add($moduleType)
        $module.Name = [System.IO.Path]::GetFileNameWithoutExtension($file)

        $lines = [System.Collections.ArrayList][System.IO.File]::ReadAllLines($file, [System.Text.Encoding]::GetEncoding(936))
        Strip-VBAHeader $lines
        $code = [string]::Join("`r`n", $lines.ToArray())
        if ([string]::IsNullOrWhiteSpace($code)) { $code = "" }
        
        $tmp = [System.IO.Path]::GetTempFileName() + ".vba"
        [System.IO.File]::WriteAllText($tmp, $code, [System.Text.Encoding]::GetEncoding(936))
        if ($code.Length -gt 0) {
            $module.CodeModule.AddFromFile($tmp)
        }
        Remove-Item $tmp -Force
    }

    # 1) Import ThisWorkbook (check root first, then Sheets subdir)
    $twFile = "$SrcDir\ThisWorkbook.cls"
    if (-not (Test-Path $twFile)) { $twFile = "$SrcDir\Sheets\ThisWorkbook.cls" }
    if (Test-Path $twFile) {
        $twComp = $project.VBComponents | Where-Object { $_.Name -eq "ThisWorkbook" } | Select-Object -First 1
        if ($twComp) {
            Import-VBAModule $twFile $twComp
            Write-Host "  Imported: ThisWorkbook"
            $imported++
        }
    }

    # 2) Import Sheet objects
    $sheetsDir = "$SrcDir\Sheets"
    if (Test-Path $sheetsDir) {
        Get-ChildItem "$sheetsDir\*.cls" | ForEach-Object {
            $sheetName = [System.IO.Path]::GetFileNameWithoutExtension($_.FullName)
            $sheetComp = $project.VBComponents | Where-Object { $_.Name -eq $sheetName } | Select-Object -First 1
            if ($sheetComp) {
                Import-VBAModule $_.FullName $sheetComp
                Write-Host "  Imported: $sheetName"
                $imported++
            } else {
                Write-Warning "  Sheet not found in workbook: $sheetName"
            }
        }
    }

    # 3) Import Class modules
    $classesDir = "$SrcDir\Classes"
    if (Test-Path $classesDir) {
        Get-ChildItem "$classesDir\*.cls" | ForEach-Object {
            Add-NewVBAModule $_.FullName $VBCOMP_CLASS
            Write-Host "  Imported: $([System.IO.Path]::GetFileNameWithoutExtension($_.FullName))"
            $imported++
        }
    }

    # 4) Import Standard modules
    $modulesDir = "$SrcDir\Modules"
    if (Test-Path $modulesDir) {
        Get-ChildItem "$modulesDir\*.bas" | ForEach-Object {
            Add-NewVBAModule $_.FullName $VBCOMP_STANDARD
            Write-Host "  Imported: $([System.IO.Path]::GetFileNameWithoutExtension($_.FullName))"
            $imported++
        }
    }

    Write-Host ""
    Write-Host "=========================================="
    Write-Host "  BUILD COMPLETE"
    Write-Host "  Imported: $imported modules"
    Write-Host "  Output: $OutputPath"
    Write-Host "=========================================="

} finally {
    $book.Save()
    $book.Close($false)
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($book) | Out-Null
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}
