<#
.SYNOPSIS
    Export all VBA modules from a .xlsm workbook to the src/ directory.
    All default paths are auto-detected from the current working directory,
    falling back to the script's own directory.

.PARAMETER XlsmPath
    Path to the source .xlsm file. Auto-detected if omitted.

.PARAMETER OutDir
    Output directory for VBA source files. Default: <ProjectRoot>\src
#>

param(
    [string]$XlsmPath,
    [string]$OutDir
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

if (-not $XlsmPath) {
    $XlsmPath = Find-ProjectXlsm
    if (-not $XlsmPath) {
        Write-Error "Cannot auto-detect .xlsm file. Specify -XlsmPath or ensure exactly one .xlsm exists in the current directory."
        exit 1
    }
}

$projectRoot = Split-Path $XlsmPath -Parent
if (-not $OutDir) { $OutDir = Join-Path $projectRoot "src" }

$ErrorActionPreference = "Stop"

# Clear and recreate output directory
if (Test-Path $OutDir) { Remove-Item -Recurse -Force $OutDir }
New-Item -ItemType Directory -Force -Path "$OutDir\Modules" | Out-Null
New-Item -ItemType Directory -Force -Path "$OutDir\Classes" | Out-Null
New-Item -ItemType Directory -Force -Path "$OutDir\Sheets" | Out-Null

$xlsmName = [System.IO.Path]::GetFileName($XlsmPath)
Write-Host "Opening $xlsmName..."
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    $book = $excel.Workbooks.Open($XlsmPath)
    $project = $book.VBProject
    
    $componentCount = $project.VBComponents.Count
    Write-Host "Found $componentCount VBA components"
    
    foreach ($comp in $project.VBComponents) {
        $name = $comp.Name
        $type = $comp.Type  # 1=StdModule, 2=Class, 100=Document (Sheet + ThisWorkbook)

        $ext = ".bas"
        $subdir = "Modules"

        if ($type -eq 100) {
            $ext = ".cls"
            if ($name -eq "ThisWorkbook") {
                $subdir = ""       # root of src/
            } else {
                $subdir = "Sheets"
            }
        } elseif ($type -eq 2) {
            # Class module
            $ext = ".cls"
            $subdir = "Classes"
        }
        
        if ($subdir) {
            $outPath = "$OutDir\$subdir\$name$ext"
        } else {
            $outPath = "$OutDir\$name$ext"
        }
        
        try {
            $comp.Export($outPath)
            Write-Host "  Exported: $name -> $outPath"
        } catch {
            Write-Warning "  FAILED: $name -> $_"
        }
    }
    
    Write-Host ""
    Write-Host "Export complete. Files in: $OutDir"
    Write-Host "  Modules: $((Get-ChildItem "$OutDir\Modules" -Filter *.bas).Count) .bas files"
    Write-Host "  Classes: $((Get-ChildItem "$OutDir\Classes" -Filter *.cls).Count) .cls files"
    Write-Host "  Sheets:  $((Get-ChildItem "$OutDir\Sheets" -Filter *.cls).Count) .cls files"
} finally {
    $book.Close($false)
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($book) | Out-Null
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}
