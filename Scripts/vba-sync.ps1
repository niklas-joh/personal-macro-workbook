<#
.SYNOPSIS
    Smart sync VBA code between Excel and files based on timestamps
.DESCRIPTION
    This script automatically detects whether to export or import based on
    file modification timestamps, or can be used to compare current state
.PARAMETER Direction
    Sync direction: 'auto' (default), 'export', 'import', or 'compare'
.PARAMETER Verbose
    Enable verbose output for debugging
#>

[CmdletBinding()]
param(
    [ValidateSet('auto', 'export', 'import', 'compare')]
    [string]$Direction = 'auto',
    [switch]$Verbose
)

# Set error action preference
$ErrorActionPreference = "Stop"

# Define paths
$PersonalWorkbookPaths = @(
    "$env:APPDATA\Microsoft\Excel\XLSTART\PERSONAL.XLSB",
    "$env:USERPROFILE\AppData\Roaming\Microsoft\Excel\XLSTART\PERSONAL.XLSB"
)

$WorkspaceRoot = Split-Path -Parent $PSScriptRoot
$ModulesPath = Join-Path $WorkspaceRoot "Modules"
$ClassesPath = Join-Path $WorkspaceRoot "Classes"
$FormsPath = Join-Path $WorkspaceRoot "Forms"

# Find Personal Workbook
$PersonalWorkbook = $null
foreach ($path in $PersonalWorkbookPaths) {
    if (Test-Path $path) {
        $PersonalWorkbook = $path
        Write-Verbose "Found Personal Workbook at: $path"
        break
    }
}

if (-not $PersonalWorkbook) {
    Write-Error "PERSONAL.XLSB not found. Please create it first by recording a macro in Excel."
    exit 1
}

# Get timestamps
$ExcelTimestamp = (Get-Item $PersonalWorkbook).LastWriteTime
Write-Verbose "Excel file timestamp: $ExcelTimestamp"

# Get all VBA files
$VBAFiles = @()
$VBAFiles += Get-ChildItem -Path $ModulesPath -Filter "*.bas" -ErrorAction SilentlyContinue
$VBAFiles += Get-ChildItem -Path $ClassesPath -Filter "*.cls" -ErrorAction SilentlyContinue
$VBAFiles += Get-ChildItem -Path $FormsPath -Filter "*.frm" -ErrorAction SilentlyContinue

if ($VBAFiles.Count -eq 0) {
    Write-Host "No VBA files found. Running export to create initial files..." -ForegroundColor Yellow
    & "$PSScriptRoot\vba-export.ps1" -Verbose:$Verbose
    exit 0
}

# Get newest file timestamp
$NewestFileTimestamp = ($VBAFiles | Sort-Object LastWriteTime -Descending | Select-Object -First 1).LastWriteTime
Write-Verbose "Newest VBA file timestamp: $NewestFileTimestamp"

# Determine action based on direction parameter
switch ($Direction) {
    'compare' {
        Write-Host "=== VBA Sync Status ===" -ForegroundColor Cyan
        Write-Host "Excel file: $PersonalWorkbook" -ForegroundColor Gray
        Write-Host "Last modified: $ExcelTimestamp" -ForegroundColor Gray
        Write-Host ""
        Write-Host "VBA Files found: $($VBAFiles.Count)" -ForegroundColor Gray
        Write-Host "Newest file modified: $NewestFileTimestamp" -ForegroundColor Gray
        Write-Host ""
        
        if ($ExcelTimestamp -gt $NewestFileTimestamp) {
            Write-Host "📤 Excel is newer - would EXPORT to files" -ForegroundColor Yellow
        } elseif ($NewestFileTimestamp -gt $ExcelTimestamp) {
            Write-Host "📥 Files are newer - would IMPORT to Excel" -ForegroundColor Yellow
        } else {
            Write-Host "✅ Files are in sync" -ForegroundColor Green
        }
        
        Write-Host ""
        Write-Host "Recent VBA files:" -ForegroundColor Gray
        $VBAFiles | Sort-Object LastWriteTime -Descending | Select-Object -First 5 | ForEach-Object {
            Write-Host "  $($_.Name) - $($_.LastWriteTime)" -ForegroundColor Gray
        }
        exit 0
    }
    
    'export' {
        Write-Host "Force exporting from Excel..." -ForegroundColor Cyan
        & "$PSScriptRoot\vba-export.ps1" -Verbose:$Verbose
        exit 0
    }
    
    'import' {
        Write-Host "Force importing to Excel..." -ForegroundColor Cyan
        & "$PSScriptRoot\vba-import.ps1" -Force -Verbose:$Verbose
        exit 0
    }
    
    'auto' {
        Write-Host "Smart sync: Analyzing timestamps..." -ForegroundColor Cyan
        
        if ($ExcelTimestamp -gt $NewestFileTimestamp) {
            Write-Host "Excel is newer - exporting to files" -ForegroundColor Yellow
            & "$PSScriptRoot\vba-export.ps1" -Verbose:$Verbose
        } elseif ($NewestFileTimestamp -gt $ExcelTimestamp) {
            Write-Host "Files are newer - importing to Excel" -ForegroundColor Yellow
            & "$PSScriptRoot\vba-import.ps1" -Force -Verbose:$Verbose
        } else {
            Write-Host "Files are already in sync! ✅" -ForegroundColor Green
            Write-Host "Excel: $ExcelTimestamp" -ForegroundColor Gray
            Write-Host "Files: $NewestFileTimestamp" -ForegroundColor Gray
        }
    }
}
