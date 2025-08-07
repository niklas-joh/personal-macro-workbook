<#
.SYNOPSIS
    Import VBA code from individual files back to Excel Personal Macro Workbook
.DESCRIPTION
    This script imports VBA modules, classes, and forms from separate files
    back into PERSONAL.XLSB after editing in VS Code
.PARAMETER Force
    Force import without confirmation prompts
.PARAMETER Verbose
    Enable verbose output for debugging
#>

[CmdletBinding()]
param(
    [switch]$Force,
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
$BackupsPath = Join-Path $WorkspaceRoot "Backups"

# Create backup directory if it doesn't exist
if (-not (Test-Path $BackupsPath)) {
    New-Item -ItemType Directory -Path $BackupsPath -Force | Out-Null
    Write-Verbose "Created backup directory: $BackupsPath"
}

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

# Create backup
$BackupName = "PERSONAL_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsb"
$BackupPath = Join-Path $BackupsPath $BackupName
try {
    Copy-Item $PersonalWorkbook $BackupPath -Force
    Write-Host "Created backup: $BackupName" -ForegroundColor Yellow
} catch {
    Write-Warning "Failed to create backup: $($_.Exception.Message)"
}

# Get all VBA files to import
$FilesToImport = @()
$FilesToImport += Get-ChildItem -Path $ModulesPath -Filter "*.bas" -ErrorAction SilentlyContinue
$FilesToImport += Get-ChildItem -Path $ClassesPath -Filter "*.cls" -ErrorAction SilentlyContinue  
$FilesToImport += Get-ChildItem -Path $FormsPath -Filter "*.frm" -ErrorAction SilentlyContinue

if ($FilesToImport.Count -eq 0) {
    Write-Warning "No VBA files found to import. Run export first or create some VBA files."
    exit 0
}

try {
    Write-Host "Starting VBA Import..." -ForegroundColor Cyan
    
    # Create Excel Application
    $Excel = New-Object -ComObject Excel.Application
    $Excel.Visible = $false
    $Excel.DisplayAlerts = $false
    
    Write-Verbose "Opening Personal Workbook: $PersonalWorkbook"
    $Workbook = $Excel.Workbooks.Open($PersonalWorkbook)
    
    $ImportedCount = 0
    $UpdatedCount = 0
    
    foreach ($File in $FilesToImport) {
        $ComponentName = [System.IO.Path]::GetFileNameWithoutExtension($File.Name)
        $Extension = $File.Extension.ToLower()
        
        Write-Verbose "Processing file: $($File.Name)"
        
        # Check if component already exists
        $ExistingComponent = $null
        try {
            $ExistingComponent = $Workbook.VBProject.VBComponents.Item($ComponentName)
        } catch {
            # Component doesn't exist, which is fine
        }
        
        if ($ExistingComponent) {
            Write-Verbose "  Component $ComponentName exists, removing old version"
            $Workbook.VBProject.VBComponents.Remove($ExistingComponent)
            $UpdatedCount++
        } else {
            $ImportedCount++
        }
        
        # Import the component
        try {
            $Workbook.VBProject.VBComponents.Import($File.FullName)
            
            switch ($Extension) {
                ".bas" { Write-Host "  Imported module: $($File.Name)" -ForegroundColor Green }
                ".cls" { Write-Host "  Imported class: $($File.Name)" -ForegroundColor Green }
                ".frm" { Write-Host "  Imported form: $($File.Name)" -ForegroundColor Green }
            }
        } catch {
            Write-Error "Failed to import $($File.Name): $($_.Exception.Message)"
        }
    }
    
    # Save the workbook
    Write-Verbose "Saving Personal Workbook"
    $Workbook.Save()
    
    Write-Host "Import completed successfully!" -ForegroundColor Green
    Write-Host "Imported: $ImportedCount new components" -ForegroundColor Yellow
    Write-Host "Updated: $UpdatedCount existing components" -ForegroundColor Yellow
    
} catch {
    Write-Error "Import failed: $($_.Exception.Message)"
    Write-Host "Backup available at: $BackupPath" -ForegroundColor Yellow
    exit 1
} finally {
    # Clean up COM objects
    if ($Workbook) {
        $Workbook.Close($true)  # Save changes
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($Workbook) | Out-Null
    }
    if ($Excel) {
        $Excel.Quit()
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($Excel) | Out-Null
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

Write-Host "VBA code has been imported to Excel!" -ForegroundColor Cyan
Write-Host "You can now test your macros in Excel." -ForegroundColor Gray
