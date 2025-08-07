<#
.SYNOPSIS
    Export VBA code from Excel Personal Macro Workbook to individual files
.DESCRIPTION
    This script exports all VBA modules, classes, and forms from PERSONAL.XLSB
    to separate files for editing in VS Code with syntax highlighting
.PARAMETER Verbose
    Enable verbose output for debugging
#>

[CmdletBinding()]
param()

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

# Create directories if they don't exist
@($ModulesPath, $ClassesPath, $FormsPath) | ForEach-Object {
    if (-not (Test-Path $_)) {
        New-Item -ItemType Directory -Path $_ -Force | Out-Null
        Write-Verbose "Created directory: $_"
    }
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

try {
    Write-Host "Starting VBA Export..." -ForegroundColor Cyan
    
    # Create Excel Application
    $Excel = New-Object -ComObject Excel.Application
    $Excel.Visible = $false
    $Excel.DisplayAlerts = $false
    
    Write-Verbose "Opening Personal Workbook: $PersonalWorkbook"
    $Workbook = $Excel.Workbooks.Open($PersonalWorkbook)
    
    $ExportedCount = 0
    
    # Export each VBA component
    foreach ($Component in $Workbook.VBProject.VBComponents) {
        $ComponentName = $Component.Name
        $ComponentType = $Component.Type
        
        Write-Verbose "Processing component: $ComponentName (Type: $ComponentType)"
        
        switch ($ComponentType) {
            1 { # vbext_ct_StdModule
                $OutputPath = Join-Path $ModulesPath "$ComponentName.bas"
                $Component.Export($OutputPath)
                Write-Host "  Exported module: $ComponentName.bas" -ForegroundColor Green
                $ExportedCount++
            }
            2 { # vbext_ct_ClassModule  
                $OutputPath = Join-Path $ClassesPath "$ComponentName.cls"
                $Component.Export($OutputPath)
                Write-Host "  Exported class: $ComponentName.cls" -ForegroundColor Green
                $ExportedCount++
            }
            3 { # vbext_ct_MSForm
                $OutputPath = Join-Path $FormsPath "$ComponentName.frm"
                $Component.Export($OutputPath)
                Write-Host "  Exported form: $ComponentName.frm" -ForegroundColor Green
                $ExportedCount++
            }
            100 { # vbext_ct_Document (ThisWorkbook, worksheets)
                Write-Verbose "  Skipping document component: $ComponentName"
            }
            default {
                Write-Verbose "  Unknown component type $ComponentType for: $ComponentName"
            }
        }
    }
    
    Write-Host "Export completed successfully!" -ForegroundColor Green
    Write-Host "Exported $ExportedCount components" -ForegroundColor Yellow
    
} catch {
    Write-Error "Export failed: $($_.Exception.Message)"
    exit 1
} finally {
    # Clean up COM objects
    if ($Workbook) {
        $Workbook.Close($false)
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($Workbook) | Out-Null
    }
    if ($Excel) {
        $Excel.Quit()
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($Excel) | Out-Null
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

Write-Host "VBA files are ready for editing in VS Code!" -ForegroundColor Cyan
