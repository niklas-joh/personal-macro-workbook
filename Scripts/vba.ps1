<#
.SYNOPSIS
    VBA Development Helper - Main command dispatcher
.DESCRIPTION
    This script provides a unified 'vba' command interface for VBA development tasks
.PARAMETER Command
    The command to execute: export, import, sync, watch, compare
.PARAMETER Verbose
    Enable verbose output for debugging
.PARAMETER Force
    Force operation without prompts (for import)
.PARAMETER Direction
    Direction for sync: auto, compare (for sync command)
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory=$true, Position=0)]
    [ValidateSet("export", "import", "sync", "watch", "compare")]
    [string]$Command,
    
    [switch]$Force,
    
    [ValidateSet("auto", "compare")]
    [string]$Direction = "auto"
)

# Get the script directory
$ScriptDir = $PSScriptRoot

# Define script mappings
$Scripts = @{
    "export" = "vba-export.ps1"
    "import" = "vba-import.ps1" 
    "sync" = "vba-sync.ps1"
    "watch" = "vba-watch.ps1"
    "compare" = "vba-sync.ps1"
}

# Build arguments based on command
$ScriptArgs = @()

switch ($Command) {
    "import" {
        if ($Force) { $ScriptArgs += "-Force" }
    }
    "sync" {
        $ScriptArgs += "-Direction", $Direction
    }
    "compare" {
        $ScriptArgs += "-Direction", "compare"
    }
}

# Add verbose if requested
if ($VerbosePreference -eq "Continue") { 
    $ScriptArgs += "-Verbose" 
}

# Get the target script path
$TargetScript = Join-Path $ScriptDir $Scripts[$Command]

# Check if script exists
if (-not (Test-Path $TargetScript)) {
    Write-Error "Script not found: $TargetScript"
    exit 1
}

# Execute the target script
Write-Host "Executing VBA $Command..." -ForegroundColor Cyan
try {
    & $TargetScript @ScriptArgs
} catch {
    Write-Error "Failed to execute VBA $Command`: $($_.Exception.Message)"
    exit 1
}
