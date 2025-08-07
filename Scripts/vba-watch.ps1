<#
.SYNOPSIS
    Watch VBA files for changes and automatically import to Excel
.DESCRIPTION
    This script monitors VBA files for changes and automatically imports
    them to Excel when they are modified, enabling real-time development
.PARAMETER Verbose
    Enable verbose output for debugging
#>

[CmdletBinding()]
param(
    [switch]$Verbose
)

# Set error action preference
$ErrorActionPreference = "Stop"

$WorkspaceRoot = Split-Path -Parent $PSScriptRoot
$ModulesPath = Join-Path $WorkspaceRoot "Modules"
$ClassesPath = Join-Path $WorkspaceRoot "Classes"
$FormsPath = Join-Path $WorkspaceRoot "Forms"

Write-Host "🔍 Starting VBA File Watcher..." -ForegroundColor Cyan
Write-Host "Monitoring directories:" -ForegroundColor Gray
Write-Host "  - $ModulesPath" -ForegroundColor Gray
Write-Host "  - $ClassesPath" -ForegroundColor Gray
Write-Host "  - $FormsPath" -ForegroundColor Gray
Write-Host ""
Write-Host "Press Ctrl+C to stop watching" -ForegroundColor Yellow
Write-Host "=" * 50

# Create file system watchers for each directory
$Watchers = @()

# Function to create a watcher for a specific path
function New-VBAWatcher {
    param($Path, $Filter)
    
    if (-not (Test-Path $Path)) {
        New-Item -ItemType Directory -Path $Path -Force | Out-Null
        Write-Verbose "Created directory: $Path"
    }
    
    $Watcher = New-Object System.IO.FileSystemWatcher
    $Watcher.Path = $Path
    $Watcher.Filter = $Filter
    $Watcher.NotifyFilter = [System.IO.NotifyFilters]::LastWrite
    $Watcher.EnableRaisingEvents = $true
    
    return $Watcher
}

# Create watchers for each file type
$Watchers += New-VBAWatcher -Path $ModulesPath -Filter "*.bas"
$Watchers += New-VBAWatcher -Path $ClassesPath -Filter "*.cls"
$Watchers += New-VBAWatcher -Path $FormsPath -Filter "*.frm"

# Debounce mechanism to prevent multiple rapid imports
$LastImportTime = [DateTime]::MinValue
$DebounceSeconds = 2

# Event handler for file changes
$Action = {
    $Path = $Event.SourceEventArgs.FullPath
    $Name = $Event.SourceEventArgs.Name
    $ChangeType = $Event.SourceEventArgs.ChangeType
    
    # Debounce rapid changes
    $Now = Get-Date
    if (($Now - $script:LastImportTime).TotalSeconds -lt $script:DebounceSeconds) {
        Write-Verbose "Debouncing change for $Name"
        return
    }
    
    Write-Host "📝 File changed: $Name" -ForegroundColor Yellow
    
    try {
        # Run import script
        $ImportScript = Join-Path $PSScriptRoot "vba-import.ps1"
        & $ImportScript -Force -Verbose:$false
        
        $script:LastImportTime = $Now
        Write-Host "✅ Auto-imported to Excel" -ForegroundColor Green
        
    } catch {
        Write-Host "❌ Auto-import failed: $($_.Exception.Message)" -ForegroundColor Red
    }
    
    Write-Host "=" * 30
}

# Register event handlers
$Jobs = @()
foreach ($Watcher in $Watchers) {
    $Jobs += Register-ObjectEvent -InputObject $Watcher -EventName "Changed" -Action $Action
}

try {
    # Keep the script running
    Write-Host "File watcher is active. Waiting for changes..." -ForegroundColor Green
    
    while ($true) {
        Start-Sleep -Seconds 1
        
        # Check if any watchers are still enabled
        $ActiveWatchers = $Watchers | Where-Object { $_.EnableRaisingEvents }
        if ($ActiveWatchers.Count -eq 0) {
            Write-Host "All watchers stopped. Exiting..." -ForegroundColor Yellow
            break
        }
    }
    
} catch [System.Management.Automation.PipelineStoppedException] {
    Write-Host "`n🛑 File watcher stopped by user" -ForegroundColor Yellow
} finally {
    # Clean up
    Write-Host "Cleaning up watchers..." -ForegroundColor Gray
    
    # Unregister events
    $Jobs | ForEach-Object {
        Unregister-Event -SourceIdentifier $_.Name -ErrorAction SilentlyContinue
    }
    
    # Dispose watchers
    $Watchers | ForEach-Object {
        $_.EnableRaisingEvents = $false
        $_.Dispose()
    }
    
    Write-Host "File watcher cleanup complete" -ForegroundColor Green
}
