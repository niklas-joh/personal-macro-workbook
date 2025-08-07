<#
.SYNOPSIS
    Setup VBA command for global use in PowerShell
.DESCRIPTION
    This script adds the 'vba' function to your PowerShell profile for easy access
#>

# Get the current script location
$VBAScriptPath = Join-Path $PSScriptRoot "vba.ps1"
$WorkspaceRoot = Split-Path -Parent $PSScriptRoot

# Create the function definition
$FunctionDefinition = @"
function vba {
    param(
        [Parameter(Mandatory=`$true, Position=0)]
        [ValidateSet("export", "import", "sync", "watch", "compare")]
        [string]`$Command,
        
        [switch]`$Force,
        [switch]`$VerboseOutput,
        
        [ValidateSet("auto", "compare")]
        [string]`$Direction = "auto"
    )
    
    `$VBAScript = "$VBAScriptPath"
    `$Args = @(`$Command)
    
    if (`$Force) { `$Args += "-Force" }
    if (`$VerboseOutput) { `$Args += "-Verbose" }
    if (`$Direction -ne "auto") { `$Args += "-Direction", `$Direction }
    
    & `$VBAScript @Args
}
"@

Write-Host "VBA Command Setup" -ForegroundColor Cyan
Write-Host "=================" -ForegroundColor Cyan
Write-Host ""

# Check if PowerShell profile exists
$ProfilePath = $PROFILE.CurrentUserCurrentHost
$ProfileDir = Split-Path $ProfilePath -Parent

Write-Host "PowerShell Profile: $ProfilePath" -ForegroundColor Yellow

if (-not (Test-Path $ProfileDir)) {
    Write-Host "Creating profile directory..." -ForegroundColor Green
    New-Item -ItemType Directory -Path $ProfileDir -Force | Out-Null
}

# Add or update the function in the profile
if (Test-Path $ProfilePath) {
    $ProfileContent = Get-Content $ProfilePath -Raw
    if ($ProfileContent -match "function vba") {
        Write-Host "VBA function already exists in profile. Recreating profile..." -ForegroundColor Yellow
        # Create a clean profile with just the VBA function
        $ProfileContent = $FunctionDefinition
    } else {
        Write-Host "Adding VBA function to existing profile..." -ForegroundColor Green
        $ProfileContent = $ProfileContent.Trim() + "`n`n" + $FunctionDefinition
    }
} else {
    Write-Host "Creating new PowerShell profile with VBA function..." -ForegroundColor Green
    $ProfileContent = $FunctionDefinition
}

# Write the updated profile
Set-Content -Path $ProfilePath -Value $ProfileContent -Encoding UTF8

Write-Host ""
Write-Host "Setup completed successfully!" -ForegroundColor Green
Write-Host ""
Write-Host "To use the VBA command globally:" -ForegroundColor Cyan
Write-Host "1. Restart PowerShell, or run: . `$PROFILE" -ForegroundColor White
Write-Host "2. Then you can use: vba export, vba import, vba sync, etc." -ForegroundColor White
Write-Host ""
Write-Host "Available commands:" -ForegroundColor Yellow
Write-Host "  vba export          - Export VBA code from Excel to files" -ForegroundColor White
Write-Host "  vba import          - Import VBA files back to Excel" -ForegroundColor White
Write-Host "  vba sync            - Smart sync (auto-detect direction)" -ForegroundColor White
Write-Host "  vba watch           - Start file watcher for auto-sync" -ForegroundColor White
Write-Host "  vba compare         - Compare files vs Excel content" -ForegroundColor White
Write-Host ""
Write-Host "Options:" -ForegroundColor Yellow
Write-Host "  -Verbose            - Enable detailed output" -ForegroundColor White
Write-Host "  -Force              - Force import without prompts" -ForegroundColor White
Write-Host ""
