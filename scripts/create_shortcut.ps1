# Requires -Version 3.0

function Get-ProjectPaths {
    [CmdletBinding()]
    Param()
    
    $scriptDir = $PSScriptRoot
    if (-not $scriptDir) {
        $scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
    }
    $projectDir = (Get-Item $scriptDir).Parent.FullName
    
    return @{
        ProjectDir = $projectDir
        LaunchBat  = Join-Path $projectDir "_launch-addin.bat"
        Icon       = Join-Path $projectDir "assets\icon.ico"
    }
}

function Create-WindowsShortcut {
    [CmdletBinding()]
    Param(
        [Parameter(Mandatory=$true)]
        [string]$TargetPath,
        
        [Parameter(Mandatory=$true)]
        [string]$Arguments,
        
        [Parameter(Mandatory=$true)]
        [string]$WorkingDirectory,
        
        [Parameter(Mandatory=$true)]
        [string]$IconPath,
        
        [Parameter(Mandatory=$true)]
        [string]$ShortcutName,
        
        [Parameter(Mandatory=$true)]
        [string]$Description
    )
    
    try {
        $WshShell = New-Object -ComObject WScript.Shell
        $StartMenuPath = Join-Path $env:APPDATA "Microsoft\Windows\Start Menu\Programs"
        $ShortcutPath = Join-Path $StartMenuPath "$ShortcutName.lnk"
        
        Write-Host "Creating shortcut at: $ShortcutPath" -ForegroundColor Cyan
        $Shortcut = $WshShell.CreateShortcut($ShortcutPath)
        $Shortcut.TargetPath = $TargetPath
        $Shortcut.Arguments = $Arguments
        $Shortcut.WorkingDirectory = $WorkingDirectory
        $Shortcut.IconLocation = "$IconPath,0"
        $Shortcut.Description = $Description
        $Shortcut.Save()
        
        Write-Host "Shortcut created successfully!" -ForegroundColor Green
    }
    catch {
        Write-Error "Failed to create shortcut: $_"
        exit 1
    }
}

function Main {
    $paths = Get-ProjectPaths
    
    if (-not (Test-Path $paths.LaunchBat)) {
        Write-Error "Error: Launch script not found at $($paths.LaunchBat)"
        exit 1
    }
    
    if (-not (Test-Path $paths.Icon)) {
        Write-Error "Error: Icon file not found at $($paths.Icon). Please run generate_icon.py first."
        exit 1
    }
    
    Create-WindowsShortcut `
        -TargetPath "C:\Windows\System32\cmd.exe" `
        -Arguments "/c `"$($paths.LaunchBat)`"" `
        -WorkingDirectory $paths.ProjectDir `
        -IconPath $paths.Icon `
        -ShortcutName "Audit Formula Add-in" `
        -Description "Launch Audit Formula Excel Add-in"
}

Main
