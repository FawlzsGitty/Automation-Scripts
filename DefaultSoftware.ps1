#Requires -RunAsAdministrator

$InstallerFolder = "D:\Updated\Default Software"
$LogFile = Join-Path $InstallerFolder ("Install_Log_" + (Get-Date -Format "yyyy-MM-dd_HH-mm-ss") + ".txt")

$SupportedExtensions = @(".msi", ".exe", ".msix", ".msixbundle", ".appx")

function Write-Log {
    param(
        [string]$Message,
        [string]$Level = "INFO"
    )
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $line = "[$timestamp] [$Level] $Message"
    Add-Content -Path $LogFile -Value $line
    switch ($Level) {
        "SUCCESS" { Write-Host $line -ForegroundColor Green }
        "WARN"    { Write-Host $line -ForegroundColor Yellow }
        "ERROR"   { Write-Host $line -ForegroundColor Red }
        default   { Write-Host $line }
    }
}

function Install-MSI {
    param([System.IO.FileInfo]$File)
    Write-Log ("Installing MSI: " + $File.Name)
    $argList = "/i `"" + $File.FullName + "`" /qn /norestart"
    $proc = Start-Process -FilePath "msiexec.exe" -ArgumentList $argList -Wait -PassThru
    return $proc.ExitCode
}

function Install-EXE {
    param([System.IO.FileInfo]$File)
    Write-Log ("Installing EXE: " + $File.Name)

    $silentSwitches = @(
        "/S",
        "/s",
        "/silent",
        "/quiet",
        "--silent",
        "--quiet",
        "-s",
        "-q",
        "/VERYSILENT /SUPPRESSMSGBOXES /NORESTART"
    )

    foreach ($switch in $silentSwitches) {
        try {
            $proc = Start-Process -FilePath ("`"" + $File.FullName + "`"") -ArgumentList $switch -Wait -PassThru -ErrorAction Stop
            if ($proc.ExitCode -eq 0 -or $proc.ExitCode -eq 3010) {
                return $proc.ExitCode
            }
        }
        catch { }
    }

    Write-Log ("No silent switch worked, running without flags: " + $File.Name) -Level "WARN"
    $proc = Start-Process -FilePath ("`"" + $File.FullName + "`"") -Wait -PassThru
    return $proc.ExitCode
}

function Install-AppxOrMSIX {
    param([System.IO.FileInfo]$File)
    Write-Log ("Installing MSIX/AppX: " + $File.Name)
    try {
        Add-AppxPackage -Path $File.FullName -ErrorAction Stop
        return 0
    }
    catch {
        Write-Log ("Add-AppxPackage failed: " + $_) -Level "ERROR"
        return 1
    }
}

Clear-Host
Write-Host "============================================" -ForegroundColor Cyan
Write-Host "   Default Software Auto-Installer"          -ForegroundColor Cyan
Write-Host "============================================" -ForegroundColor Cyan

if (-not (Test-Path $InstallerFolder)) {
    Write-Host ("ERROR: Folder not found: " + $InstallerFolder) -ForegroundColor Red
    exit 1
}

$installers = Get-ChildItem -Path $InstallerFolder -File | Where-Object { $SupportedExtensions -contains $_.Extension } | Sort-Object Name

if ($installers.Count -eq 0) {
    Write-Host ("No supported installers found in: " + $InstallerFolder) -ForegroundColor Yellow
    exit 0
}

Write-Log ("Found " + $installers.Count + " installer(s) in " + $InstallerFolder)
Write-Log ("Log file: " + $LogFile)
Write-Host ""

$results = @()
$index = 0

foreach ($file in $installers) {
    $index++
    Write-Host ("[$index/$($installers.Count)] Processing: " + $file.Name) -ForegroundColor Cyan

    $exitCode = -1

    switch ($file.Extension.ToLower()) {
        ".msi"        { $exitCode = Install-MSI        $file }
        ".exe"        { $exitCode = Install-EXE        $file }
        ".msix"       { $exitCode = Install-AppxOrMSIX $file }
        ".msixbundle" { $exitCode = Install-AppxOrMSIX $file }
        ".appx"       { $exitCode = Install-AppxOrMSIX $file }
        default       { Write-Log ("Skipping unsupported type: " + $file.Extension) -Level "WARN" }
    }

    if ($exitCode -eq 0 -or $exitCode -eq 3010) {
        $status = "SUCCESS"
        $level  = "SUCCESS"
    } elseif ($exitCode -eq -1) {
        $status = "SKIPPED"
        $level  = "WARN"
    } else {
        $status = "FAILED (exit " + $exitCode + ")"
        $level  = "ERROR"
    }

    Write-Log ($file.Name + " -> " + $status) -Level $level

    $results += [PSCustomObject]@{
        File     = $file.Name
        Status   = $status
        ExitCode = $exitCode
    }

    Write-Host ""
}

Write-Host "============================================" -ForegroundColor Cyan
Write-Host "   Installation Summary"                     -ForegroundColor Cyan
Write-Host "============================================" -ForegroundColor Cyan
$results | Format-Table -AutoSize

$successCount = ($results | Where-Object { $_.ExitCode -eq 0 -or $_.ExitCode -eq 3010 }).Count
$failCount    = ($results | Where-Object { $_.ExitCode -ne 0 -and $_.ExitCode -ne 3010 -and $_.ExitCode -ne -1 }).Count
$rebootNeeded = ($results | Where-Object { $_.ExitCode -eq 3010 }).Count -gt 0

Write-Log ("Done. Success: $successCount | Failed: $failCount")
Write-Log ("Full log saved to: " + $LogFile)

if ($rebootNeeded) {
    Write-Host ""
    Write-Host "One or more installers require a reboot to complete." -ForegroundColor Yellow
    $choice = Read-Host "Restart now? [Y/N]"
    if ($choice -eq "Y") {
        Restart-Computer -Force
    }
}
