# BackupUserFolders.ps1
# Backs up Desktop, Documents, and Downloads to a dated folder on the Desktop

$Date       = Get-Date -Format "yyyy-MM-dd"
$BackupRoot = Join-Path $env:USERPROFILE "Desktop\Backup_$Date"

$Folders = @(
    @{ Name = "Desktop";   Source = Join-Path $env:USERPROFILE "Desktop" },
    @{ Name = "Documents"; Source = Join-Path $env:USERPROFILE "Documents" },
    @{ Name = "Downloads"; Source = Join-Path $env:USERPROFILE "Downloads" }
)

Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "       User Folder Backup Utility       " -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Backup destination: $BackupRoot"
Write-Host ""

# Create (or recreate) the backup root folder
if (Test-Path $BackupRoot) {
    Write-Host "Existing backup found for today. Overwriting..." -ForegroundColor Yellow
    Remove-Item -Path $BackupRoot -Recurse -Force
}
New-Item -ItemType Directory -Path $BackupRoot | Out-Null

$TotalErrors = 0

foreach ($Folder in $Folders) {
    $Destination = Join-Path $BackupRoot $Folder.Name

    # Skip backing up the backup folder itself (avoids infinite loop on Desktop)
    $ExcludePattern = "Backup_*"

    Write-Host "Backing up $($Folder.Name)..." -NoNewline

    try {
        if ($Folder.Name -eq "Desktop") {
            # Copy Desktop but exclude any existing Backup_ folders
            New-Item -ItemType Directory -Path $Destination | Out-Null
            Get-ChildItem -Path $Folder.Source -Force |
                Where-Object { $_.Name -notlike $ExcludePattern } |
                ForEach-Object {
                    Copy-Item -Path $_.FullName -Destination $Destination -Recurse -Force -ErrorAction SilentlyContinue
                }
        } else {
            Copy-Item -Path $Folder.Source -Destination $Destination -Recurse -Force -ErrorAction Stop
        }
        Write-Host " Done" -ForegroundColor Green
    } catch {
        Write-Host " FAILED" -ForegroundColor Red
        Write-Host "  Error: $_" -ForegroundColor Red
        $TotalErrors++
    }
}

Write-Host ""
if ($TotalErrors -eq 0) {
    Write-Host "Backup completed successfully!" -ForegroundColor Green
} else {
    Write-Host "Backup completed with $TotalErrors error(s). Check output above." -ForegroundColor Yellow
}

Write-Host "Location: $BackupRoot" -ForegroundColor Cyan
Write-Host ""
Write-Host "Press any key to exit..."
$null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
