# deploy.ps1 - Build and deploy Audit Formula add-in to OneDrive-synced SharePoint folder
# Run from the project root: .\deploy.ps1
#
# ONE-TIME SETUP (do this once per machine, per user):
# 1. Open Excel → File → Options → Trust Center → Trust Center Settings
# 2. Go to "Trusted Add-in Catalogs"
# 3. Add catalog URL: https://vivendigroup.sharepoint.com/sites/Monthlyclosingprocess/Shared%20Documents/General/M7%20Excel%20addin/Audit%20Formula
#    OR the local OneDrive path: C:\Users\<you>\Canal Plus\Monthly closing process - General\M7 Excel addin\Audit Formula
# 4. Check "Show in Menu" → OK → Restart Excel
# 5. In Excel: Insert → Get Add-ins → My Add-ins → Shared Folder → "Audit Formula" → Add

$dest = "$env:USERPROFILE\Canal Plus\Monthly closing process - General\M7 Excel addin\Audit Formula"

# --- Pre-flight checks ---
if (!(Test-Path "$env:USERPROFILE\Canal Plus")) {
    Write-Host "ERROR: OneDrive 'Canal Plus' folder not found at $env:USERPROFILE\Canal Plus" -ForegroundColor Red
    Write-Host "Make sure OneDrive is running and the SharePoint library is synced." -ForegroundColor Yellow
    exit 1
}

# --- Build ---
Write-Host "Building production bundle..." -ForegroundColor Cyan
npm run build
if ($LASTEXITCODE -ne 0) {
    Write-Host "Build failed. Aborting deployment." -ForegroundColor Red
    exit 1
}

# --- Verify dist output ---
if (!(Test-Path ".\dist\taskpane.html") -or !(Test-Path ".\dist\manifest.excel.xml")) {
    Write-Host "ERROR: Expected build outputs not found in .\dist\" -ForegroundColor Red
    exit 1
}

# --- Verify manifest has production URLs (not localhost) ---
$manifestContent = Get-Content ".\dist\manifest.excel.xml" -Raw
if ($manifestContent -match "localhost") {
    Write-Host "ERROR: dist\manifest.excel.xml still contains localhost URLs. Build may have used wrong mode." -ForegroundColor Red
    exit 1
}

# --- Deploy ---
Write-Host "Deploying to: $dest" -ForegroundColor Cyan
if (!(Test-Path $dest)) {
    New-Item -ItemType Directory -Path $dest -Force | Out-Null
}

# Copy all dist files except source maps (large, debug-only)
Get-ChildItem .\dist -File | Where-Object { $_.Extension -ne ".map" } | ForEach-Object {
    Copy-Item $_.FullName -Destination $dest -Force
    Write-Host "  Copied: $($_.Name)" -ForegroundColor Gray
}

# Copy assets folder
if (Test-Path ".\dist\assets") {
    Copy-Item .\dist\assets -Destination "$dest\assets" -Recurse -Force
    Write-Host "  Copied: assets\" -ForegroundColor Gray
}

Write-Host ""
Write-Host "Deployment complete!" -ForegroundColor Green
Write-Host "Files deployed to: $dest" -ForegroundColor Green
Write-Host "OneDrive will sync to SharePoint automatically. Wait for the sync icon to clear before testing." -ForegroundColor Yellow
Write-Host ""
Write-Host "To test: In Excel → Insert → Get Add-ins → My Add-ins → Shared Folder → Audit Formula" -ForegroundColor Cyan
