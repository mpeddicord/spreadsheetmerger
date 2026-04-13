$Host.UI.RawUI.WindowTitle = "Localization Sheet Merger"
Set-Location $PSScriptRoot

# Initialize fnm so node is available
fnm env --use-on-cd | Out-String | Invoke-Expression

Write-Host "Starting server..." -ForegroundColor Cyan
$server = Start-Process node -ArgumentList "server.js" -WorkingDirectory $PSScriptRoot -PassThru -NoNewWindow

# Wait for server to be ready
do {
    Start-Sleep -Milliseconds 500
    try { $null = Invoke-WebRequest -Uri http://localhost:3000/ -UseBasicParsing -ErrorAction Stop; $ready = $true }
    catch { $ready = $false }
} while (-not $ready)

Write-Host "Opening browser..." -ForegroundColor Green
Start-Process "http://localhost:3000"

Write-Host ""
Write-Host "Server running at http://localhost:3000" -ForegroundColor Green
Write-Host "Press any key to stop the server..." -ForegroundColor DarkGray
$null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")

Stop-Process -Id $server.Id -Force -ErrorAction SilentlyContinue
Write-Host "Server stopped." -ForegroundColor Yellow
