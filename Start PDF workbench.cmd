@echo off
setlocal
set "RA_WORKBENCH_ENTRY=%~dp0workbench\server.mjs"
where node.exe >nul 2>nul
if not errorlevel 1 (
  node.exe "%RA_WORKBENCH_ENTRY%" --open
) else (
  powershell.exe -NoProfile -Command "$p=Get-AppxPackage -Name 'OpenAI.CodexPrimaryRuntime*' | Sort-Object Version -Descending | Select-Object -First 1; if ($p) { $n=Join-Path $p.InstallLocation 'dependencies\node\bin\node.exe'; if (Test-Path -LiteralPath $n) { & $n $env:RA_WORKBENCH_ENTRY --open; exit $LASTEXITCODE } }; Write-Host 'Node.js 22 or later was not found. The workbench needs a local Node.js runtime.'; exit 1"
)
if errorlevel 1 pause
