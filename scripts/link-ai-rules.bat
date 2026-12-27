@echo off
REM Sync .ai rules to AI tool rule paths. Rules live in .ai/rules.md (single source).
REM Usage: scripts\link-ai-rules.bat [--tools=agents,claude] [--copy] [--check] [--force]
setlocal
chcp 65001 >nul
set "SCRIPT_DIR=%~dp0"
where node >nul 2>nul
if errorlevel 1 (
  echo [ERROR] Node.js not found in PATH. Install Node 18+ first.
  exit /b 1
)
node "%SCRIPT_DIR%link-ai-rules.mjs" %*
exit /b %ERRORLEVEL%
