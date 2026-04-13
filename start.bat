@echo off
title Localization Sheet Merger
cd /d "%~dp0"

:: Initialize fnm so node is on PATH
for /f "tokens=*" %%i in ('fnm env --use-on-cd --shell cmd') do %%i

echo Starting server...
start /b node server.js

echo Server running at http://localhost:3000
