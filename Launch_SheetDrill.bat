@echo off
title SheetDrill — MO-210 Practice Simulator
cd /d "%~dp0"
set "PYTHONPATH=%~dp0src;%PYTHONPATH%"
start "" pythonw.exe -m sheetdrill
if errorlevel 1 (
    python -m sheetdrill
    pause
)
