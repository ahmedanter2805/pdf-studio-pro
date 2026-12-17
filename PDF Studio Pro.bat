@echo off
title PDF Studio Pro - All-in-One Offline PDF Suite
cd /d "%~dp0"

python --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python 3.10+ is required. Download from https://www.python.org/
    pause
    exit /b 1
)

python -c "import fitz, pikepdf, PIL, fontTools, fastapi, uvicorn, lxml" >nul 2>&1
if errorlevel 1 (
    echo Installing required binary PDF packages from requirements.txt ...
    python -m pip install -r requirements.txt
)

echo Starting PDF Studio Pro Engine on http://127.0.0.1:8765 ...
python pdf_engine.py
if errorlevel 1 pause
