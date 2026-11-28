@echo off
chcp 65001 > nul
title IWK Manual Generator & CCMS Web Application
color 0B

echo ======================================================================
echo           IWK Manual Generator ^& CCMS Maintenance System
echo           ระบบสร้างและบำรุงรักษาคู่มือเครื่องจักร IWK (A4 Word / PDF)
echo ======================================================================
echo.

:: ตรวจสอบหรือกำหนด Port (ค่าเริ่มต้น 8000 สามารถรันเช่น run.bat 8080 ได้)
set PORT=%1
if "%PORT%"=="" set PORT=8000

:: 1. ตรวจสอบ Python
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] ไม่พบ Python ในเครื่อง กรุณาติดตั้ง Python 3.10+ และตั้ง PATH ให้เรียบร้อย
    pause
    exit /b 1
)

echo [1/3] ตรวจสอบสภาพแวดล้อม Python... OK

:: 2. ตรวจสอบ Package สำคัญ
python -c "import fastapi, uvicorn, docx, jinja2, bs4" >nul 2>&1
if %errorlevel% neq 0 (
    echo [INFO] กำลังติดตั้ง Package ที่จำเป็นจาก requirements.txt...
    pip install -r requirements.txt
)
echo [2/3] ตรวจสอบ Dependencies... OK

:: 3. เตรียมฐานข้อมูลและดึงข้อมูล Master Manual
echo [3/3] กำลังเตรียมฐานข้อมูลโมดูลาร์...
python -c "from app.parser import ingest_master_manual; ingest_master_manual(force=False)" >nul 2>&1

echo.
echo ======================================================================
echo  [SUCCESS] ระบบพร้อมทำงานแล้ว!
echo  URL: http://127.0.0.1:%PORT%
echo.
echo  กำลังเปิดเบราว์เซอร์อัตโนมัติ...
echo  (หากต้องการปิดโปรแกรม ให้กด Ctrl + C ในหน้าต่างนี้)
echo ======================================================================
echo.

:: เปิด Browser อัตโนมัติหลังสตาร์ท 2 วินาที
start "" http://127.0.0.1:%PORT%

:: รัน FastAPI Server พร้อม Auto-reload
python -m uvicorn app.main:app --host 127.0.0.1 --port %PORT% --reload
pause
