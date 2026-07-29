@echo off
chcp 65001 >nul
cd /d "%~dp0"
title חידוש ספרות קודש

echo.
echo  ========================================
echo   חידוש ספרות קודש
echo  ========================================
echo.

REM בדיקת Python
python --version >nul 2>&1
if errorlevel 1 (
    echo [שגיאה] Python לא מותקן.
    echo הורידי מ: https://www.python.org/downloads/
    echo בסימון "Add Python to PATH"
    pause
    exit /b 1
)

REM התקנת חבילות אם חסרות
python -c "import fastapi, uvicorn, docx, openpyxl" 2>nul
if errorlevel 1 (
    echo מתקין חבילות...
    python -m pip install -r requirements.txt
)

REM עצירת שרת ישן תקוע על פורט 8000
for /f "tokens=5" %%a in ('netstat -ano ^| findstr ":8000" ^| findstr LISTENING') do (
    echo עוצר שרת ישן...
    taskkill /PID %%a /F >nul 2>&1
)
timeout /t 2 /nobreak >nul

echo מפעיל שרת...
REM פתיחת דפדפן רק אחרי שהשרת עולה (ברקע)
start /b powershell -WindowStyle Hidden -Command "$u='http://127.0.0.1:8000'; for($i=0;$i -lt 45;$i++){ try { (Invoke-WebRequest -Uri $u -UseBasicParsing -TimeoutSec 1).StatusCode | Out-Null; Start-Process $u; exit 0 } catch { Start-Sleep -Seconds 1 } }; Start-Process $u"
echo.
echo  אם הדפדפן לא נפתח — העתיקי לשורת הכתובת:
echo  http://127.0.0.1:8000
echo.
echo  *** אל תסגרי חלון זה בזמן העבודה ***
echo  לעצירה: Ctrl+C
echo.

python -m uvicorn backend.main:app --host 127.0.0.1 --port 8000 --reload --reload-dir backend
pause
