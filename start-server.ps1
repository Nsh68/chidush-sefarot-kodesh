# הפעלת השרת של «חידוש ספרות קודש»
#
# חשוב: אין כאן --reload בכוונה.
# --reload מפעיל את השרת מחדש בכל שינוי בקוד, וזה מוחק עבודה שטרם נשמרה.
#
# שימוש: קליק ימני על הקובץ -> Run with PowerShell
#        או בטרמינל:  .\start-server.ps1

Set-Location -LiteralPath $PSScriptRoot

Write-Host ""
Write-Host "  מפעיל את השרת..." -ForegroundColor Cyan
Write-Host "  כתובת: http://127.0.0.1:8000" -ForegroundColor Yellow
Write-Host "  לעצירה: Ctrl+C" -ForegroundColor DarkGray
Write-Host ""

python -m uvicorn backend.main:app --host 127.0.0.1 --port 8000
