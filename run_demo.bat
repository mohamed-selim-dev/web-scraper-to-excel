@echo off
cd /d "%~dp0"
if exist "%USERPROFILE%\anaconda3\python.exe" (
  "%USERPROFILE%\anaconda3\python.exe" scraper.py --pages 3
) else (
  python scraper.py --pages 3
)
echo.
echo Done. Open books.xlsx in this folder.
pause
