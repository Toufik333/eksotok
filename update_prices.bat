@echo off
cd /d "%~dp0"
echo Updating BD RAM prices (Star Tech, Potaka IT, Ryans)...
python scraper.py
echo.
echo Done! Check the "output" folder for:
echo   - RAM_Price_Tracker_LATEST.xlsx  (and dated Excel file)
echo   - RAM_Price_Dashboard.html       (interactive comparison view)
pause
