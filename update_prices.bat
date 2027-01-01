@echo off
cd /d "%~dp0"
echo Updating BD RAM prices across 8 stores (Star Tech, Potaka IT, Ryans, TechLand, Skyland, PCB Store, UltraTech, UCC)...
python scraper.py
echo.
echo Done! Check the "output" folder for:
echo   - RAM_Price_Tracker_LATEST.xlsx  (and dated Excel file)
echo   - RAM_Price_Dashboard.html       (interactive comparison view)
pause
