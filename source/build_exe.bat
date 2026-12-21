@echo off
rem Rebuilds "Gatehouse.exe" (in the folder above this one) from gatehouse.py, rent.py,
rem keys.py, post.py, visitors.py, cleaner.py, logbook.py, insights.py, uikit.py, monthly.py, search.py and noticeboard.py.
rem Needs Python with: pip install pyserial pyinstaller pillow reportlab openpyxl opencv-python-headless pywin32
rem SumatraPDF.exe (prints receipts silently) is bundled into the .exe too.
rem The brand logo and cleaner_history.csv (the paper cleaning checklists) are bundled into the .exe;
rem a copy next to the .exe overrides either.
rem The loading screen is Gatehouse_splash.png (drawn by make_splash.py) with a moving bar from build_splash.py.
rem Gatehouse.manifest makes the .exe sharp on screens scaled above 100% (4K monitors, laptops at 150%).
rem Close the app before building: Windows won't let a running .exe be replaced.
cd /d "%~dp0"
python "%~dp0build_splash.py" --noconfirm --onefile --windowed --name "Gatehouse" ^
  --paths "%~dp0." --icon "%~dp0Gatehouse_icon.ico" --manifest "%~dp0Gatehouse.manifest" ^
  --splash "%~dp0Gatehouse_splash.png" --add-data "%~dp0brand_logo_white.png;." --add-data "%~dp0cleaner_history.csv;." --add-binary "%~dp0SumatraPDF.exe;." ^
  --hidden-import rent --hidden-import keys --hidden-import post --hidden-import visitors --hidden-import cleaner --hidden-import logbook --hidden-import insights --hidden-import uikit --hidden-import monthly --hidden-import search --hidden-import noticeboard ^
  --distpath "%~dp0.." --workpath "%TEMP%\gatehouse_build" --specpath "%TEMP%\gatehouse_build" ^
  gatehouse.py
if exist "%~dp0__pycache__" rmdir /s /q "%~dp0__pycache__"
pause
