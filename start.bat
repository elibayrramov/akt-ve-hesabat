@echo off
cd /d "%~dp0"
python -c "import flask, docx, pymupdf, PIL, comtypes, openpyxl" 2>nul || python -m pip install -r requirements.txt || goto fail
python server.py
if not errorlevel 1 exit /b
:fail
echo.
echo Proqram ishe dushmedi. Yuxaridaki xetaya baxin.
pause
