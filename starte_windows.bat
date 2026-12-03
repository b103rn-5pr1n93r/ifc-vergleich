@echo off
cd /d "%~dp0"
where py >nul 2>nul && (set PY=py -3) || (set PY=python)
%PY% -c "import ifcopenshell, pandas, openpyxl" 2>nul || (
  echo Pakete werden installiert, das dauert beim ersten Start einige Minuten ...
  %PY% -m pip install -r requirements.txt || (echo Installation fehlgeschlagen. Ist Python 3.10+ installiert? & pause & exit /b 1)
)
%PY% vergleich_app.py
pause
