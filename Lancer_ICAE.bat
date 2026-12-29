@echo off
cd /d "%~dp0"
py -3.12 -m streamlit run app.py
if errorlevel 1 (
  echo.
  echo L'application n'a pas demarre. Voir README.md, partie "Installer et lancer".
  pause
)
