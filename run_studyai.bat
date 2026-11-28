@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PY_EXE=C:\Users\MY PC\AppData\Local\Python\pythoncore-3.14-64\python.exe"
if not exist "%PY_EXE%" set "PY_EXE=python"
echo Dang khoi chay StudyAI tren http://localhost:8501 ...
"%PY_EXE%" -m streamlit run app.py
pause
