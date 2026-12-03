@echo off
setlocal
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  py -3.13 -m venv .venv
  if errorlevel 1 (
    echo Python 3.13을 찾을 수 없습니다. Python 3.13 설치 후 다시 실행하세요.
    pause
    exit /b 1
  )
)
call ".venv\Scripts\activate.bat"
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
if errorlevel 1 (
  echo 라이브러리 설치에 실패했습니다.
  pause
  exit /b 1
)
set MANUFACTURING_LOCAL_MODE=1
python -m streamlit run app.py
pause
