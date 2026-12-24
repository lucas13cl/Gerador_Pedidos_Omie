@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Pasta: %cd%
echo.

set "PY_EXE=python"
if exist "C:\Users\euronote\AppData\Local\Programs\Python\Python312\python.exe" (
    set "PY_EXE=C:\Users\euronote\AppData\Local\Programs\Python\Python312\python.exe"
)

echo Usando: %PY_EXE%
"%PY_EXE%" -m streamlit run app.py --server.port 8501 --server.headless false

echo.
echo [AVISO] O Streamlit encerrou ou nao conseguiu iniciar. Veja a mensagem acima.
pause