@echo off
setlocal

echo ==============================================
echo Cai dat thu vien cho ung dung Streamlit
 echo ==============================================

python -m pip install --upgrade pip
if errorlevel 1 goto :error

python -m pip install -r requirements.txt
if errorlevel 1 goto :error

echo.
echo Da cai dat day du thu vien trong requirements.txt.
echo Ban co the chay ung dung bang lenh:
echo     streamlit run app.py
echo.
pause
exit /b 0

:error
echo.
echo Cai dat that bai. Hay kiem tra Python/PIP va file requirements.txt.
pause
exit /b 1
