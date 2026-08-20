@echo off
setlocal

echo ==============================================
echo Cai dat Plotly cho ung dung Streamlit
 echo ==============================================

python -m pip install --upgrade pip
if errorlevel 1 goto :error

python -m pip install "plotly>=5.18"
if errorlevel 1 goto :error

echo.
echo Da cai dat Plotly thanh cong.
echo Ban co the chay ung dung bang lenh:
echo     streamlit run app.py
echo.
pause
exit /b 0

:error
echo.
echo Cai dat that bai. Hay kiem tra Python/PIP da duoc them vao PATH.
pause
exit /b 1
