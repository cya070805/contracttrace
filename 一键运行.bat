@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ============================================
echo   ContractTrace 合同起草与条款溯源
echo ============================================
echo.
echo [1/3] 安装依赖 ...
python -m pip install -r requirements.txt -q
if errorlevel 1 (
  echo 依赖安装失败，请确认已安装 Python 3.9+ 并加入 PATH。
  pause
  exit /b 1
)
echo [2/3] 生成样例结果 ...
python engine.py --materials 资料 --out runs
echo [3/3] 启动原型（浏览器将自动打开 http://127.0.0.1:8765）...
start "" http://127.0.0.1:8765
python app.py
pause
