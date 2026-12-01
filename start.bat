@echo off
chcp 65001 > nul
cd /d "%~dp0"
echo 必要なライブラリを確認しています...
py -m pip install -q -r requirements.txt 2>nul || python -m pip install -q -r requirements.txt
echo ブラウザで請求書発行画面を開きます。終了するにはこの画面を閉じてください。
py -m streamlit run app.py 2>nul || python -m streamlit run app.py
pause
