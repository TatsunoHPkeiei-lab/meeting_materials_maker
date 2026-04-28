@echo off
chcp 65001 > nul
echo === 次第作成アプリ セットアップ ===
echo.
echo パッケージをインストールしています...
pip install -r requirements.txt
echo.
echo セットアップ完了。
echo アプリを起動するには run.bat を実行してください。
pause
