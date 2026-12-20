@echo off
chcp 65001 > nul
cd /d "%~dp0"

echo AI候補（試作）の部品とモデルを入れます。
echo 合わせて 1GB ほどをダウンロードします（初回だけ。数分〜十数分かかります）。
echo 入れた後は、文書の中身を外に送ることはありません（モデルはこのPCの中で動きます）。
echo.

py -m pip install --disable-pip-version-check -r requirements-ner.txt
if errorlevel 1 goto failed
py ner_candidates.py --download
if errorlevel 1 goto failed

echo.
echo 入りました。「起動.bat」で起動し直すと、候補の一覧に「AI候補」が出ます。
pause
exit /b 0

:failed
echo.
echo 入れられませんでした。上のメッセージを確認してください。
echo （入らなくても、マスクツールは今までどおり使えます）
pause
exit /b 1
