@echo off
chcp 65001 > nul
cd /d "%~dp0"

echo マスクツール起動中...

rem 最新版に更新（gitがある場合のみ）
where git > nul 2>&1
if %errorlevel%==0 (
    echo 最新版を確認中...
    git pull -q origin main
)

rem 必要な部品の一覧（requirements.txt）が前回入れた時から変わっていなければ、入れ直さない
rem （毎回確かめると、何も変わっていなくても起動のたびに数秒〜十数秒かかる）
fc /b requirements.txt .requirements.installed > nul 2>&1
if errorlevel 1 (
    echo 必要な部品を入れています（初回と更新時だけ。少し時間がかかります）...
    py -m pip install -q --disable-pip-version-check -r requirements.txt
    if not errorlevel 1 copy /y requirements.txt .requirements.installed > nul
)

rem ブラウザは、準備ができてから app.py が自分で開く（先に開くと「アクセスできません」と出る）
py app.py
if errorlevel 1 (
    echo.
    echo 起動できませんでした。上のメッセージを確認してください。
    echo すでに起動している黒い画面があれば、そちらを閉じてからやり直してください。
    pause
)
