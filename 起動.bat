@echo off
chcp 65001 > nul
cd /d "%~dp0"

echo マスクツール起動中...

where git > nul 2>&1
if %errorlevel%==0 (
    echo 最新版を確認中...
    git pull -q origin main
)

fc /b requirements.txt .requirements.installed > nul 2>&1
if errorlevel 1 (
    echo 必要な部品を入れています...
    py -m pip install -q --disable-pip-version-check -r requirements.txt
    if not errorlevel 1 copy /y requirements.txt .requirements.installed > nul
)

py app.py
if errorlevel 1 (
    echo.
    echo 起動できませんでした。上のメッセージを確認してください。
    echo すでに起動している黒い画面があれば、そちらを閉じてからやり直してください。
    pause
)
exit /b

---- ここから下は実行されない説明書き ----
説明を rem の行に日本語で書くと、Windows のコマンドプロンプトが行の途中を命令として読んでしまうことがある
（「'...' is not recognized as an internal or external command」と出る）。そのため説明はここにまとめる。

1. git があれば最新版に更新する（git pull）。
2. 必要な部品の一覧（requirements.txt）が、前回入れた時の控え（.requirements.installed）と違うときだけ入れ直す。
   毎回確かめると、何も変わっていなくても起動のたびに数秒から十数秒かかるため。初回と更新時は少し時間がかかる。
3. app.py を起動する。ブラウザは、準備ができてから app.py が自分で開く（先に開くと「アクセスできません」と出る）。
