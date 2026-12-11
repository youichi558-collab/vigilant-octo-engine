# 引継ぎ情報

> 最終更新: 2026-12-11
> このファイルは**現在の状態**を書く。作業のたびに上書きする（履歴はgitログが持つ）。

---

## 1. リポジトリの状態

- ブランチは `main` のみ。作業は `main` で直接行い、完了後 `git push origin main` する
- **セッション開始時は最初に `git fetch origin main`**。コンテナは古いスナップショットから
  クローンされるため、fetchするまで `origin/main` が古いコミットを指していることがある。
  古い `main` を `--force` で push しない

---

## 2. 今回（2026-12-11）やったこと: 範囲を2つに絞った

ユーザーの判断で**エージェント構想を廃止**した（機能せず、使われていなかったため）。
今後の対象は **部品カタログの整理** と **マスクツール** だけ。

削除したもの（必要ならgit履歴 `e318591` 以前から取り出せる）:

- `agents/`（Agent00〜08 の AGENT.md）
- `database/projects/`（案件フォルダ・ひな形・projects_index.csv）
- `database/inventory/`・`database/knowledge/`・`database/logs/`
- `database/rules/標準仕様.md`・`規格.md`・`電線選定.md`
- `scripts/generate_inquiry.py`・`scripts/import_inquiry.py`（質疑書・承認依頼のExcel変換）

残したもの: `database/parts_master/index.csv`、`database/rules/選定ルール.md`
（Agent参照を除去）、`scripts/convert_catalog.py`、`tools/mask/`。
`CLAUDE.md`・`README.md` を新しい範囲に合わせて書き直した。Driveアクセス制限は維持。

### 部品カタログ整理で残っていること

- 三菱 総合カタログ.pdf（124MB）内の FR-A800/E800・MR-J5・iQ-R/iQ-F の選定ページが未特定。
  PDF閲覧ソフトで目次を確認し `index.csv` の `selection_guide_ref` を手動更新する
- 富士電機 FRENIC インバータのカタログが Drive 未登録
- index.csv の列構成の最終決定

`convert_catalog.py` は表単位の単発利用に限る。カタログ全体の事前一括変換は、
精度が低い表（80%未満49表・最悪-318.2%）が混ざり信頼度が判断できないため行わない。
`scripts/download_catalog.py`（任意のfile_idをDLでき、Drive制限に対して危険）は取り込まない。

---

## 3. マスクツールの残る既知の制約

- **XLSXの図形内画像**: テキストボックスの文字は消えるが、選択しなければ画像は残る。
  画像パネルで選択すれば黒塗りされる
- **塗れない画像形式**: EMF/WMF等のベクタ形式は黒画像を生成できないため選択不可
- **シートの図形から参照されていない画像**: 印刷ヘッダー/フッターに貼った画像などは
  openpyxlが保存時に落とすため出力に残らない。漏洩はしないが**マスクではなく欠落**になる。
  実ファイルで踏んだら対応する
- **数式セル**: キャッシュ済み計算結果がルールに一致した場合、数式ごとマスク後の文字列で
  置き換える（機密情報を数式経由で再現させないことを数式保持より優先している）。
  Excelで一度も計算・保存されていないファイルはキャッシュが無く検出できない

### 動かし方・テスト

```
cd tools/mask
pip install -r requirements.txt
python app.py          # → http://localhost:5000
```

Windowsは `起動.bat`（git pull → 依存インストール → ブラウザ起動まで行う）。
`tools/mask/*マスク設定*.json` は実在の氏名・客先名が入るため `.gitignore` 済み。

---

## 4. 引き継ぐ際の注意

- **Google Driveアクセス制限が最優先ルール**。`CLAUDE.md` の該当節を必ず読むこと。
  「部品カタログ」フォルダ以外は検索・一覧・読込を一切しない。読み取り専用
- **開発の主対象はマスクツール**。部品カタログ整理は副次（現状維持・指示時のみ）。
  エージェント構想は廃止済みで、復活させない
- マスクツールには自動テストが無い。検証は実ファイルで手動（マスク→マスク後検査）
