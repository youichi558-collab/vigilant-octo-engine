# vigilant-octo-engine

社外共有用ファイルのマスクツール（開発の主対象）と、部品カタログの索引。

## マスクツール（このフォルダー直下）

客先名・氏名・設備番号等を隠して社外共有用のファイルを作る。PDF・DOCX・XLSX・PPTX・テキスト・画像（PNG/JPEG等。画面で囲んだ範囲を黒塗りし、撮影日時・位置情報などの埋め込み情報を取り除く）に対応。旧形式の DOC・XLS・PPT は、Windows で Microsoft Office が入っていれば新形式に変換して処理する（出力は新形式）。

```
pip install -r requirements.txt
python app.py          # → http://127.0.0.1:5000（ブラウザが自動で開く）
```

マスクした Word・Excel を社外で編集してもらい、あとで元の値に戻すこともできる: マスクのとき「あとで元に戻せるようにする」を入れると、目印に番号が付き（《マスク1》）、対応表（.json。**社外に出さない**）が一緒に保存される。画面上部の「マスクを復元（Word・Excelのみ）」で、原本・編集後のファイル・対応表の3つを選ぶと、編集を残したまま元の値に戻したファイルができる（戻せなかった所は一覧に出る）。

Windowsは `起動.bat` をダブルクリック。試しに使うなら `samples/確認表.md`（架空のサンプルファイルと手順）。

テスト:

```
pip install -r requirements.txt -r requirements-dev.txt
python -m pytest
```

## 部品カタログ（`parts_catalog/`）

- `parts_catalog/database/parts_master/index.csv` — カタログPDFの該当ページを引くインデックス
- `parts_catalog/database/rules/選定ルール.md` — カタログ内の選定基準の場所
- `parts_catalog/scripts/convert_catalog.py` — カタログPDFの表を単発でCSV/JSON化

運用ルールは `CLAUDE.md` を参照。
