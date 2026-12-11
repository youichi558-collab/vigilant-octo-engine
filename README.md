# vigilant-octo-engine

部品カタログの整理と、社外共有用ファイルのマスクツール。

- `database/parts_master/index.csv` — カタログPDFの該当ページを引くインデックス
- `database/rules/選定ルール.md` — カタログ内の選定基準の場所
- `scripts/convert_catalog.py` — カタログPDFの表を単発でCSV/JSON化
- `tools/mask/` — マスクツール（`python app.py` → http://localhost:5000、Windowsは `起動.bat`）

運用ルールは `CLAUDE.md` を参照。
