# vigilant-octo-engine

社外共有用ファイルのマスクツール（開発の主対象）と、部品カタログの索引。

## マスクツール（このフォルダー直下）

客先名・氏名・設備番号等を隠して社外共有用のファイルを作る。PDF・DOCX・XLSX・PPTX・テキスト・画像（PNG/JPEG等。画面で囲んだ範囲を黒塗りし、撮影日時・位置情報などの埋め込み情報を取り除く）に対応。旧形式の DOC・XLS・PPT は、Windows で Microsoft Office が入っていれば新形式に変換して処理する（出力は新形式）。

```
pip install -r requirements.txt
python app.py          # → http://127.0.0.1:5000（ブラウザが自動で開く）
```

「プレビュー」を押すと、保存せずにマスク後の状態を確かめられる（PDF・画像はページの絵、Word・Excel・PowerPoint・テキストは変わった所の一覧）。PDF は「前へ」「次へ」でページを送れる。

消したい文字は、画面左の「消したい文字」の欄に1行に1つ入れる。**入れた文字をそのまま消す**（全角と半角・空白の有無・
ハイフンの字種・㈱と株式会社の違いは同じ文字として消える）。姓だけ・略称・区切りを変えた番号など別の書き方は、それも入れる。
ファイルから自動検出した候補（チェック済みで並ぶ）は、今までどおり別の書き方（姓だけ・読み・会社の種類の有無 等）も消す。

**AI候補（試作・任意）**: 公開されている日本語のモデル2つ（氏名: ja-pii-masker-30m、会社名: bert-ner-japanese）で、
ルールでは拾えない氏名・会社名（法人格の付かない社名など）を「自動検出した候補」に足す。候補を足すだけで、消すかどうかは
ほかの候補と同じく画面のチェックで決まる。入れなくても今までどおり動く（候補の下に「AI候補は未導入です」と出る）。
入れるには Windows は `AI候補を入れる.bat`（合わせて約1GBをダウンロード。初回だけ）、手で入れるなら
`pip install -r requirements-ner.txt && python ner_candidates.py --download`。入れた後はネットワークに出ない（文書の中身は外に送らない）。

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
