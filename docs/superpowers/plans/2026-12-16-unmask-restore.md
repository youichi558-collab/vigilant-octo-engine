# マスクしたファイルを編集後に元へ戻す Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Word・Excel をマスクするとき「あとで元に戻せるようにする」を選ぶと番号付きの目印と対応表ができ、原本・編集後のファイル・対応表から、編集を失わずに元の値へ戻したファイルを作れるようにする。

**Architecture:** マスク側は、スレッドごとの「番号の台帳」を `process_file(restorable=True)` のときだけ有効にし、置き換えの中心（`apply_rules`・`_replace_in_text_nodes`）が台帳に元の文字列を登録して番号付きの目印を返す。番号を付けない経路は今のまま通し、出力に残った番号なしの目印を数えて警告する。戻す側は新しい `restore_tool.py` が、編集後ファイルの ZIP の XML を直接書き換える（openpyxl / python-docx で保存し直さない。編集・図形を失わないため）。Excel の数式・数値は、条件を満たすシートだけ原本のセルを XML に差し戻す。

**Tech Stack:** Python / Flask / openpyxl（読むだけ）/ lxml / zipfile / pytest / Playwright

**Spec:** `docs/superpowers/specs/2026-12-16-unmask-restore-design.md`（利用者が 2026-12-16 に全項目を承認）

## Global Constraints

- `restorable` を選ばないときの出力・警告は今と変わらない（既存テスト 1039 件が全部通る。番号・対応表は作られない）
- 対応表の中身（元の文字列）はマスク済みファイルに入らない。`tests/leak_check.py` で番号付きの出力も残存なし
- 番号を付けるために置き換えをやめない。番号を付けられない所は番号なしの目印のまま＋件数を警告
- 対象は .docx / .xlsx（旧形式 .doc / .xls は変換後）。PDF・PowerPoint・テキスト・画像では `restorable` を無視し、対応表を作らない
- 形式ルール・入力欄の並びは変えない。対応表・原本はコミットしない（テストはその場で作る）
- 目印の形: `《種類の名前+通し番号》`（`《マスク1》` `《電話番号3》`）。番号は元の文字列ごとに1つ、種類をまたいだ通し番号、1 から
- ファイル名: 対応表 `マスク済み_年月日_時分秒_対応表（社外に出さない）.json`、戻したファイル `元に戻した_年月日_時分秒.拡張子`
- 画面は v29 の見た目の決まり（`HANDOVER.md` §4）。版表示を v33 にする。絵文字は使わない
- 戻せなかった所は必ず一覧に出す。戻したファイルに番号付きの目印を黙って残さない

## Review Focus

1. 元の値に XML・数式で意味を持つ字（`A&B<C>`、シート名の `O'Neil`、数式の文字列の中の `"`）がある → 戻したファイルが壊れず、値が一字一句戻る（Task 2・3）
2. 編集で目印が書式の切れ目で分かれた（Word の `《マスク` と `1》` が別の run、Excel のセル内の部分書式）→ 戻る（Task 2）
3. 形式ルールが目印の中の番号に一致する（数字だけのパターン＋番号が大きい）→ 目印を壊さない・二重に置き換えない（Task 1）
4. 対応表・編集後のファイルが壊れている／別の形式／別のファイルの対応表 → 500 ではなく、分かる文言のエラーか警告（Task 2・4）
5. Excel で編集者がシート名を変えた・シートを消した・行を入れて別の行を消した（範囲は同じ）→ 数式を黙って別の行に入れない。戻さなかったことが一覧に出る（Task 3）

---

### Task 1: 番号付きの目印と対応表（マスク側）

**Files:**
- Modify: `mask_tool.py`（警告の収集の近くに台帳、`apply_rules`、`_replace_in_text_nodes`、`_mask_embedded`、`_mask_ooxml_import_part`、`_mask_pct_encoded`、`_mask_xml_b64`、`_mask_xml_encoded_words`、`mask_xlsx`、`process_file`、`_process_legacy`）
- Test: `tests/test_restore_numbering.py`

**Interfaces:**
- Produces:
  - `process_file(..., restorable: bool = False) -> list[str]`（戻り値は今と同じ。警告）
  - `last_restore_table() -> dict | None` — 直前の `process_file` が作った対応表（同じスレッド）。`restorable=False`・対象外の形式では `None`
  - 対応表の形:
    ```json
    {"format": "mask-restore-table", "version": 1, "created": "2026-12-16T18:00:00",
     "masked_file": "", "original_file": "",
     "entries": {"1": {"original": "瑞穂野ケミカル株式会社", "kind": "マスク", "prefix": "", "suffix": ""}},
     "cells": [{"sheet": "《マスク2》_台帳", "original_sheet": "瑞穂野_台帳", "cell": "C12", "kind": "formula", "text": "《マスク1》"}],
     "sheets": {"《マスク2》_台帳": {"rows": 40, "cols": 8}},
     "unnumbered": 0}
    ```
    `kind` は `"formula"`（数式だったセルが文字列になった）か `"number"`（数値だったセルが文字列になった）。`number` には `"formatted": true/false`（表示形式つきの数値だったか）を足す。`rows`/`cols` は値のあるセルの最大の行・列。`masked_file`/`original_file` は `app.py` が入れる
  - 内部: `_numbering_suspended()`（with で囲むと番号を付けない）、`_numbered_label(rule, m) -> str`、`xlsx_value_extent(ws) -> tuple[int, int]`（Task 3 も使う）

- [ ] **Step 1: 落ちるテストを書く**（`tests/test_restore_numbering.py`。入力は `tests/builders.py` と openpyxl / python-docx でその場に作る。規則は `app.build_literal_rules` と `mask_tool.load_rules`）
  - `test_default_output_has_no_numbers`: docx・xlsx を `restorable` なしで通す → 出力の全パートに `《マスク\d` が無い、`last_restore_table() is None`
  - `test_numbers_per_original_string`: 「㈱瑞穂野ケミカル」「瑞穂野ケミカル株式会社」「鈴木 一郎」「鈴木　一郎」が別の番号、同じ文字列は同じ番号。`entries[n]["original"]` が書かれていた字のまま
  - `test_pattern_rules_numbered`: 電話番号・メールアドレス（形式ルール）も `《電話番号N》` になり対応表に入る。`〒《郵便番号N》` は `prefix == "〒"`
  - `test_numbered_output_passes_independent_leak_check`: docx・xlsx（本文・表・ヘッダー・コメント・図形・シート名・文書プロパティ・数式）で `leak_check` が残存なし。対応表の `original` のどれも出力 ZIP のどのパートにも無い
  - `test_split_runs_numbered`: 値が2つの run に分かれた docx → 目印は1つで番号付き（`tests/test_split_runs.py` の作り方）
  - `test_token_not_rematched`: 規則に `MaskRule(re.compile(r"\d+"), "《番号》")` を足す → 出力に `《マスク《` が無く、対応表の全番号の目印が出力に正しい形である
  - `test_unnumbered_counted_and_warned`: 埋め込みの docx を持つ docx → 埋め込みの中は `《マスク》`（番号なし）、警告に「番号を付けられなかった」と件数、`table["unnumbered"] >= 1`
  - `test_xlsx_cells_recorded`: 数式 `=A1&""`（結果が値に一致）・数値 4500012345・表示形式つきの数値 → `cells` に `formula` / `number`（`formatted`）で記録、`text` が出力のセルの文字、`sheets` に行・列
  - `test_not_for_other_formats`: pdf・pptx・txt に `restorable=True` → 番号なし、`last_restore_table() is None`、警告に「この形式は元に戻せません」
- [ ] **Step 2:** `python -m pytest tests/test_restore_numbering.py -q` → 全部 FAIL（`restorable` を知らない）
- [ ] **Step 3: 台帳を実装**。`threading.local` に `{active, suspended, numbers: {(label, original): n}, entries, cells, unnumbered}`。
  - `_numbered_label(rule, m)`: 台帳が無効・中断中・`rule.label` に `《…》` がちょうど1つでない → 今の文字列（`m.expand(rule.label)`）。一致が既にある番号付きの目印 `《[^《》]*[0-9]+》` の内側にかかるなら `m.group(0)` をそのまま返す（Review Focus 3）。それ以外は `(rule.label, m.group(0))` で番号を引き当て、`》` の前に番号を入れた目印を返す
  - `apply_rules`: 台帳が有効なときだけ `pattern.subn(lambda m: _numbered_label(rule, m), text)`。無効なときは今の1行のまま（出力を変えない）
  - `_replace_in_text_nodes`: `rule.label` の所を `_numbered_label(rule, m)` に
  - 番号を付けない経路を `_numbering_suspended()` で囲む: `_mask_embedded`（埋め込み文書）、`_mask_ooxml_import_part`（取り込んだ別形式）、`_mask_pct_encoded`、`_mask_xml_b64`、`_mask_xml_encoded_words`
- [ ] **Step 4: Excel のセルの記録**。`mask_xlsx` で、`_mask_formula_cell` の後に数式でなくなったセル、数値から文字列になったセルを台帳に `(ws, coordinate, kind, formatted)` で控える（シート名はこの時点＝原本の名前）。`process_file` の最後（全部の掃除の後）に出力を openpyxl で開き、控えたセルの最終の文字と、シートごとの `xlsx_value_extent` を対応表に入れる
- [ ] **Step 5: `process_file` / `_process_legacy`**。`restorable` かつ出力が .docx/.xlsx のときだけ台帳を有効にする。それ以外で `restorable=True` なら警告「この形式は元に戻せません（元に戻せるのは Word・Excel だけです）」。終わりに、出力の全テキストパートに残る番号なしの目印（使った `rule.label` の `《…》` 部分）を数えて `unnumbered` に入れ、1件以上なら警告「番号を付けられなかった目印が N か所あります。そこは元に戻せません」。台帳は必ず `finally` で無効に戻す
- [ ] **Step 6:** `python -m pytest tests/test_restore_numbering.py -q` → PASS。`python -m pytest -q --ignore=tests/test_ui_browser.py --ignore=tests/test_ui_scenarios.py --ignore=tests/test_ui_scenarios2.py` → 既存も全部 PASS
- [ ] **Step 7:** コミット「元に戻す: 番号付きの目印と対応表（マスク側）」

### Task 2: 目印を元の文字に戻す（Word・Excel 共通）

**Files:**
- Create: `restore_tool.py`
- Test: `tests/test_restore_docx.py`

**Interfaces:**
- Consumes: Task 1 の対応表の形
- Produces:
  - `load_table(data: bytes) -> dict` — JSON でない・`format` が違う・`entries` が無い → `ValueError("対応表として読めません…")`
  - `restore_file(original: Path | None, edited: Path, table: dict, output: Path) -> dict` — 戻り値 `{"restored": int, "cells_restored": int, "problems": list[str], "notes": list[str]}`。`problems` は戻せなかった所（件数に数える）、`notes` は知らせるだけのもの。.docx/.xlsx 以外・ZIP として読めない → `ValueError`（日本語の文言）

- [ ] **Step 1: 落ちるテストを書く**（`tests/test_restore_docx.py`。「マスク→（編集）→戻す」を通す `roundtrip(tmp_path, build, edit=None)` を conftest かテスト内に作る）
  - `test_roundtrip_unedited`: 本文・表・ヘッダー/フッター・コメント・テキストボックス・文書プロパティ・コメントの作成者名に値のある docx → 戻したファイルの各所の文字が原本と一致、`problems == []`、全パートに `《[^》]*\d+》` が無い
  - `test_edits_kept`: 編集後に段落を足す・文を書き換える・表の行を足す → 足した内容が残り、目印は戻る
  - `test_token_moved_and_copied`: 目印を別の段落へ写す・2か所に増やす → 両方戻る
  - `test_split_token`: `《マスク` と `1》` を別の run にする → 戻る
  - `test_mangled_tokens`: `《マスク１》`・`《マスク 1》`・`《 マスク1 》` は戻る。`《会社1》`・`《Company 1》`・`《1》` は戻さず、`problems` に場所と「番号1は対応表にある」。`《マスク》`・`マスク1` も `problems` に場所
  - `test_unknown_and_missing_numbers`: 対応表に無い `《マスク99》` → `problems`。編集で消した番号 → `notes`
  - `test_special_characters`: 値 `A&B<C>株式会社` → 戻したファイルを python-docx で開けて字が一致
  - `test_prefix_label`: `〒《郵便番号N》` → `〒100-0005`（〒が2つにならない）
  - `test_nested`: `original` が別の目印を含む対応表 → 最後まで戻る（最大3回くり返す）
  - `test_bad_inputs`: 対応表が壊れた JSON → `ValueError`。編集後が .pdf・壊れた ZIP → `ValueError`
- [ ] **Step 2:** 実行して FAIL（`restore_tool` が無い）
- [ ] **Step 3: 実装**
  - 目印の照合: `《\s*(種類)\s*([0-9０-９]+)\s*》`。番号を NFKC で半角にし、番号が対応表にあり、種類（空白を除く）が対応表の `kind` と同じときだけ置き換える。`prefix`/`suffix` が目印の前後にそのままあれば一緒に置き換える
  - ZIP の `.xml`・`.rels`・`.vml` を順に処理: (a) タグの間の文字と属性値を置き換える（`mask_tool._sweep_xml_text` を「文字列→(文字列, 件数)」の関数を受け取る形に分けて使う。XML のエスケープはそこが行う）。(b) まだ `《` が残るパートは lxml で開き、段落・セルの単位（`w:p`→`w:t`/`w:delText`、`a:p`→`a:t`、`si`/`is`/`comment`→`t`）で文字をつないで照合し、`_replace_in_text_nodes` と同じ「先頭の要素に入れ、残りから取り除く」で書き戻す
  - 書き換えたパートだけ差し替え、ほかは編集後ファイルのバイトのまま ZIP に書く
  - 残りの洗い出し: 戻したファイルを `mask_tool._iter_docx_texts`（docx）／`_iter_xlsx_all_texts` ほか（xlsx）で場所付きに読み、残った目印を `problems` に入れる。場所の取れないものは ZIP 全体を直接見て「ファイル内部（パート名）」で出す
  - `notes`: 編集後に無い番号、`table["unnumbered"] > 0`、原本に画像・埋め込みがある場合の「黒塗りした画像・取り除いた埋め込みファイルは戻りません」、マスクが目印を入れずに書き換えたもの（リンク先の場所・プリンター設定など）は戻らないこと
- [ ] **Step 4:** `python -m pytest tests/test_restore_docx.py -q` → PASS
- [ ] **Step 5:** コミット「元に戻す: 目印を元の文字に戻す」

### Task 3: Excel（シート名・数式・数値の差し戻し）

**Files:**
- Modify: `restore_tool.py`
- Test: `tests/test_restore_xlsx.py`

**Interfaces:**
- Consumes: `restore_file`（Task 2）、`mask_tool.xlsx_value_extent`、`mask_tool._xlsx_sheets`、対応表の `cells`・`sheets`
- Produces: `restore_file` が .xlsx で `cells_restored` を返す

- [ ] **Step 1: 落ちるテストを書く**（openpyxl で原本を作る。数式の結果を持たせるため、`<v>` を入れる小さな補助を `tests/builders.py` の既存のものから使う。無ければ足す）
  - `test_roundtrip_unedited`: 文字のセル・数式（結果が値に一致）・数値のセル・シート名・コメント・ヘッダー・図形 → 戻したファイルで文字、数式（`data_only=False` で原本と同じ式）、数値（型も）が原本と一致。`problems == []`
  - `test_edits_kept`: 別のセルを書き換える・末尾でない列に値を足す（範囲は変えない）→ 残る。数式も戻る
  - `test_row_inserted_same_values_column`: 同じ社名の数式が縦に並ぶ列で行を1つ入れる → そのシートの数式は1つも戻さず（文字は戻る）、`problems` に「このシートは数式には戻せませんでした（N個）」
  - `test_recorded_cell_overwritten`: 記録したセルを1つ上書き → そのシートは差し戻さない、`problems` に出る
  - `test_sheet_renamed_or_deleted`: シート名を変える／消す → 差し戻さない、`problems` に出る。ほかのシートは戻る
  - `test_sheet_name_restored_with_refs`: シート名 `瑞穂野's台帳` を参照する数式 `='瑞穂野''s台帳'!A1`、文字列の中に値を持つ数式 `=IF(A1="瑞穂野""ケミカル",1,2)` → 戻したファイルが開け、式が原本と一致
  - `test_formatted_number_stays_text`: 表示形式 `000-0000` の数値 → 戻した後は文字 `123-4567`、`notes` に「数値ではなく文字として戻しました」
  - `test_wrong_original`: 原本として別のブックを渡す → 差し戻さない、`problems`。`original=None` → 文字だけ戻し、`problems` に数式を戻せないこと
  - `test_defined_name_left`: 名前の定義 `マスクN_台帳` が残る → `notes` に1行
  - `test_restored_file_reopens`: 戻したファイルを openpyxl で開ける（全テストの共通の確認にする）
- [ ] **Step 2:** 実行して FAIL
- [ ] **Step 3: 実装**
  - 数式の要素（`f`・`definedName`・`formula`・`formula1`・`formula2`）の中で置き換えるときは、`'…'` の中なら元の文字列の `'` を `''` に、`"…"` の中なら `"` を `""` にして入れる
  - シート名を戻した結果、同じ名前が2つになるなら2つ目以降に `_2` を付けて `problems` に出す
  - 差し戻しは、目印を戻す**前**の編集後ファイルで判定する。シートごとに: (1) そのシート名（マスク後の名前）が編集後にある、(2) `xlsx_value_extent` が `table["sheets"]` と同じ、(3) 記録したセルが全部、同じ番地で `text` のまま、(4) 原本にそのシート（`original_sheet`）があり、記録した番地が数式（`formula`）／数値（`number`）である。1つでも欠けたシートは差し戻さず `problems` に1行（個数つき）
  - 差し戻すセルは、シートの XML の `<c r="番地" …>` を書き換える: `s`（書式）は編集後のまま。`formula` は `<f>式</f>` だけにして `t` を外す（結果は開いたときに計算させる）。`number` で `formatted` でないものは `<v>数値</v>`。`formatted` は差し戻さず文字のままにして `notes`。配列数式・表の数式など文字列で取れない式は差し戻さず `problems`
  - 1つでも差し戻したら `xl/workbook.xml` の `calcPr` に `fullCalcOnLoad="1"` を付ける
  - 原本が .xls のときは `mask_tool.as_modern` で変換して読む。変換できなければ `problems` に「数式は戻せません（旧形式の変換には Windows と Office が必要です）」
- [ ] **Step 4:** `python -m pytest tests/test_restore_xlsx.py tests/test_restore_docx.py -q` → PASS
- [ ] **Step 5:** コミット「元に戻す: Excel のシート名・数式・数値」

### Task 4: 画面のつなぎ（app.py）

**Files:**
- Modify: `app.py`
- Test: `tests/test_restore_app.py`

**Interfaces:**
- Consumes: `process_file(restorable=)`、`last_restore_table()`、`restore_tool.load_table`、`restore_tool.restore_file`
- Produces:
  - `POST /process` に `restorable=on` → 対応表ができたとき、ヘッダー `X-Mask-Table`（受け取り用の合言葉）と `X-Mask-Table-Name`（Base64 のファイル名）
  - `GET /restore_table/<token>` → 対応表の JSON（添付）。1回渡したら消す。無い合言葉は 404
  - `POST /restore`（`original`・`edited`・`table` の3ファイル）→ 戻したファイル（`元に戻した_年月日_時分秒.拡張子`）＋ヘッダー `X-Restore-Report`（Base64 の JSON: `restore_file` の戻り値）。足りない・読めないときは 400 と `{"error": …}`

- [ ] **Step 1: 落ちるテストを書く**（Flask の `app.test_client()`）
  - `test_process_without_option_has_no_table_headers`
  - `test_process_restorable_returns_table`: ヘッダーあり → `/restore_table/<token>` で JSON、`masked_file`・`original_file` が入っている、ファイル名が `マスク済み_…_対応表（社外に出さない）.json`、2回目は 404
  - `test_process_restorable_pdf`: ヘッダーなし、警告に「元に戻せません」
  - `test_restore_roundtrip`: `/process` → `/restore` → 戻したファイルの文字が原本と一致、ファイル名、`X-Restore-Report`
  - `test_restore_name_mismatch_warns`: 編集後のファイル名が対応表の `masked_file` と違う → 止めずに `notes` に1行
  - `test_restore_errors`: ファイルが足りない／対応表が JSON でない／編集後が .pdf → 400 と日本語の `error`
- [ ] **Step 2:** 実行して FAIL
- [ ] **Step 3:** 実装。対応表は `_TABLES: dict[str, tuple[str, bytes]]`（`secrets.token_urlsafe`、多くても直近20件）に持つ
- [ ] **Step 4:** PASS を確かめてコミット「元に戻す: /process の対応表と /restore」

### Task 5: 画面（templates/index.html）

**Files:**
- Modify: `templates/index.html`
- Test: `tests/test_ui_restore.py`（`tests/test_ui_scenarios.py` の fixture の形に合わせる）

- [ ] **Step 1:** 既存の画面の決まりを読む（ui-consistency の finding-patterns 相当: カード・ボタン・警告の箱・見出し右の一括操作の使い方）
- [ ] **Step 2: 落ちるブラウザのテストを書く**
  - `test_option_off_by_default`: チェックが外れている。PDF を選ぶと押せなくなり理由の文が出る。docx/xlsx を選ぶと押せる
  - `test_mask_with_option_downloads_two_files`: チェック→マスク実行→マスク済みファイルと対応表の2つのリンク。対応表のリンクのそばに「社外に出さない」
  - `test_restore_flow`: 「元に戻す」に切り替え→3ファイルを選ぶ→実行→「戻した N か所／戻せなかった M か所」と一覧→ダウンロードしたファイルの文字が原本と一致
  - `test_restore_missing_file`: 2つしか選ばず実行できない（ボタンが押せない）
  - `test_switch_back_keeps_mask_state`: 「マスクする」に戻ると、入れた値・選んだファイルが残っている
  - 800px 幅でも通る
- [ ] **Step 3:** 実装。上部に「マスクする／元に戻す」の切り替え、マスク側にチェック「あとで元に戻せるようにする」（既定は外す。設定の保存・読込には含めない）、結果に対応表のダウンロード、元に戻す側のフォームと結果の一覧。版表示 v33
- [ ] **Step 4:** `python -m pytest tests/test_ui_restore.py tests/test_ui_browser.py tests/test_ui_scenarios.py tests/test_ui_scenarios2.py -q` → PASS。落ちたら画面を直して再実行（テストを緩めない）
- [ ] **Step 5:** 画面を 1400px・800px で撮って目で確かめる。コミット「元に戻す: 画面」

### Task 6: 通しの確認と記録

- [ ] **Step 1:** `python -m pytest -q` 全件 PASS
- [ ] **Step 2:** `samples/files/` の Word・Excel 全部を、画面と同じ経路（`/process` restorable → そのまま `/restore`）で通し、`problems` と、原本との文字・数式の一致を確かめる。出た問題は先にテストにしてから直す
- [ ] **Step 3:** 設計書に「番号なしになる経路」を追記。`HANDOVER.md`（§1・§3・§5・§6・§8）、`README.md`、`CLAUDE.md` のディレクトリ構成（`restore_tool.py`）を更新
- [ ] **Step 4:** コミットしてプッシュ
