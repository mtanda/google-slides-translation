# Phase 6: 連携スプレッドシートによる翻訳メモリ

Phase 5までで完成した翻訳アドオンに、翻訳結果を連携Google Sheetに保存する「翻訳メモリ」機能を実装してください。
作業の区切りごとにconventional commitで英語のコミットメッセージを作成してください。

## 背景と問題

現在の翻訳処理は、実行するたびに全テキストを翻訳し直す。これには2つの問題がある。

1. **非決定性**: `LanguageApp.translate` は同じ原文でも実行ごとに訳文が変わりうる。再実行するたびにスライド上の文言が揺れる。
2. **手動修正が保持できない**: ユーザーが訳文を手で直しても、再翻訳で上書きされて失われる。

そこで、翻訳結果をプレゼンテーションに紐づくGoogle Sheetに「翻訳メモリ」として保存する。翻訳はメモリに未登録のテキストだけを対象にし（決定論的な再実行）、ユーザーがシート上で編集した行だけを再適用できるようにする。

この機能はPhase 5のオートフィット・スケール焼き込みの上に成り立つ。メモリへ記録する訳文および再適用する訳文は、焼き込み後の実効フォントサイズと矛盾しないよう扱う（詳細は方針を参照）。本Phaseはメモリ基盤の確立に集中し、長さ判定の高度化は後続のPhase 7/8で扱う。

## 方針

- **独立モジュール**: シート読み書きは新規モジュール `src/sheet.ts` にまとめ、`index.ts` の翻訳RPCから呼び出す。走査・書式保持ロジック（`traversal.ts` / `formatting.ts`）は極力変更しない。
- **run単位で記録**: 図形run・表セルrun・スピーカーノートrunのそれぞれ1つを1行として記録する。位置情報（slideIndex / slideId / elementId / unit）で一意に特定できるようにする。
- **本文とノートの分離**: 本文は `<lang>` タブ、ノートは `<lang>-notes` タブに分ける。本文を主役にするための命名。
- **決定論的翻訳**: 翻訳時、メモリに既登録のunitはスキップし、新規unitだけを翻訳して追記する。既登録の訳文は絶対に再翻訳しない。
- **編集の差分適用**: シートで編集された行のうち、スライド上の現テキストと異なるものだけを再構築する。小さな編集は安価で、他は前回と完全に同一に保たれる。
- **Phase 5との順序整合**: `applyAutofitScales` は翻訳の「後」に走る。再適用（applyFromSheet）でもフォントサイズを読み書きする際は、この焼き込み後の状態と矛盾しないようにする。再適用後にもスケール焼き込みが必要かをStepで明示する。

---

## Step 1: 型定義の追加 (`src/types.ts`)

翻訳メモリ用の型を追加する。

- `UnitKind = "shape" | "table" | "notes"`
- `UnitLocation`: `slideIndex`(1-based) / `slideId` / `elementId` / `kind` / `row`(表セル、非表はnull) / `col`(同) / `runIndex`
- `MemoryRow`: `location: UnitLocation` / `context`(要素・セル全文、人間用の読み取り専用) / `sourceText`(トリム済み原文) / `translatedText`(初回は自動、以降ユーザー編集可) / `trailingNewline`(元runが `\n` で終わるか)

---

## Step 2: シート読み書きモジュールの新規作成 (`src/sheet.ts`)

### スプレッドシートのライフサイクル

- ドキュメントプロパティ（キー `translationSheetId`）に連携先スプレッドシートIDを保存し、以降は再利用する。
- 初回はプレゼンテーションと同じDriveフォルダに `<プレゼン名> - Translations` を作成する。フォルダアクセスできない場合はMy Driveルートに置く。
- シートが削除済みで開けない場合は未連携扱いにし、次回に再作成する。
- `getSpreadsheetUrl()` でサイドバーから開けるURLを返す。

### タブ

- `bodyTabName(lang) = lang`、`notesTabName(lang) = "<lang>-notes"`。
- タブ新規作成時はヘッダー行を書き、1行目を固定。未使用のデフォルト "Sheet1" は削除する。

### 列構成（ヘッダー）

`slideIndex` / `slideId` / `elementId` / `unit` / `context` / `sourceText` / `translatedText` / `trailingNewline`

- `unit` 列に kind/row/col/runIndex をエンコードする（`s:<run>` / `n:<run>` / `t:<row>c<col>:<run>`）。デコードは正規表現で行い、壊れた行でも `apply` がクラッシュしないようフォールバック（shape run 0）する。

> 注: 本Phaseでは幅計算列（`srcWidth` / `tgtWidth` 等）を追加しない。長さ計測はPhase 7の面積モデルで扱う。

### 読み書き

- `readRows(ss, tab)`: タブが無い/データ0行なら `[]`。各行を `MemoryRow` に復元する。`trailingNewline` はboolまたは "TRUE" 文字列を真とみなす。
- `appendRows(ss, tab, rows)`: 1回のバッチ書き込みで追記する（Apps Scriptクォータ対策）。
- `hideEmptySourceRows(ss, tab)`: `sourceText` が空白のみのrun行は、忠実な再構築のためデータとしては残すが、フィルタで表示だけ隠す。適用時には読み込む。

### 位置キー

- `groupKey({elementId,row,col})`: 同一要素グループ（1図形・1表セル・ノート図形）の全runが共有する安定キー。
- unit識別キー（slideId + elementId + unit）で既登録判定に使う。

---

## Step 3: 翻訳RPCのメモリ対応 (`src/index.ts`)

### `translatePresentation` の改修

1. 対象範囲（全スライド / 現スライド）を走査し、run単位のunitを列挙する。
2. 既存メモリを `readRows` で読み、既登録unitはスキップする。
3. 新規unitだけを翻訳し、`MemoryRow` を作って本文/ノートのタブに `appendRows` する。
4. 行はスライド順、スライド内はおおむね上→下に並ぶよう、走査順を保って追記する。
5. スライドへの反映（テキスト差し替え）は既存の書式保持ロジックを使う。
6. Phase 5の `applyAutofitScales` を従来どおり翻訳後に呼ぶ。
7. 追記後に `hideEmptySourceRows` を呼ぶ。

### `applyFromSheet(targetLanguage)` の新規実装

1. 本文/ノートのタブを `readRows` で読む。
2. 各行の位置情報から生きているTextRangeを解決する（`buildElementIndex` / `resolveTextRange` を用意し、グループも再帰的に辿る）。
3. スライド上の現テキストとシートの `translatedText` が異なる行だけを再構築する。
4. 書式・末尾改行を保持する。
5. 再適用対象の図形について、Phase 5と同様にオートフィット・スケールの焼き込みが必要かを確認し、必要なら適用する（翻訳後と同じ順序整合を保つ）。

### RPCの追加

- `getTranslationSheetUrl()`: 連携シートURLを返す（未連携ならnull）。
- `applyFromSheet` をgoogle.script.run経由で呼べるようにする。

---

## Step 4: サイドバーUI (`html/sidebar.html`)

- 「翻訳シートを開く」ボタン: `getTranslationSheetUrl()` を呼び、新規タブで開く（未連携なら無効表示）。
- 「シートの編集を適用」ボタン: `applyFromSheet` を呼び、進捗と結果を表示する。
- 既存の言語選択・範囲選択・進捗表示は維持する。

---

## Step 5: ドキュメント更新 (`README.md`)

- Features に「翻訳メモリ」「シート編集による微調整」「決定論的再実行」を追記。
- Fine-tuning のワークフロー（シートを開く→`translatedText`列を編集→編集を適用）を記載。
- 「スライド上で直接直さず、シート上で直す」旨の注意を記載。

---

## 制約

- 既登録unitは再翻訳しない（決定論性）。
- 適用時は書式・末尾改行をすべて保持する。
- 既存Phaseのタイムアウト保護を維持する。
- オートフィットの再有効化はしない（Slides API制約、Phase 5と同じ）。
- 大規模デッキでもクォータに収まるよう、読み書きはバッチ化する。

## 完了条件

- 初回翻訳で連携シートが作成され、本文・ノートの両タブが埋まる。
- 再翻訳で既登録の訳文が変化せず、新規unitのみ追記される。
- `translatedText` を編集して適用すると、変更行だけが再適用される。
- 空白のみ行は非表示だが、再構築は忠実に行われる。
- 既存のテストと型チェックが通る。

## 非目標（本Phaseでは扱わない）

- 溢れ検出・フォント調整の提示（Phase 7）。
- 長さの可視化（Phase 8）。
