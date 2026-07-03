# Phase 9: 翻訳ラウンドトリップにおける改行・空白の保持修正

実際の変換結果で見つかった2つの不具合を修正してください。(1) 翻訳のたびに末尾へ余計な改行が付加される、(2) テキストボックス先頭の位置調整用スペースが翻訳後に失われる。どちらも「周辺の空白・改行の扱いを翻訳サービスの出力に委ねてしまっている」という同じ根本原因に起因するため、本Phaseでまとめて修正します。
作業の区切りごとにconventional commitで英語のコミットメッセージを作成してください。

## 背景と問題

### 不具合1: 翻訳のたびに末尾に余計な改行が付加される

`src/formatting.ts` の `buildRowsForRange` は、runごとに末尾の改行だけを切り出して翻訳します。

```typescript
const originalText = run.asString();
const trailingNewline = originalText.endsWith("\n");
const sourceText = trailingNewline ? originalText.slice(0, -1) : originalText;
const translatedText = sourceText.trim() ? translate(sourceText, targetLanguage) : sourceText;
```

問題は、1つのrunが複数行にまたがる場合（同じ書式のまま改行だけで区切られた複数行が1 runとして扱われるケース）に起きます。このとき `sourceText` には**内部改行がそのまま残った状態**で `translate()` に渡され、そのまま `LanguageApp.translate()` に渡されます。Google翻訳は複数行の入力に対して改行位置を忠実に保持するとは限らず、余分な改行を混入させることがあります。

さらに `rebuildTextRange` / `renderRows`（`src/formatting.ts`）は `trailingNewline` フラグに基づき、`translatedText` の内容に関わらず**無条件で** `"\n"` を末尾へ追加します。

```typescript
const text = row.translatedText + (row.trailingNewline ? "\n" : "");
```

翻訳結果側に既に改行が残っていると、ここでさらに `"\n"` が足され、見た目上の空行（余計な改行）としてスライドに現れます。

### 不具合2: 位置調整用の先頭スペースが翻訳後に失われる

ユーザーはテキストボックスの先頭に半角スペースをいくつか入れて、重なっている図形（アイコン等）との位置合わせをすることがあります。しかし `sourceText` の前後の空白は一切保持されず、翻訳結果をそのまま `translatedText` として使っています。翻訳サービスは通常、出力文字列の前後の空白を除去するため、位置調整用の先頭スペースが翻訳後に消え、図形とのズレが発生します。

### 共通の根本原因

`src/translator.ts` の `translate()` は、末尾改行についてのみ簡易的な退避処理を持っています（`text.replace(/\n$/, "")` で切り離し、戻り値に `text.endsWith("\n") ? "\n" : ""` を付け直す）が、これは「入力の末尾に改行が1つあるかどうか」しか見ておらず、(a) 入力に**内部改行**が含まれるケースも、(b) **前後の空白**も、まったくカバーしていません。翻訳サービスの出力フォーマットに周辺の空白・改行の保持を委ねている限り、同様の不具合は今後も再発します。

## 方針

- **周辺の空白・改行は必ず呼び出し側でキャプチャ→復元する**。翻訳サービス（`LanguageApp.translate`）には、前後の空白・内部改行を含まない「翻訳すべき本文だけ」を渡し、その戻り値も余計な空白・改行が付いていない前提を置かない（防御的にトリムする）。
- **段落単位で翻訳する**: run内に内部改行がある場合は `"\n"` で分割し、各段落を個別に翻訳してから `"\n"` で再結合する。翻訳サービスに複数行をまとめて渡さないことで、改行位置の誤変換・混入を構造的に防ぐ。
- **前後の空白は既存の `trailingNewline` と同じパターンで保持する**: run本文から前後の空白（改行を除く）をキャプチャし、翻訳は空白を除いた中心部分のみに対して行い、翻訳後に元の空白を寸分違わず復元する。
- **シート上の `sourceText` / `translatedText` は空白を含まないトリム済みの本文を表示する**。位置調整用の空白は見えない別列（`trailingNewline` 同様の復元用メタデータ）で保持し、シート編集時に紛れて消えないようにする。
- **既存の書式保持・タイムアウト保護・翻訳メモリの決定論性は変更しない**。

---

## Step 1: 段落単位の翻訳 (`src/formatting.ts`)

`buildRowsForRange` で、run本文に内部改行が含まれる場合は `"\n"` で分割し、空白を除いた各段落を個別に `translate()` へ渡してから `"\n"` で再結合する。空段落（連続する改行による空行）は翻訳せずそのまま保持する。

## Step 2: 前後の空白（位置調整用スペース）のキャプチャと復元 (`src/formatting.ts`)

`buildRowsForRange` で、（Step 1で末尾改行を切り離した後の）run本文から先頭・末尾の空白（スペース・タブ等、改行は含まない）を正規表現で切り出し、`leadingWhitespace` / `trailingWhitespace` として保持する。翻訳は空白を除いた中心部分（段落分割後は各段落）にのみ適用する。

`rebuildTextRange` / `renderRows` では、次の順で組み立てる:

```
leadingWhitespace + translatedText + trailingWhitespace + (trailingNewline ? "\n" : "")
```

全体が空白のみのrun（`sourceText` 全体が空白）は、従来どおり翻訳せずそのまま復元する。

## Step 3: `translate()` の出力を防御的にトリムする (`src/translator.ts`)

`translate()` は、翻訳結果の前後に翻訳サービス由来の余計な空白・改行が付いていないことを保証するため、`LanguageApp.translate()` の戻り値を防御的にトリムしてから返す。末尾改行の退避・復元ロジック（`text.endsWith("\n") ? "\n" : ""`）は、Step 1/2により呼び出し側（`buildRowsForRange`）が改行・前後空白を含まない文字列のみを渡すようになるため不要になり、削除できる。

## Step 4: 型とシート列の追加 (`src/types.ts` / `src/sheet.ts`)

- `MemoryRow`（`src/types.ts`）に `leadingWhitespace` / `trailingWhitespace`（保持された空白文字列、既定は空文字）を追加する。
- `HEADERS`（`src/sheet.ts`）に列を追加する。既存の `trailingNewline` と同じ「行の忠実な再構築に使う復元用メタデータ」としてまとめて隣接させる（`suggestedFont` の後、`trailingNewline` の前が妥当）。
- `appendRows` / `readRowsIndexed` を新しい列構成に合わせて更新する。`sourceText` / `translatedText` 列には空白を含まない中心部分のみを書き込み、位置調整用の空白は編集時に紛れないよう独立した列に隠す。

> ⚠️ 列構成が変わるため既存の連携シートとは非互換。既存シートはタブ削除→再Translateで作り直す（Phase 8と同様の運用）。

## Step 5: ドキュメント更新 (`README.md` / `html/sidebar.html`)

- 前後の空白（位置調整用スペース）が別列で保持され、`sourceText` / `translatedText` 表示上は見えないことを明記する。
- 翻訳・適用のたびに改行・空白の保持が再計算される旨を明記する。

---

## 制約

- 既存の書式保持（`captureStyle` / `applyStyle`）・翻訳メモリの決定論性（既登録unitは再翻訳しない）は変更しない。
- 既存Phaseのタイムアウト保護・バッチ書き込み（クォータ対策）を維持する。
- オートフィットの再有効化はしない（Slides API制約、Phase 5と同じ）。
- 空白・改行の保持はrun単位で行う（要素全体をまたぐ空白の意味解釈はしない）。

## 完了条件

- 1 runに複数行が含まれるテキストを翻訳しても、末尾に余計な空行が現れない。
- テキストボックス先頭の位置調整用スペースが、翻訳後も元の文字数のまま保持される。
- `translatedText` 列を編集して Apply しても、保持された前後の空白・末尾改行が正しく復元される。
- 既存のテストと型チェックが通る。

## 非目標（本Phaseでは扱わない）

- フォントサイズの自動調整・適用（後続Phase）。
- 溢れ検出の判定ロジック自体の変更（Phase 7で確定済み）。
- 前後の空白以外の書式（インデント・タブ幅等）の再現。
