# Phase 11: フォントサイズ変更の適用

シートに「元のフォントサイズ」「変更後のフォントサイズ」の列を追加し、既存の「Apply edits from sheet」で翻訳の反映とあわせてフォントサイズの変更も適用できるようにしてください。本アドオンで初めて、明示的にスライドのフォントサイズを書き換える機能になります（Phase 7以降の「提示のみ」方針を、フォントサイズに限り拡張するもの）。
作業の区切りごとにconventional commitで英語のコミットメッセージを作成してください。

## 背景と問題

Phase 7で溢れ検出（占有率・提案フォントサイズ・下限ガード）を計算し、Phase 8でシート上に `occupancy` / `suggestedFont` 列として可視化した。しかしこれらは提示のみで、実際にフォントサイズを変更するには、ユーザーがスライドを直接編集するしかなかった。

翻訳メモリシートは既に「①Translate → ②シートで編集 → ③Apply」というワークフローを確立している（Phase 6）。フォントサイズの調整もこの流れに乗せ、シート上で提案値を確認・必要なら書き換え、Applyで訳文の変更とまとめて反映できるようにする。

## 方針

- **`originalFontSize`（読み取り専用の記録用）**: Translateで新規行を作成する際に一度だけ記録する、その時点の実効フォントサイズ（`src/metrics.ts` の `effectiveFontSize()` が返す値。Phase7と同じ「ボックス内最大runのサイズ」）。以後のTranslate/Applyでは上書きしない。変更前の基準値として残す。
- **`targetFontSize`（編集可能な指示値）**: 実際に適用するフォントサイズ。Translateで新規行を作成する際、占有率が100%を超え、かつ下限ガードに収まる提案（`suggestedFontSize`）がある場合はその値で事前プレビューする。既に収まっている場合や「要短縮」（`cannotFit`）の場合は空欄のままにする（＝変更なしを意味する）。
- **倍率スケールで適用する**: `targetFontSize / (Apply時点の実効フォントサイズ)` の倍率を、ボックス内の**各runの現在のフォントサイズにそれぞれ**掛ける。絶対値を一律に設定するのではない。これにより、ボックス内でrunごとにフォントサイズが異なる場合（一部の単語だけ強調で大きい、等）でも相対的な大小関係を保ったまま縮小・拡大できる。`src/autofit.ts` の `applyAutofitScales` と同じ考え方。
- **既存の「Apply edits from sheet」に統合する**: 訳文の変更とフォントサイズの変更は独立に判定し、どちらか一方だけが変わっている場合もそれぞれ適用する（訳文が同じでもフォントサイズだけ変える、を許容する）。
- **`targetFontSize` が空欄の行は変更しない**（現状維持）。ユーザーが明示的に入力した値は基本的に尊重するが、正の数値として解釈できない場合は適用をスキップし、ログに理由を残す（サイレントな無視を避ける）。
- **`occupancy` / `suggestedFont` はフォントサイズ変更後の状態で再計算し、書き戻す**。`originalFontSize` はApplyでは変更しない。`targetFontSize` もApply側からは書き換えない（ユーザーの入力をそのまま尊重する）。
- オートフィットの再有効化・ボックスサイズ/位置の変更は引き続き行わない（Phase 5〜10の制約を維持）。

---

## Step 1: 型とシート列の追加

### 型 (`src/types.ts`)

`MemoryRow` に `originalFontSize?: number | null` / `targetFontSize?: number | null` を追加する。

### シート列 (`src/sheet.ts`)

`HEADERS` に `originalFontSize` / `targetFontSize` 列を追加する（`suggestedFont` の後、`leadingWhitespace` の前。フォント関連の列をまとめる）。

```
... | occupancy | suggestedFont | originalFontSize | targetFontSize | leadingWhitespace | trailingWhitespace | trailingNewline
```

`appendRows` / `readRowsIndexed` を新しい列位置に合わせて更新する。空セルは `null` として読み込む。

> ⚠️ 列構成が変わるため既存の連携シートとは非互換。既存シートはタブ削除→再Translateで作り直す（Phase 8/9と同様の運用）。

---

## Step 2: Translate時のプレビュー値書き込み (`src/index.ts`)

`translatePresentation` の `pendingGroups` 評価ループ（Phase 7/8で `evaluateOverflow` を呼んでいる箇所）で、同じ `range.textRange` に対して `effectiveFontSize(range.textRange, 1)`（焼き込み後の実効フォントサイズ、Phase 5のスケール適用後）も取得する。

- `originalFontSize` = その値。
- `targetFontSize` = `metrics.suggestedFontSize` があればその値、なければ `null`（既に収まっている、または `cannotFit` の場合）。

`occupancyPercent` / `fontSuggestion` と同様に、同一グループの全run行に同じ値を付与してから `appendRows` する。

---

## Step 3: Apply時のフォントサイズ適用ロジック

### スケール適用関数 (`src/formatting.ts` または新規モジュール)

`applyAutofitScales`（`src/autofit.ts`）と同じパターンで、`textRange` の全run（`getRuns()`）それぞれの現在のフォントサイズに倍率を掛けて `setFontSize` する関数を用意する。

### `applyFromSheet` の改修 (`src/index.ts`)

現在のループは「スライドの現在テキストとシートの内容が一致すれば何もしない」という判定でグループをスキップしている。これを次のように改める。

1. グループの `targetFontSize`（先頭行の値。全run行に同じ値が入っている前提）を読む。
2. `resolveTextRange` で取得した `textRange` に対し、Apply時点の実効フォントサイズを `effectiveFontSize(textRange, 1)` で取得する。
3. 「訳文がシートと異なるか」と「`targetFontSize` が実効フォントサイズと有意に異なるか（数値として妥当かつ差がある場合）」を**それぞれ独立に**判定する。
4. どちらも変化なしならそのグループはスキップ（従来どおり）。
5. 訳文が異なれば `rebuildTextRange` で反映する。
6. `targetFontSize` が妥当な正の数値で、かつ実効フォントサイズと異なれば、倍率（`targetFontSize / 実効フォントサイズ`）をStep3の関数でボックス内の全runに適用する。
7. どちらか一方でも適用した場合に、要素数・スライド数のカウントを更新する（二重カウントしない）。
8. 適用後（訳文・フォントサイズいずれかの変更後）の状態で `occupancy` / `suggestedFont` を再計算し、シートへ書き戻す（`originalFontSize` / `targetFontSize` は書き換えない）。

---

## Step 4: 入力値の検証

`targetFontSize` が数値として解釈できない、または0以下の場合は、そのグループへのフォントサイズ適用をスキップし、理由（不正な値だった旨、対象のslide/element）を `Logger.log` に残す。訳文の適用自体はこの検証と独立して行う。

---

## Step 5: UI/ドキュメント更新

- `html/sidebar.html`: `targetFontSize` 列には提案値が事前入力されていること、必要なら書き換えてApplyすること、`originalFontSize` は変更前の記録用で編集しても適用に影響しないことを案内する。
- `README.md`: 新しい2列の意味、倍率スケールで適用される旨（ボックス内の相対的なサイズ差は維持される）、既存シート非互換の注記を追記する。

---

## 制約

- 適用対象はフォントサイズのみ。ボックスサイズ・位置・オートフィットの変更は行わない。
- オートフィットの再有効化はしない（Slides API制約、Phase 5と同じ）。
- 既存の書式保持（`captureStyle` / `applyStyle`）・翻訳メモリの決定論性（既登録unitは再翻訳しない）は変更しない。
- 既存Phaseのタイムアウト保護・バッチ書き込み（クォータ対策）を維持する。
- Phase 9/10で対応した改行・空白の保持ロジックは変更しない。

## 完了条件

- Translateで新規作成された行のうち、占有率が100%を超え下限ガードに収まる行には `targetFontSize` が事前入力される。収まっている行・要短縮の行は空欄のままである。
- `targetFontSize` を編集（またはそのまま）してApplyすると、対象ボックス内の全runのフォントサイズが倍率スケールで変更される。
- 訳文が変わらず `targetFontSize` だけ変わった行も、Applyで正しく反映される。
- 適用後、`occupancy` / `suggestedFont` が新しいフォントサイズを基準に再計算され、書き戻される。
- `originalFontSize` はApply前後で変化しない。
- 不正な `targetFontSize`（数値でない・0以下）はスキップされ、ログに残る。
- 既存のテストと型チェックが通る。

## 非目標（本Phaseでは扱わない）

- テキストボックスのサイズ・位置の自動変更。
- オートフィットの再有効化（Slides API制約）。
- Canvas `measureText` による精度向上（引き続き将来段階）。
- フォントサイズ以外の書式（色・太字・フォントファミリー等）の自動調整。
