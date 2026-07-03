# Phase 10: 再構築時に残る末尾の空段落（箇条書きの空バレット）の修正

翻訳後、テキストボックス末尾に余計な一行が残る不具合を修正してください。特に箇条書きでは、末尾に黒丸（バレット）付きの空行として現れます。Phase 9で修正した「翻訳サービスの出力に起因する改行の混入」とは別の原因（`insertText` によるテキスト再構築の仕組み）によるものです。
作業の区切りごとにconventional commitで英語のコミットメッセージを作成してください。

## 背景と問題

`src/formatting.ts` の `rebuildTextRange` は、`textRange` を `clear()` した後、行ごとに `insertText()` で順に書き戻しています。

```typescript
textRange.clear();

let offset = 0;
rows.forEach((row, i) => {
  const text = renderRow(row); // 例: "Translated1\n"
  const inserted = textRange.insertText(offset, text);
  ...
  offset += text.length;
});
```

`clear()` は範囲を空にしますが、内部的には**1つの空段落**が残ります。ここに `insertText(0, "Translated1\n")` のように末尾が `"\n"` で終わる文字列を挿入すると、Slides APIはこの `"\n"` を「段落を閉じて新しい段落を開始する」指示として解釈します。複数行の場合、次の行の `insertText` がその新しくできた空段落の先頭に挿入されるため、途中の行では見かけ上問題が起きません。しかし**最後の行**の `insertText` にも同じことが起き、その後を埋める挿入が存在しないため、**誰にも埋められない空段落が末尾に残ります**。

段落が箇条書き（リスト）に属している場合、この空段落もリストの書式を引き継ぐため、**黒丸（バレット）付きの空行**として視覚的にはっきり現れます（今回報告された症状と一致）。普通の段落（箇条書きでない）でも同じ余分な空段落自体は発生していると考えられますが、見た目上ほぼ気づかれないため、これまで報告に上がっていなかった可能性があります。

一方、`textRange.asString()` が返す文字列は、シェイプの**最後の段落の終端を示す構造的な `"\n"`** を含みます。これはSlides APIのテキストモデルにおいて常に存在する終端マーカーであり、`insertText` で明示的に打ち込むべき「実体のある改行」ではありません（既存の `trailingNewline` フラグが常に最後のrunで `true` になるのはこのためです）。つまり `asString()` に現れる末尾の `"\n"` と、`insertText` に渡すべき文字列は区別する必要があります。

## 方針

- **`rebuildTextRange` に渡す挿入テキストでは、全体の最後の行（`rows` 配列の最後の要素）に限り、末尾の `"\n"` を明示的に挿入しない**。`clear()` 後に残る1つの空段落が、そのまま最後の段落として機能し、Slides API側の終端マーカーが自動的に補われるため、これで元の段落数と一致する。
- **最後の行以外は現状どおり**（`trailingNewline` が `true` の行だけ `"\n"` を付与）。同一段落内での複数run（`trailingNewline` が `false` のrun）の扱いは変更しない。
- **`renderRows`（`applyFromSheet` の一致判定に使用）は `textRange.asString()` と比較するための文字列を返すので、こちらは変更しない**（`asString()` は最後の段落の終端 `"\n"` を含むため、比較対象として `renderRows` も含めたままにする）。つまり「`insertText` に渡す文字列の組み立て」と「`asString()` と比較するための文字列の組み立て」は、最後の行の扱いが異なることを明示的にコードで区別する。
- リスト（箇条書き）固有のAPIを新たに使う必要はない。純粋に「どの `"\n"` を実際に挿入するか」の問題として解決する。

---

## Step 1: 最後の行の判定と挿入テキストの組み立てを分離 (`src/formatting.ts`)

`rebuildTextRange` 内で、`rows.forEach((row, i) => ...)` のループにおいて、`i === rows.length - 1`（全体で最後の行）の場合は、`renderRow(row)` が含む末尾の `"\n"` を取り除いてから `insertText` に渡す。それ以外の行は現状どおり `renderRow(row)` をそのまま使う。

`renderRow`（`asString()` との比較用に使う `renderRows` からも呼ばれる）自体のロジックは変更せず、`rebuildTextRange`側で「挿入直前に最後の行だけ末尾の `"\n"` を1つ取り除く」処理を追加する形にする。

```typescript
rows.forEach((row, i) => {
  let text = renderRow(row);
  const isLastRow = i === rows.length - 1;
  if (isLastRow && text.endsWith("\n")) {
    text = text.slice(0, -1);
  }
  if (text.length === 0) return;
  const inserted = textRange.insertText(offset, text);
  ...
  offset += text.length;
});
```

`offset` の計算がずれないよう、実際に挿入した `text`（末尾処理後の文字列）の長さで更新すること。

## Step 2: 動作確認

- 箇条書き（3項目程度）を含むテキストボックスを翻訳し、末尾に空のバレット行が残らないことを確認する。
- 箇条書きでない複数段落のテキストボックスでも、翻訳後の段落数が元と一致することを確認する（余分な空行が増えない）。
- 単一段落・単一runのシンプルなテキストボックスが従来どおり正しく翻訳されることを確認する（回帰がないこと）。
- `applyFromSheet` によるシート編集の反映後も、同様に余分な空段落が残らないことを確認する。

---

## 制約

- `renderRows`（`applyFromSheet` の「シートと一致するか」の判定に使う文字列）は変更しない。`textRange.asString()` 側の末尾 `"\n"` の扱いと整合させる。
- Phase 9で導入した前後空白（`leadingWhitespace` / `trailingWhitespace`）・段落単位翻訳のロジックは変更しない。
- 既存の書式保持（`captureStyle` / `applyStyle`）・翻訳メモリの決定論性は変更しない。
- 既存Phaseのタイムアウト保護は維持する。

## 完了条件

- 箇条書きを翻訳しても、末尾に空のバレット行が残らない。
- 箇条書きでない複数段落のテキストボックスでも、翻訳後の段落数が元のスライドと一致する。
- シート編集後の `Apply` でも同様に余分な空段落が残らない。
- 既存のテストと型チェックが通る。

## 非目標（本Phaseでは扱わない）

- フォントサイズの自動調整・適用（後続Phase）。
- 溢れ検出の判定ロジック自体の変更（Phase 7で確定済み）。
- Phase 9で対応した改行・空白のキャプチャ/復元ロジック自体の変更。
- 箇条書き特有の書式（ネストレベル・グリフ種別等）の変更・再現。
