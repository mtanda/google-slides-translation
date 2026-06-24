# Phase 3: 完全な要素対応

Phase 2で実装したコア翻訳機能を拡張し、すべてのスライド要素に対応してください。
作業の区切りごとにconventional commitで英語のコミットメッセージを作成してください。

## 前提

- Phase 2が完了済み: SHAPE/TABLE要素の翻訳、サイドバーUIが動作する
- `src/traversal.ts` に `collectTextRanges()` と `processPageElement()` が存在する
- `src/translator.ts` に `translate()` と `clearCache()` が存在する

---

## Step 1: GROUP要素の再帰走査

### `src/traversal.ts` の変更

`processPageElement` 関数に `GROUP` タイプの処理を追加してください。

GROUPは複数の `PageElement` を含むコンテナで、入れ子にもなれる。`group.getChildren()` で子要素を取得し、各子要素に対して `processPageElement` を再帰呼び出しする。

`switch` 文に以下のcaseを追加:

```typescript
case SlidesApp.PageElementType.GROUP: {
  const children = element.asGroup().getChildren();
  for (const child of children) {
    processPageElement(child, ranges);
  }
  break;
}
```

注意:
- GROUPの中にさらにGROUPが入ることがある（深い入れ子）。再帰で自然に対応できる。
- GROUPの中にSHAPE, TABLE, IMAGE等が混在しうる。既存の `processPageElement` の分岐がそのまま適用される。

**コミット**: `feat: add recursive group element traversal`

---

## Step 2: スピーカーノート翻訳

### `src/traversal.ts` の変更

`collectTextRanges` 関数にスピーカーノートの `TextRange` 収集を追加してください。

各スライドのスピーカーノートは以下のパスでアクセスする:
```
slide.getNotesPage().getSpeakerNotesShape().getText()
```

`collectTextRanges` の `return ranges;` の直前に以下を追加:

```typescript
try {
  const notesPage = slide.getNotesPage();
  if (notesPage) {
    const notesShape = notesPage.getSpeakerNotesShape();
    if (notesShape) {
      const notesText = notesShape.getText();
      if (notesText.asString().trim()) {
        ranges.push(notesText);
      }
    }
  }
} catch (_) {
  // some slides may not have notes pages
}
```

注意:
- `getNotesPage()` はスライドにノートページがなくても通常は `NotesPage` オブジェクトを返すが、一部のエッジケースで例外が発生する可能性がある。`try/catch` で安全に処理する。
- スピーカーノートの `TextRange` は通常のSHAPEのTextRangeと同じAPIを持つため、`formatting.ts` の `translateTextRange` がそのまま適用できる。

**コミット**: `feat: add speaker notes translation support`

---

## Step 3: マージセル対策

### `src/traversal.ts` の変更

TABLE処理の `getCell(r, c)` の後に、マージセルのチェックを追加してください。

マージされたテーブルセルは複数の座標に同じテキストを持つが、`CellMergeState` で区別できる:
- `HEAD`: マージグループの先頭セル → 翻訳する
- `MERGED`: マージされた従属セル → スキップする（翻訳すると同じテキストを複数回翻訳してしまう）
- `NORMAL`: マージされていない通常セル → 翻訳する

TABLE処理のcaseを以下のように修正:

```typescript
case SlidesApp.PageElementType.TABLE: {
  const table = element.asTable();
  for (let r = 0; r < table.getNumRows(); r++) {
    for (let c = 0; c < table.getNumColumns(); c++) {
      const cell = table.getCell(r, c);
      if (cell.getMergeState() === SlidesApp.CellMergeState.MERGED) {
        continue;
      }
      const cellText = cell.getText();
      if (cellText.asString().trim()) {
        ranges.push(cellText);
      }
    }
  }
  break;
}
```

注意:
- `SlidesApp.CellMergeState.MERGED` はGASのグローバルenum。
- `HEAD` と `NORMAL` はどちらも翻訳対象。`MERGED` のみスキップする。

**コミット**: `fix: skip merged table cells to avoid duplicate translation`

---

## Step 4: 実行タイムアウト保護

### `src/index.ts` の変更

GASには6分（360秒）の実行時間制限がある。大規模なプレゼンテーション（50+スライド）で制限に達するとスクリプトが強制終了し、途中のデータが失われる。

5分（300秒）を超えた時点で翻訳を停止し、部分結果をユーザーに返すように `translateAllSlides` を修正してください。

```typescript
function translateAllSlides(targetLanguage: string): TranslationResult {
  clearCache();

  const presentation = SlidesApp.getActivePresentation();
  const slides = presentation.getSlides();
  let elementsTranslated = 0;
  let slidesTranslated = 0;
  const startTime = Date.now();
  const timeoutMs = 5 * 60 * 1000; // 5 minutes

  for (const slide of slides) {
    if (Date.now() - startTime > timeoutMs) {
      return {
        success: true,
        slidesTranslated,
        elementsTranslated,
        stoppedAtSlide: slidesTranslated + 1,
        error:
          "Translation stopped due to time limit. " +
          "Translated " + slidesTranslated + " of " + slides.length + " slides. " +
          "Please run again to continue from where it stopped.",
      };
    }

    const textRanges = collectTextRanges(slide);
    for (const textRange of textRanges) {
      translateTextRange(textRange, targetLanguage);
      elementsTranslated++;
    }
    slidesTranslated++;
  }

  return {
    success: true,
    slidesTranslated,
    elementsTranslated,
  };
}
```

### `html/sidebar.html` の変更

サイドバーの `successHandler` を更新して、部分完了時のメッセージを表示してください:

`successHandler` 内の `if (result.success)` ブロックを以下のように修正:

```javascript
if (result.success) {
  var msg = 'Done! Translated ' + result.elementsTranslated +
    ' elements across ' + result.slidesTranslated + ' slides.';
  if (result.stoppedAtSlide) {
    msg = 'Partial translation: ' + result.elementsTranslated +
      ' elements across ' + result.slidesTranslated + ' slides. ' +
      'Stopped at slide ' + result.stoppedAtSlide + ' due to time limit. ' +
      'Run again to continue.';
    document.getElementById('status').className = '';
  } else {
    document.getElementById('status').className = 'success';
  }
  document.getElementById('status').textContent = msg;
}
```

**コミット**: `feat: add execution timeout protection`

---

## ビルド確認

すべての変更後に以下を実行してください:

```bash
npm run build
npx tsc --noEmit
```

`src/traversal.ts` に以下が含まれることを確認:
- `SlidesApp.PageElementType.GROUP` のcase文と再帰呼び出し
- `getNotesPage().getSpeakerNotesShape()` によるスピーカーノート取得
- `getMergeState()` によるマージセルスキップ

`src/index.ts` の `translateAllSlides` に `Date.now()` によるタイムアウトチェックがあることを確認。
