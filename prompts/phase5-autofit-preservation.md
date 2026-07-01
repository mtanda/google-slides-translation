# Phase 5: オートフィット（縮小して合わせる）の保持

Phase 4までで完成した翻訳アドオンに、翻訳時にオートフィット設定が失われる不具合の対策を実装してください。
作業の区切りごとにconventional commitで英語のコミットメッセージを作成してください。

## 背景と問題

Google Slidesの図形には「テキストを図形に合わせて縮小」(Shrink text to fit the shape) というオートフィット設定がある。この設定が有効な図形では、Slidesは **基準フォントサイズ** とは別に **フォントスケール** を保持し、実際の表示サイズを `基準サイズ × フォントスケール` で計算する。たとえば基準36ptの文字がスケール0.9で表示され、見た目は約32ptになる。

現在の翻訳処理（`formatting.ts`）は `TextRange.clear()` で既存テキストを削除し、`insertText()` で翻訳後テキストを挿入する。このテキスト差し替えによってオートフィットがリセットされ（フォントスケールが1に戻る）、結果として「原文では32ptで表示されていた文字が、翻訳後は基準サイズの36ptで表示される」という現象が起きる。ユーザーからは「オートフィットが外れた」ように見える。

## 方針

- **原因**: `SlidesApp` サービスは図形のオートフィット設定（種別・フォントスケール）を **読み取るAPIを持たない**。`TextStyle.getFontSize()` が返すのは基準サイズであり、フォントスケールは取得できない。
- **重要な制約**: Slides API (Advanced Service) では、`updateShapeProperties` で `autofitType` に設定できるのは **`NONE` のみ**。`TEXT_AUTOFIT`（縮小して合わせる）を **API から再有効化することはできない**（`Autofit types other than NONE are not supported` エラーになる）。したがって「オートフィット種別を復元する」アプローチは成立しない。
- **対策**: オートフィットを戻す代わりに、**元のフォントスケールを実際のフォントサイズに焼き込む**。
  1. 翻訳の **前** に、Slides Advanced Service で各図形の `fontScale` を読み取り、`fontScale ≠ 1`（実際に縮小されている）図形を記録する。
  2. 翻訳（テキスト差し替え）を実行する。この時点でオートフィットはリセットされ、フォントは基準サイズ（例: 36pt）で表示される。
  3. 翻訳の **後** に、記録した図形の各Runのフォントサイズに `fontScale` を掛けて設定し直す（例: 36 → 32.4pt）。オートフィット自体はNONEのままでも、見た目が元の縮小表示と一致する。
- **読み書きの分担**: `fontScale` の読み取りは `SlidesApp` では不可能なため **Slides Advanced Service** を使う。フォントサイズの書き換えは **`SlidesApp`** で行う（API側は縮小オートフィットを扱えないため）。
- **継承プレースホルダー対応**: タイトルなどのプレースホルダーはオートフィットをレイアウト/マスターから継承するため、インスタンスの `autofitType` が未指定のことが多い。そのため `autofitType` ではなく **`fontScale ≠ 1`** を判定基準にする。これで継承ケースも確実に捕捉できる。
- **既存スタイルの踏襲**: 機能ごとに独立したTypeScriptモジュールを追加し、`index.ts` の翻訳RPCから呼び出す。走査・書式保持のロジック（`traversal.ts` / `formatting.ts`）は変更しない。オートフィットは図形の `objectId` を介して横断的に扱える。
- **既知の限界**: 翻訳で文章が長くなった場合、元の `fontScale` では収まりきらずわずかにはみ出す可能性がある（オートフィットが無効なので自動再縮小はしない）。「元の見た目を保つ」ことを優先した仕様。翻訳後の長さに合わせて最適縮小まで求める場合は、テキスト置換自体をSlides API経由で行い、継承オートフィットを維持したまま再計算させる必要がある（より大きな改修）。

---

## Step 1: Slides Advanced Serviceの有効化

### `appsscript.json` の変更

Slides Advanced Serviceを有効化する。OAuthスコープ `https://www.googleapis.com/auth/presentations` は既存のものをそのまま使う（追加スコープは不要）。

`dependencies` を追加:

```json
{
  "timeZone": "Asia/Tokyo",
  "exceptionLogging": "STACKDRIVER",
  "runtimeVersion": "V8",
  "oauthScopes": [
    "https://www.googleapis.com/auth/presentations",
    "https://www.googleapis.com/auth/script.container.ui",
    "https://www.googleapis.com/auth/script.locale"
  ],
  "dependencies": {
    "enabledAdvancedServices": [
      {
        "userSymbol": "Slides",
        "serviceId": "slides",
        "version": "v1"
      }
    ]
  }
}
```

注意:
- `userSymbol` が `Slides` なので、コードからはグローバル変数 `Slides` としてアクセスする。
- Apps Scriptエディタの「サービス」で `Slides API` を追加し、有効化後にOAuthの再承認が必要になる。`appsscript.json` に記載しておけば `clasp push` で反映される。

**コミット**: `chore: enable Slides advanced service`

---

## Step 2: オートフィットのキャプチャと焼き込みモジュール

### `src/autofit.ts`

Slides Advanced Serviceで `fontScale` を読み取り、`SlidesApp` でフォントサイズに焼き込むモジュールを作成する。

要件:
1. `captureAutofitScales(presentationId, pageObjectId?)`: 図形の `objectId` → `fontScale` の `Map` を返す。`fontScale ≠ 1` の図形のみ対象。`pageObjectId` を渡した場合はそのページのみ、省略時はプレゼンテーション全体を走査する。
2. `applyAutofitScales(presentation, scales)`: 記録した各図形の各Runのフォントサイズに `fontScale` を掛けて設定し直す。`SlidesApp` の `presentation.getPageElementById(objectId).asShape()` で図形を取得する。
3. GROUP要素は再帰的に子要素をたどる（`elementGroup.children`）。
4. Advanced Serviceが未定義の場合や例外時は、翻訳自体を失敗させず握りつぶす（ベストエフォート）。

```typescript
declare global {
  namespace GoogleAppsScript {
    namespace Slides {
      namespace Schema {
        interface Autofit {
          autofitType?: string;
          fontScale?: number;
          lineSpacingReduction?: number;
        }
        interface ShapeProperties {
          autofit?: GoogleAppsScript.Slides.Schema.Autofit;
        }
      }
    }
  }
}

export function captureAutofitScales(
  presentationId: string,
  pageObjectId?: string
): Map<string, number> {
  const result = new Map<string, number>();

  if (typeof Slides === "undefined" || !Slides) return result;
  const service = Slides;

  try {
    if (pageObjectId) {
      const page = service.Presentations.Pages.get(presentationId, pageObjectId);
      collectAutofitScales(page.pageElements, result);
    } else {
      const presentation = service.Presentations.get(presentationId);
      for (const slide of presentation.slides || []) {
        collectAutofitScales(slide.pageElements, result);
      }
    }
  } catch (_) {
    // advanced service unavailable or read failed; skip autofit preservation
  }

  return result;
}

export function applyAutofitScales(
  presentation: GoogleAppsScript.Slides.Presentation,
  scales: Map<string, number>
): void {
  scales.forEach((scale, objectId) => {
    if (scale === 1) return;

    try {
      const element = presentation.getPageElementById(objectId);
      if (!element) return;

      const runs = element.asShape().getText().getRuns();
      for (const run of runs) {
        const style = run.getTextStyle();
        const size = style.getFontSize();
        if (size) {
          style.setFontSize(size * scale);
        }
      }
    } catch (_) {
      // skip shapes that are missing or are not shapes (best-effort)
    }
  });
}

function collectAutofitScales(
  elements: GoogleAppsScript.Slides.Schema.PageElement[] | undefined,
  result: Map<string, number>
): void {
  if (!elements) return;

  for (const element of elements) {
    if (element.elementGroup) {
      collectAutofitScales(element.elementGroup.children, result);
      continue;
    }

    if (!element.shape || !element.objectId) continue;

    const fontScale = element.shape.shapeProperties?.autofit?.fontScale;
    if (typeof fontScale === "number" && fontScale !== 1) {
      result.set(element.objectId, fontScale);
    }
  }
}
```

重要な注意点:
- 同梱の `@types/google-apps-script` (v2.0.11) はSlides Advanced Serviceのオートフィット関連フィールドをまだ定義していない。`declare global` による宣言マージで `Autofit` と `ShapeProperties.autofit` を補う。実行時のAPIには存在するため、これで型と実体の両方を満たせる。
- `Slides` は `GoogleAppsScript.Slides | undefined` 型のグローバル変数。ガード後に `const service = Slides` で束縛し、クロージャ内での型の絞り込み消失を避ける。
- 判定は `autofitType` ではなく `fontScale ≠ 1` で行う。継承プレースホルダーは `autofitType` が未指定でも `fontScale` は入っているため。
- `applyAutofitScales` は翻訳（テキスト差し替え）が終わった **後** に呼ぶ。翻訳後のRunに対して基準サイズ × スケールを設定する。
- テーブルのセルやスピーカーノートはこの不具合の対象外（`fontScale` を持つ通常の図形が対象）。走査は `shape` を持つ要素のみを見る。

**コミット**: `feat: preserve shrink-to-fit by baking font scale into sizes`

---

## Step 3: 翻訳RPCへの組み込み

### `src/index.ts` の変更

`translateAllSlides` と `translateCurrentSlide` に、翻訳前のキャプチャと翻訳後の焼き込みを組み込む。`try/finally` で、タイムアウトによる途中リターン時も確実に焼き込む。

インポートを追加:

```typescript
import { captureAutofitScales, applyAutofitScales } from "./autofit";
```

`translateAllSlides` はプレゼンテーション全体をキャプチャ対象にする:

```typescript
  const presentation = SlidesApp.getActivePresentation();
  const presentationId = presentation.getId();
  const slides = presentation.getSlides();
  // ...

  // Capture the shrink-to-fit font scale before editing text, then bake it into
  // the font sizes afterwards, so shrunk text does not revert to full size.
  const autofitScales = captureAutofitScales(presentationId);

  try {
    for (const slide of slides) {
      // ... 既存のタイムアウトチェックと翻訳ループ ...
    }
  } finally {
    applyAutofitScales(presentation, autofitScales);
  }
```

`translateCurrentSlide` は現在のスライドのみをキャプチャ対象にする（`slide.getObjectId()` を渡す）:

```typescript
  const slide = currentPage.asSlide();
  const presentationId = presentation.getId();
  const textRanges = collectTextRanges(slide);
  let elementsTranslated = 0;

  const autofitScales = captureAutofitScales(presentationId, slide.getObjectId());

  try {
    for (const textRange of textRanges) {
      translateTextRange(textRange, targetLanguage);
      elementsTranslated++;
    }
  } finally {
    applyAutofitScales(presentation, autofitScales);
  }
```

重要な注意点:
- `try/finally` を使い、タイムアウトによる途中 `return` の場合でもフォントスケールを焼き込む。翻訳できたスライド分は表示が崩れないようにする。
- キャプチャ（Advanced Serviceの読み取り）は翻訳 **前** に行い、元の `fontScale` を取得する。焼き込み（SlidesAppの書き込み）は翻訳 **後** に行う。すべてSlidesAppの書き込みなので、Advanced Serviceへの書き込みは発生せず、コミット順序の問題も起きない。
- カレントスライドのみの翻訳では、`pageObjectId` を渡して対象を絞る。

**コミット**: `feat: capture and apply autofit font scale around translation`

---

## ビルド確認

すべての変更後に以下を実行してください:

```bash
npm run build
npm run typecheck
```

確認項目:
- `dist/appsscript.json` に `enabledAdvancedServices`（`Slides` / `slides` / `v1`）が含まれること
- `dist/index.js` に `captureAutofitScales` / `applyAutofitScales` が含まれること
- 「テキストを図形に合わせて縮小」を設定した図形（fontScale < 1）を翻訳し、翻訳後もフォントサイズが縮小表示のまま保たれること
