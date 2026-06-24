# Phase 2: コア翻訳機能

Phase 1で構築したプロジェクト骨格に、コア翻訳機能を実装してください。
作業の区切りごとにconventional commitで英語のコミットメッセージを作成してください。

## 前提

- Phase 1が完了済み: `npm run build` が成功し、`dist/index.js` に `onOpen`, `showSidebar` が存在する
- GAS組み込みの `LanguageApp.translate(text, sourceLanguage, targetLanguage)` を翻訳に使用する
  - `sourceLanguage` に `''` を渡すと自動検出
  - 追加のOAuthスコープは不要
- `@types/google-apps-script` がインストール済みで型補完が効く

---

## Step 1: 言語リストと共有型定義

### `src/languages.ts`

対応言語のリストを定義してください。英語・日本語を先頭に、主要言語を含めます:

```typescript
export interface LanguageOption {
  code: string;
  name: string;
}

export const LANGUAGES: LanguageOption[] = [
  { code: "en", name: "English" },
  { code: "ja", name: "Japanese (日本語)" },
  { code: "zh", name: "Chinese Simplified (简体中文)" },
  { code: "zh-TW", name: "Chinese Traditional (繁體中文)" },
  { code: "ko", name: "Korean (한국어)" },
  { code: "es", name: "Spanish (Español)" },
  { code: "fr", name: "French (Français)" },
  { code: "de", name: "German (Deutsch)" },
  { code: "pt", name: "Portuguese (Português)" },
];
```

### `src/types.ts`

翻訳結果とスタイルキャプチャの型を定義してください:

```typescript
export interface TranslationResult {
  success: boolean;
  slidesTranslated: number;
  elementsTranslated: number;
  error?: string;
  stoppedAtSlide?: number;
}

export interface CapturedStyle {
  bold: boolean | null;
  italic: boolean | null;
  underline: boolean | null;
  strikethrough: boolean | null;
  fontFamily: string | null;
  fontSize: number | null;
  foregroundColorHex: string | null;
  backgroundColorHex: string | null;
  linkUrl: string | null;
}
```

注意:
- `CapturedStyle` の各プロパティは `null` を許容する。`TextStyle` のgetterは、対象範囲が混合スタイルの場合 `null` を返すことがある。
- 色は16進文字列として保存する。`TextStyle.getForegroundColor()` は `Color` オブジェクトを返すので、`Color.asRgbColor().asHexString()` で変換する。

**コミット**: `feat: add language list and shared type definitions`

---

## Step 2: 翻訳ラッパー

### `src/translator.ts`

`LanguageApp.translate()` をラップし、キャッシュとリトライ機能を提供するモジュールを作成してください。

要件:
1. **翻訳キャッシュ**: `Map<string, string>` を使い、同一の `(text, targetLanguage)` ペアに対する重複呼び出しを防ぐ。キーは `${targetLanguage}:${text}` の形式。
2. **空文字スキップ**: 空文字列、空白のみ、改行のみのテキストは翻訳せずそのまま返す。
3. **指数バックオフ付きリトライ**: `LanguageApp.translate()` がレート制限で例外をスローした場合、最大3回リトライする。待機時間は `1000 * retryCount` ミリ秒（`Utilities.sleep()` を使用）。
4. **翻訳結果の安全チェック**: 翻訳結果が空文字列の場合、元のテキストをそのまま返す（空文字で上書きしない）。

```typescript
const cache = new Map<string, string>();

export function translate(text: string, targetLanguage: string): string {
  const trimmed = text.replace(/\n$/, "");
  if (!trimmed || !trimmed.trim()) {
    return text;
  }

  const cacheKey = `${targetLanguage}:${trimmed}`;
  const cached = cache.get(cacheKey);
  if (cached !== undefined) {
    const suffix = text.endsWith("\n") ? "\n" : "";
    return cached + suffix;
  }

  let result: string;
  let retries = 0;
  const maxRetries = 3;

  while (true) {
    try {
      result = LanguageApp.translate(trimmed, "", targetLanguage);
      break;
    } catch (e) {
      retries++;
      if (retries > maxRetries) throw e;
      Utilities.sleep(1000 * retries);
    }
  }

  if (!result || !result.trim()) {
    result = trimmed;
  }

  cache.set(cacheKey, result);

  const suffix = text.endsWith("\n") ? "\n" : "";
  return result + suffix;
}

export function clearCache(): void {
  cache.clear();
}
```

重要な注意点:
- `LanguageApp` と `Utilities` はGASのグローバルオブジェクト。`import` は不要。`@types/google-apps-script` が型を提供する。
- 末尾の改行 (`\n`) を保持する処理が重要。GASのTextRangeの各Runは末尾に `\n` を含むことがあり、これを翻訳に含めると意図しない結果になる。

**コミット**: `feat: add translation wrapper with caching and retry`

---

## Step 3: スライド要素走査

### `src/traversal.ts`

スライドの全要素を走査し、翻訳対象の `TextRange` を収集するモジュールを作成してください。

要件:
1. `collectTextRanges(slide)` 関数: 1つのスライドからすべての `TextRange` を収集する
2. `PageElement` の `getPageElementType()` で要素タイプを判定し、以下の通り処理する:
   - `SHAPE`: `element.asShape().getText()` で `TextRange` を取得。空でなければ配列に追加。
   - `TABLE`: `element.asTable()` で全行・全列を走査。各セルの `getText()` を取得。空でなければ配列に追加。
   - `GROUP`, `IMAGE`, `VIDEO`, `LINE`, `WORD_ART`, `SHEETS_CHART`: この段階ではスキップ（Phase 3でGROUPを追加）。
3. スピーカーノートはこの段階ではスキップ（Phase 3で追加）。

```typescript
export function collectTextRanges(
  slide: GoogleAppsScript.Slides.Slide
): GoogleAppsScript.Slides.TextRange[] {
  const ranges: GoogleAppsScript.Slides.TextRange[] = [];

  for (const element of slide.getPageElements()) {
    processPageElement(element, ranges);
  }

  return ranges;
}

function processPageElement(
  element: GoogleAppsScript.Slides.PageElement,
  ranges: GoogleAppsScript.Slides.TextRange[]
): void {
  const type = element.getPageElementType();

  switch (type) {
    case SlidesApp.PageElementType.SHAPE: {
      const textRange = element.asShape().getText();
      if (textRange.asString().trim()) {
        ranges.push(textRange);
      }
      break;
    }
    case SlidesApp.PageElementType.TABLE: {
      const table = element.asTable();
      for (let r = 0; r < table.getNumRows(); r++) {
        for (let c = 0; c < table.getNumColumns(); c++) {
          const cell = table.getCell(r, c);
          const cellText = cell.getText();
          if (cellText.asString().trim()) {
            ranges.push(cellText);
          }
        }
      }
      break;
    }
  }
}
```

重要な注意点:
- `SlidesApp.PageElementType` はGASのグローバルenum。`import` は不要。
- `textRange.asString()` でテキストを文字列として取得する。`getText()` ではない（`getText()` は `TextRange` を返す）。
- `asString()` の結果を `.trim()` して空チェックする。空のテキストボックスも `asString()` が `"\n"` を返す場合がある。

**コミット**: `feat: add slide element traversal for shapes and tables`

---

## Step 4: 書式保持テキスト置換

### `src/formatting.ts`

TextRangeの書式を保持しながらテキストを翻訳するモジュールを作成してください。

アルゴリズム:
1. `textRange.getRuns()` で書式が同一な連続テキスト区間（Run）を取得
2. 各Runについて:
   - テキストを `translator.translate()` で翻訳
   - `TextStyle` のプロパティをすべてキャプチャ（`CapturedStyle` オブジェクトに保存）
3. `textRange.clear()` で全テキストをクリア
4. 翻訳済みの各Runを `textRange.insertText(offset, text)` で挿入し、キャプチャしたスタイルを再適用

```typescript
import { translate } from "./translator";
import { CapturedStyle } from "./types";

export function translateTextRange(
  textRange: GoogleAppsScript.Slides.TextRange,
  targetLanguage: string
): void {
  const runs = textRange.getRuns();
  if (runs.length === 0) return;

  const runData: Array<{ text: string; style: CapturedStyle }> = [];

  for (const run of runs) {
    const originalText = run.asString();
    const style = captureStyle(run.getTextStyle());

    const trimmed = originalText.replace(/\n$/, "");
    if (!trimmed || !trimmed.trim()) {
      runData.push({ text: originalText, style });
      continue;
    }

    const translated = translate(trimmed, targetLanguage);
    const suffix = originalText.endsWith("\n") ? "\n" : "";
    runData.push({ text: translated + suffix, style });
  }

  textRange.clear();

  let offset = 0;
  for (const { text, style } of runData) {
    if (text.length === 0) continue;
    const insertedRange = textRange.insertText(offset, text);
    applyStyle(insertedRange.getTextStyle(), style);
    offset += text.length;
  }
}

function captureStyle(
  textStyle: GoogleAppsScript.Slides.TextStyle
): CapturedStyle {
  let foregroundColorHex: string | null = null;
  let backgroundColorHex: string | null = null;

  try {
    const fg = textStyle.getForegroundColor();
    if (fg) {
      foregroundColorHex = fg.asRgbColor().asHexString();
    }
  } catch (_) {
    // mixed styles or unsupported color type
  }

  try {
    const bg = textStyle.getBackgroundColor();
    if (bg) {
      backgroundColorHex = bg.asRgbColor().asHexString();
    }
  } catch (_) {
    // mixed styles or unsupported color type
  }

  let linkUrl: string | null = null;
  try {
    const link = textStyle.getLink();
    if (link) {
      linkUrl = link.getUrl();
    }
  } catch (_) {
    // no link
  }

  return {
    bold: textStyle.isBold(),
    italic: textStyle.isItalic(),
    underline: textStyle.isUnderline(),
    strikethrough: textStyle.isStrikethrough(),
    fontFamily: textStyle.getFontFamily(),
    fontSize: textStyle.getFontSize(),
    foregroundColorHex,
    backgroundColorHex,
    linkUrl,
  };
}

function applyStyle(
  textStyle: GoogleAppsScript.Slides.TextStyle,
  captured: CapturedStyle
): void {
  if (captured.bold !== null) textStyle.setBold(captured.bold);
  if (captured.italic !== null) textStyle.setItalic(captured.italic);
  if (captured.underline !== null) textStyle.setUnderline(captured.underline);
  if (captured.strikethrough !== null)
    textStyle.setStrikethrough(captured.strikethrough);
  if (captured.fontFamily !== null)
    textStyle.setFontFamily(captured.fontFamily);
  if (captured.fontSize !== null) textStyle.setFontSize(captured.fontSize);
  if (captured.foregroundColorHex !== null) {
    textStyle.setForegroundColor(captured.foregroundColorHex);
  }
  if (captured.backgroundColorHex !== null) {
    textStyle.setBackgroundColor(captured.backgroundColorHex);
  }
  if (captured.linkUrl !== null) {
    textStyle.setLinkUrl(captured.linkUrl);
  }
}
```

重要な注意点:
- `textRange.clear()` はテキストとその書式をすべて削除する。だからRunのスタイルを **先に** キャプチャしてから `clear()` する。
- `textRange.insertText(offset, text)` は `offset` 位置にテキストを挿入し、挿入されたテキストの `TextRange` を返す。この返り値に対してスタイルを適用する。
- 色の取得で `asRgbColor()` が `ThemeColor` に対して例外をスローすることがある。`try/catch` で安全に処理する。
- `TextStyle.getLink()` は `Link` オブジェクトまたは `null` を返す。`Link.getUrl()` でURL文字列を取得する。

**コミット**: `feat: add format-preserving text replacement`

---

## Step 5: 翻訳RPCとサイドバーUI更新

### `src/index.ts` の更新

既存の `onOpen`, `onInstall`, `showSidebar` に加えて、以下のトップレベル関数を追加してください:

```typescript
import { LANGUAGES, LanguageOption } from "./languages";
import { TranslationResult } from "./types";
import { collectTextRanges } from "./traversal";
import { translateTextRange } from "./formatting";
import { clearCache } from "./translator";

function onOpen(): void {
  SlidesApp.getUi()
    .createMenu("Slides Translator")
    .addItem("Open Translator", "showSidebar")
    .addToUi();
}

function onInstall(): void {
  onOpen();
}

function showSidebar(): void {
  const html =
    HtmlService.createHtmlOutputFromFile("sidebar").setTitle(
      "Slides Translator"
    );
  SlidesApp.getUi().showSidebar(html);
}

function getSupportedLanguages(): LanguageOption[] {
  return LANGUAGES;
}

function translateAllSlides(targetLanguage: string): TranslationResult {
  clearCache();

  const presentation = SlidesApp.getActivePresentation();
  const slides = presentation.getSlides();
  let elementsTranslated = 0;

  for (const slide of slides) {
    const textRanges = collectTextRanges(slide);
    for (const textRange of textRanges) {
      translateTextRange(textRange, targetLanguage);
      elementsTranslated++;
    }
  }

  return {
    success: true,
    slidesTranslated: slides.length,
    elementsTranslated,
  };
}

function translateCurrentSlide(targetLanguage: string): TranslationResult {
  clearCache();

  const presentation = SlidesApp.getActivePresentation();
  const selection = presentation.getSelection();
  const currentPage = selection.getCurrentPage();

  if (!currentPage) {
    return {
      success: false,
      slidesTranslated: 0,
      elementsTranslated: 0,
      error: "No slide is currently selected.",
    };
  }

  const slide = currentPage.asSlide();
  const textRanges = collectTextRanges(slide);
  let elementsTranslated = 0;

  for (const textRange of textRanges) {
    translateTextRange(textRange, targetLanguage);
    elementsTranslated++;
  }

  return {
    success: true,
    slidesTranslated: 1,
    elementsTranslated,
  };
}
```

重要な注意点:
- `getSupportedLanguages`, `translateAllSlides`, `translateCurrentSlide` はサイドバーから `google.script.run` で呼び出されるため、トップレベル関数として宣言する。
- `translateCurrentSlide` では `getSelection().getCurrentPage()` で現在のスライドを取得する。ユーザーがスライド一覧でスライドを選択していない場合は `null` が返るため、エラーハンドリングが必要。
- 各翻訳実行の冒頭で `clearCache()` を呼び、前回の翻訳キャッシュをクリアする。

### `html/sidebar.html` の更新

サイドバーを完全な翻訳UIに更新してください:

```html
<!DOCTYPE html>
<html>
<head>
  <base target="_top">
  <style>
    body {
      font-family: 'Google Sans', Roboto, Arial, sans-serif;
      padding: 16px;
      margin: 0;
      color: #202124;
    }
    h3 {
      margin-top: 0;
      font-size: 16px;
    }
    label {
      display: block;
      font-size: 13px;
      font-weight: 500;
      margin-bottom: 4px;
      color: #5f6368;
    }
    select {
      width: 100%;
      padding: 8px;
      font-size: 14px;
      border: 1px solid #dadce0;
      border-radius: 4px;
      margin-bottom: 16px;
      background: white;
    }
    .scope-group {
      margin-bottom: 16px;
    }
    .scope-group label {
      display: inline;
      font-weight: normal;
      color: #202124;
      margin-left: 4px;
      cursor: pointer;
    }
    .scope-group div {
      margin-bottom: 8px;
    }
    button {
      width: 100%;
      padding: 10px 16px;
      font-size: 14px;
      font-weight: 500;
      color: white;
      background-color: #1a73e8;
      border: none;
      border-radius: 4px;
      cursor: pointer;
    }
    button:hover {
      background-color: #1557b0;
    }
    button:disabled {
      background-color: #dadce0;
      color: #80868b;
      cursor: not-allowed;
    }
    #status {
      margin-top: 16px;
      font-size: 13px;
      color: #5f6368;
    }
    #status.error {
      color: #d93025;
    }
    #status.success {
      color: #188038;
    }
    .spinner {
      display: none;
      margin-top: 16px;
      text-align: center;
    }
    .spinner::after {
      content: '';
      display: inline-block;
      width: 24px;
      height: 24px;
      border: 3px solid #dadce0;
      border-top-color: #1a73e8;
      border-radius: 50%;
      animation: spin 0.8s linear infinite;
    }
    @keyframes spin {
      to { transform: rotate(360deg); }
    }
  </style>
</head>
<body>
  <h3>Slides Translator</h3>

  <label for="targetLang">Target Language</label>
  <select id="targetLang">
    <option value="" disabled selected>Loading...</option>
  </select>

  <div class="scope-group">
    <label style="display:block; color:#5f6368; font-weight:500; margin-left:0; margin-bottom:8px;">Scope</label>
    <div>
      <input type="radio" name="scope" id="scopeAll" value="all" checked>
      <label for="scopeAll">All slides</label>
    </div>
    <div>
      <input type="radio" name="scope" id="scopeCurrent" value="current">
      <label for="scopeCurrent">Current slide only</label>
    </div>
  </div>

  <button id="translateBtn" onclick="startTranslation()" disabled>Translate</button>

  <div class="spinner" id="spinner"></div>
  <div id="status"></div>

  <script>
    document.addEventListener('DOMContentLoaded', function() {
      google.script.run
        .withSuccessHandler(function(languages) {
          var select = document.getElementById('targetLang');
          select.innerHTML = '';
          languages.forEach(function(lang) {
            var option = document.createElement('option');
            option.value = lang.code;
            option.textContent = lang.name;
            select.appendChild(option);
          });
          document.getElementById('translateBtn').disabled = false;
        })
        .withFailureHandler(function(error) {
          document.getElementById('status').textContent = 'Failed to load languages: ' + error.message;
          document.getElementById('status').className = 'error';
        })
        .getSupportedLanguages();
    });

    function startTranslation() {
      var lang = document.getElementById('targetLang').value;
      if (!lang) return;

      var scope = document.querySelector('input[name="scope"]:checked').value;

      document.getElementById('translateBtn').disabled = true;
      document.getElementById('spinner').style.display = 'block';
      document.getElementById('status').textContent = '';
      document.getElementById('status').className = '';

      var successHandler = function(result) {
        document.getElementById('translateBtn').disabled = false;
        document.getElementById('spinner').style.display = 'none';
        if (result.success) {
          document.getElementById('status').textContent =
            'Done! Translated ' + result.elementsTranslated +
            ' elements across ' + result.slidesTranslated + ' slides.';
          document.getElementById('status').className = 'success';
        } else {
          document.getElementById('status').textContent = 'Error: ' + result.error;
          document.getElementById('status').className = 'error';
        }
      };

      var failureHandler = function(error) {
        document.getElementById('translateBtn').disabled = false;
        document.getElementById('spinner').style.display = 'none';
        document.getElementById('status').textContent = 'Error: ' + error.message;
        document.getElementById('status').className = 'error';
      };

      if (scope === 'all') {
        google.script.run
          .withSuccessHandler(successHandler)
          .withFailureHandler(failureHandler)
          .translateAllSlides(lang);
      } else {
        google.script.run
          .withSuccessHandler(successHandler)
          .withFailureHandler(failureHandler)
          .translateCurrentSlide(lang);
      }
    }
  </script>
</body>
</html>
```

重要な注意点:
- `google.script.run` はGASのサーバーサイド関数を非同期で呼び出すクライアントAPIである。`import` は不要（GAS HTML Serviceが自動で注入する）。
- `withSuccessHandler` と `withFailureHandler` をチェーンし、最後にサーバー関数名をメソッド呼び出しする。
- サイドバーのJavaScriptは **ES5互換** で書く必要がある（`var` を使用、アロー関数は使わない）。GASのHTML Serviceはモダンブラウザで動作するが、安全側に倒して互換性を保つ。

**コミット**: `feat: wire up translation RPC and update sidebar UI`

---

## ビルド確認

すべての変更後に以下を実行してください:

```bash
npm run build
npx tsc --noEmit
```

`dist/index.js` に以下の関数がすべて含まれていることを確認してください:
- `onOpen`
- `onInstall`
- `showSidebar`
- `getSupportedLanguages`
- `translateAllSlides`
- `translateCurrentSlide`
