# Phase 4: UI仕上げ

Phase 3で完全な要素対応を実装したので、サイドバーUIを仕上げてください。
作業の区切りごとにconventional commitで英語のコミットメッセージを作成してください。

## 前提

- Phase 3が完了済み: GROUP再帰、スピーカーノート、マージセル、タイムアウト保護が動作する
- `html/sidebar.html` にはPhase 2で作成した基本UIが存在する

---

## Step 1: サイドバーのスタイリング改善

### `html/sidebar.html` のCSS更新

Google Material Design風のより洗練されたスタイリングに更新してください。以下の改善を適用:

1. **セクション区切り**: 言語選択とスコープ選択の間に視覚的な区切りを追加
2. **フォーカス状態**: select要素とradioボタンにフォーカス時のスタイルを追加
3. **翻訳中の状態表示**: スピナーの下に「Translating... This may take a while for large presentations.」のテキストを表示
4. **レスポンシブ**: サイドバーの幅（300px固定）に最適化

CSSに以下を追加/修正:

```css
* {
  box-sizing: border-box;
}

body {
  font-family: 'Google Sans', Roboto, Arial, sans-serif;
  padding: 20px 16px;
  margin: 0;
  color: #202124;
  font-size: 14px;
  line-height: 1.5;
}

h3 {
  margin: 0 0 20px 0;
  font-size: 18px;
  font-weight: 500;
  color: #202124;
}

.section {
  margin-bottom: 20px;
}

label.section-label {
  display: block;
  font-size: 12px;
  font-weight: 500;
  text-transform: uppercase;
  letter-spacing: 0.5px;
  margin-bottom: 8px;
  color: #5f6368;
}

select {
  width: 100%;
  padding: 10px 12px;
  font-size: 14px;
  border: 1px solid #dadce0;
  border-radius: 4px;
  background: white;
  color: #202124;
  outline: none;
  transition: border-color 0.2s;
  appearance: none;
  -webkit-appearance: none;
  background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='12' height='12' viewBox='0 0 12 12'%3E%3Cpath fill='%235f6368' d='M2 4l4 4 4-4'/%3E%3C/svg%3E");
  background-repeat: no-repeat;
  background-position: right 12px center;
}

select:focus {
  border-color: #1a73e8;
  box-shadow: 0 0 0 2px rgba(26, 115, 232, 0.2);
}

.radio-option {
  display: flex;
  align-items: center;
  padding: 6px 0;
}

.radio-option input[type="radio"] {
  margin: 0 8px 0 0;
  accent-color: #1a73e8;
}

.radio-option label {
  display: inline;
  font-size: 14px;
  font-weight: normal;
  color: #202124;
  cursor: pointer;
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
  transition: background-color 0.2s, box-shadow 0.2s;
  letter-spacing: 0.25px;
}

button:hover:not(:disabled) {
  background-color: #1557b0;
  box-shadow: 0 1px 3px rgba(0,0,0,0.12);
}

button:active:not(:disabled) {
  background-color: #174ea6;
}

button:disabled {
  background-color: #dadce0;
  color: #80868b;
  cursor: not-allowed;
  box-shadow: none;
}

.progress-area {
  margin-top: 20px;
  text-align: center;
}

.spinner {
  display: none;
  margin: 0 auto 8px;
  width: 28px;
  height: 28px;
  border: 3px solid #e8eaed;
  border-top-color: #1a73e8;
  border-radius: 50%;
  animation: spin 0.8s linear infinite;
}

@keyframes spin {
  to { transform: rotate(360deg); }
}

.progress-text {
  display: none;
  font-size: 13px;
  color: #5f6368;
}

#status {
  margin-top: 12px;
  font-size: 13px;
  padding: 8px 12px;
  border-radius: 4px;
  display: none;
}

#status.error {
  display: block;
  color: #c5221f;
  background-color: #fce8e6;
}

#status.success {
  display: block;
  color: #137333;
  background-color: #e6f4ea;
}

#status.warning {
  display: block;
  color: #b05a00;
  background-color: #fef7e0;
}
```

HTMLのbody部分も以下に更新:

```html
<body>
  <h3>Slides Translator</h3>

  <div class="section">
    <label class="section-label" for="targetLang">Target Language</label>
    <select id="targetLang">
      <option value="" disabled selected>Loading...</option>
    </select>
  </div>

  <div class="section">
    <label class="section-label">Scope</label>
    <div class="radio-option">
      <input type="radio" name="scope" id="scopeAll" value="all" checked>
      <label for="scopeAll">All slides</label>
    </div>
    <div class="radio-option">
      <input type="radio" name="scope" id="scopeCurrent" value="current">
      <label for="scopeCurrent">Current slide only</label>
    </div>
  </div>

  <button id="translateBtn" onclick="startTranslation()" disabled>Translate</button>

  <div class="progress-area">
    <div class="spinner" id="spinner"></div>
    <div class="progress-text" id="progressText">Translating... This may take a while for large presentations.</div>
  </div>

  <div id="status"></div>
</body>
```

**コミット**: `style: improve sidebar UI with Material-style CSS`

---

## Step 2: エラー表示と結果サマリの改善

### `html/sidebar.html` のJavaScript更新

`<script>` ブロック全体を以下に置き換えてください:

```javascript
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
      showStatus('Failed to load languages: ' + error.message, 'error');
    })
    .getSupportedLanguages();
});

function startTranslation() {
  var lang = document.getElementById('targetLang').value;
  if (!lang) return;

  var scope = document.querySelector('input[name="scope"]:checked').value;

  setTranslating(true);
  hideStatus();

  var handler = scope === 'all' ? 'translateAllSlides' : 'translateCurrentSlide';

  google.script.run
    .withSuccessHandler(function(result) {
      setTranslating(false);
      if (result.stoppedAtSlide) {
        showStatus(
          'Partial translation: ' + result.elementsTranslated +
          ' elements across ' + result.slidesTranslated + ' slides. ' +
          'Stopped at slide ' + result.stoppedAtSlide + ' due to time limit. ' +
          'Run again to continue.',
          'warning'
        );
      } else if (result.success) {
        showStatus(
          'Translated ' + result.elementsTranslated +
          ' elements across ' + result.slidesTranslated + ' slides.',
          'success'
        );
      } else {
        showStatus(result.error || 'Unknown error occurred.', 'error');
      }
    })
    .withFailureHandler(function(error) {
      setTranslating(false);
      showStatus(error.message || 'An unexpected error occurred.', 'error');
    })
    [handler](lang);
}

function setTranslating(active) {
  document.getElementById('translateBtn').disabled = active;
  document.getElementById('spinner').style.display = active ? 'block' : 'none';
  document.getElementById('progressText').style.display = active ? 'block' : 'none';
}

function showStatus(message, type) {
  var el = document.getElementById('status');
  el.textContent = message;
  el.className = type;
}

function hideStatus() {
  var el = document.getElementById('status');
  el.textContent = '';
  el.className = '';
  el.style.display = 'none';
}
```

注意:
- `google.script.run[handler](lang)` の形式でメソッド名を動的に指定する。これにより `translateAllSlides` と `translateCurrentSlide` の分岐を簡潔に書ける。
- `showStatus` の `type` 引数がCSSクラスに対応: `'error'`, `'success'`, `'warning'`
- `hideStatus` で `display: none` を設定し、`showStatus` のCSSクラスで `display: block` に戻す。
- `setTranslating(true)` でボタン無効化 + スピナー + プログレステキスト表示、`setTranslating(false)` で復帰。

ただし、`showStatus` で `display` の制御を行うため、CSSの `#status` ルールで `display: none;` のデフォルトが設定されていることを確認してください（Step 1のCSSに含まれています）。`showStatus` 呼び出し時に `el.style.display = 'none'` をリセットする必要があるため、`showStatus` を修正:

```javascript
function showStatus(message, type) {
  var el = document.getElementById('status');
  el.textContent = message;
  el.className = type;
  el.style.display = '';
}
```

`el.style.display = ''` とすることで、インラインスタイルを除去し、CSSクラスの `display: block` が適用される。

**コミット**: `feat: improve error display and result summary in sidebar`

---

## ビルド確認

すべての変更後に以下を実行してください:

```bash
npm run build
npx tsc --noEmit
```

`dist/sidebar.html` を確認:
- Material Design風のCSSが含まれること
- `showStatus`, `hideStatus`, `setTranslating` 関数が含まれること
- `stoppedAtSlide` の条件分岐による部分完了メッセージの表示ロジックが含まれること
- スピナーとプログレステキストの表示/非表示制御が含まれること
