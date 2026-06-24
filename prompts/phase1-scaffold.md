# Phase 1: プロジェクト骨格

このドキュメントに従い、Google Slides翻訳アドオンのプロジェクト骨格を構築してください。
作業の区切りごとにconventional commitで英語のコミットメッセージを作成してください。

## 前提

- 作業ディレクトリ: `/home/ymotongpoo/repos/google-slides-translation`（空のgitリポジトリ）
- Node.js v24、npm 11 がインストール済み
- Google Apps Script V8ランタイム向け
- ビルドにはRollup + TypeScriptを使用
- デプロイには `@google/clasp` を使用

---

## Step 1: package.json の作成と依存関係インストール

`package.json` を以下の内容で作成してください:

```json
{
  "name": "google-slides-translation",
  "version": "0.1.0",
  "private": true,
  "type": "module",
  "scripts": {
    "build": "rollup -c",
    "clean": "rm -rf dist",
    "rebuild": "npm run clean && npm run build",
    "push": "npm run build && npx @google/clasp push",
    "deploy": "npm run push && npx @google/clasp deploy",
    "open": "npx @google/clasp open",
    "logs": "npx @google/clasp logs",
    "typecheck": "tsc --noEmit"
  },
  "devDependencies": {
    "@google/clasp": "^3.3.0",
    "@rollup/plugin-node-resolve": "^16.0.0",
    "@rollup/plugin-typescript": "^12.0.0",
    "@types/google-apps-script": "^2.0.11",
    "rollup": "^4.0.0",
    "rollup-plugin-copy": "^3.5.0",
    "typescript": "^5.7.0"
  }
}
```

作成後、`npm install` を実行してください。

**コミット**: `chore: initialize npm project with dependencies`（package.json と package-lock.json をステージ）

---

## Step 2: TypeScript と Rollup の設定

### `tsconfig.json`

```json
{
  "compilerOptions": {
    "target": "ES2021",
    "module": "ES2020",
    "lib": ["ES2021"],
    "strict": true,
    "moduleResolution": "Node",
    "isolatedModules": true,
    "allowSyntheticDefaultImports": true,
    "skipLibCheck": true,
    "forceConsistentCasingInFileNames": true,
    "noUnusedLocals": true,
    "noUnusedParameters": true,
    "noImplicitReturns": true,
    "noFallthroughCasesInSwitch": true,
    "outDir": "./dist",
    "rootDir": "./src"
  },
  "include": ["src/**/*.ts"],
  "exclude": ["node_modules", "dist"]
}
```

注意:
- `target: "ES2021"` — GAS V8ランタイムが対応するモダンJS
- `module: "ES2020"` — RollupがES Modules形式を必要とする
- `isolatedModules: true` — Rollupの TypeScript プラグインに必須

### `rollup.config.mjs`

```javascript
import typescript from "@rollup/plugin-typescript";
import resolve from "@rollup/plugin-node-resolve";
import copy from "rollup-plugin-copy";

function gasEntryPoint() {
  return {
    name: "gas-entry-point",
    resolveId(id, importer) {
      if (!importer) {
        return { id, moduleSideEffects: "no-treeshake" };
      }
      return null;
    },
  };
}

export default {
  input: "./src/index.ts",
  output: {
    file: "dist/index.js",
    format: "esm",
  },
  plugins: [
    gasEntryPoint(),
    resolve(),
    typescript(),
    copy({
      targets: [
        { src: "html/sidebar.html", dest: "dist" },
        { src: "appsscript.json", dest: "dist" },
      ],
    }),
  ],
};
```

重要な注意点:
- `gasEntryPoint()` プラグインは必須。GASはトップレベル関数を名前で呼び出すが、Rollupのtree-shakingはそれらを「未使用」と判定して除去してしまう。このプラグインがエントリポイントのすべての関数を保持する。
- `format: "esm"` — GAS V8はトップレベルコードをそのまま実行する。出力に含まれる `export` 文はGASでは無視される（エラーにはならない）。
- `output.file` で単一ファイルに出力する（`output.dir` ではない）。

**コミット**: `build: add TypeScript and Rollup configuration`

---

## Step 3: GASマニフェストと設定ファイル

### `appsscript.json`（プロジェクトルートに配置）

```json
{
  "timeZone": "Asia/Tokyo",
  "exceptionLogging": "STACKDRIVER",
  "runtimeVersion": "V8",
  "oauthScopes": [
    "https://www.googleapis.com/auth/presentations",
    "https://www.googleapis.com/auth/script.locale"
  ]
}
```

### `.claspignore`

```
node_modules/**
src/**
html/**
docs/**
rollup.config.mjs
tsconfig.json
package.json
package-lock.json
.git/**
.gitignore
README.md
```

### `.gitignore`

```
node_modules/
dist/
.clasp.json
```

注意:
- `.clasp.json` はGASプロジェクトの `scriptId` を含むため、gitignoreする。ユーザーが後で `npx @google/clasp create` で生成する。
- `dist/` はビルド出力でありgit管理しない。

**コミット**: `chore: add GAS manifest and clasp configuration files`

---

## Step 4: エントリポイントと最小サイドバー

### ディレクトリ作成

`src/` と `html/` ディレクトリを作成してください。

### `src/index.ts`

```typescript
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
  const html = HtmlService.createHtmlOutputFromFile("sidebar")
    .setTitle("Slides Translator");
  SlidesApp.getUi().showSidebar(html);
}
```

注意:
- `onOpen`, `onInstall`, `showSidebar` はすべてトップレベル関数として宣言する。`export` は付けても付けなくても良い（GASは無視する）が、Rollupの `gasEntryPoint()` プラグインによりtree-shakingされない。
- `SlidesApp`, `HtmlService` はGASのグローバルオブジェクト。`@types/google-apps-script` により型が提供される。
- `createMenu` のラベル `"Slides Translator"` がGoogle Slidesのメニューバーに表示される。

### `html/sidebar.html`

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
    }
    h3 {
      margin-top: 0;
      color: #202124;
    }
  </style>
</head>
<body>
  <h3>Slides Translator</h3>
  <p>Translation features will be added in Phase 2.</p>
</body>
</html>
```

注意:
- `<base target="_top">` は GAS HTML Service で必須。これがないとリンクがサンドボックスiframe内で開かれる。
- CSS/JSはすべてインラインで記述する。GAS HTML ServiceではCDNからの外部リソース読み込みができない。

**コミット**: `feat: add onOpen menu stub and minimal sidebar`

---

## ビルド確認

すべてのファイルを作成し終えたら、以下を実行して動作確認してください:

```bash
npm run build
```

成功すると `dist/` ディレクトリに以下の3ファイルが生成されます:
- `dist/index.js` — バンドルされたJSコード
- `dist/sidebar.html` — コピーされたHTMLファイル
- `dist/appsscript.json` — コピーされたマニフェスト

`dist/index.js` の中に `function onOpen()`, `function onInstall()`, `function showSidebar()` が含まれていることを確認してください（tree-shakingで除去されていないこと）。

型チェックも実行してください:

```bash
npx tsc --noEmit
```

エラーが出ないことを確認してください。
