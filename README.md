# Google Slides Translator

A Google Slides add-on that translates all text elements in a presentation to a specified language while preserving formatting.

## Features

- Translates text in shapes, text boxes, tables, grouped elements, and speaker notes
- Preserves text formatting (bold, italic, font, color, etc.)
- Preserves "shrink text to fit" autofit so shrunk text does not revert to full size
- Supports translating all slides or the current slide only
- Translation memory in a linked Google Sheet: each run/unit is stored so results are reproducible
- Deterministic re-runs: already-translated units are skipped, only newly added content is translated
- Sheet-based fine-tuning: edit translations in the sheet and apply only the changed rows back
- Body text and speaker notes are stored in separate tabs (`<lang>` and `<lang>-notes`)
- Execution timeout protection for large presentations
- Sidebar UI with language selection and progress display

## Supported Languages

English, Japanese, Chinese (Simplified/Traditional), Korean, Spanish, French, German, Portuguese

## Development

### Prerequisites

- Node.js v24+
- A Google account with Apps Script API enabled
- [clasp](https://github.com/nicedoc/google/clasp) authentication (`npx @google/clasp login`)

### Setup

```bash
npm install
```

### Build

```bash
npm run build
```

### Deploy to Google Apps Script

```bash
npm run push
```

### Other Commands

| Command | Description |
|---|---|
| `npm run build` | Build TypeScript to `dist/` |
| `npm run push` | Build and push to Google Apps Script |
| `npm run deploy` | Build, push, and create a new deployment |
| `npm run typecheck` | Run TypeScript type checking |
| `npm run clean` | Remove `dist/` directory |
| `npm run rebuild` | Clean and rebuild |
| `npm run open` | Open the Apps Script project in browser |
| `npm run logs` | Tail Stackdriver logs |

### Initial Setup

1. Enable Apps Script API at https://script.google.com/home/usersettings
2. Login to clasp: `npx @google/clasp login`
3. Create a standalone Apps Script project: `npx @google/clasp create --type standalone --title "Slides Translator" --rootDir ./dist`
4. Link a GCP project in the Apps Script editor (Project Settings > Google Cloud Platform project)

### Project Structure

```
src/
  index.ts        — Entry point: menu, sidebar, translate/apply RPCs
  translator.ts   — LanguageApp.translate wrapper with caching and retry
  traversal.ts    — Recursive slide element traversal into per-run units
  formatting.ts   — Format-preserving text rebuild from memory rows
  sheet.ts        — Translation memory read/write in the linked spreadsheet
  autofit.ts      — Autofit capture/restore via the Slides advanced service
  languages.ts    — Supported language list
  types.ts        — Shared TypeScript interfaces
html/
  sidebar.html    — Sidebar UI (inline CSS/JS)
```

## Usage

1. Open a Google Slides presentation
2. Click **Slides Translator** > **Open Translator** in the menu bar
3. Select a target language and scope (all slides or current slide)
4. Click **Translate**. A linked spreadsheet (`<presentation> - Translations`) is
   created next to the presentation and filled with the translation memory.

### Fine-tuning translations

Edit translations in the sheet rather than directly on the slides, so your
changes are not lost on the next run:

1. Click **Open translation sheet** in the sidebar (or open it from Drive)
2. Edit the `translatedText` column for the rows you want to change
3. Click **Apply edits from sheet** — only the rows whose text differs from the
   slide are rebuilt; everything else stays identical

Re-running **Translate** never re-translates units already in the sheet, so
existing (and manually edited) translations are stable; only newly added
content is translated and appended.

## Known Limitations

- WordArt text is read-only and cannot be translated in-place
- Run-by-run translation may produce slightly less natural results for text with mid-sentence formatting changes
- Google Apps Script has a 6-minute execution limit; for very large presentations, the add-on stops at 5 minutes and reports partial progress

## License

Apache License 2.0. See [LICENSE](LICENSE) for details.
