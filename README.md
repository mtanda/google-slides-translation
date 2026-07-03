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
- Overflow risk visualization: an area/capacity model estimates whether each translation fits its box, shown as an occupancy percentage and a suggested font size, color-coded yellow/red in the sheet
- Font size changes: a suggested `targetFontSize` is pre-filled for overflowing boxes; edit it (or leave the suggestion) and Apply to actually resize the text, scaled proportionally to preserve relative sizes within the box
- Preserves leading/trailing spaces used to manually align text with an overlapping shape, and avoids duplicated trailing newlines, across the translation round-trip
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

### Overflow risk columns

Each row shows two computed columns next to `translatedText`:

- `occupancy` — estimated percentage of the text box's height the translation
  would need. Blank when the box could not be measured.
- `suggestedFont` — a font size (pt) that would make the text fit, or `要短縮`
  ("needs shortening") when even the readability-floor font size (80% of the
  original, or 10pt, whichever is larger) would not be enough.

Rows are colored by `occupancy`: **yellow** at 85–100% (tight, worth checking),
**red** above 100% (does not fit). These are estimates from a language/font
coefficient table, not exact glyph measurements. `occupancy` and
`suggestedFont` are read-only and recalculated every time you run
**Translate** or **Apply edits**, so editing `translatedText` and re-applying
updates them. The add-on never changes box size or position, and never
re-enables autofit — the only thing it can resize is font size, and only
through the `targetFontSize` column described below.

> Adding these columns changes the sheet's column layout; a translation sheet
> created before this feature is incompatible. Delete its tabs and run
> **Translate** again to rebuild them with the new columns.

### Applying a font size change

Two more columns drive an actual font-size change, applied together with
translation edits:

- `originalFontSize` — read-only. Recorded once when the row is first created
  by **Translate** and never overwritten afterwards, so it stays a stable
  record of the size before any change.
- `targetFontSize` — editable. Pre-filled with the `suggestedFont` value when
  a box overflows and shrinking alone can fix it; left blank when the box
  already fits or even the readability-floor size wouldn't be enough (`要短縮`
  in `suggestedFont` — shorten the text instead).

Edit `targetFontSize` (or leave the pre-filled suggestion) and click **Apply
edits from sheet**. The add-on computes `targetFontSize / (current font size)`
and multiplies every run's own current font size in the box by that ratio, so
relative size differences within the box (e.g. an emphasized larger word) are
preserved rather than flattened to one size. This applies even for rows whose
`translatedText` didn't change — a font-size-only edit is applied on its own.

A blank `targetFontSize` means no change; clearing it after a change has
already been applied does not revert the size — type the original value back
to undo. An invalid value (not a positive number) is skipped and logged
instead of applied.

> This also changes the sheet's column layout; delete existing tabs and run
> **Translate** again to rebuild them with the new columns.

### Whitespace and newline preservation

Some text boxes use leading spaces to visually align text with an overlapping
shape (e.g. an icon). These spaces — and any trailing spaces before the run's
newline — are captured separately and restored verbatim after translation, so
they are not lost even though translation services normally trim edge
whitespace. They are stored in hidden `leadingWhitespace` /
`trailingWhitespace` columns rather than embedded in `sourceText` /
`translatedText`, so they don't get accidentally deleted while editing a
translation in the sheet.

Runs that span multiple lines are translated one paragraph at a time instead
of as a single multi-line string, which avoids a translation service
occasionally reintroducing an extra line break — previously visible as a
stray blank line at the end of a translated box.

> This also changes the sheet's column layout; delete existing tabs and run
> **Translate** again to rebuild them with the new columns.

## Known Limitations

- WordArt text is read-only and cannot be translated in-place
- Run-by-run translation may produce slightly less natural results for text with mid-sentence formatting changes
- Google Apps Script has a 6-minute execution limit; for very large presentations, the add-on stops at 5 minutes and reports partial progress

## License

Apache License 2.0. See [LICENSE](LICENSE) for details.
