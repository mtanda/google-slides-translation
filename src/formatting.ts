// SPDX-FileCopyrightText: 2026 Yoshi Yamaguchi <yoshi.yamaguchi@grafana.com>
// SPDX-License-Identifier: Apache-2.0

import { translate } from "./translator";
import { CapturedStyle, MemoryRow } from "./types";
import { CollectedRange } from "./traversal";

// Split off leading/trailing whitespace (not newlines) from a string. An
// all-whitespace input puts everything into `leading` so nothing is lost.
function splitPeripheralWhitespace(text: string): {
  leading: string;
  core: string;
  trailing: string;
} {
  if (!text.trim()) {
    return { leading: text, core: "", trailing: "" };
  }
  const leadingMatch = text.match(/^\s+/);
  const trailingMatch = text.match(/\s+$/);
  const leading = leadingMatch ? leadingMatch[0] : "";
  const trailing = trailingMatch ? trailingMatch[0] : "";
  const core = text.slice(leading.length, text.length - trailing.length);
  return { leading, core, trailing };
}

// Translate a (possibly multi-line) run core paragraph by paragraph, so the
// translation service never sees an embedded newline — passing multi-line
// text to LanguageApp.translate can reintroduce or duplicate line breaks in
// its output. Each line's own leading/trailing whitespace is preserved around
// its translated core.
function translateCore(core: string, targetLanguage: string): string {
  return core
    .split("\n")
    .map((line) => {
      const { leading, core: lineCore, trailing } = splitPeripheralWhitespace(line);
      if (!lineCore) return line; // blank or whitespace-only line
      return leading + translate(lineCore, targetLanguage) + trailing;
    })
    .join("\n");
}

// Build one MemoryRow per run for a collected range, translating each run.
// The row order matches the run order so rebuildTextRange can re-apply them.
export function buildRowsForRange(
  collected: CollectedRange,
  targetLanguage: string
): MemoryRow[] {
  const { textRange, location } = collected;
  const runs = textRange.getRuns();
  const context = textRange.asString().replace(/\n+$/, "");
  const rows: MemoryRow[] = [];

  runs.forEach((run, runIndex) => {
    const originalText = run.asString();
    const trailingNewline = originalText.endsWith("\n");
    const withoutNewline = trailingNewline
      ? originalText.slice(0, -1)
      : originalText;

    // Peripheral whitespace (e.g. leading spaces used to manually align text
    // with an overlapping shape) is captured here and restored verbatim on
    // rebuild, never left to the translation service to preserve.
    const { leading: leadingWhitespace, core: sourceText, trailing: trailingWhitespace } =
      splitPeripheralWhitespace(withoutNewline);

    const translatedText = sourceText
      ? translateCore(sourceText, targetLanguage)
      : sourceText;

    rows.push({
      location: { ...location, runIndex },
      context,
      sourceText,
      translatedText,
      trailingNewline,
      leadingWhitespace,
      trailingWhitespace,
    });
  });

  return rows;
}

// Rebuild a TextRange from sheet rows (ordered by runIndex). Current run styles
// are captured before clearing so manual font-size or layout tweaks made on the
// slide survive re-application. Falls back to the first run's style when the run
// count no longer matches the row count (e.g. runs were split manually).
export function rebuildTextRange(
  textRange: GoogleAppsScript.Slides.TextRange,
  rows: MemoryRow[]
): void {
  if (rows.length === 0) return;

  const runs = textRange.getRuns();
  const styles = runs.map((run) => captureStyle(run.getTextStyle()));

  textRange.clear();

  let offset = 0;
  rows.forEach((row, i) => {
    let text = renderRow(row);
    // clear() leaves exactly one empty paragraph behind, which becomes the
    // final paragraph once filled. insertText treats an embedded "\n" as
    // "end this paragraph, start a new one", so inserting the last row's own
    // trailing "\n" would create one further (unfilled) empty paragraph after
    // it — a stray empty bullet at the end of a list. Only the very last row
    // needs this trimmed; earlier rows' "\n" correctly seeds the next row's
    // paragraph, which the next insertText immediately fills.
    const isLastRow = i === rows.length - 1;
    if (isLastRow && text.endsWith("\n")) {
      text = text.slice(0, -1);
    }
    if (text.length === 0) return;
    const inserted = textRange.insertText(offset, text);
    const style = styles[i] ?? styles[0];
    if (style) applyStyle(inserted.getTextStyle(), style);
    offset += text.length;
  });
}

// Render one row's full text: peripheral whitespace restored around the
// translated core, followed by the trailing newline if the original run had
// one. `?? ""` guards rows read from a sheet written before these columns
// existed (undefined at runtime despite the type).
function renderRow(row: MemoryRow): string {
  return (
    (row.leadingWhitespace ?? "") +
    row.translatedText +
    (row.trailingWhitespace ?? "") +
    (row.trailingNewline ? "\n" : "")
  );
}

// Join the rendered text of an element's rows (in run order) the same way
// rebuildTextRange would render it. Used to skip elements that already match.
export function renderRows(rows: MemoryRow[]): string {
  return rows.map(renderRow).join("");
}

export function captureStyle(
  textStyle: GoogleAppsScript.Slides.TextStyle
): CapturedStyle {
  let foregroundColorHex: string | null = null;

  try {
    const fg = textStyle.getForegroundColor();
    if (fg) {
      foregroundColorHex = fg.asRgbColor().asHexString();
    }
  } catch (_) {
    // mixed styles or unsupported color type
  }

  // Background color is intentionally not captured. getBackgroundColor()
  // returns a Color object even when no background is set, which would
  // cause transparent backgrounds to become white after translation.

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
    linkUrl,
  };
}

export function applyStyle(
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
  if (captured.linkUrl !== null) {
    textStyle.setLinkUrl(captured.linkUrl);
  }
}

// Multiply every run's current font size by `scale` (phase 11: apply a
// user-chosen target font size proportionally). Scaling rather than setting an
// absolute size preserves relative size differences between runs in the same
// box (e.g. an emphasized larger word stays proportionally larger). Mirrors
// applyAutofitScales (src/autofit.ts), but driven by an explicit user choice
// recorded in the sheet rather than a captured shrink-to-fit scale.
export function applyFontScale(
  textRange: GoogleAppsScript.Slides.TextRange,
  scale: number
): void {
  for (const run of textRange.getRuns()) {
    const style = run.getTextStyle();
    const size = style.getFontSize();
    if (size) {
      style.setFontSize(size * scale);
    }
  }
}
