// SPDX-FileCopyrightText: 2026 Yoshi Yamaguchi <yoshi.yamaguchi@grafana.com>
// SPDX-License-Identifier: Apache-2.0

import { translate } from "./translator";
import { CapturedStyle, MemoryRow } from "./types";
import { CollectedRange } from "./traversal";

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
    const sourceText = trailingNewline
      ? originalText.slice(0, -1)
      : originalText;

    // translate() returns whitespace-only input unchanged.
    const translatedText = sourceText.trim()
      ? translate(sourceText, targetLanguage)
      : sourceText;

    rows.push({
      location: { ...location, runIndex },
      context,
      sourceText,
      translatedText,
      trailingNewline,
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
    const text = row.translatedText + (row.trailingNewline ? "\n" : "");
    if (text.length === 0) return;
    const inserted = textRange.insertText(offset, text);
    const style = styles[i] ?? styles[0];
    if (style) applyStyle(inserted.getTextStyle(), style);
    offset += text.length;
  });
}

// Join the translatedText of an element's rows (in run order) the same way
// rebuildTextRange would render it. Used to skip elements that already match.
export function renderRows(rows: MemoryRow[]): string {
  return rows
    .map((row) => row.translatedText + (row.trailingNewline ? "\n" : ""))
    .join("");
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
