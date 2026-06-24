// SPDX-FileCopyrightText: 2026 Yoshi Yamaguchi <yoshi.yamaguchi@grafana.com>
// SPDX-License-Identifier: Apache-2.0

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
