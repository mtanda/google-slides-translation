// SPDX-FileCopyrightText: 2026 Yoshi Yamaguchi <yoshi.yamaguchi@grafana.com>
// SPDX-License-Identifier: Apache-2.0

// Area / capacity model for overflow detection (phase 7).
//
// Google Apps Script has no rendering engine, so exact glyph widths are not
// available. We approximate each character's advance width in "em" units (a
// fraction of the font size) with a small coefficient table, sum them per
// paragraph, wrap into lines against the available width, and compare the
// required height to the available height. This is deliberately an estimate;
// Canvas measureText calibration is left as a future step.
//
// All parameters (coefficients, insets, spacing, guards) are collected here so
// they are easy to tune in one place.

import { BoxGeometry, OverflowMetrics } from "./types";

// Per-character advance in em. Full-width / CJK glyphs are about one em wide;
// Latin/ASCII glyphs average about half an em. Unknown characters use a middle
// value. Fine per-font calibration is a future step.
const ADVANCE_CJK = 1.0;
const ADVANCE_LATIN = 0.5;
const ADVANCE_DEFAULT = 0.6;

// Default text insets in points. The Slides API does not expose per-shape
// insets, so we approximate with the editor defaults (~0.1in left/right,
// ~0.05in top/bottom) applied to both sides.
const INSET_X = 7.2; // each of left and right
const INSET_Y = 3.6; // each of top and bottom

// Default line spacing factor when a paragraph does not report one. Slides uses
// ~1.15 line spacing by default.
const DEFAULT_LINE_SPACING_FACTOR = 1.15;

// Readability floor for the font suggestion: never suggest below 80% of the
// current size, nor below an absolute 10pt.
const MIN_FONT_RATIO = 0.8;
const MIN_FONT_ABSOLUTE = 10;

// Wide / full-width Unicode ranges (approximation): Hiragana/Katakana, CJK
// punctuation and ideographs, Hangul, and full-width forms.
function isWideCodePoint(code: number): boolean {
  return (
    (code >= 0x3000 && code <= 0x30ff) ||
    (code >= 0x4e00 && code <= 0x9fff) ||
    (code >= 0xac00 && code <= 0xd7af) ||
    (code >= 0xff00 && code <= 0xffef)
  );
}

function advanceForCodePoint(code: number): number {
  if (isWideCodePoint(code)) return ADVANCE_CJK;
  // Basic Latin and Latin-1 letters/digits/punctuation.
  if (code <= 0x024f) return ADVANCE_LATIN;
  return ADVANCE_DEFAULT;
}

// Estimated display width of a string in em (font-size multiples).
export function displayWidthEm(text: string): number {
  let width = 0;
  for (const ch of text) {
    width += advanceForCodePoint(ch.codePointAt(0) as number);
  }
  return width;
}

// Build a BoxGeometry from a box's outer width/height (points) by subtracting
// the default insets. Returns null when the usable area is non-positive.
export function boxGeometryFromSize(
  width: number,
  height: number
): BoxGeometry | null {
  const availableWidth = width - 2 * INSET_X;
  const availableHeight = height - 2 * INSET_Y;
  if (availableWidth <= 0 || availableHeight <= 0) return null;
  return { availableWidth, availableHeight };
}

export const NO_METRICS: OverflowMetrics = {
  occupancyRatio: null,
  requiredLines: null,
  suggestedFontSize: null,
  cannotFit: false,
};

// Core area model. `text` uses "\n" as the paragraph separator. All inputs are
// in points except lineSpacingFactor (a multiplier). Returns NO_METRICS when
// the inputs are not usable.
export function computeOverflow(
  text: string,
  effectiveFontSize: number,
  geometry: BoxGeometry,
  lineSpacingFactor: number
): OverflowMetrics {
  if (
    effectiveFontSize <= 0 ||
    geometry.availableWidth <= 0 ||
    geometry.availableHeight <= 0
  ) {
    return NO_METRICS;
  }

  // Available width expressed in em. Clamp to at least one em so a very narrow
  // box still fits one character per line (charsPerLine >= 1).
  const availableWidthEm = Math.max(
    1,
    geometry.availableWidth / effectiveFontSize
  );

  // Split on newlines; empty paragraphs still consume one line of height.
  const paragraphs = text.split("\n");
  let requiredLines = 0;
  for (const paragraph of paragraphs) {
    const widthEm = displayWidthEm(paragraph);
    requiredLines += Math.max(1, Math.ceil(widthEm / availableWidthEm));
  }

  const requiredHeight =
    requiredLines * effectiveFontSize * lineSpacingFactor;
  const occupancyRatio = requiredHeight / geometry.availableHeight;

  let suggestedFontSize: number | null = null;
  let cannotFit = false;

  if (occupancyRatio > 1) {
    // Shrinking the font reduces both line width and line count, so its effect
    // on total height is roughly quadratic: scaling by k changes required
    // height by ~k^2. To reach occupancy 1 we need k ≈ sqrt(1 / occupancy).
    // Width is handled by wrapping, so height is the dominant constraint here.
    const fitScale = Math.sqrt(1 / occupancyRatio);
    const candidate = effectiveFontSize * fitScale;
    const floor = Math.max(effectiveFontSize * MIN_FONT_RATIO, MIN_FONT_ABSOLUTE);
    if (candidate < floor) {
      // Font shrink alone cannot fit it while staying readable.
      cannotFit = true;
    } else {
      suggestedFontSize = candidate;
    }
  }

  return { occupancyRatio, requiredLines, suggestedFontSize, cannotFit };
}

// Representative effective font size for a TextRange: the largest run font size
// (overflow is driven by the biggest text), multiplied by the baked autofit
// scale so it matches what is actually rendered (phase 5). Returns null when no
// run reports a size.
export function effectiveFontSize(
  textRange: GoogleAppsScript.Slides.TextRange,
  autofitScale: number
): number | null {
  let maxSize = 0;
  for (const run of textRange.getRuns()) {
    let size: number | null = null;
    try {
      size = run.getTextStyle().getFontSize();
    } catch (_) {
      size = null; // mixed styles or unsupported
    }
    if (size && size > maxSize) maxSize = size;
  }
  if (maxSize <= 0) return null;
  return maxSize * (autofitScale > 0 ? autofitScale : 1);
}

// Evaluate overflow for one text box. This is the interface phase 8 will use to
// write occupancy / suggested-font columns; here it only computes and returns
// the metrics (no slide or sheet mutation). Reads the current (already
// scale-baked) text, so pass the autofit scale only when it has not yet been
// baked into the font sizes. Returns NO_METRICS when the box is not measurable.
export function evaluateOverflow(
  textRange: GoogleAppsScript.Slides.TextRange,
  geometry: BoxGeometry | null,
  autofitScale: number
): OverflowMetrics {
  if (!geometry) return NO_METRICS;
  const size = effectiveFontSize(textRange, autofitScale);
  if (size === null) return NO_METRICS;
  const text = textRange.asString().replace(/\n+$/, "");
  return computeOverflow(text, size, geometry, lineSpacingFactor(textRange));
}

// Line spacing factor for a TextRange, read from its first paragraph. Slides
// reports line spacing as a percentage (100 = single). Falls back to the
// default when unavailable.
export function lineSpacingFactor(
  textRange: GoogleAppsScript.Slides.TextRange
): number {
  try {
    const paragraphs = textRange.getParagraphs();
    if (paragraphs.length > 0) {
      const spacing = paragraphs[0]
        .getRange()
        .getParagraphStyle()
        .getLineSpacing();
      if (spacing && spacing > 0) return spacing / 100;
    }
  } catch (_) {
    // fall through to default
  }
  return DEFAULT_LINE_SPACING_FACTOR;
}
