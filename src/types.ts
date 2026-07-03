// SPDX-FileCopyrightText: 2026 Yoshi Yamaguchi <yoshi.yamaguchi@grafana.com>
// SPDX-License-Identifier: Apache-2.0

export interface TranslationResult {
  success: boolean;
  slidesTranslated: number;
  elementsTranslated: number;
  error?: string;
  stoppedAtSlide?: number;
}

// A text unit is one run within one TextRange (shape, table cell, or notes).
export type UnitKind = "shape" | "table" | "notes";

export interface UnitLocation {
  slideIndex: number; // 1-based, for humans
  slideId: string; // Slide.getObjectId()
  elementId: string; // PageElement.getObjectId() (shape/table/notes shape)
  kind: UnitKind;
  row: number | null; // table cell row (null for non-table)
  col: number | null; // table cell column (null for non-table)
  runIndex: number; // run order within the TextRange
}

// One row of the translation memory sheet.
export interface MemoryRow {
  location: UnitLocation;
  context: string; // full element/cell text, read-only for humans
  sourceText: string; // original core text (surrounding whitespace stripped)
  translatedText: string; // auto on first run, then user-editable
  trailingNewline: boolean; // whether the original run ended with "\n"
  // Leading/trailing whitespace captured from the original run (e.g. spaces
  // used to manually align text with an overlapping shape), excluding the
  // trailing "\n" tracked separately above. Restored verbatim around
  // translatedText on rebuild so it survives the translation round-trip.
  leadingWhitespace: string;
  trailingWhitespace: string;
  // Overflow visualization (phase 8), computed per element and attached before
  // writing. occupancyPercent is null when the box could not be measured;
  // fontSuggestion is a pt value, the "要短縮" label, or "" when it fits.
  occupancyPercent?: number | null;
  fontSuggestion?: string;
  // Font size apply (phase 11), attached per element. originalFontSize is
  // recorded once at first Translate and never overwritten afterwards, as a
  // stable before-change baseline. targetFontSize is user-editable: pre-filled
  // with the phase 7 suggestion when available, otherwise left null (no
  // change). Applying it scales every run in the box proportionally rather
  // than setting an absolute size, so relative size differences within the
  // box (e.g. an emphasized larger word) are preserved.
  originalFontSize?: number | null;
  targetFontSize?: number | null;
}

// Inner text area of a box (points), after subtracting text insets. Used as
// the denominator of the overflow area model.
export interface BoxGeometry {
  availableWidth: number; // pt, box width minus left/right insets
  availableHeight: number; // pt, box height minus top/bottom insets
}

// Result of the area/capacity overflow model for one element (shape or cell).
// occupancyRatio is requiredHeight / availableHeight; > 1 means the text does
// not fit. suggestedFontSize is the font that would fit while staying readable;
// it is null when the text already fits or when shrinking cannot fit it (in
// which case cannotFit is true and the text must be shortened / relaid out).
// Any field is null when the box could not be measured.
export interface OverflowMetrics {
  occupancyRatio: number | null;
  requiredLines: number | null;
  suggestedFontSize: number | null;
  cannotFit: boolean;
}

export interface CapturedStyle {
  bold: boolean | null;
  italic: boolean | null;
  underline: boolean | null;
  strikethrough: boolean | null;
  fontFamily: string | null;
  fontSize: number | null;
  foregroundColorHex: string | null;
  linkUrl: string | null;
}
