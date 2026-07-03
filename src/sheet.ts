// SPDX-FileCopyrightText: 2026 Yoshi Yamaguchi <yoshi.yamaguchi@grafana.com>
// SPDX-License-Identifier: Apache-2.0

import { MemoryRow, UnitKind, UnitLocation } from "./types";

const PROP_KEY = "translationSheetId";

// Column order of the memory sheet. occupancy / suggestedFont are computed by
// the phase 7 area model and written here for phase 8 visualization.
// originalFontSize / targetFontSize (phase 11) drive the actual font-size
// apply: originalFontSize is recorded once at first Translate and never
// overwritten; targetFontSize is user-editable and, when set, is applied as a
// proportional scale to every run in the box on the next Apply.
// leadingWhitespace / trailingWhitespace / trailingNewline are reconstruction
// metadata (phase 9): peripheral whitespace and the trailing newline stripped
// from sourceText/translatedText, restored verbatim on rebuild so it survives
// the translation round-trip and sheet edits.
const HEADERS = [
  "slideIndex", // 1  A
  "slideId", // 2  B
  "elementId", // 3  C
  "unit", // 4  D
  "context", // 5  E
  "sourceText", // 6  F
  "translatedText", // 7  G
  "occupancy", // 8  H  (percent; blank when not measurable)
  "suggestedFont", // 9  I  (pt, "要短縮", or blank)
  "originalFontSize", // 10 J (pt; recorded once, read-only reference)
  "targetFontSize", // 11 K (pt; user-editable, applied on Apply)
  "leadingWhitespace", // 12 L
  "trailingWhitespace", // 13 M
  "trailingNewline", // 14 N
];

// 1-based column indexes in HEADERS.
const SOURCE_TEXT_COLUMN = 6; // F
const TRANSLATED_TEXT_COLUMN = 7; // G
const OCCUPANCY_COLUMN = 8; // H

// Body and speaker notes are stored in separate tabs. The body tab is named by
// the language code; notes use a "-notes" suffix so the body stays the focus.
export function bodyTabName(lang: string): string {
  return lang;
}
export function notesTabName(lang: string): string {
  return `${lang}-notes`;
}

// Stable key for an element-level unit group (one shape, one table cell, or
// the notes shape). All runs of the same group share this key.
export function groupKey(loc: {
  elementId: string;
  row: number | null;
  col: number | null;
}): string {
  return `${loc.elementId}|${loc.row ?? ""}|${loc.col ?? ""}`;
}

// Encode kind/row/col/runIndex into the single "unit" column. slideId and
// elementId live in their own columns, so the unit only needs the rest.
function encodeUnit(loc: UnitLocation): string {
  switch (loc.kind) {
    case "shape":
      return `s:${loc.runIndex}`;
    case "notes":
      return `n:${loc.runIndex}`;
    case "table":
      return `t:${loc.row}c${loc.col}:${loc.runIndex}`;
  }
}

function decodeUnit(unit: string): {
  kind: UnitKind;
  row: number | null;
  col: number | null;
  runIndex: number;
} {
  if (unit.startsWith("s:")) {
    return { kind: "shape", row: null, col: null, runIndex: Number(unit.slice(2)) };
  }
  if (unit.startsWith("n:")) {
    return { kind: "notes", row: null, col: null, runIndex: Number(unit.slice(2)) };
  }
  const m = unit.match(/^t:(\d+)c(\d+):(\d+)$/);
  if (m) {
    return {
      kind: "table",
      row: Number(m[1]),
      col: Number(m[2]),
      runIndex: Number(m[3]),
    };
  }
  // Fallback: treat as a shape run 0 so a malformed row never crashes apply.
  return { kind: "shape", row: null, col: null, runIndex: 0 };
}

export function getLinkedSpreadsheet(): GoogleAppsScript.Spreadsheet.Spreadsheet | null {
  const id = PropertiesService.getDocumentProperties().getProperty(PROP_KEY);
  if (!id) return null;
  try {
    return SpreadsheetApp.openById(id);
  } catch (_) {
    return null; // sheet was deleted; treat as unlinked
  }
}

// Return the linked spreadsheet, creating it next to the presentation if needed.
export function getOrCreateSpreadsheet(): GoogleAppsScript.Spreadsheet.Spreadsheet {
  const existing = getLinkedSpreadsheet();
  if (existing) return existing;

  const presentation = SlidesApp.getActivePresentation();
  const ss = SpreadsheetApp.create(presentation.getName() + " - Translations");

  // Move the new spreadsheet into the presentation's folder.
  try {
    const presFile = DriveApp.getFileById(presentation.getId());
    const parents = presFile.getParents();
    if (parents.hasNext()) {
      DriveApp.getFileById(ss.getId()).moveTo(parents.next());
    }
  } catch (_) {
    // leave in My Drive root if folder access is unavailable
  }

  PropertiesService.getDocumentProperties().setProperty(PROP_KEY, ss.getId());
  return ss;
}

export function getSpreadsheetUrl(): string | null {
  const ss = getLinkedSpreadsheet();
  return ss ? ss.getUrl() : null;
}

function getOrCreateTab(
  ss: GoogleAppsScript.Spreadsheet.Spreadsheet,
  tab: string
): GoogleAppsScript.Spreadsheet.Sheet {
  let sheet = ss.getSheetByName(tab);
  if (!sheet) {
    sheet = ss.insertSheet(tab);
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sheet.setFrozenRows(1);
    // Remove the default empty "Sheet1" if it is still present and unused.
    const def = ss.getSheetByName("Sheet1");
    if (def && ss.getSheets().length > 1 && def.getLastRow() === 0) {
      ss.deleteSheet(def);
    }
  }
  return sheet;
}

// One data row plus its 1-based sheet row number, so callers (apply) can write
// recomputed occupancy/suggestedFont values back to the exact same row.
export interface IndexedMemoryRow {
  row: MemoryRow;
  rowNumber: number;
}

// Read all rows for a tab along with their sheet row numbers. Returns [] if the
// tab does not exist yet.
export function readRowsIndexed(
  ss: GoogleAppsScript.Spreadsheet.Spreadsheet,
  tab: string
): IndexedMemoryRow[] {
  const sheet = ss.getSheetByName(tab);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const values = sheet
    .getRange(2, 1, sheet.getLastRow() - 1, HEADERS.length)
    .getValues();

  return values.map((v, i) => {
    const decoded = decodeUnit(String(v[3]));
    const location: UnitLocation = {
      slideIndex: Number(v[0]),
      slideId: String(v[1]),
      elementId: String(v[2]),
      kind: decoded.kind,
      row: decoded.row,
      col: decoded.col,
      runIndex: decoded.runIndex,
    };
    return {
      row: {
        location,
        context: String(v[4]),
        sourceText: String(v[5]),
        translatedText: String(v[6]),
        // v[7] = occupancy, v[8] = suggestedFont are computed display columns;
        // not read back (phase 7 recomputes them on every Translate/Apply).
        originalFontSize: parseOptionalNumber(v[9]),
        targetFontSize: parseOptionalNumber(v[10]),
        leadingWhitespace: String(v[11] ?? ""),
        trailingWhitespace: String(v[12] ?? ""),
        trailingNewline:
          v[13] === true || String(v[13]).toUpperCase() === "TRUE",
      },
      rowNumber: 2 + i,
    };
  });
}

// Parse a sheet cell into a number, treating blank/non-numeric as "not set"
// rather than 0 (a font size column left empty means "no change requested").
function parseOptionalNumber(value: unknown): number | null {
  if (value === "" || value === null || value === undefined) return null;
  const n = Number(value);
  return Number.isFinite(n) ? n : null;
}

// Read all rows for a tab. Returns [] if the tab does not exist yet.
export function readRows(
  ss: GoogleAppsScript.Spreadsheet.Spreadsheet,
  tab: string
): MemoryRow[] {
  return readRowsIndexed(ss, tab).map((r) => r.row);
}

// Overwrite the computed occupancy/suggestedFont cells for specific rows (e.g.
// after applyFromSheet re-renders a unit with edited text). One range write per
// row; edits from the sheet are expected to touch only a handful of rows.
export function updateComputedColumns(
  ss: GoogleAppsScript.Spreadsheet.Spreadsheet,
  tab: string,
  updates: Array<{
    rowNumber: number;
    occupancyPercent: number | null | undefined;
    fontSuggestion: string | undefined;
  }>
): void {
  if (updates.length === 0) return;
  const sheet = ss.getSheetByName(tab);
  if (!sheet) return;

  for (const u of updates) {
    sheet
      .getRange(u.rowNumber, OCCUPANCY_COLUMN, 1, 2)
      .setValues([[u.occupancyPercent ?? "", u.fontSuggestion ?? ""]]);
  }
}

// Append rows to a tab in a single batch write (Apps Script quota friendly).
// occupancyPercent/fontSuggestion are the phase 7 area-model output attached by
// the caller before writing; undefined/null render as a blank cell.
export function appendRows(
  ss: GoogleAppsScript.Spreadsheet.Spreadsheet,
  tab: string,
  rows: MemoryRow[]
): void {
  if (rows.length === 0) return;
  const sheet = getOrCreateTab(ss, tab);

  const startRow = sheet.getLastRow() + 1;
  const values = rows.map((r) => [
    r.location.slideIndex,
    r.location.slideId,
    r.location.elementId,
    encodeUnit(r.location),
    r.context,
    r.sourceText,
    r.translatedText,
    r.occupancyPercent ?? "",
    r.fontSuggestion ?? "",
    r.originalFontSize ?? "",
    r.targetFontSize ?? "",
    r.leadingWhitespace,
    r.trailingWhitespace,
    r.trailingNewline,
  ]);

  sheet.getRange(startRow, 1, values.length, HEADERS.length).setValues(values);
}

// Hide rows whose sourceText is empty (whitespace-only runs kept for faithful
// rebuild but not useful to edit). Rows stay in the data and are still read on
// apply; only their display is filtered out.
export function hideEmptySourceRows(
  ss: GoogleAppsScript.Spreadsheet.Spreadsheet,
  tab: string
): void {
  const sheet = ss.getSheetByName(tab);
  if (!sheet || sheet.getLastRow() < 2) return;

  const existing = sheet.getFilter();
  if (existing) existing.remove();

  const range = sheet.getRange(1, 1, sheet.getLastRow(), HEADERS.length);
  const filter = range.createFilter();
  const criteria = SpreadsheetApp.newFilterCriteria().whenCellNotEmpty().build();
  filter.setColumnFilterCriteria(SOURCE_TEXT_COLUMN, criteria);
}

// Occupancy thresholds (percent) for the 3-tier visualization.
const OCCUPANCY_WARN = 85; // yellow: tight, worth checking
const OCCUPANCY_OVERFLOW = 100; // red: does not fit

// Highlight the translatedText column by occupancy: yellow when tight
// (85-100%), red when overflowing (>100%). Uses conditional formatting so it
// re-evaluates live as occupancy values change, and re-applies over all data
// rows (including newly appended ones). Only our own rules (targeting the
// translatedText column) are replaced; user-added rules are kept.
export function highlightOverflow(
  ss: GoogleAppsScript.Spreadsheet.Spreadsheet,
  tab: string
): void {
  const sheet = ss.getSheetByName(tab);
  if (!sheet || sheet.getLastRow() < 2) return;

  const range = sheet.getRange(
    2,
    TRANSLATED_TEXT_COLUMN,
    sheet.getLastRow() - 1,
    1
  );
  const occCol = columnLetter(OCCUPANCY_COLUMN);
  const srcCol = columnLetter(SOURCE_TEXT_COLUMN);

  const redRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(
      `=AND($${srcCol}2<>"", $${occCol}2>${OCCUPANCY_OVERFLOW})`
    )
    .setBackground("#fce8e6") // light red, matches the sidebar error palette
    .setRanges([range])
    .build();

  const yellowRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(
      `=AND($${srcCol}2<>"", $${occCol}2>=${OCCUPANCY_WARN}, $${occCol}2<=${OCCUPANCY_OVERFLOW})`
    )
    .setBackground("#fff2cc") // light yellow
    .setRanges([range])
    .build();

  const kept = sheet
    .getConditionalFormatRules()
    .filter(
      (r) => !r.getRanges().some((g) => g.getColumn() === TRANSLATED_TEXT_COLUMN)
    );
  // Order matters: rules are evaluated top to bottom and the first match wins,
  // so red (the stronger condition) must precede yellow.
  kept.push(redRule, yellowRule);
  sheet.setConditionalFormatRules(kept);
}

function columnLetter(oneBasedIndex: number): string {
  let n = oneBasedIndex;
  let letters = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters;
}
