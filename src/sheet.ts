// SPDX-FileCopyrightText: 2026 Yoshi Yamaguchi <yoshi.yamaguchi@grafana.com>
// SPDX-License-Identifier: Apache-2.0

import { MemoryRow, UnitKind, UnitLocation } from "./types";

const PROP_KEY = "translationSheetId";

// Column order of the memory sheet. Length/overflow columns are intentionally
// not stored here; length measurement is handled by the area model in phase 7.
const HEADERS = [
  "slideIndex", // 1  A
  "slideId", // 2  B
  "elementId", // 3  C
  "unit", // 4  D
  "context", // 5  E
  "sourceText", // 6  F
  "translatedText", // 7  G
  "trailingNewline", // 8  H
];

// 1-based column index in HEADERS, used by the empty-source filter.
const SOURCE_TEXT_COLUMN = 6;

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

// Read all rows for a tab. Returns [] if the tab does not exist yet.
export function readRows(
  ss: GoogleAppsScript.Spreadsheet.Spreadsheet,
  tab: string
): MemoryRow[] {
  const sheet = ss.getSheetByName(tab);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const values = sheet
    .getRange(2, 1, sheet.getLastRow() - 1, HEADERS.length)
    .getValues();

  return values.map((v) => {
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
      location,
      context: String(v[4]),
      sourceText: String(v[5]),
      translatedText: String(v[6]),
      trailingNewline: v[7] === true || String(v[7]).toUpperCase() === "TRUE",
    };
  });
}

// Append rows to a tab in a single batch write (Apps Script quota friendly).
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
