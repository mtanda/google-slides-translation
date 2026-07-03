// SPDX-FileCopyrightText: 2026 Yoshi Yamaguchi <yoshi.yamaguchi@grafana.com>
// SPDX-License-Identifier: Apache-2.0

import { LANGUAGES, LanguageOption } from "./languages";
import {
  BoxGeometry,
  MemoryRow,
  OverflowMetrics,
  TranslationResult,
  UnitKind,
  UnitLocation,
} from "./types";
import { collectRanges, CollectedRange } from "./traversal";
import { buildRowsForRange, rebuildTextRange, renderRows } from "./formatting";
import {
  appendRows,
  bodyTabName,
  getLinkedSpreadsheet,
  getOrCreateSpreadsheet,
  getSpreadsheetUrl,
  groupKey,
  hideEmptySourceRows,
  notesTabName,
  readRows,
} from "./sheet";
import { clearCache } from "./translator";
import { captureAutofitScales, applyAutofitScales } from "./autofit";
import { boxGeometryFromSize, evaluateOverflow } from "./metrics";

const TIMEOUT_MS = 5 * 60 * 1000; // 5 minutes

// Occupancy at or above this is worth logging as "tight or overflowing".
const OVERFLOW_LOG_THRESHOLD = 0.85;

// Log the area-model overflow metrics for the given text boxes. This is
// suggestion-only (phase 7): nothing on the slide is changed. Sheet columns and
// coloring come in phase 8; here we only compute and report so partial coverage
// (e.g. unmeasurable boxes) is visible instead of silently dropped.
function logOverflow(
  ranges: Array<{ location: Omit<UnitLocation, "runIndex">; metrics: OverflowMetrics }>
): void {
  let measured = 0;
  let overflow = 0;
  let cannotFit = 0;
  let unmeasured = 0;

  for (const { location, metrics } of ranges) {
    if (metrics.occupancyRatio === null) {
      unmeasured++;
      continue;
    }
    measured++;
    if (metrics.occupancyRatio > 1) overflow++;
    if (metrics.cannotFit) cannotFit++;

    if (metrics.occupancyRatio >= OVERFLOW_LOG_THRESHOLD) {
      const suggestion = metrics.cannotFit
        ? "needs-shortening"
        : metrics.suggestedFontSize
        ? metrics.suggestedFontSize.toFixed(1) + "pt"
        : "-";
      Logger.log(
        "[overflow] slide=" + location.slideIndex +
        " el=" + location.elementId +
        " occ=" + Math.round(metrics.occupancyRatio * 100) + "%" +
        " lines=" + metrics.requiredLines +
        " suggest=" + suggestion
      );
    }
  }

  Logger.log(
    "[overflow] measured=" + measured +
    " overflow=" + overflow +
    " cannotFit=" + cannotFit +
    " unmeasured=" + unmeasured
  );
}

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
  const html =
    HtmlService.createHtmlOutputFromFile("sidebar").setTitle(
      "Slides Translator"
    );
  SlidesApp.getUi().showSidebar(html);
}

function getSupportedLanguages(): LanguageOption[] {
  return LANGUAGES;
}

function getTranslationSheetUrl(): string | null {
  return getSpreadsheetUrl();
}

// Translate the presentation (or only the current slide) and store every unit
// in the translation memory sheet. Units already recorded in the sheet are
// skipped, so already-translated content is never re-translated and edits are
// preserved. New content added since the last run is translated and appended.
function translatePresentation(
  targetLanguage: string,
  currentOnly: boolean
): TranslationResult {
  clearCache();

  const presentation = SlidesApp.getActivePresentation();
  const presentationId = presentation.getId();
  const slides = presentation.getSlides();

  let currentSlideId: string | null = null;
  if (currentOnly) {
    const currentPage = presentation.getSelection().getCurrentPage();
    if (!currentPage) {
      return {
        success: false,
        slidesTranslated: 0,
        elementsTranslated: 0,
        error: "No slide is currently selected.",
      };
    }
    currentSlideId = currentPage.asSlide().getObjectId();
  }

  const ss = getOrCreateSpreadsheet();
  const bodyTab = bodyTabName(targetLanguage);
  const notesTab = notesTabName(targetLanguage);
  // Body and notes are stored in separate tabs, but a unit only needs to be
  // skipped once; element IDs are disjoint across the two tabs.
  const seenGroups = new Set(
    readRows(ss, bodyTab)
      .concat(readRows(ss, notesTab))
      .map((r) => groupKey(r.location))
  );

  const bodyRows: MemoryRow[] = [];
  const notesRows: MemoryRow[] = [];
  // Ranges translated this run, kept so overflow can be evaluated after the
  // autofit scale is baked into the font sizes (phase 7, suggestion-only).
  const translatedRanges: CollectedRange[] = [];
  let elementsTranslated = 0;
  let slidesTranslated = 0;
  const startTime = Date.now();

  // Capture the shrink-to-fit font scale before editing text, so it can be
  // baked into the font sizes afterwards (phase 5). Scoped to the current slide
  // when translating a single slide.
  const autofitScales = captureAutofitScales(
    presentationId,
    currentSlideId ?? undefined
  );

  // Write memory rows and refresh the empty-source filter. Called on normal
  // completion and on timeout so partial progress is not lost.
  const flush = (): void => {
    appendRows(ss, bodyTab, bodyRows);
    appendRows(ss, notesTab, notesRows);
    for (const tab of [bodyTab, notesTab]) {
      hideEmptySourceRows(ss, tab);
    }
  };

  let stoppedAtSlide: number | undefined;
  let timedOut = false;

  try {
    for (let i = 0; i < slides.length; i++) {
      const slide = slides[i];
      if (currentSlideId && slide.getObjectId() !== currentSlideId) {
        continue;
      }

      if (Date.now() - startTime > TIMEOUT_MS) {
        stoppedAtSlide = i + 1;
        timedOut = true;
        break;
      }

      // Order body elements top-to-bottom within the slide; notes go separately.
      const ranges = collectRanges(slide, i + 1);
      const ordered = ranges.slice().sort((a, b) => a.top - b.top);

      for (const range of ordered) {
        const gk = groupKey(range.location);
        if (seenGroups.has(gk)) {
          continue; // already in the sheet; keep its stored translation
        }
        const rows = buildRowsForRange(range, targetLanguage);
        rebuildTextRange(range.textRange, rows);
        if (range.location.kind === "notes") {
          notesRows.push(...rows);
        } else {
          bodyRows.push(...rows);
        }
        translatedRanges.push(range);
        seenGroups.add(gk);
        elementsTranslated++;
      }
      slidesTranslated++;
    }
  } finally {
    // Bake the shrink-to-fit scale into the translated text, then persist rows.
    applyAutofitScales(presentation, autofitScales);
    flush();
    // Evaluate overflow after baking: the font sizes now hold the effective
    // (rendered) size, so pass scale 1. Suggestion-only — no slide changes.
    logOverflow(
      translatedRanges.map((r) => ({
        location: r.location,
        metrics: evaluateOverflow(r.textRange, r.geometry, 1),
      }))
    );
  }

  if (timedOut) {
    return {
      success: true,
      slidesTranslated,
      elementsTranslated,
      stoppedAtSlide,
      error:
        "Translation stopped due to time limit. " +
        "Translated " + slidesTranslated + " of " + slides.length + " slides. " +
        "Please run again to continue from where it stopped.",
    };
  }

  return {
    success: true,
    slidesTranslated,
    elementsTranslated,
  };
}

interface ElementRef {
  kind: UnitKind;
  shape?: GoogleAppsScript.Slides.Shape;
  table?: GoogleAppsScript.Slides.Table;
}

// Usable text area for a resolved element, mirroring traversal's geometry
// (table cells are approximated by splitting the table evenly). Returns null
// for notes or when the box cannot be measured.
function geometryForRef(
  index: Map<string, ElementRef>,
  loc: UnitLocation
): BoxGeometry | null {
  const ref = index.get(loc.elementId);
  if (!ref) return null;
  try {
    if (ref.table) {
      const cols = ref.table.getNumColumns();
      const rows = ref.table.getNumRows();
      if (cols <= 0 || rows <= 0) return null;
      return boxGeometryFromSize(
        ref.table.getWidth() / cols,
        ref.table.getHeight() / rows
      );
    }
    if (ref.shape && ref.kind === "shape") {
      return boxGeometryFromSize(ref.shape.getWidth(), ref.shape.getHeight());
    }
  } catch (_) {
    // best-effort
  }
  return null;
}

// Re-apply edited translations from the sheet. Only elements whose current
// slide text differs from the sheet are rebuilt, so a small edit stays cheap
// and everything else remains identical to the previous run.
//
// Autofit note: rebuildTextRange captures each run's current (already
// scale-baked) font size and re-applies it, so the shrunk look from phase 5 is
// preserved without re-running the advanced-service scan here. Elements being
// applied were translated earlier, so their autofit is already NONE.
function applyFromSheet(targetLanguage: string): TranslationResult {
  const ss = getLinkedSpreadsheet();
  if (!ss) {
    return {
      success: false,
      slidesTranslated: 0,
      elementsTranslated: 0,
      error: "No translation sheet found. Run Translate first.",
    };
  }

  // Apply both body and notes tabs.
  const rows = readRows(ss, bodyTabName(targetLanguage)).concat(
    readRows(ss, notesTabName(targetLanguage))
  );
  if (rows.length === 0) {
    return {
      success: false,
      slidesTranslated: 0,
      elementsTranslated: 0,
      error: "No translations stored for this language yet.",
    };
  }

  // Group rows by element-level unit and keep them ordered by runIndex.
  const groups = new Map<string, MemoryRow[]>();
  for (const row of rows) {
    const key = groupKey(row.location);
    const list = groups.get(key);
    if (list) {
      list.push(row);
    } else {
      groups.set(key, [row]);
    }
  }

  const presentation = SlidesApp.getActivePresentation();
  const index = buildElementIndex(presentation.getSlides());

  let elementsApplied = 0;
  const touchedSlides = new Set<string>();
  const startTime = Date.now();
  let processed = 0;
  const total = groups.size;
  const appliedMetrics: Array<{
    location: Omit<UnitLocation, "runIndex">;
    metrics: OverflowMetrics;
  }> = [];

  for (const group of groups.values()) {
    if (Date.now() - startTime > TIMEOUT_MS) {
      return {
        success: true,
        slidesTranslated: touchedSlides.size,
        elementsTranslated: elementsApplied,
        stoppedAtSlide: group[0].location.slideIndex,
        error:
          "Apply stopped due to time limit. " +
          "Updated " + elementsApplied + " elements (" + processed + " of " +
          total + " checked). Run Apply again to continue.",
      };
    }
    processed++;

    group.sort((a, b) => a.location.runIndex - b.location.runIndex);
    const loc = group[0].location;
    const textRange = resolveTextRange(index, loc);
    if (!textRange) {
      continue; // element was deleted since the sheet was written
    }

    if (textRange.asString() === renderRows(group)) {
      continue; // already matches the sheet; nothing to do
    }

    rebuildTextRange(textRange, group);
    elementsApplied++;
    touchedSlides.add(loc.slideId);
    // Suggestion-only overflow check on the applied text (fonts already baked).
    appliedMetrics.push({
      location: loc,
      metrics: evaluateOverflow(textRange, geometryForRef(index, loc), 1),
    });
  }

  logOverflow(appliedMetrics);

  return {
    success: true,
    slidesTranslated: touchedSlides.size,
    elementsTranslated: elementsApplied,
  };
}

// Map every element's objectId to the live element so sheet rows can be
// resolved back to a TextRange on re-apply. Recurses into groups.
function buildElementIndex(
  slides: GoogleAppsScript.Slides.Slide[]
): Map<string, ElementRef> {
  const map = new Map<string, ElementRef>();

  const walk = (element: GoogleAppsScript.Slides.PageElement): void => {
    switch (element.getPageElementType()) {
      case SlidesApp.PageElementType.SHAPE: {
        const shape = element.asShape();
        map.set(shape.getObjectId(), { kind: "shape", shape });
        break;
      }
      case SlidesApp.PageElementType.GROUP: {
        for (const child of element.asGroup().getChildren()) {
          walk(child);
        }
        break;
      }
      case SlidesApp.PageElementType.TABLE: {
        const table = element.asTable();
        map.set(table.getObjectId(), { kind: "table", table });
        break;
      }
    }
  };

  for (const slide of slides) {
    for (const element of slide.getPageElements()) {
      walk(element);
    }
    try {
      const notesPage = slide.getNotesPage();
      const notesShape = notesPage && notesPage.getSpeakerNotesShape();
      if (notesShape) {
        map.set(notesShape.getObjectId(), { kind: "notes", shape: notesShape });
      }
    } catch (_) {
      // some slides have no notes page
    }
  }

  return map;
}

function resolveTextRange(
  index: Map<string, ElementRef>,
  loc: UnitLocation
): GoogleAppsScript.Slides.TextRange | null {
  const ref = index.get(loc.elementId);
  if (!ref) return null;

  if (loc.kind === "table" && ref.table && loc.row !== null && loc.col !== null) {
    if (loc.row >= ref.table.getNumRows() || loc.col >= ref.table.getNumColumns()) {
      return null;
    }
    return ref.table.getCell(loc.row, loc.col).getText();
  }

  if (ref.shape) {
    return ref.shape.getText();
  }

  return null;
}

// GAS runtime entry points (referenced by menu, triggers, and google.script.run)
const _gasEntryPoints = [
  onOpen,
  onInstall,
  showSidebar,
  getSupportedLanguages,
  getTranslationSheetUrl,
  translatePresentation,
  applyFromSheet,
];
void _gasEntryPoints;
