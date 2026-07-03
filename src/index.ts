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
import {
  applyFontScale,
  buildRowsForRange,
  rebuildTextRange,
  renderRows,
} from "./formatting";
import {
  appendRows,
  bodyTabName,
  getLinkedSpreadsheet,
  getOrCreateSpreadsheet,
  getSpreadsheetUrl,
  groupKey,
  hideEmptySourceRows,
  highlightOverflow,
  IndexedMemoryRow,
  notesTabName,
  readRows,
  readRowsIndexed,
  updateComputedColumns,
} from "./sheet";
import { clearCache } from "./translator";
import { captureAutofitScales, applyAutofitScales } from "./autofit";
import { boxGeometryFromSize, effectiveFontSize, evaluateOverflow } from "./metrics";

const TIMEOUT_MS = 5 * 60 * 1000; // 5 minutes

// Occupancy at or above this is worth logging as "tight or overflowing".
const OVERFLOW_LOG_THRESHOLD = 0.85;

// Below this difference (pt), a requested targetFontSize is treated as
// already matching the current size — avoids re-applying due to float noise.
const FONT_SIZE_TOLERANCE = 0.05;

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

// Convert phase 7 metrics into the sheet's display columns (phase 8):
// occupancy as a one-decimal percent, and suggestedFont as a pt value, the
// "要短縮" (needs shortening) label, or "" when the text already fits or the
// box could not be measured.
function metricsToFields(
  metrics: OverflowMetrics
): { occupancyPercent: number | null; fontSuggestion: string } {
  const occupancyPercent =
    metrics.occupancyRatio === null
      ? null
      : Math.round(metrics.occupancyRatio * 1000) / 10;

  let fontSuggestion = "";
  if (metrics.cannotFit) {
    fontSuggestion = "要短縮";
  } else if (metrics.suggestedFontSize !== null) {
    fontSuggestion = metrics.suggestedFontSize.toFixed(1);
  }

  return { occupancyPercent, fontSuggestion };
}

// A user-typed targetFontSize is respected as-is (no readability floor
// clamping — that guard only applies to phase 7's own suggestions), but must
// be a usable positive number to pass to setFontSize.
function isValidFontSize(value: number | null | undefined): value is number {
  return typeof value === "number" && Number.isFinite(value) && value > 0;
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
  // Rows are grouped by their source range so overflow metrics (evaluated once
  // per box, after the autofit scale is baked) can be attached to every run row
  // of that box before they are written to the sheet (phase 7 + phase 8).
  const pendingGroups: Array<{ range: CollectedRange; rows: MemoryRow[] }> = [];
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

  // Write memory rows and refresh the filter/highlight. Called on normal
  // completion and on timeout so partial progress is not lost.
  const flush = (): void => {
    appendRows(ss, bodyTab, bodyRows);
    appendRows(ss, notesTab, notesRows);
    for (const tab of [bodyTab, notesTab]) {
      hideEmptySourceRows(ss, tab);
      highlightOverflow(ss, tab);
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
        pendingGroups.push({ range, rows });
        seenGroups.add(gk);
        elementsTranslated++;
      }
      slidesTranslated++;
    }
  } finally {
    // Bake the shrink-to-fit scale into the translated text, then evaluate
    // overflow: the font sizes now hold the effective (rendered) size, so pass
    // scale 1. Suggestion-only — no slide changes. Metrics are attached to
    // every run row of the box before the rows are persisted.
    applyAutofitScales(presentation, autofitScales);

    const evaluated = pendingGroups.map(({ range, rows }) => ({
      range,
      rows,
      metrics: evaluateOverflow(range.textRange, range.geometry, 1),
      // Recorded once as the before-change baseline (phase 11); never
      // overwritten by later Translate/Apply runs.
      originalFontSize: effectiveFontSize(range.textRange, 1),
    }));

    for (const { range, rows, metrics, originalFontSize } of evaluated) {
      const fields = metricsToFields(metrics);
      for (const row of rows) {
        row.occupancyPercent = fields.occupancyPercent;
        row.fontSuggestion = fields.fontSuggestion;
        row.originalFontSize = originalFontSize;
        // Pre-fill with the phase 7 suggestion when there is one; null (blank
        // cell) means "already fits" or "cannot fit by shrinking alone".
        row.targetFontSize = metrics.suggestedFontSize;
      }
      if (range.location.kind === "notes") {
        notesRows.push(...rows);
      } else {
        bodyRows.push(...rows);
      }
    }

    logOverflow(evaluated.map(({ range, metrics }) => ({ location: range.location, metrics })));
    flush();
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

  // Apply both body and notes tabs. Each row keeps its origin tab and sheet row
  // number so recomputed occupancy/suggestedFont values can be written back to
  // the exact cell after applying (phase 8).
  const bodyTab = bodyTabName(targetLanguage);
  const notesTab = notesTabName(targetLanguage);
  type TaggedRow = IndexedMemoryRow & { tab: string };
  const rows: TaggedRow[] = [
    ...readRowsIndexed(ss, bodyTab).map((r) => ({ ...r, tab: bodyTab })),
    ...readRowsIndexed(ss, notesTab).map((r) => ({ ...r, tab: notesTab })),
  ];
  if (rows.length === 0) {
    return {
      success: false,
      slidesTranslated: 0,
      elementsTranslated: 0,
      error: "No translations stored for this language yet.",
    };
  }

  // Group rows by element-level unit and keep them ordered by runIndex.
  const groups = new Map<string, TaggedRow[]>();
  for (const tagged of rows) {
    const key = groupKey(tagged.row.location);
    const list = groups.get(key);
    if (list) {
      list.push(tagged);
    } else {
      groups.set(key, [tagged]);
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
  // Recomputed occupancy/suggestedFont values to write back, per origin tab.
  const columnUpdates = new Map<
    string,
    Array<{ rowNumber: number; occupancyPercent: number | null; fontSuggestion: string }>
  >();

  for (const group of groups.values()) {
    if (Date.now() - startTime > TIMEOUT_MS) {
      return {
        success: true,
        slidesTranslated: touchedSlides.size,
        elementsTranslated: elementsApplied,
        stoppedAtSlide: group[0].row.location.slideIndex,
        error:
          "Apply stopped due to time limit. " +
          "Updated " + elementsApplied + " elements (" + processed + " of " +
          total + " checked). Run Apply again to continue.",
      };
    }
    processed++;

    group.sort((a, b) => a.row.location.runIndex - b.row.location.runIndex);
    const memoryRows = group.map((g) => g.row);
    const loc = memoryRows[0].location;
    const textRange = resolveTextRange(index, loc);
    if (!textRange) {
      continue; // element was deleted since the sheet was written
    }

    // Text and font-size changes are independent: a row may have an edited
    // translation, a new targetFontSize, both, or neither.
    const textMatches = textRange.asString() === renderRows(memoryRows);

    const requestedTargetFontSize = memoryRows[0].targetFontSize ?? null;
    let fontScale: number | null = null;
    if (requestedTargetFontSize !== null) {
      if (!isValidFontSize(requestedTargetFontSize)) {
        Logger.log(
          "[font-size] skipped invalid targetFontSize=" + requestedTargetFontSize +
          " slide=" + loc.slideIndex + " el=" + loc.elementId
        );
      } else {
        const currentSize = effectiveFontSize(textRange, 1);
        if (currentSize === null) {
          Logger.log(
            "[font-size] skipped: box not measurable slide=" + loc.slideIndex +
            " el=" + loc.elementId
          );
        } else if (Math.abs(requestedTargetFontSize - currentSize) > FONT_SIZE_TOLERANCE) {
          fontScale = requestedTargetFontSize / currentSize;
        }
      }
    }

    if (textMatches && fontScale === null) {
      continue; // nothing to do
    }

    if (!textMatches) {
      rebuildTextRange(textRange, memoryRows);
    }
    if (fontScale !== null) {
      applyFontScale(textRange, fontScale);
    }
    elementsApplied++;
    touchedSlides.add(loc.slideId);

    // Suggestion-only overflow check on the applied (edited) text/font size.
    // The sheet's occupancy/suggestedFont cells are stale for this box now,
    // so recompute and write them back. originalFontSize/targetFontSize are
    // left untouched — the former is a fixed baseline, the latter is the
    // user's own input.
    const metrics = evaluateOverflow(textRange, geometryForRef(index, loc), 1);
    appliedMetrics.push({ location: loc, metrics });
    const fields = metricsToFields(metrics);
    for (const tagged of group) {
      const list = columnUpdates.get(tagged.tab);
      const entry = {
        rowNumber: tagged.rowNumber,
        occupancyPercent: fields.occupancyPercent,
        fontSuggestion: fields.fontSuggestion,
      };
      if (list) {
        list.push(entry);
      } else {
        columnUpdates.set(tagged.tab, [entry]);
      }
    }
  }

  for (const [tab, updates] of columnUpdates) {
    updateComputedColumns(ss, tab, updates);
  }
  for (const tab of [bodyTab, notesTab]) {
    highlightOverflow(ss, tab);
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
