// SPDX-FileCopyrightText: 2026 Yoshi Yamaguchi <yoshi.yamaguchi@grafana.com>
// SPDX-License-Identifier: Apache-2.0

import { BoxGeometry, UnitLocation } from "./types";
import { boxGeometryFromSize } from "./metrics";

// A TextRange paired with its location on the slide. The runIndex is assigned
// later, per run, when the rows are built. `top` is the element's vertical
// position on the page, used to order rows top-to-bottom within a slide.
// `geometry` is the usable text area for the overflow model (phase 7); it is
// null when the box could not be measured (e.g. speaker notes).
export interface CollectedRange {
  location: Omit<UnitLocation, "runIndex">;
  textRange: GoogleAppsScript.Slides.TextRange;
  top: number;
  geometry: BoxGeometry | null;
}

function elementTop(element: GoogleAppsScript.Slides.PageElement): number {
  try {
    return element.getTop();
  } catch (_) {
    return 0; // some elements may not expose a position
  }
}

// Usable text area of a shape-like element.
function shapeGeometry(
  element: GoogleAppsScript.Slides.PageElement
): BoxGeometry | null {
  try {
    return boxGeometryFromSize(element.getWidth(), element.getHeight());
  } catch (_) {
    return null;
  }
}

// Approximate a table cell's box by splitting the table's outer size evenly
// across rows and columns. Per-cell sizes are not exposed by the Slides API, so
// this is a best-effort estimate (uneven column widths are not reflected).
function cellGeometry(
  element: GoogleAppsScript.Slides.PageElement,
  numRows: number,
  numCols: number
): BoxGeometry | null {
  try {
    if (numRows <= 0 || numCols <= 0) return null;
    return boxGeometryFromSize(
      element.getWidth() / numCols,
      element.getHeight() / numRows
    );
  } catch (_) {
    return null;
  }
}

export function collectRanges(
  slide: GoogleAppsScript.Slides.Slide,
  slideIndex: number
): CollectedRange[] {
  const slideId = slide.getObjectId();
  const out: CollectedRange[] = [];

  for (const element of slide.getPageElements()) {
    processElement(element, slideId, slideIndex, out);
  }

  // Speaker notes live on a separate notes page.
  try {
    const notesPage = slide.getNotesPage();
    const notesShape = notesPage && notesPage.getSpeakerNotesShape();
    if (notesShape && notesShape.getText().asString().trim()) {
      out.push({
        location: {
          slideIndex,
          slideId,
          elementId: notesShape.getObjectId(),
          kind: "notes",
          row: null,
          col: null,
        },
        textRange: notesShape.getText(),
        top: 0, // notes live on a separate page; ordering is not meaningful
        geometry: null, // notes boxes are scrollable; overflow is not meaningful
      });
    }
  } catch (_) {
    // some slides have no notes page
  }

  return out;
}

function processElement(
  element: GoogleAppsScript.Slides.PageElement,
  slideId: string,
  slideIndex: number,
  out: CollectedRange[]
): void {
  const type = element.getPageElementType();

  switch (type) {
    case SlidesApp.PageElementType.SHAPE: {
      const shape = element.asShape();
      const textRange = shape.getText();
      if (textRange.asString().trim()) {
        out.push({
          location: {
            slideIndex,
            slideId,
            elementId: shape.getObjectId(),
            kind: "shape",
            row: null,
            col: null,
          },
          textRange,
          top: elementTop(element),
          geometry: shapeGeometry(element),
        });
      }
      break;
    }
    case SlidesApp.PageElementType.GROUP: {
      // Groups are containers; recurse into children. The group itself is not
      // recorded because child element IDs are unique on their own.
      const children = element.asGroup().getChildren();
      for (const child of children) {
        processElement(child, slideId, slideIndex, out);
      }
      break;
    }
    case SlidesApp.PageElementType.TABLE: {
      const table = element.asTable();
      const tableId = table.getObjectId();
      const tableTop = elementTop(element);
      const numRows = table.getNumRows();
      const numCols = table.getNumColumns();
      const geometry = cellGeometry(element, numRows, numCols);
      for (let r = 0; r < numRows; r++) {
        for (let c = 0; c < numCols; c++) {
          const cell = table.getCell(r, c);
          if (cell.getMergeState() === SlidesApp.CellMergeState.MERGED) {
            continue;
          }
          const cellText = cell.getText();
          if (cellText.asString().trim()) {
            out.push({
              location: {
                slideIndex,
                slideId,
                elementId: tableId,
                kind: "table",
                row: r,
                col: c,
              },
              textRange: cellText,
              top: tableTop,
              geometry,
            });
          }
        }
      }
      break;
    }
  }
}
