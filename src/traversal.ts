// SPDX-FileCopyrightText: 2026 Yoshi Yamaguchi <yoshi.yamaguchi@grafana.com>
// SPDX-License-Identifier: Apache-2.0

export function collectTextRanges(
  slide: GoogleAppsScript.Slides.Slide
): GoogleAppsScript.Slides.TextRange[] {
  const ranges: GoogleAppsScript.Slides.TextRange[] = [];

  for (const element of slide.getPageElements()) {
    processPageElement(element, ranges);
  }

  try {
    const notesPage = slide.getNotesPage();
    if (notesPage) {
      const notesShape = notesPage.getSpeakerNotesShape();
      if (notesShape) {
        const notesText = notesShape.getText();
        if (notesText.asString().trim()) {
          ranges.push(notesText);
        }
      }
    }
  } catch (_) {
    // some slides may not have notes pages
  }

  return ranges;
}

function processPageElement(
  element: GoogleAppsScript.Slides.PageElement,
  ranges: GoogleAppsScript.Slides.TextRange[]
): void {
  const type = element.getPageElementType();

  switch (type) {
    case SlidesApp.PageElementType.SHAPE: {
      const textRange = element.asShape().getText();
      if (textRange.asString().trim()) {
        ranges.push(textRange);
      }
      break;
    }
    case SlidesApp.PageElementType.GROUP: {
      const children = element.asGroup().getChildren();
      for (const child of children) {
        processPageElement(child, ranges);
      }
      break;
    }
    case SlidesApp.PageElementType.TABLE: {
      const table = element.asTable();
      for (let r = 0; r < table.getNumRows(); r++) {
        for (let c = 0; c < table.getNumColumns(); c++) {
          const cell = table.getCell(r, c);
          if (cell.getMergeState() === SlidesApp.CellMergeState.MERGED) {
            continue;
          }
          const cellText = cell.getText();
          if (cellText.asString().trim()) {
            ranges.push(cellText);
          }
        }
      }
      break;
    }
  }
}
