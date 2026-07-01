// SPDX-FileCopyrightText: 2026 Yoshi Yamaguchi <yoshi.yamaguchi@grafana.com>
// SPDX-License-Identifier: Apache-2.0

// Autofit preservation for "Shrink text to fit the shape" (TEXT_AUTOFIT).
//
// When a shape shrinks text to fit, Slides keeps the base font size and applies
// a separate font scale, so 36pt text can render at ~32pt. Replacing the text
// through SlidesApp resets the autofit and drops that scale, so the translated
// text jumps back to full size.
//
// We cannot simply re-enable the autofit: SlidesApp has no autofit API, and the
// Slides API rejects setting an autofit type other than NONE, so "shrink to fit"
// cannot be turned back on programmatically. Instead we read the original font
// scale through the Slides advanced service before translation, and afterwards
// bake that scale into the actual font sizes. The result keeps the original
// (shrunk) look even though autofit itself stays off.

// The bundled @types/google-apps-script (v2.0.11) predates the autofit fields
// on the advanced service schema, so we augment them here.
declare global {
  namespace GoogleAppsScript {
    namespace Slides {
      namespace Schema {
        interface Autofit {
          autofitType?: string;
          fontScale?: number;
          lineSpacingReduction?: number;
        }
        interface ShapeProperties {
          autofit?: GoogleAppsScript.Slides.Schema.Autofit;
        }
      }
    }
  }
}

// Reads shapes whose text is shrunk to fit and returns a map of shape object ID
// to font scale. Placeholders (e.g. titles) inherit autofit from the layout or
// master, so the instance autofit type is often unspecified; a font scale other
// than 1 reliably marks a shape that is actively shrinking its text.
export function captureAutofitScales(
  presentationId: string,
  pageObjectId?: string
): Map<string, number> {
  const result = new Map<string, number>();

  if (typeof Slides === "undefined" || !Slides) return result;
  const service = Slides;

  try {
    if (pageObjectId) {
      const page = service.Presentations.Pages.get(presentationId, pageObjectId);
      collectAutofitScales(page.pageElements, result);
    } else {
      const presentation = service.Presentations.get(presentationId);
      for (const slide of presentation.slides || []) {
        collectAutofitScales(slide.pageElements, result);
      }
    }
  } catch (_) {
    // advanced service unavailable or read failed; skip autofit preservation
  }

  return result;
}

// Multiplies each captured shape's run font sizes by its original font scale, so
// text that was shrunk to fit keeps its size after the text replacement reset
// the autofit. Uses SlidesApp because the Slides API cannot re-enable autofit.
export function applyAutofitScales(
  presentation: GoogleAppsScript.Slides.Presentation,
  scales: Map<string, number>
): void {
  scales.forEach((scale, objectId) => {
    if (scale === 1) return;

    try {
      const element = presentation.getPageElementById(objectId);
      if (!element) return;

      const runs = element.asShape().getText().getRuns();
      for (const run of runs) {
        const style = run.getTextStyle();
        const size = style.getFontSize();
        if (size) {
          style.setFontSize(size * scale);
        }
      }
    } catch (_) {
      // skip shapes that are missing or are not shapes (best-effort)
    }
  });
}

function collectAutofitScales(
  elements: GoogleAppsScript.Slides.Schema.PageElement[] | undefined,
  result: Map<string, number>
): void {
  if (!elements) return;

  for (const element of elements) {
    if (element.elementGroup) {
      collectAutofitScales(element.elementGroup.children, result);
      continue;
    }

    if (!element.shape || !element.objectId) continue;

    const fontScale = element.shape.shapeProperties?.autofit?.fontScale;
    if (typeof fontScale === "number" && fontScale !== 1) {
      result.set(element.objectId, fontScale);
    }
  }
}
