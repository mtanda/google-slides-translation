// SPDX-FileCopyrightText: 2026 Yoshi Yamaguchi <yoshi.yamaguchi@grafana.com>
// SPDX-License-Identifier: Apache-2.0

import { LANGUAGES, LanguageOption } from "./languages";
import { TranslationResult } from "./types";
import { collectTextRanges } from "./traversal";
import { translateTextRange } from "./formatting";
import { clearCache } from "./translator";
import { captureAutofitScales, applyAutofitScales } from "./autofit";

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

function translateAllSlides(targetLanguage: string): TranslationResult {
  clearCache();

  const presentation = SlidesApp.getActivePresentation();
  const presentationId = presentation.getId();
  const slides = presentation.getSlides();
  let elementsTranslated = 0;
  let slidesTranslated = 0;
  const startTime = Date.now();
  const timeoutMs = 5 * 60 * 1000; // 5 minutes

  // Capture the shrink-to-fit font scale before editing text, then bake it into
  // the font sizes afterwards, so shrunk text does not revert to full size.
  const autofitScales = captureAutofitScales(presentationId);

  try {
    for (const slide of slides) {
      if (Date.now() - startTime > timeoutMs) {
        return {
          success: true,
          slidesTranslated,
          elementsTranslated,
          stoppedAtSlide: slidesTranslated + 1,
          error:
            "Translation stopped due to time limit. " +
            "Translated " + slidesTranslated + " of " + slides.length + " slides. " +
            "Please run again to continue from where it stopped.",
        };
      }

      const textRanges = collectTextRanges(slide);
      for (const textRange of textRanges) {
        translateTextRange(textRange, targetLanguage);
        elementsTranslated++;
      }
      slidesTranslated++;
    }
  } finally {
    applyAutofitScales(presentation, autofitScales);
  }

  return {
    success: true,
    slidesTranslated,
    elementsTranslated,
  };
}

function translateCurrentSlide(targetLanguage: string): TranslationResult {
  clearCache();

  const presentation = SlidesApp.getActivePresentation();
  const selection = presentation.getSelection();
  const currentPage = selection.getCurrentPage();

  if (!currentPage) {
    return {
      success: false,
      slidesTranslated: 0,
      elementsTranslated: 0,
      error: "No slide is currently selected.",
    };
  }

  const slide = currentPage.asSlide();
  const presentationId = presentation.getId();
  const textRanges = collectTextRanges(slide);
  let elementsTranslated = 0;

  // Capture the shrink-to-fit font scale before editing text, then bake it into
  // the font sizes afterwards, so shrunk text does not revert to full size.
  const autofitScales = captureAutofitScales(presentationId, slide.getObjectId());

  try {
    for (const textRange of textRanges) {
      translateTextRange(textRange, targetLanguage);
      elementsTranslated++;
    }
  } finally {
    applyAutofitScales(presentation, autofitScales);
  }

  return {
    success: true,
    slidesTranslated: 1,
    elementsTranslated,
  };
}

// GAS runtime entry points (referenced by menu, triggers, and google.script.run)
const _gasEntryPoints = [
  onOpen,
  onInstall,
  showSidebar,
  getSupportedLanguages,
  translateAllSlides,
  translateCurrentSlide,
];
void _gasEntryPoints;
