import { LANGUAGES, LanguageOption } from "./languages";
import { TranslationResult } from "./types";
import { collectTextRanges } from "./traversal";
import { translateTextRange } from "./formatting";
import { clearCache } from "./translator";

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
  const slides = presentation.getSlides();
  let elementsTranslated = 0;

  for (const slide of slides) {
    const textRanges = collectTextRanges(slide);
    for (const textRange of textRanges) {
      translateTextRange(textRange, targetLanguage);
      elementsTranslated++;
    }
  }

  return {
    success: true,
    slidesTranslated: slides.length,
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
  const textRanges = collectTextRanges(slide);
  let elementsTranslated = 0;

  for (const textRange of textRanges) {
    translateTextRange(textRange, targetLanguage);
    elementsTranslated++;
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
