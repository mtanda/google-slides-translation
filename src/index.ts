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
  const html = HtmlService.createHtmlOutputFromFile("sidebar")
    .setTitle("Slides Translator");
  SlidesApp.getUi().showSidebar(html);
}
