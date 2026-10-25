function doGet() {
  return HtmlService
    .createHtmlOutputFromFile('page')
    .setTitle('Drive Manager')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}