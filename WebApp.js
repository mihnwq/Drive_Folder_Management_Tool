function doGet() 
{
  return HtmlService.createHtmlOutputFromFile('page')
      .setTitle('Drive Manager')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
