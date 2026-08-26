function doGet() {
  return HtmlService.createTemplateFromFile("frontend/index")
    .evaluate()
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag(
      "viewport",
      "width=device-width,user-scalable=no,initial-scale=1,maximum-scale=1,minimum-scale=1"
    )
    .setTitle("Control de stock de celulares");
}

function include(ruta) {
  return HtmlService.createHtmlOutputFromFile(ruta).getContent();
}
