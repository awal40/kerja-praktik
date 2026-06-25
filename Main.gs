// Main web entry point for Apps Script HTML templating.
function include(filename) {
  return HtmlService.createTemplateFromFile(filename).evaluate().getContent();
}

function doGet(e) {
  if (e && e.parameter && e.parameter.verify) {
    return _renderCutiVerification_(e);
  }

  return HtmlService
    .createTemplateFromFile('index')
    .evaluate()
    .setTitle('Sistem Kepegawaian BRMP')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
