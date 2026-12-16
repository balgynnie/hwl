// hwl - web app entry

function doGet(e) {
  const page = e && e.parameter && e.parameter.page === 'check' ? 'check' : 'index';
  return HtmlService.createTemplateFromFile(page).evaluate()
    .setTitle('hwl')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, viewport-fit=cover')
    .addMetaTag('apple-mobile-web-app-capable', 'yes')
    .addMetaTag('mobile-web-app-capable', 'yes');
}

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}
