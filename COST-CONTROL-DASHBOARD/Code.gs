/**
 * ============================================================================
 * COST CONTROL DASHBOARD — MAIN ENTRYPOINT
 * ============================================================================
 * Entrypoint tunggal Google Apps Script untuk menyajikan Dashboard terintegrasi.
 */

function doGet(e) {
  var tpl = HtmlService.createTemplateFromFile('Views/Index');
  tpl.initialTool = resolveDashboardPage_(e && e.parameter ? e.parameter.tool : 'dashboard');
  return tpl
    .evaluate()
    .setTitle(DASHBOARD_CONFIG.appName + ' — ' + DASHBOARD_CONFIG.appSubtitle)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
