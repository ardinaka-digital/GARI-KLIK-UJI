// ============================================================================
// FILE: F_Router.gs (UPGRADED - VIEW WHITELIST VALIDATION & SAFE AJAX ROUTER)
// DESKRIPSI: Entry Point Web App & AJAX Sub-Tab Rendering (GARI-KLIK)
// DEVELOP BY: ArdinakaDigital
// ============================================================================

/**
 * Daftar halaman HTML sub-tab resmi yang diizinkan untuk dirender via AJAX
 */
const ALLOWED_GARI_VIEWS = [
  "V_FormAkad",
  "V_MasterDatabase",
  "V_TemplateBuilder",
  "V_SimulasiALCO",
  "V_DatabaseCIF",
  "V_KluisVault",
  "V_MasterData"
];

/**
 * Function utama me-render antarmuka V_Main.html saat web app diakses
 */
function doGet(e) {
  if (typeof initGariKlikEcosystem === 'function') {
    initGariKlikEcosystem();
  }

  const template = HtmlService.createTemplateFromFile("V_Main");
  template.initialTab = (e && e.parameter && e.parameter.tab) ? String(e.parameter.tab).trim() : "";

  return template.evaluate()
    .setTitle("GARI-KLIK — Digital Office Automation")
    .addMetaTag("viewport", "width=device-width, initial-scale=1")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Function helper untuk memuat tab view secara dinamis via AJAX (client-side loadTab)
 * @param {string} viewName - Nama file HTML view (contoh: 'V_FormAkad', 'V_MasterDatabase')
 */
function renderTab(viewName) {
  try {
    const cleanView = String(viewName || "").trim();
    if (!cleanView) {
      throw new Error("Nama halaman (viewName) kosong.");
    }

    if (ALLOWED_GARI_VIEWS.indexOf(cleanView) === -1) {
      throw new Error("Halaman '" + cleanView + "' tidak terdaftar dalam sistem navigasi.");
    }

    return HtmlService.createHtmlOutputFromFile(cleanView).getContent();
  } catch (err) {
    Logger.log("Error renderTab (" + viewName + "): " + err.message);
    return '<div class="toast-alert toast-warning">' +
             '⚠️ Gagal memuat tampilan <strong>' + String(viewName || "") + '</strong>: ' + err.message +
           '</div>';
  }
}