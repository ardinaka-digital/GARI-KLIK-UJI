// ============================================================================
// FILE: F_Database.gs (DYNAMIC TEMPLATES & WIZARD SUPPORT)
// DESKRIPSI: Master Database, CIF, Pejabat Dropdown, & Master Template Table
// ============================================================================

/**
 * Inisialisasi/Pastikan Tabel MASTER_TEMPLATES Ada di Spreadsheet (FUNGSI MASTER TERPUSAT)
 */
function ensureMasterTemplatesTable() {
  const db = getOrCreateDatabase();
  let sheet = db.getSheetByName("MASTER_TEMPLATES");
  
  if (!sheet) {
    sheet = db.insertSheet("MASTER_TEMPLATES");
  }
  
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, 6).setValues([["ID_TEMPLATE", "NAMA_DOKUMEN", "KATEGORI_TRANSAKSI", "SKIM_KREDIT", "GOOGLE_DOC_ID", "STATUS"]])
         .setFontWeight("bold")
         .setBackground("#0F172A")
         .setFontColor("#FFFFFF");
    sheet.setFrozenRows(1);

    // Isian Default Awal
    const defaults = [
      ["TPL-001", "Perjanjian Kredit (PK Utama)", "AKAD_KREDIT", "ALL", "", "AKTIF"],
      ["TPL-002", "Surat Pemberitahuan Persetujuan Kredit (SPPK)", "AKAD_KREDIT", "ALL", "", "AKTIF"],
      ["TPL-003", "Form Permohonan Kredit A4", "AKAD_KREDIT", "ALL", "", "AKTIF"],
      ["TPL-004", "Surat Permohonan Roya BPN", "ROYA_PELUNASAN", "ALL", "", "AKTIF"],
      ["TPL-005", "Surat Keterangan Lunas", "ROYA_PELUNASAN", "ALL", "", "AKTIF"],
      ["TPL-006", "Surat Kuasa Membebankan Hak Tanggungan (SKMHT)", "AGUNAN_HT", "ALL", "", "AKTIF"]
    ];
    sheet.getRange(2, 1, defaults.length, 6).setValues(defaults);
  }
  return sheet;
}

/**
 * Mengambil daftar master pejabat untuk opsi Dropdown di Form Akad
 */
function getMasterPejabatOptions() {
  const db = getOrCreateDatabase();
  const sheet = db.getSheetByName("MASTER_PEJABAT");
  
  let pimpinanList = [{ nama: "MARIA PRATHISTA RAHAYU", jabatan: "Pjs Pemimpin Cabang" }];
  let penyeliaList = [
    { nama: "Dedi Setiawan", jabatan: "Penyelia Admin Legal & Kredit" },
    { nama: "Indra Wiguna Y", jabatan: "Penyelia Kredit RMK" },
    { nama: "Fermi Thomas A", jabatan: "Penyelia Kredit Mikro" }
  ];
  let stafList = [
    { nama: "Analis Kredit Pertama", jabatan: "Analis Kredit" },
    { nama: "Staf Administrasi Kredit", jabatan: "Staf ADK" }
  ];

  if (sheet && sheet.getLastRow() > 1) {
    const data = sheet.getDataRange().getValues();
    pimpinanList = []; penyeliaList = []; stafList = [];

    for (let i = 1; i < data.length; i++) {
      if (data[i][1]) pimpinanList.push({ nama: data[i][1], jabatan: data[i][2] || "Pemimpin Cabang" });
      if (data[i][3]) penyeliaList.push({ nama: data[i][3], jabatan: data[i][4] || "Penyelia ADK" });
      if (data[i][5]) penyeliaList.push({ nama: data[i][5], jabatan: data[i][6] || "Penyelia Pemasaran" });
      if (data[i][7]) stafList.push({ nama: data[i][7], jabatan: data[i][8] || "Analis Kredit" });
    }
  }

  return { pimpinan: pimpinanList, penyelia: penyeliaList, staf: stafList };
}

/**
 * Pencarian instan CIF Debitur berdasarkan NIK atau Nama
 */
function searchDebiturCIF(keyword) {
  if (!keyword || String(keyword).trim().length < 3) return null;
  const db = getOrCreateDatabase();
  const sheet = db.getSheetByName("DATABASE_DEBITUR");
  if (!sheet) return null;

  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return null;
  const kw = String(keyword).trim().toLowerCase();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][1]).trim().toLowerCase() === kw || String(data[i][2]).trim().toLowerCase().includes(kw)) {
      return {
        found: true,
        cifId: data[i][0] || "",
        nik: data[i][1] || "",
        nama: data[i][2] || "",
        alamat: data[i][3] || "",
        telp: data[i][4] || "",
        jenisDebitur: data[i][5] || "PERORANGAN",
        namaUsaha: data[i][6] || ""
      };
    }
  }
  return { found: false };
}

/**
 * Menyimpan / memperbarui log pencairan kredit ke Master Sheet
 */
function saveRealisasiTransaction(payload) {
  try {
    const db = getOrCreateDatabase();
    const sCIF = db.getSheetByName("DATABASE_DEBITUR");
    const dataCIF = sCIF.getDataRange().getValues();
    let existingIndex = -1;

    for (let i = 1; i < dataCIF.length; i++) {
      if (String(dataCIF[i][1]).trim() === String(payload.nik).trim()) {
        existingIndex = i + 1;
        break;
      }
    }

    if (existingIndex > 0) {
      sCIF.getRange(existingIndex, 3, 1, 5).setValues([[payload.namaDebitur, payload.alamat, payload.noTelp, payload.jenisDebitur, payload.namaUsaha]]);
    } else {
      sCIF.appendRow(["CIF-" + new Date().getTime(), payload.nik, payload.namaDebitur, payload.alamat, payload.noTelp, payload.jenisDebitur, payload.namaUsaha, new Date()]);
    }

    const sReal = db.getSheetByName("REGISTER_REALISASI");
    sReal.appendRow([
      payload.noPk || ("PK-199/" + new Date().getFullYear() + "/TEMP"),
      new Date(),
      payload.nik,
      payload.namaDebitur,
      payload.skimKredit,
      payload.plafon,
      payload.tenor,
      payload.sukuBunga + "%",
      payload.aoPengelola || "SYSTEM_ADK",
      payload.totalBiaya || 0,
      "REALISASI"
    ]);

    if (payload.jenisAgunan && payload.jenisAgunan !== 'NONE') {
      const sKluis = db.getSheetByName("REGISTER_KLUIS");
      sKluis.appendRow(["KL-" + new Date().getTime(), payload.noPk || "-", payload.namaDebitur, payload.jenisAgunan, payload.noDokumenAgunan || "-", payload.atasNamaAgunan || payload.namaDebitur, "BELUM_SET", new Date(), "TERSIMPAN_DI_KLUIS"]);
    }

    return { success: true, message: "Pencatatan realisasi berhasil." };
  } catch (e) {
    return { success: false, message: "Gagal mencatat: " + e.message };
  }
}

function saveTemplateConfig(cfg) {
  const props = PropertiesService.getScriptProperties();
  props.setProperty("NAMA_CABANG_DEFAULT", cfg.namaCabang || "Cabang Batam (Code 199)");
  props.setProperty("LOGO_CABANG_ID", cfg.logoId || "");
  return { success: true, message: "Pengaturan tersimpan!" };
}

function getTemplateConfig() {
  const props = PropertiesService.getScriptProperties();
  return {
    namaCabang: props.getProperty("NAMA_CABANG_DEFAULT") || "Cabang Batam (Code 199)",
    logoId: props.getProperty("LOGO_CABANG_ID") || ""
  };
}