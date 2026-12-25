// ============================================================================
// FILE: F_MasterDatabaseHelper.gs
// DESKRIPSI: Manajemen Penyimpanan, Pembaruan (Overwrite), Duplikasi, &
//            Pemanggilan Ulang Data Pengisian Form Akad ke Master Database.
// ============================================================================

var SHEET_MASTER_DB_AKAD = "MASTER_DATABASE_AKAD";
var MASTER_SPREADSHEET_NAME = "GARI_KLIK_DATABASE_MASTER_2026";

/**
 * Helper internal untuk mendapatkan Spreadsheet Master Gari Klik
 */
function _getGariMasterSpreadsheet() {
  if (typeof getOrCreateDatabase === 'function') {
    return getOrCreateDatabase();
  }
  var props = PropertiesService.getScriptProperties();
  var dbId = props.getProperty("GARI_KLIK_DB_ID");
  if (dbId) {
    try { return SpreadsheetApp.openById(dbId); } catch (e) {}
  }
  var files = DriveApp.getFilesByName(MASTER_SPREADSHEET_NAME);
  if (files.hasNext()) {
    return SpreadsheetApp.openById(files.next().getId());
  }
  throw new Error("Spreadsheet Master '" + MASTER_SPREADSHEET_NAME + "' tidak ditemukan.");
}

/**
 * Helper memastikan sheet MASTER_DATABASE_AKAD tersedia beserta header kolomnya
 */
function _ensureMasterDatabaseAkadSheet() {
  var ss = _getGariMasterSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_MASTER_DB_AKAD);

  var headers = [
    "ID_RECORD",
    "TANGGAL_SIMPAN",
    "TANGGAL_UPDATE",
    "USER_ID",
    "NIK_DEBITUR",
    "NAMA_DEBITUR",
    "JENIS_DEBITUR",
    "NAMA_USAHA",
    "NO_PK",
    "NO_SPPK",
    "KATEGORI_TRANSAKSI",
    "SKIM_KREDIT",
    "PLAFON",
    "TENOR",
    "SUKU_BUNGA",
    "JUMLAH_DOKUMEN",
    "SELECTED_DOC_IDS_JSON",
    "FORM_PAYLOAD_JSON"
  ];

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_MASTER_DB_AKAD);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground("#0F172A")
      .setFontColor("#FFFFFF")
      .setFontWeight("bold");
    sheet.setFrozenRows(1);
    // Kunci kolom Tanggal, NIK, No PK, dan No SPPK sebagai Plain Text agar 16 digit NIK tidak berubah
    sheet.getRange("B:C").setNumberFormat("@");
    sheet.getRange("E:E").setNumberFormat("@");
    sheet.getRange("I:J").setNumberFormat("@");
  }
  return sheet;
}

/**
 * Mengambil seluruh daftar record tersimpan di Master Database Akad (urut terbaru)
 */
function getAllMasterDatabaseAkad() {
  try {
    var sheet = _ensureMasterDatabaseAkadSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return { success: true, records: [] };
    }

    var range = sheet.getRange(2, 1, lastRow - 1, 18);
    var rawData = range.getValues();
    var dispData = range.getDisplayValues();
    var records = [];

    for (var i = rawData.length - 1; i >= 0; i--) {
      var rawRow = rawData[i];
      var dispRow = dispData[i];
      if (!dispRow[0]) continue;

      var docIds = [];
      var formPayload = {};
      try { docIds = JSON.parse(rawRow[16] || "[]"); } catch (e) { docIds = []; }
      try { formPayload = JSON.parse(rawRow[17] || "{}"); } catch (e) { formPayload = {}; }

      records.push({
        idRecord: String(dispRow[0]),
        tanggalSimpan: String(dispRow[1]),
        tanggalUpdate: String(dispRow[2]),
        userId: String(dispRow[3]),
        nik: String(dispRow[4]),
        namaDebitur: String(dispRow[5]),
        jenisDebitur: String(dispRow[6]),
        namaUsaha: String(dispRow[7]),
        noPk: String(dispRow[8]),
        noSppk: String(dispRow[9]),
        kategori: String(dispRow[10]),
        skim: String(dispRow[11]),
        plafon: Number(rawRow[12]) || 0,
        tenor: Number(rawRow[13]) || 0,
        sukuBunga: Number(rawRow[14]) || 0,
        jumlahDokumen: Number(rawRow[15]) || docIds.length,
        selectedDocIds: docIds,
        formData: formPayload
      });
    }

    return { success: true, records: records };
  } catch (err) {
    return { success: false, message: "Gagal membaca Master Database: " + err.message, records: [] };
  }
}

/**
 * Mengecek apakah sudah ada record dengan NIK atau No. PK yang sama di Master Database
 */
function checkDuplicateMasterAkad(nik, noPk, excludeRecordId) {
  try {
    var sheet = _ensureMasterDatabaseAkadSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { exists: false };

    var cleanNik = String(nik || "").trim();
    var cleanPk = String(noPk || "").trim().toUpperCase();
    var data = sheet.getRange(2, 1, lastRow - 1, 10).getDisplayValues();

    for (var i = data.length - 1; i >= 0; i--) {
      var rowId = String(data[i][0] || "").trim();
      if (excludeRecordId && rowId === excludeRecordId) continue;

      var rowNik = String(data[i][4] || "").trim();
      var rowNama = String(data[i][5] || "").trim();
      var rowPk = String(data[i][8] || "").trim().toUpperCase();
      var rowUpdated = String(data[i][2] || "");

      var nikMatch = cleanNik.length >= 6 && cleanNik !== "0000000000000000" && rowNik === cleanNik;
      var pkMatch = cleanPk.length >= 3 && cleanPk !== "-" && rowPk === cleanPk;

      if (nikMatch || pkMatch) {
        return {
          exists: true,
          matchedRecordId: rowId,
          matchedNama: rowNama,
          matchedNik: rowNik,
          matchedNoPk: data[i][8] || "-",
          matchedUpdated: rowUpdated,
          matchReason: pkMatch ? "Nomor PK sama" : "NIK Debitur sama"
        };
      }
    }

    return { exists: false };
  } catch (err) {
    return { exists: false, error: err.message };
  }
}

/**
 * Menyimpan record baru atau menimpa (overwrite) record lama di Master Database Akad
 * payload.saveMode: "NEW" | "OVERWRITE"
 * payload.targetRecordId: ID_RECORD yang akan ditimpa jika saveMode === "OVERWRITE"
 */
function saveOrUpdateMasterDatabaseAkad(payload) {
  try {
    var sheet = _ensureMasterDatabaseAkadSheet();
    var nowStr = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
    var saveMode = (payload.saveMode || "NEW").toUpperCase();
    var targetId = String(payload.targetRecordId || "").trim();

    var selectedDocIds = payload.selectedDocIds || [];
    var formData = payload.formData || {};

    var rowValues = [
      "", // ID_RECORD diisi di bawah
      nowStr, // TANGGAL_SIMPAN
      nowStr, // TANGGAL_UPDATE
      payload.userId || "GARI_USER",
      String(payload.nik || "").trim(),
      String(payload.namaDebitur || "DEBITUR").trim(),
      String(payload.jenisDebitur || "PERORANGAN").trim(),
      String(payload.namaUsaha || "").trim(),
      String(payload.noPk || "").trim(),
      String(payload.noSppk || "").trim(),
      String(payload.kategori || "ALL").trim(),
      String(payload.skim || "ALL").trim(),
      Number(payload.plafon) || 0,
      Number(payload.tenor) || 0,
      Number(payload.sukuBunga) || 0,
      selectedDocIds.length,
      JSON.stringify(selectedDocIds),
      JSON.stringify(formData)
    ];

    if (saveMode === "OVERWRITE" && targetId) {
      var lastRow = sheet.getLastRow();
      if (lastRow > 1) {
        var ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
        for (var i = 0; i < ids.length; i++) {
          if (String(ids[i][0]).trim() === targetId) {
            var rowIndex = i + 2;
            var originalCreated = sheet.getRange(rowIndex, 2).getDisplayValue() || nowStr;
            rowValues[0] = targetId;
            rowValues[1] = originalCreated;
            rowValues[2] = nowStr;
            var targetRange = sheet.getRange(rowIndex, 1, 1, rowValues.length);
            targetRange.setValues([rowValues]);
            sheet.getRange(rowIndex, 5).setNumberFormat("@");

            return {
              success: true,
              mode: "OVERWRITE",
              idRecord: targetId,
              message: "Data Master Database (" + rowValues[5] + ") berhasil diperbarui/ditimpa!"
            };
          }
        }
      }
    }

    // Mode NEW (atau fallback jika targetId tidak ditemukan)
    var newId = "DB-AKAD-" + new Date().getTime();
    rowValues[0] = newId;
    var nextRow = sheet.getLastRow() + 1;
    var newRange = sheet.getRange(nextRow, 1, 1, rowValues.length);
    newRange.setValues([rowValues]);
    sheet.getRange(nextRow, 5).setNumberFormat("@");

    return {
      success: true,
      mode: "NEW",
      idRecord: newId,
      message: "Data pengisian baru (" + rowValues[5] + ") berhasil disimpan ke Master Database!"
    };
  } catch (err) {
    return {
      success: false,
      message: "Gagal menyimpan ke Master Database: " + err.message
    };
  }
}

/**
 * Menghapus record tertentu dari Master Database Akad
 */
function deleteMasterDatabaseAkad(idRecord) {
  try {
    var sheet = _ensureMasterDatabaseAkadSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: false, message: "Database kosong." };

    var ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]).trim() === String(idRecord).trim()) {
        sheet.deleteRow(i + 2);
        return { success: true, message: "Data berhasil dihapus dari Master Database." };
      }
    }
    return { success: false, message: "ID Record tidak ditemukan." };
  } catch (err) {
    return { success: false, message: "Error hapus data: " + err.message };
  }
}