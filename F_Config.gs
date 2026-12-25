// ============================================================================
// FILE: F_Config.gs (UPGRADED - MASTER DATABASE AKAD & PLAIN TEXT NIK GUARD)
// DESKRIPSI: Setup Otomatis Folder Drive, Sub-Folder, & Master Spreadsheet
// ============================================================================

const CONFIG = {
  APP_NAME: "GARI-KLIK",
  APP_LONG_NAME: "Gerakan Administrasi Rapi Instan Kelola Laporan Informasi Kantor",
  ROOT_FOLDER_NAME: "GARI-KLIK [MASTER SYSTEM ADK]"
};

function initGariKlikEcosystem() {
  const props = PropertiesService.getScriptProperties();
  let rootFolderId = props.getProperty("GARI_KLIK_ROOT_ID");
  let rootFolder;

  if (rootFolderId) {
    try {
      rootFolder = DriveApp.getFolderById(rootFolderId);
      if (rootFolder.isTrashed()) throw new Error("Root folder trashed");
    } catch (e) {
      rootFolder = DriveApp.createFolder(CONFIG.ROOT_FOLDER_NAME);
      props.setProperty("GARI_KLIK_ROOT_ID", rootFolder.getId());
    }
  } else {
    rootFolder = DriveApp.createFolder(CONFIG.ROOT_FOLDER_NAME);
    props.setProperty("GARI_KLIK_ROOT_ID", rootFolder.getId());
  }

  // DAFTAR SUB-FOLDER MASTER GARI-KLIK
  const subFolders = [
    { key: "FOLDER_TEMPLATES_ID", name: "01_MASTER_TEMPLATES_DOCS" },
    { key: "FOLDER_LOGOS_ID", name: "02_DATABASE_LOGO_PERUSAHAAN" },
    { key: "FOLDER_KLUIS_ID", name: "03_LABEL_AGUNAN_KLUIS" },
    { key: "FOLDER_TEMP_ID", name: "04_TEMP_BUFFER_CLEANUP" },
    { key: "FOLDER_OUTPUT_ID", name: "05_OUTPUT_DOKUMEN_AKAD" }
  ];

  subFolders.forEach(sub => {
    let subId = props.getProperty(sub.key);
    let subFolder;
    if (subId) {
      try {
        subFolder = DriveApp.getFolderById(subId);
        if (subFolder.isTrashed()) throw new Error("Subfolder trashed");
      } catch (e) {
        subFolder = null;
      }
    }
    if (!subFolder) {
      const existing = rootFolder.getFoldersByName(sub.name);
      subFolder = existing.hasNext() ? existing.next() : rootFolder.createFolder(sub.name);
      props.setProperty(sub.key, subFolder.getId());
    }
  });

  let dbId = props.getProperty("GARI_KLIK_DB_ID");
  let dbSs;
  if (dbId) {
    try {
      dbSs = SpreadsheetApp.openById(dbId);
    } catch (e) {
      dbSs = null;
    }
  }

  if (!dbSs) {
    const newSs = SpreadsheetApp.create("GARI_KLIK_DATABASE_MASTER_2026");
    dbId = newSs.getId();
    
    const ssFile = DriveApp.getFileById(dbId);
    ssFile.moveTo(rootFolder);
    
    props.setProperty("GARI_KLIK_DB_ID", dbId);
    setupDatabaseTables(newSs);
  } else {
    // Pastikan tabel baru (seperti MASTER_DATABASE_AKAD) otomatis dibuat pada database lama
    setupDatabaseTables(dbSs);
  }

  return dbId;
}

function getOrCreateDatabase() {
  return SpreadsheetApp.openById(initGariKlikEcosystem());
}

function setupDatabaseTables(ss) {
  const tables = [
    {
      name: "DATABASE_DEBITUR",
      headers: ["CIF_ID", "NIK", "NAMA_DEBITUR", "ALAMAT", "NO_TELP", "JENIS_DEBITUR", "NAMA_USAHA", "CREATED_AT"],
      textCols: ["B:B", "E:E", "H:H"]
    },
    {
      name: "REGISTER_REALISASI",
      headers: ["NO_PK", "TGL_REALISASI", "NIK_DEBITUR", "NAMA_DEBITUR", "SKIM_KREDIT", "PLAFON", "TENOR", "SUKU_BUNGA", "AO_PENGELOLA", "TOTAL_BIAYA", "STATUS"],
      textCols: ["A:C"]
    },
    {
      name: "REGISTER_KLUIS",
      headers: ["ID_KLUIS", "NO_PK", "NAMA_DEBITUR", "JENIS_AGUNAN", "NO_DOKUMEN_AGUNAN", "ATAS_NAMA", "LOKASI_RAK_MAP", "TGL_MASUK", "STATUS_KEBERADAAN"],
      textCols: ["A:B", "E:E", "H:H"]
    },
    {
      name: "MASTER_PEJABAT",
      headers: ["KODE_SKIM", "NAMA_PIMPINAN", "JABATAN_PIMPINAN", "NAMA_ADK", "JABATAN_ADK", "NAMA_PEMASARAN", "JABATAN_PEMASARAN", "NAMA_ANALIS", "JABATAN_ANALIS"],
      textCols: []
    },
    {
      name: "LOG_PINJAM_FILE",
      headers: ["LOG_ID", "NO_PK", "NAMA_DEBITUR", "JENIS_FILE", "TGL_PINJAM", "PEMINJAM", "KEPERLUAN", "TGL_KEMBALI", "PETUGAS_ADK"],
      textCols: ["A:B", "E:E", "H:H"]
    },
    {
      name: "MASTER_DATABASE_AKAD",
      headers: [
        "ID_RECORD", "TANGGAL_SIMPAN", "TANGGAL_UPDATE", "USER_ID",
        "NIK_DEBITUR", "NAMA_DEBITUR", "JENIS_DEBITUR", "NAMA_USAHA",
        "NO_PK", "NO_SPPK", "KATEGORI_TRANSAKSI", "SKIM_KREDIT",
        "PLAFON", "TENOR", "SUKU_BUNGA", "JUMLAH_DOKUMEN",
        "SELECTED_DOC_IDS_JSON", "FORM_PAYLOAD_JSON"
      ],
      textCols: ["B:C", "E:E", "I:J"]
    }
  ];
  
  tables.forEach(table => {
    let sheet = ss.getSheetByName(table.name);
    if (!sheet) {
      sheet = ss.insertSheet(table.name);
    }
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, table.headers.length).setValues([table.headers])
           .setFontWeight("bold")
           .setBackground("#0F172A")
           .setFontColor("#FFFFFF");
      sheet.setFrozenRows(1);
    }
    if (table.textCols && table.textCols.length > 0) {
      table.textCols.forEach(colRange => {
        sheet.getRange(colRange).setNumberFormat("@");
      });
    }
  });

  const defaultSheet = ss.getSheetByName("Sheet1") || ss.getSheetByName("Lembar1");
  if (defaultSheet && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }
}