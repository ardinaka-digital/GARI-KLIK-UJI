// ============================================================================
// FILE: F_TemplateBuilder.gs (STREAMLINED NATIVE GOOGLE DOCS ENGINE)
// DESKRIPSI: Backend Apps Script untuk Pengelolaan Template Native Google Docs
//            dengan Auto-Save Katalog Master, Overwrite Auto-Delete, & Scan Drive Unregistered
// ============================================================================

function getGlobalTagDictionary() {
  const props = PropertiesService.getScriptProperties();
  const categorizedDefaults = {
    identitas: ["NAMA_DEBITUR", "NIK_DEBITUR", "ALAMAT_DEBITUR", "NO_TELP", "NAMA_USAHA", "JENIS_DEBITUR"],
    nominal: ["PLAFON_TEXT", "PLAFON_TERBILANG", "SUKU_BUNGA", "TENOR_BULAN", "NOMINAL_ANGSURAN", "TOTAL_BIAYA_KREDIT", "NO_PK", "NO_SPPK"],
    agunan: ["PEMILIK_AGUNAN", "ATAS_NAMA_AGUNAN", "NO_AGUNAN", "NO_SERTIFIKAT", "JENIS_AGUNAN", "NAMA_PENJAMIN"],
    internal: ["PEMIMPIN_CABANG", "NAMA_PIMPINAN", "JABATAN_PIMPINAN", "PENYELIA_ADK", "NAMA_ADK", "JABATAN_ADK", "NAMA_RMK", "JABATAN_RMK", "NAMA_MIKRO", "JABATAN_MIKRO"]
  };

  const customTagsJson = props.getProperty("GLOBAL_CUSTOM_TAGS");
  let customTags = [];
  if (customTagsJson) {
    try { customTags = JSON.parse(customTagsJson); } catch (e) {}
  }

  return { categorized: categorizedDefaults, custom: customTags };
}

function registerNewCustomTag(newTagKey) {
  if (!newTagKey) return getGlobalTagDictionary();
  const cleanTag = String(newTagKey).trim().toUpperCase().replace(/[^A-Z0-9_]/g, "");
  const props = PropertiesService.getScriptProperties();
  const dict = getGlobalTagDictionary();
  let customList = dict.custom;
  
  const isDefault = Object.values(dict.categorized).some(arr => arr.includes(cleanTag));
  if (!isDefault && !customList.includes(cleanTag)) {
    customList.push(cleanTag);
    props.setProperty("GLOBAL_CUSTOM_TAGS", JSON.stringify(customList));
  }
  return getGlobalTagDictionary();
}

function deleteCustomTag(tagKey) {
  const props = PropertiesService.getScriptProperties();
  const dict = getGlobalTagDictionary();
  let customList = dict.custom.filter(t => t !== tagKey);
  props.setProperty("GLOBAL_CUSTOM_TAGS", JSON.stringify(customList));
  return { success: true, message: "Tag {{" + tagKey + "}} dihapus dari memori.", dictionary: getGlobalTagDictionary() };
}

// ==========================================
// PENGELOLAAN MASTER KATEGORI TRANSAKSI
// ==========================================
function getMasterCategories() {
  const props = PropertiesService.getScriptProperties();
  const defaultCategories = [
    { id: "AKAD_KREDIT", label: "📝 Akad Kredit / Pencairan Baru" },
    { id: "ROYA_PELUNASAN", label: "🔓 Pelunasan / Permohonan Roya BPN" },
    { id: "AGUNAN_HT", label: "🏠 Pengikatan Agunan / SKMHT / APHT" },
    { id: "SURAT_KETERANGAN", label: "📄 Surat Keterangan / Administrasi" }
  ];

  const customJson = props.getProperty("DYNAMIC_CATEGORIES");
  if (customJson) {
    try { return JSON.parse(customJson); } catch (e) {}
  }
  props.setProperty("DYNAMIC_CATEGORIES", JSON.stringify(defaultCategories));
  return defaultCategories;
}

function saveMasterCategoryItem(catId, catLabel) {
  if (!catLabel) return getMasterCategories();
  const categories = getMasterCategories();
  let existing = categories.find(c => c.id === catId);
  if (existing) {
    existing.label = catLabel;
  } else {
    const newId = "CAT_" + new Date().getTime();
    categories.push({ id: newId, label: catLabel });
  }
  PropertiesService.getScriptProperties().setProperty("DYNAMIC_CATEGORIES", JSON.stringify(categories));
  return categories;
}

function deleteMasterCategoryItem(catId) {
  let categories = getMasterCategories();
  categories = categories.filter(c => c.id !== catId);
  PropertiesService.getScriptProperties().setProperty("DYNAMIC_CATEGORIES", JSON.stringify(categories));
  return categories;
}

// ==========================================
// PENGELOLAAN MASTER SKIM KREDIT
// ==========================================
function getMasterSkimList() {
  const props = PropertiesService.getScriptProperties();
  const defaultSkims = [
    { id: "ALL", name: "Semua Skim Kredit (ALL)", status: "AKTIF" },
    { id: "JATIM_MIKRO", name: "Jatim Mikro / KUM Jatim", status: "AKTIF" },
    { id: "KUR", name: "Kredit Usaha Rakyat (KUR)", status: "AKTIF" },
    { id: "RETAIL", name: "Kredit Retail / Komersial", status: "AKTIF" },
    { id: "KORPORASI", name: "Kredit KorporASI & Menengah", status: "AKTIF" }
  ];

  const customJson = props.getProperty("DYNAMIC_SKIMS");
  if (customJson) {
    try { return JSON.parse(customJson); } catch (e) {}
  }
  props.setProperty("DYNAMIC_SKIMS", JSON.stringify(defaultSkims));
  return defaultSkims;
}

function saveMasterSkimItem(skimId, skimName) {
  if (!skimName) return getMasterSkimList();
  const skims = getMasterSkimList();
  let existing = skims.find(s => s.id === skimId);
  if (existing) {
    existing.name = skimName;
  } else {
    const newId = "SKIM_" + new Date().getTime();
    skims.push({ id: newId, name: skimName, status: "AKTIF" });
  }
  PropertiesService.getScriptProperties().setProperty("DYNAMIC_SKIMS", JSON.stringify(skims));
  return skims;
}

function deleteMasterSkimItem(skimId) {
  let skims = getMasterSkimList();
  skims = skims.filter(s => s.id !== skimId);
  PropertiesService.getScriptProperties().setProperty("DYNAMIC_SKIMS", JSON.stringify(skims));
  return skims;
}

// ==========================================
// KATALOG TEMPLATE GOOGLE DOCS & EDITING
// ==========================================
function getAllMasterTemplates() {
  if (typeof ensureMasterTemplatesTable === 'function') ensureMasterTemplatesTable();
  const db = getOrCreateDatabase();
  const sheet = db.getSheetByName("MASTER_TEMPLATES");
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  const results = [];
  if (data.length <= 1) return results;

  // MAP PENTERJEMAH ID KE LABEL & NAMA
  const categories = getMasterCategories();
  const catMap = {};
  categories.forEach(c => { catMap[c.id] = c.label; });

  const skims = getMasterSkimList();
  const skimMap = {};
  skims.forEach(s => { skimMap[s.id] = s.name; });

  for (let i = 1; i < data.length; i++) {
    const rawCat = String(data[i][2] || "").trim();
    const rawSkim = String(data[i][3] || "").trim();

    // Terjemahkan ID ke Label / Nama (Gunakan label jika ada, jika tidak pakai ID)
    const mappedCats = rawCat ? rawCat.split(',').map(id => catMap[id.trim()] || id.trim()).join(',') : '';
    const mappedSkims = rawSkim ? rawSkim.split(',').map(id => skimMap[id.trim()] || id.trim()).join(',') : '';

    results.push({
      id: String(data[i][0] || "").trim(),
      nama: String(data[i][1] || "").trim(),
      kategori: mappedCats,
      kategoriRaw: rawCat,
      skim: mappedSkims,
      skimRaw: rawSkim,
      docId: String(data[i][4] || "").trim(),
      status: String(data[i][5] || "AKTIF").trim()
    });
  }
  return results;
}

function loadTemplateForEditing(docId) {
  try {
    if (!docId) return { success: false, message: "Doc ID tidak valid!" };

    try {
      DriveApp.getFileById(docId).setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT);
    } catch (eShare) {
      Logger.log("Info Share Permission: " + eShare.message);
    }

    const doc = DocumentApp.openById(docId);
    const text = doc.getBody().getText();

    if (typeof ensureMasterTemplatesTable === 'function') ensureMasterTemplatesTable();
    const db = getOrCreateDatabase();
    const sheet = db.getSheetByName("MASTER_TEMPLATES");
    const data = sheet.getDataRange().getValues();
    let meta = { id: "", nama: "", kategori: "AKAD_KREDIT", skim: "ALL" };

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][4]).trim() === docId) {
        meta.id = String(data[i][0] || "").trim();
        meta.nama = data[i][1];
        meta.kategori = data[i][2]; // Menggunakan ID mentah untuk checklist selector
        meta.skim = data[i][3];     // Menggunakan ID mentah untuk checklist selector
        break;
      }
    }

    const detectedTags = extractTagsFromText(text);
    detectedTags.forEach(t => registerNewCustomTag(t));

    return {
      success: true,
      docId: docId,
      embedUrl: `https://docs.google.com/document/d/${docId}/edit?usp=sharing`,
      meta: meta,
      detectedTags: detectedTags,
      allMemoryTags: getGlobalTagDictionary(),
      allCategories: getMasterCategories(),
      allSkims: getMasterSkimList(),
      message: "Template '" + meta.nama + "' siap diedit!"
    };
  } catch (e) {
    return { success: false, message: "Gagal memuat template: " + e.message };
  }
}

// ============================================================================
// UPLOAD & KONVERSI WORD (.DOCX / .DOC / .RTF) DENGAN AUTO-SAVE OTOMATIS
// ============================================================================
function uploadAndConvertDocx(fileData) {
  try {
    if (!fileData || !fileData.base64Content) throw new Error("Data file kosong.");

    const props = PropertiesService.getScriptProperties();
    let templateFolderId = props.getProperty("FOLDER_TEMPLATES_ID");
    if (!templateFolderId && typeof initGariKlikEcosystem === "function") {
      initGariKlikEcosystem();
      templateFolderId = props.getProperty("FOLDER_TEMPLATES_ID");
    }

    const fileName = fileData.fileName || "template.docx";
    const lowerFileName = fileName.toLowerCase();
    const docTitle = "[MASTER_TEMPLATE] " + fileName.replace(/\.[^/.]+$/, "");
    const bytes = Utilities.base64Decode(fileData.base64Content);
    const replaceDocId = fileData.replaceDocId ? String(fileData.replaceDocId).trim() : "";

    let sourceMimeType = fileData.mimeType || "";
    if (lowerFileName.endsWith(".doc") || lowerFileName.endsWith(".dot")) {
      sourceMimeType = "application/msword";
    } else if (lowerFileName.endsWith(".docx")) {
      sourceMimeType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    } else if (lowerFileName.endsWith(".docm")) {
      sourceMimeType = "application/vnd.ms-word.document.macroenabled.12";
    } else if (lowerFileName.endsWith(".dotx")) {
      sourceMimeType = "application/vnd.openxmlformats-officedocument.wordprocessingml.template";
    } else if (lowerFileName.endsWith(".rtf")) {
      sourceMimeType = "application/rtf";
    } else if (lowerFileName.endsWith(".odt")) {
      sourceMimeType = "application/vnd.oasis.opendocument.text";
    } else if (lowerFileName.endsWith(".txt")) {
      sourceMimeType = "text/plain";
    } else if (lowerFileName.endsWith(".html") || lowerFileName.endsWith(".htm")) {
      sourceMimeType = "text/html";
    }

    if (!sourceMimeType) {
      sourceMimeType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    }

    if (typeof Drive === 'undefined' || !Drive.Files || !Drive.Files.insert) {
      throw new Error("Layanan Drive API v2 belum diaktifkan di Services (+). Buka Services (+) -> Tambahkan Drive API.");
    }

    let docId = "";
    let lastError = null;

    // --- TAHAP 1: Direct Conversion ---
    try {
      const blob = Utilities.newBlob(bytes, sourceMimeType, fileName);
      const resource = { title: docTitle };
      if (templateFolderId) resource.parents = [{ id: templateFolderId }];
      const converted = Drive.Files.insert(resource, blob, { convert: true });
      docId = converted.id;
    } catch (e1) {
      lastError = e1;

      // --- TAHAP 2: Octet Stream Conversion ---
      try {
        const blobOctet = Utilities.newBlob(bytes, "application/octet-stream", fileName);
        const resource = { title: docTitle };
        if (templateFolderId) resource.parents = [{ id: templateFolderId }];
        const converted = Drive.Files.insert(resource, blobOctet, { convert: true });
        docId = converted.id;
      } catch (e2) {
        lastError = e2;

        // --- TAHAP 3: Temporary Copy Conversion ---
        try {
          const rawBlob = Utilities.newBlob(bytes, sourceMimeType, fileName);
          const tempFile = DriveApp.createFile(rawBlob);
          const tempFileId = tempFile.getId();

          const copyResource = {
            title: docTitle,
            mimeType: "application/vnd.google-apps.document"
          };
          if (templateFolderId) copyResource.parents = [{ id: templateFolderId }];

          const convertedCopy = Drive.Files.copy(copyResource, tempFileId, { convert: true });
          docId = convertedCopy.id;

          try {
            if (typeof Drive !== 'undefined' && Drive.Files && Drive.Files.remove) {
              Drive.Files.remove(tempFileId);
            } else {
              DriveApp.getFileById(tempFileId).setTrashed(true);
            }
          } catch (eTrash) {}
        } catch (e3) {
          lastError = e3;
          throw new Error("Gagal mengonversi file Word. Pastikan upload menggunakan Word versi terbaru (.docx) atau buka file di Microsoft Word lalu simpan ulang sebagai (.docx / .rtf), kemudian upload ulang.");
        }
      }
    }

    // =========================================================================
    // OTOMATIS SIMPAN KE KATALOG SPREADSHEET & PENANGANAN OVERWRITE DOKUMEN LAMA
    // =========================================================================
    const rawDocName = fileName.replace(/\.[^/.]+$/, "");

    if (replaceDocId && replaceDocId !== docId) {
      try {
        if (typeof Drive !== 'undefined' && Drive.Files && Drive.Files.remove) {
          Drive.Files.remove(replaceDocId);
        } else {
          DriveApp.getFileById(replaceDocId).setTrashed(true);
        }
      } catch (eReplaceDrive) {
        Logger.log("Peringatan Hapus File Lama Drive: " + eReplaceDrive.message);
      }

      try {
        if (typeof ensureMasterTemplatesTable === 'function') ensureMasterTemplatesTable();
        const db = getOrCreateDatabase();
        const sheet = db.getSheetByName("MASTER_TEMPLATES");
        if (sheet) {
          const data = sheet.getDataRange().getValues();
          let updated = false;
          for (let i = 1; i < data.length; i++) {
            if (String(data[i][4]).trim() === replaceDocId) {
              sheet.getRange(i + 1, 5).setValue(docId);
              updated = true;
              break;
            }
          }
          if (!updated) {
            saveTemplateToMasterCatalog({
              docId: docId,
              namaDokumen: rawDocName,
              kategori: "AKAD_KREDIT",
              skim: "ALL"
            });
          }
        }
      } catch (eReplaceSheet) {
        Logger.log("Peringatan Update Sheet MASTER_TEMPLATES: " + eReplaceSheet.message);
      }
    } else {
      try {
        saveTemplateToMasterCatalog({
          docId: docId,
          namaDokumen: rawDocName,
          kategori: "AKAD_KREDIT",
          skim: "ALL"
        });
      } catch (eAutoSave) {
        Logger.log("Peringatan Auto-Save Catalog: " + eAutoSave.message);
      }
    }

    try {
      DriveApp.getFileById(docId).setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT);
    } catch (e) {}

    const doc = DocumentApp.openById(docId);
    const text = doc.getBody().getText();
    const detectedTags = extractTagsFromText(text);
    detectedTags.forEach(t => registerNewCustomTag(t));

    return {
      success: true,
      docId: docId,
      docName: docTitle,
      embedUrl: `https://docs.google.com/document/d/${docId}/edit?usp=sharing`,
      detectedTags: detectedTags,
      allMemoryTags: getGlobalTagDictionary(),
      allCategories: getMasterCategories(),
      allSkims: getMasterSkimList(),
      message: replaceDocId 
        ? "✅ Template berhasil diperbarui! File lama telah dihapus permanen dari Drive." 
        : "✅ Dokumen '" + fileName + "' berhasil di-konversi & tersimpan di Katalog Master!"
    };
  } catch (error) {
    return { success: false, message: error.message };
  }
}

function saveTemplateToMasterCatalog(payload) {
  try {
    if (typeof ensureMasterTemplatesTable === 'function') ensureMasterTemplatesTable();
    const db = getOrCreateDatabase();
    const sheet = db.getSheetByName("MASTER_TEMPLATES");
    const data = sheet.getDataRange().getValues();

    const docIdInput = String(payload.docId).trim();
    let existingRow = -1;
    let existingId = "";

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][4]).trim() === docIdInput) {
        existingRow = i + 1;
        existingId = String(data[i][0] || "").trim();
        break;
      }
    }

    const kategoriStr = Array.isArray(payload.kategoriList) ? payload.kategoriList.join(",") : (payload.kategori || "AKAD_KREDIT");
    const skimStr = Array.isArray(payload.skimList) ? payload.skimList.join(",") : (payload.skim || "ALL");
    const newId = payload.templateId || existingId || ("TPL-" + new Date().getTime());
    const docName = payload.namaDokumen || "Template Baru";

    const rowValues = [newId, docName, kategoriStr, skimStr, docIdInput, "AKTIF"];

    if (existingRow > 0) {
      sheet.getRange(existingRow, 1, 1, 6).setValues([rowValues]);
    } else {
      sheet.appendRow(rowValues);
    }

    try {
      DriveApp.getFileById(docIdInput).setName("[MASTER_TEMPLATE] " + docName);
    } catch(e) {}

    return { success: true, message: "Katalog template '" + docName + "' berhasil diperbarui!" };
  } catch (e) {
    return { success: false, message: "Gagal menyimpan katalog: " + e.message };
  }
}

function deleteMasterTemplate(docId, pin) {
  try {
    if (String(pin).trim() !== "123") {
      return { success: false, message: "❌ PIN Keamanan Salah! Penghapusan dibatalkan." };
    }

    if (typeof ensureMasterTemplatesTable === 'function') ensureMasterTemplatesTable();
    const db = getOrCreateDatabase();
    const sheet = db.getSheetByName("MASTER_TEMPLATES");
    if (!sheet) return { success: false, message: "Tabel MASTER_TEMPLATES tidak ditemukan." };

    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][4]).trim() === docId) {
        sheet.deleteRow(i + 1);
        
        try {
          if (typeof Drive !== 'undefined' && Drive.Files && Drive.Files.remove) {
            Drive.Files.remove(docId);
          } else {
            DriveApp.getFileById(docId).setTrashed(true);
          }
        } catch (eDrive) {
          Logger.log("Peringatan Hapus Drive: " + eDrive.message);
        }
        
        return { success: true, message: "✅ Template & Berkas Google Drive berhasil dihapus PERMANEN!" };
      }
    }
    return { success: false, message: "Template tidak ditemukan." };
  } catch (e) {
    return { success: false, message: "Gagal menghapus: " + e.message };
  }
}

// ============================================================================
// PENGELOLAAN TEMPLATE LAMA / UNREGISTERED GOOGLE DRIVE FILES
// ============================================================================
function getUnregisteredDriveTemplates() {
  try {
    const props = PropertiesService.getScriptProperties();
    let templateFolderId = props.getProperty("FOLDER_TEMPLATES_ID");
    if (!templateFolderId && typeof initGariKlikEcosystem === "function") {
      initGariKlikEcosystem();
      templateFolderId = props.getProperty("FOLDER_TEMPLATES_ID");
    }

    if (!templateFolderId) {
      return { success: false, message: "ID Folder Template Drive belum dikonfigurasi.", files: [] };
    }

    // 1. Ambil daftar docId yang SUDAH terdaftar di MASTER_TEMPLATES
    if (typeof ensureMasterTemplatesTable === 'function') ensureMasterTemplatesTable();
    const db = getOrCreateDatabase();
    const sheet = db.getSheetByName("MASTER_TEMPLATES");
    const registeredDocIds = new Set();
    
    if (sheet) {
      const data = sheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        const id = String(data[i][4] || "").trim();
        if (id) registeredDocIds.add(id);
      }
    }

    // 2. Scan file yang ada di Folder Google Drive
    const folder = DriveApp.getFolderById(templateFolderId);
    const filesIter = folder.getFiles();
    const unregisteredFiles = [];

    while (filesIter.hasNext()) {
      const file = filesIter.next();
      const fId = file.getId();
      
      // Filter: Hanya berkas yang TIDAK tercatat di MASTER_TEMPLATES
      if (!registeredDocIds.has(fId)) {
        unregisteredFiles.push({
          docId: fId,
          nama: file.getName(),
          lastUpdated: Utilities.formatDate(file.getLastUpdated(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm"),
          mimeType: file.getMimeType(),
          url: file.getUrl()
        });
      }
    }

    return { success: true, files: unregisteredFiles };
  } catch (e) {
    return { success: false, message: "Gagal memindai folder Drive: " + e.message, files: [] };
  }
}

function activateUnregisteredTemplate(docId, docName) {
  try {
    if (!docId) return { success: false, message: "Doc ID tidak valid." };
    
    const res = saveTemplateToMasterCatalog({
      docId: docId,
      namaDokumen: docName || "Template Re-Activated",
      kategori: "AKAD_KREDIT",
      skim: "ALL"
    });

    if (res.success) {
      return { success: true, message: "✅ Template berhasil diaktifkan kembali dan masuk ke Katalog Master!" };
    } else {
      return res;
    }
  } catch (e) {
    return { success: false, message: "Gagal mengaktifkan template: " + e.message };
  }
}

function deleteUnregisteredFile(docId, pin) {
  try {
    if (String(pin).trim() !== "123") {
      return { success: false, message: "❌ PIN Keamanan Salah! Penghapusan dibatalkan." };
    }

    if (!docId) return { success: false, message: "Doc ID tidak valid." };

    try {
      if (typeof Drive !== 'undefined' && Drive.Files && Drive.Files.remove) {
        Drive.Files.remove(docId);
      } else {
        DriveApp.getFileById(docId).setTrashed(true);
      }
    } catch (eDrive) {
      DriveApp.getFileById(docId).setTrashed(true);
    }

    return { success: true, message: "✅ Berkas dari Google Drive berhasil dihapus PERMANEN!" };
  } catch (e) {
    return { success: false, message: "Gagal menghapus file: " + e.message };
  }
}

function extractTagsFromText(text) {
  if (!text) return [];
  const regex = /\{\{([^}]+)\}\}/g;
  const tags = new Set();
  let match;
  while ((match = regex.exec(text)) !== null) {
    if (match[1]) tags.add(match[1].trim());
  }
  return Array.from(tags);
}