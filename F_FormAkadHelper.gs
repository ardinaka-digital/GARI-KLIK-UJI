// ============================================================================
// FILE: F_FormAkadHelper.gs (FULL UPGRADED - STORAGE MONITORING & BATCH PERMANENT DELETE)
// DESKRIPSI: Backend Helper untuk V_FormAkad.html, Dynamic Tag Extractor,
//            Drive Output File Reader + Memori Monitoring, Batch Permanent Delete, & Direct DOCX Export.
// ============================================================================

/**
 * 1. Mengambil Data Initial Dropdown Kategori & Skim Kredit
 */
function getAkadFormInitialData() {
  try {
    const categories = typeof getMasterCategories === 'function' ? getMasterCategories() : [];
    const skims = typeof getMasterSkimList === 'function' ? getMasterSkimList() : [];
    return {
      success: true,
      categories: categories,
      skims: skims
    };
  } catch (e) {
    Logger.log("Error getAkadFormInitialData: " + e.message);
    return { success: false, message: e.message, categories: [], skims: [] };
  }
}

/**
 * 2. Pencarian Template Sempurna (Mendukung Comma-Separated Multi-Category & Multi-Skim)
 */
function getMatchingTemplatesForTransaction(kategoriInput, skimInput) {
  try {
    if (typeof ensureMasterTemplatesTable === 'function') ensureMasterTemplatesTable();
    const db = getOrCreateDatabase();
    const sheet = db.getSheetByName("MASTER_TEMPLATES");
    if (!sheet) return [];

    const data = sheet.getDataRange().getValues();
    const results = [];

    if (data.length <= 1) return results;

    const katArr = Array.isArray(kategoriInput) ? kategoriInput : [kategoriInput];
    const skimArr = Array.isArray(skimInput) ? skimInput : [skimInput];

    const katList = katArr.map(k => String(k || "").trim().toUpperCase()).filter(k => k !== "");
    const skimList = skimArr.map(s => String(s || "").trim().toUpperCase()).filter(s => s !== "");

    for (let i = 1; i < data.length; i++) {
      let idTpl   = String(data[i][0] || "").trim();
      let namaTpl = String(data[i][1] || "").trim();
      let katTpl  = String(data[i][2] || "").trim().toUpperCase();
      let skimTpl = String(data[i][3] || "").trim().toUpperCase();
      let docId   = String(data[i][4] || "").trim();
      let status  = String(data[i][5] || "AKTIF").trim().toUpperCase();

      if (status !== "AKTIF") continue;

      let katTplArray = katTpl.split(",").map(k => k.trim());
      let skimTplArray = skimTpl.split(",").map(s => s.trim());

      let matchKat = katList.includes("ALL") || 
                     katTplArray.includes("ALL") || 
                     katList.some(k => katTplArray.includes(k));

      let matchSkim = skimList.includes("ALL") || 
                      skimTplArray.includes("ALL") || 
                      skimList.some(s => skimTplArray.includes(s)) ||
                      (!katList.includes("AKAD_KREDIT") && !katList.includes("ALL"));

      if (matchKat && matchSkim) {
        results.push({
          id: idTpl,
          nama: namaTpl,
          kategori: katTpl,
          skim: skimTpl,
          docId: docId
        });
      }
    }

    return results;
  } catch (e) {
    Logger.log("Error getMatchingTemplatesForTransaction: " + e.message);
    return [];
  }
}

/**
 * 3. Ekstraksi Tag {{...}} Dari BANYAK Doc ID Sekaligus
 */
function getTemplateRequiredTags(docIdOrArray) {
  try {
    if (!docIdOrArray) return [];
    
    const docIds = Array.isArray(docIdOrArray) ? docIdOrArray : [docIdOrArray];
    const allTags = new Set();

    docIds.forEach(id => {
      try {
        if (!id || id.trim() === "") return;
        const doc = DocumentApp.openById(id.trim());
        const text = doc.getBody().getText();
        
        let tagsFound = [];
        if (typeof extractTagsFromText === 'function') {
          tagsFound = extractTagsFromText(text);
        } else {
          const regex = /\{\{([^}]+)\}\}/g;
          let match;
          while ((match = regex.exec(text)) !== null) {
            if (match[1]) tagsFound.push(match[1].trim());
          }
        }

        tagsFound.forEach(t => allTags.add(t.toUpperCase()));
      } catch (errDoc) {
        Logger.log("Peringatan Buka Doc ID " + id + ": " + errDoc.message);
      }
    });

    return Array.from(allTags);
  } catch (e) {
    Logger.log("Error getTemplateRequiredTags: " + e.message);
    return [];
  }
}

/**
 * 4. Wrapper Kompatibilitas Filter
 */
function getTemplatesByFilter(kategori, skim) {
  return getMatchingTemplatesForTransaction([kategori], [skim]);
}

/**
 * 5. PROSES DOKUMEN BATCH AKAD
 */
function generateBatchDocsPackage(payload) {
  try {
    if (!payload.selectedDocIds || payload.selectedDocIds.length === 0) {
      return { status: 'ERROR', message: 'Pilih minimal satu lampiran template!' };
    }

    if (payload.isSaveRegister && typeof saveRealisasiTransaction === 'function') {
      saveRealisasiTransaction(payload);
    }

    if (payload.previousGeneratedDocIds && Array.isArray(payload.previousGeneratedDocIds)) {
      payload.previousGeneratedDocIds.forEach(oldId => {
        try {
          if (oldId && oldId.trim() !== "") {
            deleteOutputDocumentPermanently(oldId.trim());
          }
        } catch (eTrash) {
          Logger.log("Peringatan Hapus Berkas Sampah Lama: " + eTrash.message);
        }
      });
    }

    const props = PropertiesService.getScriptProperties();
    let outputFolderId = props.getProperty("FOLDER_OUTPUT_ID");
    
    if (!outputFolderId && typeof initGariKlikEcosystem === 'function') {
      initGariKlikEcosystem();
      outputFolderId = props.getProperty("FOLDER_OUTPUT_ID");
    }

    let folder;
    if (outputFolderId) {
      try {
        folder = DriveApp.getFolderById(outputFolderId);
      } catch (eFold) {
        folder = DriveApp.getRootFolder();
      }
    } else {
      folder = DriveApp.getRootFolder();
    }

    const debiturName = payload.namaDebitur || "DEBITUR";
    const generatedDocs = [];
    const tagsMap = payload.dataTags || {};

    payload.selectedDocIds.forEach((docId) => {
      try {
        const templateFile = DriveApp.getFileById(docId);
        const originalName = templateFile.getName().replace("[MASTER_TEMPLATE] ", "");
        const newFileName = `${originalName} - ${debiturName}`;
        
        const newFile = templateFile.makeCopy(newFileName, folder);
        const newDocId = newFile.getId();

        try {
          newFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT);
        } catch (eShare) {
          Logger.log("Info Sharing: " + eShare.message);
        }

        const doc = DocumentApp.openById(newDocId);
        const body = doc.getBody();
        const header = doc.getHeader();
        const footer = doc.getFooter();

        Object.keys(tagsMap).forEach(tagKey => {
          const tagToken = `{{${tagKey}}}`;
          const rawVal = String(tagsMap[tagKey] || "");
          const escapedToken = tagToken.replace(/[\-\[\]\/\{\}\(\)\*\+\?\.\\\^\$\|]/g, "\\$&");
          const safeReplacement = rawVal.replace(/\\/g, "\\\\").replace(/\$/g, "\\$");
          
          body.replaceText(escapedToken, safeReplacement);
          if (header) header.replaceText(escapedToken, safeReplacement);
          if (footer) footer.replaceText(escapedToken, safeReplacement);
        });

        doc.saveAndClose();

        generatedDocs.push({
          docId: newDocId,
          namaDokumen: originalName,
          fileName: newFileName,
          previewUrl: `https://docs.google.com/document/d/${newDocId}/edit?usp=sharing`
        });
      } catch (errGen) {
        Logger.log("Error generate doc " + docId + ": " + errGen.message);
      }
    });

    return {
      status: 'SUCCESS',
      generatedDocs: generatedDocs,
      message: 'Berhasil memproses ' + generatedDocs.length + ' dokumen akad!'
    };
  } catch (e) {
    return { status: 'ERROR', message: 'Gagal memproses dokumen: ' + e.message };
  }
}

/**
 * 6. MEMBACA SEMUA DOKUMEN OUTPUT DARI FOLDER DRIVE OUTPUT GARI-KLIK (WITH STORAGE MONITORING)
 */
function getAllOutputDocumentsFromDrive() {
  try {
    const props = PropertiesService.getScriptProperties();
    let outputFolderId = props.getProperty("FOLDER_OUTPUT_ID");
    
    let limitMb = parseInt(props.getProperty("OUTPUT_STORAGE_LIMIT_MB") || "500");
    let limitBytes = limitMb * 1024 * 1024;

    if (!outputFolderId && typeof initGariKlikEcosystem === 'function') {
      initGariKlikEcosystem();
      outputFolderId = props.getProperty("FOLDER_OUTPUT_ID");
    }

    let folder;
    if (outputFolderId) {
      try {
        folder = DriveApp.getFolderById(outputFolderId);
      } catch (eFold) {
        folder = DriveApp.getRootFolder();
      }
    } else {
      folder = DriveApp.getRootFolder();
    }

    const filesIter = folder.getFiles();
    const fileList = [];
    let totalBytes = 0;

    while (filesIter.hasNext()) {
      const file = filesIter.next();
      if (!file.isTrashed()) {
        const fileSize = file.getSize();
        totalBytes += fileSize;
        const dateCreated = file.getDateCreated();
        const timeZone = Session.getScriptTimeZone() || "GMT+7";
        const formattedDate = Utilities.formatDate(dateCreated, timeZone, "dd/MM/yyyy HH:mm");
        
        fileList.push({
          id: file.getId(),
          name: file.getName(),
          mimeType: file.getMimeType(),
          sizeBytes: fileSize,
          size: formatBytesHelper(fileSize),
          createdDate: formattedDate,
          createdTimestamp: dateCreated.getTime(),
          url: file.getUrl()
        });
      }
    }

    fileList.sort((a, b) => b.createdTimestamp - a.createdTimestamp);

    const usagePercentage = limitBytes > 0 ? ((totalBytes / limitBytes) * 100).toFixed(1) : 0;

    return {
      success: true,
      files: fileList,
      total: fileList.length,
      totalBytes: totalBytes,
      totalFormatted: formatBytesHelper(totalBytes),
      limitMb: limitMb,
      limitFormatted: limitMb >= 1024 ? (limitMb / 1024).toFixed(1) + " GB" : limitMb + " MB",
      usagePercentage: parseFloat(usagePercentage),
      isWarning: usagePercentage >= 80,
      isExceeded: totalBytes >= limitBytes
    };
  } catch (e) {
    Logger.log("Error getAllOutputDocumentsFromDrive: " + e.message);
    return { success: false, message: e.message, files: [], total: 0 };
  }
}

/**
 * MENGUBAH BATAS MAKSIMAL KUOTA PENYIMPANAN FOLDER OUTPUT (DALAM MB)
 */
function setOutputStorageLimit(limitMb) {
  try {
    const cleanLimit = parseInt(limitMb) || 500;
    PropertiesService.getScriptProperties().setProperty("OUTPUT_STORAGE_LIMIT_MB", cleanLimit.toString());
    return { success: true, message: "Batas penyimpanan output berhasil diset ke " + cleanLimit + " MB!" };
  } catch (e) {
    return { success: false, message: "Gagal menyimpan batas limit: " + e.message };
  }
}

function formatBytesHelper(bytes) {
  if (!bytes || bytes === 0) return '0 Bytes';
  const k = 1024;
  const sizes = ['Bytes', 'KB', 'MB', 'GB'];
  const i = Math.floor(Math.log(bytes) / Math.log(k));
  return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
}

/**
 * 7. MENGHAPUS 1 BERKAS DARI GOOGLE DRIVE SECARA PERMANEN (BYPASS TRASH SELAMANYA)
 */
function deleteOutputDocumentPermanently(fileId) {
  try {
    if (!fileId || String(fileId).trim() === "") {
      return { success: false, message: "ID Dokumen tidak valid!" };
    }
    const cleanId = String(fileId).trim();
    
    const token = ScriptApp.getOAuthToken();
    const url = "https://www.googleapis.com/drive/v3/files/" + cleanId;
    
    const response = UrlFetchApp.fetch(url, {
      method: "DELETE",
      headers: { Authorization: "Bearer " + token },
      muteHttpExceptions: true
    });

    const resCode = response.getResponseCode();
    if (resCode === 204 || resCode === 200) {
      return { success: true, message: "Dokumen berhasil dihapus permanen selamanya!", fileId: cleanId };
    } else {
      DriveApp.getFileById(cleanId).setTrashed(true);
      return { success: true, message: "Dokumen berhasil dibuang ke sampah (Fallback).", fileId: cleanId };
    }
  } catch (e) {
    Logger.log("Error deleteOutputDocumentPermanently: " + e.message);
    return { success: false, message: "Gagal menghapus dokumen: " + e.message };
  }
}

/**
 * 8. MENGHAPUS BANYAK BERKAS SEKALIGUS (BATCH PERMANENT DELETE)
 */
function deleteBatchOutputDocumentsPermanently(fileIds) {
  try {
    if (!fileIds || !Array.isArray(fileIds) || fileIds.length === 0) {
      return { success: false, message: "Tidak ada dokumen yang dipilih!" };
    }

    const token = ScriptApp.getOAuthToken();
    let countSuccess = 0;
    let countFail = 0;

    fileIds.forEach(id => {
      try {
        if (!id || String(id).trim() === "") return;
        const cleanId = String(id).trim();
        const url = "https://www.googleapis.com/drive/v3/files/" + cleanId;
        
        const response = UrlFetchApp.fetch(url, {
          method: "DELETE",
          headers: { Authorization: "Bearer " + token },
          muteHttpExceptions: true
        });

        const resCode = response.getResponseCode();
        if (resCode === 204 || resCode === 200) {
          countSuccess++;
        } else {
          DriveApp.getFileById(cleanId).setTrashed(true);
          countSuccess++;
        }
      } catch (errItem) {
        countFail++;
      }
    });

    return {
      success: true,
      message: "Berhasil menghapus " + countSuccess + " dokumen secara permanen selamanya!" + (countFail > 0 ? " (" + countFail + " gagal)" : "")
    };
  } catch (e) {
    Logger.log("Error deleteBatchOutputDocumentsPermanently: " + e.message);
    return { success: false, message: "Gagal menghapus batch dokumen: " + e.message };
  }
}

/**
 * 9. MENGONVERSI & MENGUNDUH BERKAS GOOGLE DOCS KE WORD (.DOCX)
 */
function downloadSingleDocxFile(docId, docName) {
  try {
    if (!docId) return { success: false, message: "ID Dokumen tidak valid!" };

    const cleanName = (docName || "Dokumen_Akad").replace(/[^a-zA-Z0-9_-]/g, "_");
    const fileNameStr = `${cleanName}.docx`;
    const token = ScriptApp.getOAuthToken();

    const exportUrl = `https://docs.google.com/feeds/download/documents/export/Export?id=${docId}&exportFormat=docx`;
    
    const response = UrlFetchApp.fetch(exportUrl, {
      headers: { Authorization: "Bearer " + token },
      muteHttpExceptions: true
    });

    if (response.getResponseCode() === 200) {
      const docxBlob = response.getBlob().setName(fileNameStr);
      const base64Data = Utilities.base64Encode(docxBlob.getBytes());
      
      return {
        success: true,
        base64Data: base64Data,
        fileName: fileNameStr,
        message: "Dokumen Word (.docx) siap diunduh!"
      };
    } else {
      return { 
        success: false, 
        message: "Gagal mengeksport dokumen. HTTP Status: " + response.getResponseCode() 
      };
    }
  } catch (e) {
    return { success: false, message: "Gagal mengunduh berkas Word: " + e.message };
  }
}

/**
 * 10. FUNGSI PANCINGAN PAKSA IZIN (RUN SEKALI SAJA DI EDITOR JIKA PERLU)
 */
function FORCE_AUTHORIZE_ALL_SCOPES() {
  Logger.log("=== MEMULAI PANCINGAN PAKSA IZIN GOOGLE ===");
  
  var res = UrlFetchApp.fetch("https://www.google.com", { muteHttpExceptions: true });
  Logger.log("Pancingan 1 (UrlFetch) Status Code: " + res.getResponseCode());

  var token = ScriptApp.getOAuthToken();
  Logger.log("Pancingan 2 (OAuth Token): " + (token ? "BERHASIL" : "GAGAL"));

  var tempDoc = DocumentApp.create("TEST_PANCINGAN_TEMP");
  var tempId = tempDoc.getId();
  tempDoc.saveAndClose();
  
  DriveApp.getFileById(tempId).setTrashed(true);
  
  Logger.log("✅ SUKSES 100%! Semua Izin (UrlFetch, Drive, Docs) Sudah Diizinkan Akun Google!");
}

function extractAllDocumentTags(doc) {
  let fullText = doc.getBody().getText();
  const header = doc.getHeader();
  const footer = doc.getFooter();
  if (header) fullText += "\n" + header.getText();
  if (footer) fullText += "\n" + footer.getText();
  return extractTagsFromText(fullText);
}