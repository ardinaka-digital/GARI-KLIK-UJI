// ============================================================================
// FILE: F_DocEngine.gs
// DESKRIPSI: Multi-Tag Document Generation Engine (Output PDF / ZIP Base64)
// ============================================================================

function generatePdfPackage(payload) {
  const props = PropertiesService.getScriptProperties();
  const tempFolderId = props.getProperty("FOLDER_TEMP_ID");
  const tempFolder = DriveApp.getFolderById(tempFolderId);

  // Bersihkan file temporary user sebelumnya
  cleanupPreviousPreviewFiles(tempFolder, payload.userId || "ACTIVE_USER");

  // Jika opsi 'Simpan ke Register' aktif, simpan log transaksi
  if (payload.isSaveRegister && typeof saveRealisasiTransaction === 'function') {
    saveRealisasiTransaction(payload);
  }

  const generatedPdfBlobs = [];
  const boldKeys = [
    "PLAFON_TEXT", "NAMA_DEBITUR", "NIK_DEBITUR", "NO_PK", "NO_SPPK",
    "NOMINAL_ANGSURAN", "TOTAL_BIAYA_KREDIT", "NAMA_PENJAMIN",
    "NAMA_PIMPINAN", "NAMA_ADK", "NAMA_RMK", "NAMA_MIKRO"
  ];

  payload.selectedDocIds.forEach(templateId => {
    try {
      if (!templateId) return;
      const tFile = DriveApp.getFileById(templateId);
      
      const previewName = `PREVIEW_${payload.userId || "ACTIVE_USER"}_${tFile.getName().replace('.docx','')}`;
      const tempCopy = tFile.makeCopy(previewName, tempFolder);
      const doc = DocumentApp.openById(tempCopy.getId());
      const body = doc.getBody();

      // Injeksi seluruh tag data
      for (let tag in payload.dataTags) {
        let tagValue = payload.dataTags[tag] || "-";
        let shouldBold = boldKeys.includes(tag);
        replaceTagWithFormatting(body, `{{${tag}}}`, tagValue, shouldBold);
      }

      // Penanganan Logo
      const logoCfgStr = props.getProperty(`LOGO_CFG_${templateId}`);
      let logoCfg = { enableLogo: true, position: "LEFT", verticalPos: "TOP", width: 120, height: 60 };
      if (logoCfgStr) {
        try { logoCfg = JSON.parse(logoCfgStr); } catch(e){}
      }

      handleLogoPlacement(body, payload.isBadanUsaha, payload.logoFileId || logoCfg.logoId, logoCfg);

      doc.saveAndClose();

      const pdfBlob = tempCopy.getAs(MimeType.PDF);
      pdfBlob.setName(`${tFile.getName().replace('.docx','')}_${payload.namaDebitur}.pdf`);
      generatedPdfBlobs.push(pdfBlob);

      // Hapus file Google Doc sementara
      tempCopy.setTrashed(true);

    } catch (e) {
      Logger.log("Error processing doc ID: " + templateId + " -> " + e.message);
    }
  });

  if (generatedPdfBlobs.length === 0) {
    throw new Error("Pilih minimal satu template dokumen yang valid untuk diproses.");
  }

  let activeBlob;
  let fileName;

  if (generatedPdfBlobs.length === 1) {
    activeBlob = generatedPdfBlobs[0];
    fileName = activeBlob.getName();
  } else {
    activeBlob = Utilities.zip(generatedPdfBlobs, `BUNDEL_AKAD_${payload.namaDebitur}.zip`);
    fileName = activeBlob.getName();
  }

  const activeFile = tempFolder.createFile(activeBlob);
  activeFile.setName(`PREVIEW_ACTIVE_${payload.userId || "ACTIVE_USER"}_${fileName}`);

  const base64Data = Utilities.base64Encode(activeBlob.getBytes());

  return {
    status: "SUCCESS",
    fileName: fileName,
    fileId: activeFile.getId(),
    mimeType: activeBlob.getContentType(),
    base64Data: base64Data
  };
}

function cleanupPreviousPreviewFiles(tempFolder, userId) {
  const files = tempFolder.getFiles();
  while (files.hasNext()) {
    let file = files.next();
    if (file.getName().indexOf(`PREVIEW_ACTIVE_${userId}`) !== -1 || file.getName().indexOf(`PREVIEW_${userId}`) !== -1) {
      file.setTrashed(true);
    }
  }
}

function replaceTagWithFormatting(body, tag, value, isBold) {
  let searchResult = body.findText(tag);
  
  while (searchResult) {
    let textElement = searchResult.getElement().asText();
    let startOffset = searchResult.getStartOffset();
    let endOffsetInclusive = startOffset + tag.length - 1;
    
    textElement.deleteText(startOffset, endOffsetInclusive);
    textElement.insertText(startOffset, value);
    
    if (isBold && value && value.length > 0) {
      textElement.setBold(startOffset, startOffset + value.length - 1, true);
    }
    
    searchResult = body.findText(tag, searchResult);
  }
}

function handleLogoPlacement(docBody, isBadanUsaha, logoFileId, logoCfg) {
  const searchElement = docBody.findText("{{LOGO_PERUSAHAAN}}");
  if (!searchElement) return;

  const element = searchElement.getElement();
  const parentParagraph = element.getParent().asParagraph();

  const removeOrClearParagraph = (para) => {
    try {
      const parent = para.getParent();
      if (parent.getType() === DocumentApp.ElementType.TABLE_CELL) {
        const cell = parent.asTableCell();
        if (cell.getNumChildren() <= 1) {
          para.setText("");
          return;
        }
      }
      para.removeFromParent();
    } catch (ePara) {
      para.setText("");
    }
  };

  if (logoCfg && logoCfg.enableLogo === false) {
    removeOrClearParagraph(parentParagraph);
    return;
  }

  if (logoFileId) {
    try {
      const logoFile = DriveApp.getFileById(logoFileId);
      const logoBlob = logoFile.getBlob();
      
      element.removeFromParent();
      
      const img = parentParagraph.appendInlineImage(logoBlob);
      const w = parseInt(logoCfg.width) || 120;
      const h = parseInt(logoCfg.height) || 60;
      img.setWidth(w).setHeight(h);
      
      if (logoCfg.position === 'CENTER') {
        parentParagraph.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
      } else if (logoCfg.position === 'RIGHT') {
        parentParagraph.setAlignment(DocumentApp.HorizontalAlignment.RIGHT);
      } else {
        parentParagraph.setAlignment(DocumentApp.HorizontalAlignment.LEFT);
      }
      
    } catch (e) {
      removeOrClearParagraph(parentParagraph);
    }
  } else {
    removeOrClearParagraph(parentParagraph);
  }
}