// ============================================================================
// FILE: F_Auth.gs
// DESKRIPSI: Verifikasi Login User dari Google Sheet External Master User
// ============================================================================

const AUTH_CONFIG = {
  USER_SPREADSHEET_ID: "1W1-NRQdacfBkkXUjxsO3BK286MDz7HNJD0JDgOegRDs",
  SHEET_NAME: "Master User"
};

function checkUserLogin(usernameInput, passwordInput) {
  try {
    const ss = SpreadsheetApp.openById(AUTH_CONFIG.USER_SPREADSHEET_ID);
    const sheet = ss.getSheetByName(AUTH_CONFIG.SHEET_NAME) || ss.getSheets()[0];
    const data = sheet.getDataRange().getValues();

    if (data.length <= 1) {
      return { success: false, message: "Database Master User kosong!" };
    }

    const inputUser = String(usernameInput).trim().toLowerCase();
    const inputPass = String(passwordInput).trim();

    for (let i = 1; i < data.length; i++) {
      let userId      = String(data[i][0] || "").trim();
      let namaUser    = String(data[i][1] || "").trim();
      let usernameVal = String(data[i][2] || "").trim();
      let passwordVal = String(data[i][3] || "").trim();
      let roleAccess  = String(data[i][4] || "").trim();
      let statusAkun  = String(data[i][5] || "").trim();
      let keterangan  = String(data[i][6] || "").trim();

      let matchUser = (
        (usernameVal && usernameVal.toLowerCase() === inputUser) ||
        (userId && userId.toLowerCase() === inputUser) ||
        (namaUser && namaUser.toLowerCase() === inputUser)
      );

      let matchPass = (passwordVal === inputPass);

      if (matchUser && matchPass) {
        if (statusAkun.toUpperCase() !== "AKTIF") {
          return { 
            success: false, 
            message: "Akun berstatus '" + statusAkun + "'. Silakan hubungi Administrator." 
          };
        }

        return {
          success: true,
          user: {
            userId: userId,
            nama: namaUser || userId,
            username: usernameVal || userId,
            role: roleAccess || "STAFF",
            keterangan: keterangan,
            loginTime: new Date().getTime()
          }
        };
      }
    }

    return { success: false, message: "Username/User ID atau Password tidak cocok!" };

  } catch (error) {
    return { success: false, message: "Gagal terhubung ke Master User: " + error.message };
  }
}