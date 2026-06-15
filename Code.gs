const SS_ID = "1036y1DxDkQS54UJma8uRZ6D9jK4W8X2AHpDaKNdTcEU";

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle('Aplikasi Surat Keluar - Masuk ')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// 1. Otorisasi
function checkLogin(username, password) {
  const data = SpreadsheetApp.openById(SS_ID).getSheetByName("USERS").getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] == username && data[i][1] == password) {
      return { status: "success", role: data[i][3] };
    }
  }
  return { status: "error" };
}

// 2. Statistik
function getStats() {
  const ss = SpreadsheetApp.openById(SS_ID);
  return {
    masuk: ss.getSheetByName("SURAT_MASUK").getLastRow() - 1,
    keluar: ss.getSheetByName("SURAT_KELUAR").getLastRow() - 1
  };
}

// 3. Data CRUD
function getData(sheetName) {
  return SpreadsheetApp.openById(SS_ID).getSheetByName(sheetName).getDataRange().getValues();
}

function tambahData(sheetName, data) {
  const sheet = SpreadsheetApp.openById(SS_ID).getSheetByName(sheetName);
  sheet.appendRow([new Date().getTime(), data.nomor, data.tgl, data.tujuan, data.perihal, data.ket, "", new Date()]);
  return "Berhasil";
}