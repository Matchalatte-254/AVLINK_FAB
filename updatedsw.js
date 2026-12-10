function doGet(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lcdSheet = ss.getSheetByName("LCD");
  const rekodSheet = ss.getSheetByName("Rekod");

  const lcdData = lcdSheet.getDataRange().getValues();
  const lcds = [];
  for (let i = 1; i < lcdData.length; i++) {
    if (!lcdData[i][0]) continue;
    lcds.push({
      id: String(lcdData[i][0]).trim(),
      brand: String(lcdData[i][1]).trim(),
      serial: String(lcdData[i][2]).trim(),
      tag: String(lcdData[i][3]).trim(),
      status: String(lcdData[i][4]).trim() || "Available"
    });
  }

  const rekodData = rekodSheet.getDataRange().getValues();
  const activeLoans = [];
  for (let i = 1; i < rekodData.length; i++) {
    if (!rekodData[i][0]) continue;
    const statusPinjaman = String(rekodData[i][16]).trim();
    if (statusPinjaman === "Dipinjam" || statusPinjaman === "On Loan") {
      activeLoans.push({
        loanId: String(rekodData[i][0]).trim(),
        tarikhPinjam: String(rekodData[i][1]).trim(),
        masaPinjam: String(rekodData[i][2]).trim(),
        nama: String(rekodData[i][3]).trim(),
        idPeminjam: String(rekodData[i][4]).trim(),
        courseCode: String(rekodData[i][5]).trim(),
        semester: String(rekodData[i][6]).trim(),
        phone: String(rekodData[i][7]).trim(),
        lecturer: String(rekodData[i][8]).trim(),
        lcdId: String(rekodData[i][9]).trim(),
        brand: String(rekodData[i][10]).trim(),
        tag: String(rekodData[i][11]).trim(),
        serial: String(rekodData[i][12]).trim()
      });
    }
  }

  return ContentService.createTextOutput(JSON.stringify({
    status: "success",
    lcds: lcds,
    activeLoans: activeLoans
  })).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000);

  try {
    const data = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const lcdSheet = ss.getSheetByName("LCD");
    const rekodSheet = ss.getSheetByName("Rekod");
    const lcdData = lcdSheet.getDataRange().getValues();

    if (data.action === "borrow") {
      let lcdRow = -1;
      for (let i = 1; i < lcdData.length; i++) {
        if (String(lcdData[i][0]).trim() === data.lcdId) {
          if (String(lcdData[i][4]).trim() !== "Available") {
            return ContentService.createTextOutput(JSON.stringify({
              status: "error",
              message: "Sorry, this LCD unit was just borrowed by someone else."
            })).setMimeType(ContentService.MimeType.JSON);
          }
          lcdRow = i + 1;
          break;
        }
      }

      const loanId = "LN-" + new Date().getTime();
      rekodSheet.appendRow([
        loanId,
        data.tarikh,
        data.masa,
        data.nama,
        data.idPeminjam,
        data.courseCode,
        data.semester,
        data.phone,
        data.lecturer,
        data.lcdId,
        data.brand,
        data.tag,
        data.serial,
        "", "", "",
        "Dipinjam"
      ]);

      if (lcdRow > 0) {
        lcdSheet.getRange(lcdRow, 5).setValue("Dipinjam");
      }

      return ContentService.createTextOutput(JSON.stringify({
        status: "success",
        message: "Loan recorded successfully!"
      })).setMimeType(ContentService.MimeType.JSON);
    }

    if (data.action === "return") {
      const rekodData = rekodSheet.getDataRange().getValues();
      for (let i = 1; i < rekodData.length; i++) {
        if (String(rekodData[i][0]).trim() === data.loanId) {
          const row = i + 1;
          rekodSheet.getRange(row, 14).setValue(data.tarikhPulang);
          rekodSheet.getRange(row, 15).setValue(data.masaPulang);
          rekodSheet.getRange(row, 16).setValue(data.namaPemulang);
          rekodSheet.getRange(row, 17).setValue("Selesai (" + data.kondisi + ")");
          break;
        }
      }

      const newStatus = data.kondisi === "Rosak" ? "Rosak" : "Available";
      for (let i = 1; i < lcdData.length; i++) {
        if (String(lcdData[i][0]).trim() === data.lcdId) {
          lcdSheet.getRange(i + 1, 5).setValue(newStatus);
          break;
        }
      }

      return ContentService.createTextOutput(JSON.stringify({
        status: "success",
        message: "Return recorded successfully!"
      })).setMimeType(ContentService.MimeType.JSON);
    }
  } finally {
    lock.releaseLock();
  }
}
