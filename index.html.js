function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetName = data.sheetName || "Tong_Hop";
    var sheet = ss.getSheetByName(sheetName);

    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      sheet.appendRow([
        "Thời gian nộp",
        "Họ và tên",
        "Lớp",
        "Nội dung làm bài",
        "Điểm số",
        "Số câu đúng / Chi tiết"
      ]);
      sheet.getRange(1, 1, 1, 6).setFontWeight("bold").setBackground("#ccfbf1");
    }

    var now = Utilities.formatDate(new Date(), "GMT+7", "dd/MM/yyyy HH:mm:ss");
    sheet.appendRow([
      now,
      data.hoTen || "",
      data.lop || "",
      data.muc || "Kiểm tra cuối bài",
      data.diem !== undefined ? data.diem : "",
      data.chiTiet || ""
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ status: "success" }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}