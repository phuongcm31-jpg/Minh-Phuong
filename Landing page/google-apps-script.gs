/**
 * Minh Phương — nhận yêu cầu báo giá từ website vào Google Sheet
 * Dán toàn bộ file này vào Tiện ích mở rộng > Apps Script của sheet
 * "Minh Phương — Yêu cầu báo giá từ website", rồi Triển khai dưới dạng Ứng dụng web.
 */

// Tên tab trong sheet (để trống = dùng tab đầu tiên)
var SHEET_NAME = '';
// Thư mục Google Drive chứa ảnh/file khách gửi (tự tạo nếu chưa có)
var FOLDER_NAME = 'Minh Phương - File khách gửi báo giá';
// Email nhận thông báo khi có yêu cầu mới (để trống '' nếu không cần)
var NOTIFY_EMAIL = '';

var HEADERS = ['Thời gian', 'Họ và tên', 'Số điện thoại / Zalo', 'Khách hàng là',
  'Địa chỉ công trình', 'Danh sách vật tư', 'File đính kèm', 'Trang gửi', 'Trạng thái'];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var data = JSON.parse(e.postData.contents);

    // Bẫy chống spam: bot thường điền ô ẩn "website"
    if (data.website) return json_({ ok: true });

    var name = clean_(data.name, 120);
    var phone = clean_(data.phone, 20);
    if (!name || !/^(\+?84|0)\d{9,10}$/.test(phone)) {
      return json_({ ok: false, error: 'Thiếu họ tên hoặc số điện thoại không hợp lệ' });
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = SHEET_NAME ? (ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME)) : ss.getSheets()[0];
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(HEADERS);
      sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
      sheet.setFrozenRows(1);
    }

    // Lưu file đính kèm vào Drive
    var links = [];
    var files = Array.isArray(data.files) ? data.files.slice(0, 5) : [];
    if (files.length) {
      var folder = getFolder_();
      var stamp = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyyMMdd-HHmm');
      files.forEach(function (f) {
        var blob = Utilities.newBlob(Utilities.base64Decode(f.data), f.type,
          stamp + ' - ' + phone + ' - ' + clean_(f.name, 120));
        links.push(folder.createFile(blob).getUrl());
      });
    }

    var row = [
      new Date(),
      name,
      phone,
      clean_(data.segment, 60),
      clean_(data.site, 200),
      clean_(data.items, 5000),
      links.join('\n'),
      clean_(data.page, 300),
      'Mới'
    ].map(safe_);
    sheet.appendRow(row);

    if (NOTIFY_EMAIL) {
      MailApp.sendEmail({
        to: NOTIFY_EMAIL,
        subject: 'Yêu cầu báo giá mới: ' + name + ' - ' + phone,
        body: 'Khách: ' + name + '\nSĐT/Zalo: ' + phone + '\nLoại khách: ' + data.segment +
          '\nCông trình: ' + data.site + '\n\nVật tư:\n' + data.items +
          (links.length ? '\n\nFile:\n' + links.join('\n') : '') +
          '\n\nXem sheet: ' + ss.getUrl()
      });
    }

    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Mở URL Web App trên trình duyệt để kiểm tra script đã chạy
function doGet() {
  return json_({ ok: true, message: 'Form báo giá Minh Phương đang hoạt động' });
}

function getFolder_() {
  var it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}

function clean_(v, max) {
  return String(v == null ? '' : v).trim().slice(0, max);
}

// Giữ số 0 đầu số điện thoại và chặn công thức độc hại (=, +, -, @)
function safe_(v) {
  if (typeof v === 'string' && /^[=+\-@0]/.test(v)) return "'" + v;
  return v;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
