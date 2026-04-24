// --- TÊN TRANG TÍNH ---
const SHEET_NAME = "Sheet1"; // Đổi tên này nếu trang tính của bạn có tên khác

// --- CẤU HÌNH CỘT (Đếm từ 1) ---
// Đảm bảo các cột này khớp với file Google Sheets của bạn
const COL_MA_QR = 3;       // Cột "Mã QR" (dùng để tạo QR và check-in)
const COL_HO_TEN = 4;      // Cột "Họ và Tên"
const COL_GMAIL = 5;       // Cột "Gmail"
const COL_EMAIL_STATUS = 6;// Cột "Trạng thái gửi Email"
const COL_CHECKIN_STATUS = 7; // Cột "Trạng thái Check in"
const COL_CHECKIN_TIME = 8;   // Cột "Thời gian Check in"

/**
 * @OnlyCurrentDoc
 * Hàm này chạy khi file Google Sheet được mở, tạo một menu tùy chỉnh.
 */
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('Điểm Danh')
    .addItem('Gửi QR Code qua Email', 'sendQRCodes')
    .addToUi();
}

/**
 * Hàm setup (chạy 1 lần) để bạn có thể test menu ngay
 */
function setup() {
  onOpen();
}

/**
 * Gửi email chứa mã QR cho tất cả người dùng chưa được gửi.
 */
function sendQRCodes() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) {
    Logger.log(`Không tìm thấy trang tính với tên: ${SHEET_NAME}`);
    SpreadsheetApp.getUi().alert(`Lỗi: Không tìm thấy trang tính tên là "${SHEET_NAME}".`);
    return;
  }
  
  const dataRange = sheet.getDataRange();
  const values = dataRange.getValues();
  const ui = SpreadsheetApp.getUi();
  let sentCount = 0;

  // Bắt đầu từ hàng 2 (bỏ qua tiêu đề)
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const qrData = row[COL_MA_QR - 1];
    const email = row[COL_GMAIL - 1];
    const emailStatus = row[COL_EMAIL_STATUS - 1];

    // Chỉ gửi nếu có email, có mã QR và chưa được gửi
    if (email && qrData && emailStatus !== "Đã gửi") {
      try {
        const qrCodeBlob = generateQRCodeBlob(qrData);
        
        const subject = "Mã QR Check-in của bạn";
        const hoTen = row[COL_HO_TEN - 1] || "bạn";
        const htmlBody = `
          <html>
            <body>
              <p>Chào ${hoTen},</p>
              <p>Đây là mã QR của bạn để check-in. Vui lòng đưa mã này cho camera tại quầy.</p>
              <img src="cid:qrImage" style="width: 250px; height: 250px;">
              <p>Mã của bạn là: <strong>${qrData}</strong></p>
            </body>
          </html>
        `;

        // Gửi email
        GmailApp.sendEmail(email, subject, "", {
          htmlBody: htmlBody,
          inlineImages: {
            qrImage: qrCodeBlob
          }
        });

        // Cập nhật trạng thái "Đã gửi" vào cột
        sheet.getRange(i + 1, COL_EMAIL_STATUS).setValue("Đã gửi");
        sentCount++;
        
      } catch (e) {
        Logger.log(`Lỗi khi gửi email đến ${email}: ${e.message}`);
        sheet.getRange(i + 1, COL_EMAIL_STATUS).setValue(`Lỗi: ${e.message}`);
      }
    }
  }
  
  ui.alert(`Đã gửi ${sentCount} email QR code.`);
}

/**
 * Tạo ảnh QR code từ dữ liệu text.
 * Sử dụng dịch vụ miễn phí của qrserver.
 */
function generateQRCodeBlob(data) {
  const url = `https://api.qrserver.com/v1/create-qr-code/?size=250x250&data=${encodeURIComponent(data)}`;
  const response = UrlFetchApp.fetch(url);
  return response.getBlob().setName("qrCode.png");
}

/**
 * Hàm này phục vụ giao diện Web App khi người dùng truy cập URL.
 */
function doGet(e) {
  return HtmlService.createTemplateFromFile('Scanner')
    .evaluate()
    .setTitle('Máy Quét Check-in')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Hàm này được gọi từ JavaScript phía client (máy quét) để xử lý check-in.
 * @param {string} qrData Dữ liệu đọc được từ mã QR.
 * @returns {object} Một đối tượng chứa { status, message }
 */
function processCheckIn(qrData) {
  Logger.log(`Đang xử lý check-in cho: ${qrData}`);
  
  if (!qrData) {
    return { status: 'error', message: 'Không nhận được dữ liệu QR.' };
  }

  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    const data = sheet.getDataRange().getValues();

    // Tìm kiếm mã QR trong trang tính
    for (let i = 1; i < data.length; i++) { // Bắt đầu từ 1 để bỏ qua tiêu đề
      const row = data[i];
      const maQR_InSheet = row[COL_MA_QR - 1];

      if (maQR_InSheet === qrData) {
        const checkInStatus = row[COL_CHECKIN_STATUS - 1];
        const hoTen = row[COL_HO_TEN - 1];

        // Trường hợp đã check-in rồi
        if (checkInStatus === "Đã Check in") {
          Logger.log(`Mã ${qrData} (${hoTen}) đã check-in.`);
          return { status: 'warn', message: `Bạn đã Check-in rồi! (${hoTen})` };
        }

        // Trường hợp chưa check-in -> Ghi nhận
        const now = new Date();
        sheet.getRange(i + 1, COL_CHECKIN_STATUS).setValue("Đã Check in");
        sheet.getRange(i + 1, COL_CHECKIN_TIME).setValue(now);
        
        Logger.log(`Check-in thành công cho ${qrData} (${hoTen})`);
        return { status: 'success', message: `Check-in thành công! Chào ${hoTen}!` };
      }
    }

    // Nếu vòng lặp kết thúc mà không tìm thấy mã
    Logger.log(`Mã QR không hợp lệ: ${qrData}`);
    return { status: 'error', message: 'Mã QR không hợp lệ hoặc không tìm thấy.' };

  } catch (e) {
    Logger.log(`Lỗi nghiêm trọng khi xử lý check-in: ${e.message}`);
    return { status: 'error', message: `Lỗi máy chủ: ${e.message}` };
  }
}
