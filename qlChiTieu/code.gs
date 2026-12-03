const LOG_SHEET = 'LOG';
const META_SHEET = 'META';
const HEADERS = ['ID', 'Thời gian', 'Loại', 'Số tiền', 'Danh mục', 'Nội dung', 'Nguyên văn'];

// Tăng phiên bản schema khi có cập nhật cấu trúc hoặc logic để chỉ chạy migration 1 lần
const SCHEMA_VERSION = 'v2.1-fix-totals';
const SCHEMA_VERSION_PROP = 'schemaVersion';
const META_BOOTSTRAP_PROP = 'metaBootstrapped';

function doGet() {
  return HtmlService
    .createHtmlOutputFromFile('index')
    .setTitle('Nhật ký chi tiêu')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function setup() {
  const sheet = getOrCreateSheet_();
  const metaSheet = getMetaSheet_();
  recalculateMetaTotals_(metaSheet);
  return {
    success: true,
    sheet: sheet.getName(),
    timezone: SpreadsheetApp.getActive().getSpreadsheetTimeZone()
  };
}

/**
 * Lấy hoặc khởi tạo sheet LOG giao dịch
 */
function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(LOG_SHEET);

  if (!sheet) {
    sheet = ss.insertSheet(LOG_SHEET);
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    formatHeader_(sheet);
    markSchemaUpToDate_();
    return sheet;
  }

  if (!isSchemaUpToDate_()) {
    migrateSchema_(sheet);
    markSchemaUpToDate_();
  }

  return sheet;
}

function isSchemaUpToDate_() {
  return PropertiesService.getDocumentProperties().getProperty(SCHEMA_VERSION_PROP) === SCHEMA_VERSION;
}

function markSchemaUpToDate_() {
  PropertiesService.getDocumentProperties().setProperty(SCHEMA_VERSION_PROP, SCHEMA_VERSION);
}

function migrateSchema_(sheet) {
  const lastColumn = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0]
    .map(v => String(v || '').trim());

  if (sheet.getLastRow() === 0 || headers.every(h => !h)) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    formatHeader_(sheet);
    return;
  }

  // Xóa cột "Ngày" cũ nếu tồn tại trong schema cũ
  const dateIndex = headers.indexOf('Ngày');
  if (
    dateIndex === 2 &&
    headers[0] === 'ID' &&
    headers[1] === 'Thời gian' &&
    headers[3] === 'Loại'
  ) {
    sheet.deleteColumn(dateIndex + 1);
  }

  const after = sheet.getRange(
    1, 1, 1, Math.max(sheet.getLastColumn(), HEADERS.length)
  ).getValues()[0].map(v => String(v || '').trim());

  if (after.indexOf('Danh mục') === -1) {
    const amountIndex = after.indexOf('Số tiền');
    if (amountIndex >= 0) {
      sheet.insertColumnAfter(amountIndex + 1);
      sheet.getRange(1, amountIndex + 2).setValue('Danh mục');
    } else {
      sheet.insertColumnAfter(sheet.getLastColumn());
      sheet.getRange(1, sheet.getLastColumn()).setValue('Danh mục');
    }
  }

  sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  formatHeader_(sheet);
  backfillCategories_(sheet);
}

function formatHeader_(sheet) {
  sheet.getRange(1, 1, 1, HEADERS.length)
    .setFontWeight('bold')
    .setBackground('#172a4a')
    .setFontColor('#ffffff');
  sheet.setFrozenRows(1);

  [230, 155, 90, 120, 140, 280, 280].forEach((width, i) => {
    sheet.setColumnWidth(i + 1, width);
  });

  if (sheet.getMaxRows() > 1) {
    sheet.getRange(2, 2, sheet.getMaxRows() - 1, 1)
      .setNumberFormat('dd/MM/yyyy HH:mm:ss');
    sheet.getRange(2, 4, sheet.getMaxRows() - 1, 1)
      .setNumberFormat('#,##0');
  }
}

function backfillCategories_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const range = sheet.getRange(2, 1, lastRow - 1, HEADERS.length);
  const rows = range.getValues();
  let changed = false;

  rows.forEach(row => {
    if (!row[4] && row[5]) {
      row[4] = detectCategory_(row[5], row[2]);
      changed = true;
    }
  });

  if (changed) range.setValues(rows);
}

// ============================================================
// CÁC HÀM TIỆN ÍCH CHUYỂN ĐỔI & LÀM SẠCH DỮ LIỆU AN TOÀN
// ============================================================

/**
 * Chuyển đổi và làm sạch số tiền an toàn tuyệt đối từ bất kỳ kiểu dữ liệu nào
 * Xử lý hoàn hảo các trường hợp: 50000, "50.000", "50,000", "1.500.000 ₫", "2,500,000 VND"
 */
function cleanNumber_(val) {
  if (val === null || val === undefined || val === '') return 0;
  if (typeof val === 'number') return isFinite(val) ? val : 0;

  let str = String(val).trim();
  // Xóa ký hiệu tiền tệ và khoảng trắng: "50.000 ₫" -> "50.000"
  str = str.replace(/[₫đvndVND\s]/g, '');

  const dotCount = (str.match(/\./g) || []).length;
  const commaCount = (str.match(/,/g) || []).length;

  if (dotCount && commaCount) {
    const lastDot = str.lastIndexOf('.');
    const lastComma = str.lastIndexOf(',');
    if (lastComma > lastDot) {
      // Dạng VN/Châu Âu: 1.000.000,00
      str = str.replace(/\./g, '').replace(',', '.');
    } else {
      // Dạng Mỹ: 1,000,000.00
      str = str.replace(/,/g, '');
    }
  } else if (dotCount > 1) {
    str = str.replace(/\./g, '');
  } else if (commaCount > 1) {
    str = str.replace(/,/g, '');
  } else if (dotCount === 1) {
    const parts = str.split('.');
    // Nếu có đúng 3 chữ số sau dấu chấm -> phân cách hàng nghìn (50.000 -> 50000)
    if (parts[1] && parts[1].length === 3) {
      str = parts[0] + parts[1];
    }
  } else if (commaCount === 1) {
    const parts = str.split(',');
    // Nếu có đúng 3 chữ số sau dấu phẩy -> phân cách hàng nghìn (50,000 -> 50000)
    if (parts[1] && parts[1].length === 3) {
      str = parts[0] + parts[1];
    } else {
      str = parts[0] + '.' + parts[1];
    }
  }

  const num = parseFloat(str);
  return isFinite(num) ? num : 0;
}

/**
 * Phân tích ngày tháng an toàn từ Date, ISO string, text DD/MM/YYYY của Google Sheets
 */
function parseDateSafe_(val) {
  if (!val) return null;
  if (val instanceof Date) {
    return isNaN(val.getTime()) ? null : val;
  }
  if (typeof val === 'number') {
    if (val > 100000000000) return new Date(val);
    const excelEpoch = new Date(1899, 11, 30);
    return new Date(excelEpoch.getTime() + val * 86400000);
  }

  const str = String(val).trim();
  if (!str) return null;

  // Định dạng DD/MM/YYYY hoặc DD-MM-YYYY (rất phổ biến trong Google Sheets tiếng Việt)
  const vnMatch = str.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})(?:\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?/);
  if (vnMatch) {
    const day = parseInt(vnMatch[1], 10);
    const month = parseInt(vnMatch[2], 10);
    const year = parseInt(vnMatch[3], 10);
    const hour = parseInt(vnMatch[4] || '0', 10);
    const min = parseInt(vnMatch[5] || '0', 10);
    const sec = parseInt(vnMatch[6] || '0', 10);
    const res = new Date(year, month - 1, day, hour, min, sec);
    return isNaN(res.getTime()) ? null : res;
  }

  const d = new Date(str);
  return isNaN(d.getTime()) ? null : d;
}

// ============================================================
// META SHEET: TỔNG THU / TỔNG CHI / SỐ DƯ VÀ ĐỒNG BỘ TỰ ĐỘNG
// ============================================================

function getMetaSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(META_SHEET);

  if (!sheet) {
    sheet = ss.insertSheet(META_SHEET);
    sheet.getRange('A1:B4').setValues([
      ['Tổng thu (toàn thời gian)', 0],
      ['Tổng chi (toàn thời gian)', 0],
      ['Số dư hiện tại', 0],
      ['Cập nhật lúc', '']
    ]);
    sheet.getRange('B3').setFormula('=B1-B2');
    sheet.getRange('A1:A4').setFontWeight('bold');
    sheet.setColumnWidth(1, 220);
    sheet.setColumnWidth(2, 160);
  }

  if (!isMetaBootstrapped_()) {
    recalculateMetaTotals_(sheet);
    markMetaBootstrapped_();
  }

  return sheet;
}

function isMetaBootstrapped_() {
  return PropertiesService.getDocumentProperties().getProperty(META_BOOTSTRAP_PROP) === '1';
}

function markMetaBootstrapped_() {
  PropertiesService.getDocumentProperties().setProperty(META_BOOTSTRAP_PROP, '1');
}

/**
 * Tính toán lại chính xác 100% Tổng thu, Tổng chi, Số dư từ toàn bộ dữ liệu trong sheet LOG
 * Tự động sửa chữa khi có sai lệch (Auto-heal)
 */
function recalculateMetaTotals_(metaSheet) {
  metaSheet = metaSheet || getMetaSheet_();
  const logSheet = getOrCreateSheet_();
  const lastRow = logSheet.getLastRow();

  let income = 0;
  let expense = 0;

  if (lastRow >= 2) {
    const values = logSheet.getRange(2, 3, lastRow - 1, 2).getValues();
    for (let i = 0; i < values.length; i++) {
      const type = String(values[i][0] || '').trim();
      const amount = cleanNumber_(values[i][1]);
      if (type === 'Thu') {
        income += amount;
      } else {
        expense += amount;
      }
    }
  }

  metaSheet.getRange('B1').setValue(income);
  metaSheet.getRange('B2').setValue(expense);
  metaSheet.getRange('B3').setFormula('=B1-B2');
  metaSheet.getRange('B4').setValue(new Date());
  SpreadsheetApp.flush();

  return {
    income: income,
    expense: expense,
    balance: income - expense
  };
}

/**
 * Hàm công khai cho frontend gọi khi người dùng bấm nút Làm mới (Refresh)
 * Đảm bảo số dư luôn đồng bộ 100% với dữ liệu thực tế
 */
function recalculateBalance() {
  const metaSheet = getMetaSheet_();
  return recalculateMetaTotals_(metaSheet);
}

/**
 * Điều chỉnh cộng/trừ O(1) vào META khi có giao dịch thêm/sửa/xóa
 */
function adjustMetaTotals_(type, amountDelta) {
  amountDelta = cleanNumber_(amountDelta);
  if (!amountDelta) return;

  const sheet = getMetaSheet_();
  const cell = sheet.getRange(type === 'Thu' ? 'B1' : 'B2');
  const current = cleanNumber_(cell.getValue());
  cell.setValue(current + amountDelta);
  sheet.getRange('B4').setValue(new Date());
}

/**
 * Lấy số dư hiện tại từ bảng META.
 * Tự động đồng bộ lại nếu bảng META bị trống hoặc chưa có dữ liệu hợp lệ.
 */
function getBalance() {
  const sheet = getMetaSheet_();
  const values = sheet.getRange('B1:B3').getValues();
  const income = cleanNumber_(values[0][0]);
  const expense = cleanNumber_(values[1][0]);
  const balance = cleanNumber_(values[2][0]);

  // Tự phục hồi: nếu cả thu và chi đều bằng 0 nhưng LOG có dữ liệu
  if (income === 0 && expense === 0) {
    const logSheet = getOrCreateSheet_();
    if (logSheet.getLastRow() >= 2) {
      return recalculateMetaTotals_(sheet);
    }
  }

  return {
    income: income,
    expense: expense,
    balance: balance
  };
}

// ============================================================
// BỘ PHÂN TÍCH TIẾNG VIỆT THÔNG MINH (NATURAL LANGUAGE PARSER)
// ============================================================

/**
 * Nhận diện cụm số kết hợp đặc biệt trong tiếng Việt:
 * Ví dụ: "1tr5", "2k5", "1củ5", "2 triệu rưỡi", "1 củ rưỡi", "50 nghìn rưỡi"
 */
function parseCompoundAmount_(text) {
  // Cú pháp "... rưỡi"
  const ruoiRegex = /([0-9]+(?:[.,][0-9]+)?)\s*(triệu|tr|củ|nghìn|ngàn|k)\s*rưỡi(?=$|[\s,;:.!?-])/i;
  const ruoiMatch = text.match(ruoiRegex);
  if (ruoiMatch) {
    let base = parseFloat(ruoiMatch[1].replace(',', '.'));
    const unit = ruoiMatch[2].toLowerCase();
    if (unit === 'triệu' || unit === 'tr' || unit === 'củ') {
      base = base * 1000000 + 500000;
    } else {
      base = base * 1000 + 500;
    }
    return {
      rawMatch: ruoiMatch[0],
      amount: Math.round(base)
    };
  }

  // Cú pháp viết tắt: "1tr5", "2tr350", "1k5"
  const shortCompoundRegex = /([0-9]+)(tr|triệu|củ|k)([0-9]+)(?=$|[\s,;:.!?-])/i;
  const shortMatch = text.match(shortCompoundRegex);
  if (shortMatch) {
    const main = parseInt(shortMatch[1], 10);
    const unit = shortMatch[2].toLowerCase();
    const subStr = shortMatch[3];
    let amount = 0;
    if (unit === 'tr' || unit === 'triệu' || unit === 'củ') {
      let frac = parseFloat('0.' + subStr);
      amount = Math.round((main + frac) * 1000000);
    } else if (unit === 'k') {
      let frac = parseFloat('0.' + subStr);
      amount = Math.round((main + frac) * 1000);
    }
    return {
      rawMatch: shortMatch[0],
      amount: amount
    };
  }

  return null;
}

/**
 * Chuyển đổi token số và đơn vị tiền tệ thành số tiền chuẩn (₫)
 * Tái sử dụng cleanNumber_ để loại bỏ hoàn toàn code trùng lặp
 */
function parseAmountToken_(numberText, unit) {
  let amount = cleanNumber_(numberText);
  if (!isFinite(amount) || amount <= 0) return 0;

  unit = String(unit || '').toLowerCase().trim();

  if (unit === 'k' || unit === 'nghìn' || unit === 'ngàn') {
    amount *= 1000;
  } else if (unit === 'tr' || unit === 'triệu' || unit === 'm' || unit === 'củ') {
    amount *= 1000000;
  } else if (unit === 'tỷ' || unit === 'ti' || unit === 'ty') {
    amount *= 1000000000;
  } else if (unit === 'lít' || unit === 'lit' || unit === 'lốp' || unit === 'lop' || unit === 'loét') {
    amount *= 100000;
  }

  return Math.round(amount);
}

/**
 * Phân tích chuỗi nhập tự nhiên thông minh:
 * - Tránh bắt nhầm các số trong ghi chú (tháng 5, 2 ly, 7 chỗ, số 10, 20/10)
 * - Tự động nhận diện Thu / Chi
 */
function parseInput(text) {
  let value = String(text || '').trim();
  if (!value) {
    throw new Error('Bạn chưa nhập nội dung.');
  }

  const lower = value.toLowerCase();
  let type = 'Chi';

  // Nhận diện tiền tố Thu / Chi rõ ràng hoặc tự nhiên
  if (/^(thu|thu:|thu\s*-)\b/i.test(value)) {
    type = 'Thu';
    value = value.replace(/^(thu|thu:|thu\s*-)\s*/i, '').trim();
  } else if (/^(chi|chi:|chi\s*-)\b/i.test(value)) {
    type = 'Chi';
    value = value.replace(/^(chi|chi:|chi\s*-)\s*/i, '').trim();
  } else if (/^(nhận|được tặng|được thưởng|hoàn tiền|lương|tiền về)\b/i.test(lower)) {
    type = 'Thu';
  }

  // 1. Kiểm tra các cụm số phức hợp ("1tr5", "2 triệu rưỡi", "1 củ rưỡi")
  const compound = parseCompoundAmount_(value);
  let bestMatch = null;
  let chosenAmount = 0;

  if (compound) {
    bestMatch = compound.rawMatch;
    chosenAmount = compound.amount;
  } else {
    // 2. Tìm các token số có đơn vị tiền tệ rõ ràng (Ưu tiên số 1)
    const unitPattern = /([0-9][0-9.,]*)\s*(nghìn|ngàn|triệu|củ|lít|lit|lốp|lop|loét|tỷ|ti|ty|đồng|vnđ|vnd|k|tr|m|đ|d)(?=$|[\s,;:.!?-])/gi;
    const unitMatches = [];
    let m;
    while ((m = unitPattern.exec(value)) !== null) {
      const amt = parseAmountToken_(m[1], m[2]);
      if (amt > 0) {
        unitMatches.push({
          rawMatch: m[0],
          amount: amt,
          index: m.index
        });
      }
    }

    if (unitMatches.length > 0) {
      chosenAmount = unitMatches[0].amount;
      bestMatch = unitMatches[0].rawMatch;
    } else {
      // 3. Không có đơn vị tiền tệ: Tìm số đứng độc lập (không nằm trong ngày tháng như 20/10)
      const rawPattern = /(?<![\/\d])([0-9][0-9.,]*)(?![\/\d])/g;
      const rawMatches = [];
      while ((m = rawPattern.exec(value)) !== null) {
        const cleanedStr = m[1].replace(/[.,]$/, '');
        const amt = cleanNumber_(cleanedStr);
        if (amt > 0) {
          rawMatches.push({
            rawMatch: m[0],
            amount: Math.round(amt),
            index: m.index
          });
        }
      }

      if (rawMatches.length === 0) {
        throw new Error('Không nhận diện được số tiền. Ví dụ: 50k ăn sáng');
      }

      // Ưu tiên số tiền lớn (>= 1000) để không bắt nhầm các số đếm như "2 ly", "7 chỗ", "số 10"
      const largeMatches = rawMatches.filter(r => r.amount >= 1000);
      if (largeMatches.length > 0) {
        chosenAmount = largeMatches[largeMatches.length - 1].amount;
        bestMatch = largeMatches[largeMatches.length - 1].rawMatch;
      } else {
        chosenAmount = rawMatches[rawMatches.length - 1].amount;
        bestMatch = rawMatches[rawMatches.length - 1].rawMatch;
      }
    }
  }

  if (!isFinite(chosenAmount) || chosenAmount <= 0) {
    throw new Error('Số tiền không hợp lệ.');
  }

  let note = value
    .replace(bestMatch, '')
    .trim()
    .replace(/^[\s\-:;,.]+/, '')
    .replace(/[\s\-:;,.]+$/, '')
    .trim();

  if (!note) note = type === 'Thu' ? 'Thu nhập' : 'Chi tiêu';

  return {
    type: type,
    amount: Math.round(chosenAmount),
    category: detectCategory_(note, type),
    note: note
  };
}

// Ranh giới từ chuẩn hỗ trợ đầy đủ ký tự tiếng Việt có dấu (tránh lỗi substring như 'xăng' dính 'ăn', 'gemini' dính 'em')
const VN_WORD_L = '(?:^|[^a-zA-Z0-9\\u00C0-\\u024F\\u1E00-\\u1EFF])';
const VN_WORD_R = '(?=$|[^a-zA-Z0-9\\u00C0-\\u024F\\u1E00-\\u1EFF])';

function buildWordRegex_(keywords) {
  const escaped = keywords.map(k => k.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'));
  return new RegExp(VN_WORD_L + '(?:' + escaped.join('|') + ')' + VN_WORD_R, 'i');
}

// Bảng quy tắc phân loại CHI tĩnh theo tầng ưu tiên rõ ràng (khởi tạo 1 lần duy nhất)
const EXPENSE_RULES_STATIC = [
  // Tầng 1: Ngữ cảnh gia đình (ưu tiên cao hơn Mua sắm / Hóa đơn: "mua đồng hồ cho mẹ", "nạp đt cho bố")
  ['Gia đình', buildWordRegex_([
    'gia đình', 'bố', 'mẹ', 'ba mẹ', 'bố mẹ', 'ông bà', 'vợ', 'chồng', 'con cái',
    'cho bố', 'cho mẹ', 'cho ba', 'cho má', 'cho vợ', 'cho chồng', 'cho con',
    'gửi bố', 'gửi mẹ', 'biếu bố', 'biếu mẹ'
  ])],
  // Tầng 2: Nợ & Cho vay (ưu tiên trước Quà tặng để "cho vay/cho mượn" không dính "cho <tên>")
  ['Nợ & Cho vay', buildWordRegex_([
    'trả nợ', 'nợ', 'cho vay', 'cho mượn', 'vay', 'mượn', 'trả góp'
  ])],
  // Tầng 3: Dịch vụ số & Phần mềm / Công nghệ
  ['Dịch vụ số', buildWordRegex_([
    'gemini', 'gemini pro', 'chatgpt', 'gpt', 'claude', 'copilot', 'cursor',
    'ytb', 'youtube', 'netflix', 'spotify', 'icloud', 'google one', 'gg one',
    'gg plus', 'g1', 'vpn', 'vps', 'host', 'hosting', 'domain', 'tên miền',
    'server', 'api', 'canva', 'capcut', 'zoom', 'notion', 'github',
    'microsoft 365', 'office 365', 'dropbox', 'cloud', 'app store', 'ch play'
  ])],
  // Tầng 4: Hóa đơn tiện ích định kỳ cụ thể (không bắt từ "nước" đơn lẻ)
  ['Hóa đơn', buildWordRegex_([
    'hóa đơn', 'tiền điện', 'hóa đơn điện', 'tiền nước', 'hóa đơn nước', 'nước sinh hoạt',
    'wifi', 'internet', 'tiền mạng', 'cước mạng', 'mua gas', 'đổi gas', 'tiền gas',
    'bình gas', 'gas', 'cước', 'nạp đt', 'nạp tiền đt', 'nạp thẻ', 'thẻ cào',
    'điện thoại', 'tiền đt', '4g', '5g', 'truyền hình', 'phí dịch vụ', 'phí quản lý', 'tiền rác'
  ])],
  // Tầng 5: Di chuyển
  ['Di chuyển', buildWordRegex_([
    'đổ xăng', 'xăng', 'đổ dầu', 'rửa xe', 'đồ rửa xe', 'sửa xe', 'thay nhớt',
    'bảo dưỡng', 'gửi xe', 'vé xe', 'grab', 'taxi', 'be', 'xanh sm', 'gojek',
    'xe ôm', 'bus', 'xe buýt', 'tàu', 'vé tàu', 'vé máy bay', 'máy bay',
    'cầu đường', 'phí đường', 'lốp xe', 'xăm xe', 'xe'
  ])],
  // Tầng 6: Sức khỏe
  ['Sức khỏe', buildWordRegex_([
    'thuốc', 'mua thuốc', 'thuốc ngậm', 'c sủi', 'vitamin', 'thực phẩm chức năng',
    'khám', 'khám bệnh', 'bệnh viện', 'phòng khám', 'nha khoa', 'bác sĩ', 'y tế',
    'xét nghiệm', 'dán vết thương', 'băng cá nhân', 'băng gạc', 'khẩu trang',
    'bảo hiểm y tế', 'gym', 'thể thao', 'cầu lông', 'bóng đá'
  ])],
  // Tầng 7: Chăm sóc cá nhân
  ['Chăm sóc cá nhân', buildWordRegex_([
    'cắt tóc', 'gội đầu', 'làm tóc', 'nhuộm tóc', 'chăm sóc da', 'skincare',
    'spa', 'mỹ phẩm', 'sữa rửa mặt', 'kem chống nắng', 'tẩy trang', 'toner',
    'serum', 'kem dưỡng', 'son', 'nước hoa', 'dầu gội', 'sữa tắm',
    'lăn khử mùi', 'dao cạo', 'làm móng', 'nail'
  ])],
  // Tầng 8: Cà phê & đồ uống (đặt trước Ăn uống để "cafe + kẹo", "mời nước" vào đúng nhóm)
  ['Cà phê & đồ uống', buildWordRegex_([
    'cà phê', 'cafe', 'cf', 'trà sữa', 'trà đá', 'trà chanh', 'trà đào', 'matcha',
    'sinh tố', 'nước ép', 'nước mía', 'nước ngọt', 'nước suối', 'mời nước',
    'uống nước', 'nước uống', 'đồ uống', 'bia', 'rượu', 'nhậu',
    'highlands', 'phúc long', 'katinat', 'starbucks', 'trà'
  ])],
  // Tầng 9: Ăn uống
  ['Ăn uống', buildWordRegex_([
    'ăn', 'cơm', 'phở', 'bún', 'mì', 'miến', 'hủ tiếu', 'cháo', 'xôi',
    'bánh', 'bánh mì', 'bánh tiêu', 'xúc xích', 'vịt quay', 'gà rán', 'gà',
    'thịt', 'cá', 'tôm', 'rau', 'trứng', 'sữa', 'kẹo', 'bim bim', 'snack',
    'trái cây', 'hoa quả', 'lẩu', 'nướng', 'buffet', 'pizza', 'burger', 'sushi',
    'liên hoan', 'quán ăn', 'nhà hàng', 'đồ ăn', 'food', 'đi chợ', 'chợ',
    'siêu thị', 'bữa sáng', 'bữa trưa', 'bữa tối', 'ăn sáng', 'ăn trưa', 'ăn tối',
    'ăn vặt', 'ăn vjawt'
  ])],
  // Tầng 10: Nhà ở & đồ gia dụng sinh hoạt
  ['Nhà ở', buildWordRegex_([
    'thuê nhà', 'tiền nhà', 'tiền phòng', 'phòng trọ', 'sửa nhà', 'nội thất',
    'vòi nước', 'bóng đèn', 'ổ cắm', 'dây điện', 'đồ gia dụng', 'gia dụng',
    'nước xả vải', 'nước giặt', 'bột giặt', 'nước rửa chén', 'nước lau sàn',
    'tinh dầu', 'lọ đựng tinh dầu', 'giấy vệ sinh', 'khăn giấy', 'chổi',
    'thùng rác', 'chăn ga', 'gối'
  ])],
  // Tầng 11: Giải trí
  ['Giải trí', buildWordRegex_([
    'giải trí', 'vietlot', 'vietlott', 'vé số', 'xổ số', 'phim', 'rạp phim',
    'cgv', 'lotte cinema', 'game', 'nạp game', 'donate', 'steam', 'du lịch',
    'karaoke', 'bida', 'bi-a', 'bowling', 'concert', 'vé xem', 'tham quan'
  ])],
  // Tầng 12: Quà tặng & Hiếu hỉ / Cỗ bàn (bao gồm mẫu "Cho <tên>")
  ['Quà tặng', buildWordRegex_([
    'quà', 'tặng', 'sinh nhật', 'cưới', 'đám cưới', 'mừng', 'mừng cưới',
    'phong bì', 'hiếu hỉ', 'đám giỗ', 'cỗ', 'đồ cỗ', 'đi cỗ', 'lì xì',
    'biếu', 'hoa tươi'
  ])],
  ['Quà tặng', /^cho\s+[a-zA-Z\u00C0-\u024F\u1E00-\u1EFF]+$/i],
  // Tầng 13: Mua sắm
  ['Mua sắm', buildWordRegex_([
    'mua sắm', 'shopee', 'lazada', 'tiki', 'tiktok shop', 'quần áo', 'quần',
    'áo', 'áo mưa', 'váy', 'giày', 'dép', 'tất', 'vớ', 'túi', 'balo', 'ví',
    'đồng hồ', 'dây đồng hồ', 'dán đồng hồ', 'dây đeo', 'kính', 'mũ', 'nón',
    'phụ kiện', 'tai nghe', 'sạc', 'cáp', 'ốp lưng', 'chuột', 'bàn phím',
    'màn hình', 'tắm chó mèo', 'chó mèo', 'thú cưng', 'cát mèo', 'hạt mèo', 'đồ dùng'
  ])],
  // Tầng 14: Học tập
  ['Học tập', buildWordRegex_([
    'học', 'học phí', 'khóa học', 'course', 'sách', 'vở', 'bút',
    'văn phòng phẩm', 'đào tạo', 'chứng chỉ', 'lệ phí thi'
  ])],
  // Tầng 15: Đầu tư
  ['Đầu tư', buildWordRegex_([
    'đầu tư', 'cổ phiếu', 'chứng khoán', 'quỹ', 'crypto', 'bitcoin', 'vàng',
    'tiết kiệm', 'gửi tiết kiệm'
  ])]
];

// Bảng quy tắc phân loại THU tĩnh
const INCOME_RULES_STATIC = [
  ['Lương', buildWordRegex_(['lương', 'salary', 'payroll', 'ứng lương'])],
  ['Thưởng', buildWordRegex_(['thưởng', 'bonus', 'hoa hồng', 'commission', 'lì xì'])],
  ['Thu nợ & Hoàn tiền', buildWordRegex_([
    'trả', 'trả nợ', 'trả tiền', 'thu nợ', 'hoàn tiền', 'refund', 'cashback',
    'share tiền', 'chia tiền'
  ])],
  ['Đầu tư', buildWordRegex_(['lãi', 'tiết kiệm', 'cổ tức', 'đầu tư', 'chứng khoán', 'crypto'])]
];

const LEARNED_RULES_PROP = 'learnedCategoryRules';
const MAX_LEARNED_RULES = 200;

function normalizeNoteKey_(note, type) {
  const clean = String(note || '').trim().toLowerCase().replace(/\s+/g, ' ');
  return clean ? (type === 'Thu' ? 'Thu' : 'Chi') + ':' + clean : '';
}

function getLearnedCategoryRules_() {
  try {
    const raw = PropertiesService.getDocumentProperties().getProperty(LEARNED_RULES_PROP);
    if (!raw) return {};
    const parsed = JSON.parse(raw);
    return (parsed && typeof parsed === 'object') ? parsed : {};
  } catch (e) {
    return {};
  }
}

function saveLearnedCategoryRule_(note, type, category) {
  const key = normalizeNoteKey_(note, type);
  const cat = String(category || '').trim();
  if (!key || !cat) return;

  const map = getLearnedCategoryRules_();
  delete map[key]; // Đưa key mới sửa lên cuối để giữ thứ tự LRU
  map[key] = cat;

  const keys = Object.keys(map);
  if (keys.length > MAX_LEARNED_RULES) {
    for (let i = 0; i < keys.length - MAX_LEARNED_RULES; i++) {
      delete map[keys[i]];
    }
  }

  try {
    PropertiesService.getDocumentProperties().setProperty(LEARNED_RULES_PROP, JSON.stringify(map));
  } catch (e) {
    // Bỏ qua nếu vượt quota PropertiesService
  }
}

/**
 * Nhận diện các trường hợp bị phân loại sai do quy tắc cũ (khớp chuỗi con hoặc từ khóa "nước"/"điện" quá rộng)
 */
function isLegacyMisclassified_(oldCategory, note, type) {
  if (!oldCategory || oldCategory === 'Khác' || oldCategory === 'Thu nhập khác') return true;
  if (type === 'Thu') return false;

  const t = String(note || '').toLowerCase();
  if (oldCategory === 'Ăn uống' && /xăng/i.test(t)) return true;
  if (oldCategory === 'Gia đình' && /gemini/i.test(t)) return true;
  if (oldCategory === 'Hóa đơn' && /mời nước|xúc xích|xả vải|vòi nước/i.test(t)) return true;
  if (oldCategory === 'Nhà ở' && /tiền điện|wifi/i.test(t)) return true;
  return false;
}

/**
 * Tự động phân loại danh mục theo thứ tự: Thói quen đã học -> Quy tắc ranh giới từ chuẩn tiếng Việt
 */
function detectCategory_(note, type, learnedMap) {
  const text = String(note || '').trim();
  if (!text) return type === 'Thu' ? 'Thu nhập khác' : 'Khác';

  const map = learnedMap || getLearnedCategoryRules_();
  const learnedKey = normalizeNoteKey_(text, type);
  if (learnedKey && map[learnedKey]) {
    return map[learnedKey];
  }

  const rules = type === 'Thu' ? INCOME_RULES_STATIC : EXPENSE_RULES_STATIC;
  for (let i = 0; i < rules.length; i++) {
    if (rules[i][1].test(text)) return rules[i][0];
  }

  return type === 'Thu' ? 'Thu nhập khác' : 'Khác';
}

/**
 * Phân loại lại thông minh: chỉ cập nhật các dòng ở mục "Khác"/"Thu nhập khác"/trống
 * hoặc có dấu hiệu bị sai quy tắc cũ, bảo toàn các giao dịch người dùng đã sửa tay.
 */
function recategorizeAllTransactions() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw new Error('Hệ thống đang bận, thử lại sau ít giây.');
  }

  try {
    const sheet = getOrCreateSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return { updated: 0, total: 0 };
    }

    const total = lastRow - 1;
    const learnedMap = getLearnedCategoryRules_();
    // Đọc 4 cột liên tiếp: Loại (C), Số tiền (D), Danh mục (E), Nội dung (F)
    const range = sheet.getRange(2, 3, total, 4);
    const values = range.getValues();
    const newCategories = [];
    let updated = 0;

    for (let i = 0; i < values.length; i++) {
      const type = String(values[i][0] || 'Chi').trim();
      const oldCategory = String(values[i][2] || '').trim();
      const note = String(values[i][3] || '').trim();

      if (isLegacyMisclassified_(oldCategory, note, type)) {
        const nextCategory = detectCategory_(note, type, learnedMap);
        if (nextCategory !== oldCategory) {
          updated++;
        }
        newCategories.push([nextCategory]);
      } else {
        newCategories.push([oldCategory]);
      }
    }

    if (updated > 0) {
      // Chỉ ghi đè duy nhất cột Danh mục (Cột E = cột 5)
      sheet.getRange(2, 5, total, 1).setValues(newCategories);
      SpreadsheetApp.flush();
    }

    return { updated: updated, total: total };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================
// TRANSACTION CRUD (THÊM / SỬA / XÓA AN TOÀN)
// ============================================================

/**
 * Xác định thời gian giao dịch: mặc định là hiện tại, hoặc ngày tuỳ chọn (YYYY-MM-DD / Date)
 * Với chuỗi YYYY-MM-DD, giữ đúng ngày theo múi giờ Sheet và ghép giờ hiện tại để sắp xếp tự nhiên.
 */
function resolveTransactionDate_(customDate) {
  const now = new Date();
  if (customDate === undefined || customDate === null || customDate === '') {
    return now;
  }

  const str = String(customDate).trim();
  if (!str) return now;

  const isoDayMatch = str.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (isoDayMatch) {
    const year = parseInt(isoDayMatch[1], 10);
    const month = parseInt(isoDayMatch[2], 10);
    const day = parseInt(isoDayMatch[3], 10);
    const res = new Date(year, month - 1, day, now.getHours(), now.getMinutes(), now.getSeconds());
    if (!isNaN(res.getTime()) &&
        res.getFullYear() === year &&
        res.getMonth() === month - 1 &&
        res.getDate() === day) {
      return res;
    }
    throw new Error('Ngày giao dịch không hợp lệ.');
  }

  const parsed = parseDateSafe_(customDate);
  if (!parsed) {
    throw new Error('Ngày giao dịch không hợp lệ.');
  }
  return parsed;
}

function addTransaction(text, customDate) {
  if (!text || !String(text).trim()) {
    throw new Error('Bạn chưa nhập nội dung.');
  }

  const parsed = parseInput(text);
  const txDate = resolveTransactionDate_(customDate);
  const lock = LockService.getScriptLock();

  if (!lock.tryLock(10000)) {
    throw new Error('Hệ thống đang bận, thử lại sau ít giây.');
  }

  try {
    const sheet = getOrCreateSheet_();
    const id = Utilities.getUuid();

    sheet.appendRow([
      id,
      txDate,
      parsed.type,
      parsed.amount,
      parsed.category,
      parsed.note,
      text
    ]);

    adjustMetaTotals_(parsed.type, parsed.amount);
    SpreadsheetApp.flush();

    return {
      id: id,
      type: parsed.type,
      amount: parsed.amount,
      category: parsed.category,
      note: parsed.note,
      timestamp: txDate.toISOString()
    };
  } finally {
    lock.releaseLock();
  }
}

function deleteTransaction(id) {
  if (!id) throw new Error('Thiếu mã giao dịch.');

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw new Error('Hệ thống đang bận, thử lại sau ít giây.');
  }

  try {
    const sheet = getOrCreateSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: false };

    // Chỉ đọc duy nhất 1 cột ID (Cột A) để tìm dòng cần xóa nhanh nhất
    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();

    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]).trim() === String(id).trim()) {
        const rowIndex = i + 2;
        // Đọc Loại & Số tiền của dòng đó để trừ META
        const rowMeta = sheet.getRange(rowIndex, 3, 1, 2).getValues()[0];
        const type = String(rowMeta[0] || 'Chi').trim();
        const amount = cleanNumber_(rowMeta[1]);

        sheet.deleteRow(rowIndex);
        adjustMetaTotals_(type, -amount);
        SpreadsheetApp.flush();

        return { success: true };
      }
    }

    return { success: false };
  } finally {
    lock.releaseLock();
  }
}

function updateTransaction(id, updates) {
  if (!id) throw new Error('Thiếu mã giao dịch.');
  updates = updates || {};

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw new Error('Hệ thống đang bận, thử lại sau ít giây.');
  }

  try {
    const sheet = getOrCreateSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) throw new Error('Không tìm thấy giao dịch.');

    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();

    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]).trim() !== String(id).trim()) continue;

      const row = i + 2;
      const currentRow = sheet.getRange(row, 1, 1, HEADERS.length).getValues()[0];
      const oldType = String(currentRow[2] || 'Chi').trim();
      const oldAmount = cleanNumber_(currentRow[3]);

      if (updates.type === 'Thu' || updates.type === 'Chi') {
        sheet.getRange(row, 3).setValue(updates.type);
      }

      let newAmount = oldAmount;
      if (updates.amount !== undefined && updates.amount !== null && updates.amount !== '') {
        const amount = cleanNumber_(updates.amount);
        if (!isFinite(amount) || amount <= 0) {
          throw new Error('Số tiền không hợp lệ.');
        }
        newAmount = Math.round(amount);
        sheet.getRange(row, 4).setValue(newAmount);
      }

      const oldCategory = String(currentRow[4] || '').trim();
      const oldNote = String(currentRow[5] || '').trim();

      if (updates.category) {
        sheet.getRange(row, 5).setValue(String(updates.category).trim());
      }

      if (updates.note !== undefined) {
        const note = String(updates.note).trim();
        if (!note) throw new Error('Nội dung không được để trống.');
        sheet.getRange(row, 6).setValue(note);
      }

      const newType = (updates.type === 'Thu' || updates.type === 'Chi') ? updates.type : oldType;
      const finalCategory = updates.category ? String(updates.category).trim() : oldCategory;
      const finalNote = updates.note !== undefined ? String(updates.note).trim() : oldNote;

      // Tự động học thói quen nếu người dùng đổi danh mục bằng tay
      if (updates.category && finalCategory && finalCategory !== oldCategory && finalNote) {
        saveLearnedCategoryRule_(finalNote, newType, finalCategory);
      }

      if (oldType === newType) {
        adjustMetaTotals_(oldType, newAmount - oldAmount);
      } else {
        adjustMetaTotals_(oldType, -oldAmount);
        adjustMetaTotals_(newType, newAmount);
      }

      SpreadsheetApp.flush();

      const updatedRow = sheet.getRange(row, 1, 1, HEADERS.length).getValues()[0];
      const date = parseDateSafe_(updatedRow[1]);

      return {
        id: updatedRow[0] || null,
        timestamp: date ? date.toISOString() : new Date().toISOString(),
        type: updatedRow[2] || 'Chi',
        amount: cleanNumber_(updatedRow[3]),
        category: updatedRow[4] || 'Khác',
        note: updatedRow[5] || ''
      };
    }

    throw new Error('Không tìm thấy giao dịch.');
  } finally {
    lock.releaseLock();
  }
}

// ============================================================
// ĐỌC DỮ LIỆU THEO KHOẢNG THỜI GIAN (BATCH READ TỐI ƯU)
// ============================================================

function rowsToTransactions_(values) {
  return values
    .map(row => {
      const date = parseDateSafe_(row[1]);
      if (!date) return null;
      return {
        id: row[0] || null,
        timestamp: date.toISOString(),
        type: row[2] || 'Chi',
        amount: cleanNumber_(row[3]),
        category: row[4] || detectCategory_(row[5], row[2]),
        note: row[5] || ''
      };
    })
    .filter(item => item && item.id);
}

/**
 * Lấy danh sách giao dịch trong khoảng thời gian [startIso, endIso)
 * TỐI ƯU HÓA: Quét 1 lần duy nhất cột Thời gian (B) thay cho Binary Search
 * Hoạt động chính xác 100% kể cả khi bảng tính bị sắp xếp (Sort) hoặc sai thứ tự
 */
function getTransactionsInRange(startIso, endIso) {
  const sheet = getOrCreateSheet_();
  const lastRow = sheet.getLastRow();
  const totalDataRows = Math.max(0, lastRow - 1);
  if (totalDataRows === 0) return [];

  const start = startIso ? parseDateSafe_(startIso) : null;
  const end = endIso ? parseDateSafe_(endIso) : null;

  // 1. Đọc duy nhất 1 cột Thời gian (Cột B) chỉ với 1 network call
  const dateValues = sheet.getRange(2, 2, totalDataRows, 1).getValues();
  const matchedIndices = [];

  for (let i = 0; i < dateValues.length; i++) {
    const raw = dateValues[i][0];
    if (!raw) continue;
    const d = parseDateSafe_(raw);
    if (!d) continue;

    if (start && d < start) continue;
    if (end && d >= end) continue;

    matchedIndices.push(i);
  }

  if (matchedIndices.length === 0) return [];

  // 2. Đọc theo cụm (Clustered Batch Read) tối ưu hóa số lần gọi Google Sheets API
  // Gom các dòng kế tiếp nhau (khoảng cách <= 5 dòng) vào chung 1 khối
  const clusters = [];
  let curCluster = { start: matchedIndices[0], end: matchedIndices[0], indices: [matchedIndices[0]] };

  for (let i = 1; i < matchedIndices.length; i++) {
    const idx = matchedIndices[i];
    if (idx - curCluster.end <= 5) {
      curCluster.end = idx;
      curCluster.indices.push(idx);
    } else {
      clusters.push(curCluster);
      curCluster = { start: idx, end: idx, indices: [idx] };
    }
  }
  clusters.push(curCluster);

  const selectedRows = [];
  clusters.forEach(cluster => {
    const startRow = 2 + cluster.start;
    const span = cluster.end - cluster.start + 1;
    const blockValues = sheet.getRange(startRow, 1, span, HEADERS.length).getValues();
    const matchSubSet = new Set(cluster.indices.map(id => id - cluster.start));
    for (let k = 0; k < blockValues.length; k++) {
      if (matchSubSet.has(k)) {
        selectedRows.push(blockValues[k]);
      }
    }
  });

  return rowsToTransactions_(selectedRows);
}

/**
 * Tính tổng Thu và Chi trong khoảng thời gian [startIso, endIso)
 * Chỉ đọc 1 range duy nhất gồm 3 cột (B, C, D) -> Tốc độ cực nhanh ~50ms
 */
function getExpenseSumInRange(startIso, endIso) {
  const sheet = getOrCreateSheet_();
  const lastRow = sheet.getLastRow();
  const totalDataRows = Math.max(0, lastRow - 1);
  if (totalDataRows === 0) return { income: 0, expense: 0 };

  const start = startIso ? parseDateSafe_(startIso) : null;
  const end = endIso ? parseDateSafe_(endIso) : null;

  // Đọc 3 cột Thời gian, Loại, Số tiền (Cột B, C, D)
  const values = sheet.getRange(2, 2, totalDataRows, 3).getValues();

  let income = 0;
  let expense = 0;

  for (let i = 0; i < values.length; i++) {
    const rawDate = values[i][0];
    if (!rawDate) continue;
    const d = parseDateSafe_(rawDate);
    if (!d) continue;

    if (start && d < start) continue;
    if (end && d >= end) continue;

    const type = String(values[i][1] || '').trim();
    const amount = cleanNumber_(values[i][2]);

    if (type === 'Thu') {
      income += amount;
    } else {
      expense += amount;
    }
  }

  return { income: income, expense: expense };
}

/**
 * Đọc theo phân trang cho chế độ xem "Tất cả"
 */
function getTransactionsChunk(offset, limit) {
  offset = Math.max(0, Number(offset) || 0);
  limit = Math.max(1, Number(limit) || 3000);

  const sheet = getOrCreateSheet_();
  const lastRow = sheet.getLastRow();
  const totalDataRows = Math.max(0, lastRow - 1);

  if (offset >= totalDataRows) {
    return { rows: [], total: totalDataRows };
  }

  const startRow = 2 + offset;
  const rowsToRead = Math.min(limit, totalDataRows - offset);

  const values = sheet.getRange(startRow, 1, rowsToRead, HEADERS.length).getValues();
  return { rows: rowsToTransactions_(values), total: totalDataRows };
}
