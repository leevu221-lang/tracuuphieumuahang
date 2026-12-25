/**
 * ========================================================================================
 * HỆ THỐNG TRA CỨU & QUẢN LÝ PHIẾU MUA HÀNG (PMH) - GOOGLE APPS SCRIPT
 * Dành cho trang tính: 1841 - PHIẾU MUA HÀNG EVENT
 * ========================================================================================
 */

// Tên trang tính chứa dữ liệu phiếu mua hàng (để trống "" sẽ tự động lấy trang tính đang chọn)
const SHEET_NAME = "PMH";

/**
 * 1. Tự động tạo Menu "🏷️ Tra Cứu Phiếu Mua Hàng" trên thanh công cụ khi mở Sheet
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu("🏷️ Tra Cứu Phiếu Mua Hàng")
    .addItem("🔍 Mở Form Tra Cứu (Sidebar bên phải)", "showSidebar")
    .addItem("🖥️ Mở Form Tra Cứu (Cửa sổ lớn Dialog)", "showDialog")
    .addSeparator()
    .addItem("👑 Quản Lý & Tạo Bản Sao Ứng Dụng (CLONES)", "setupClonesSheetPrompt")
    .addItem("🧹 Dọn Dẹp Sheet PMH2 (Chỉ giữ User 43751 & 7721)", "cleanPmh2SheetData")
    .addItem("⚡ Cài đặt Cột Checkbox & Định dạng Sheet", "setupSheetFormatting")
    .addItem("ℹ️ Hướng Dẫn Sử Dụng", "showHelp")
    .addToUi();
}

/**
 * 2. Mở form dưới dạng Sidebar bên phải màn hình (Khuyên dùng)
 */
function showSidebar() {
  const html = getAppHtmlOutput()
    .setTitle("Tra Cứu Mã Phiếu Mua Hàng")
    .setWidth(400);
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * 3. Mở form dưới dạng Hộp thoại (Modal Dialog) ở giữa màn hình
 */
function showDialog() {
  const html = getAppHtmlOutput()
    .setWidth(980)
    .setHeight(720);
  SpreadsheetApp.getUi().showModalDialog(html, "Tra Cứu & Quản Lý Phiếu Mua Hàng");
}

/**
 * 4. Mở qua link Web App và API tiếp nhận dữ liệu từ GitHub Pages
 */
function doGet(e) {
  return handleApiOrHtml(e);
}

function doPost(e) {
  return handleApiOrHtml(e);
}

function handleApiOrHtml(e) {
  let params = (e && e.parameter) ? Object.assign({}, e.parameter) : {};
  let postBody = null;

  if (e && e.postData && e.postData.contents) {
    try {
      postBody = JSON.parse(e.postData.contents);
      for (const k in postBody) {
        if (params[k] === undefined) params[k] = postBody[k];
      }
    } catch (err) {
      if (!params.data) params.data = e.postData.contents;
    }
  }

  // API 1: Cập nhật trạng thái phiếu mua hàng (Sheet 1 hoặc sheet PMH2)
  if (params && (params.action === "markUsed" || params.action === "mark")) {
    const row = parseInt(params.row || params.rowIndex, 10);
    const isUsed = (params.used === "true" || params.used === true || params.used === "1");
    const targetCode = params.code ? String(params.code).trim() : "";
    const sheetName = params.sheet ? String(params.sheet).trim() : "";
    const user = params.user ? String(params.user).trim() : "";
    const targetSheetId = params.sheetId || (postBody && postBody.sheetId) || "";
    const res = markVoucher(row, isUsed, targetCode, sheetName, user, targetSheetId);
    return ContentService.createTextOutput(JSON.stringify(res))
      .setMimeType(ContentService.MimeType.JSON);
  }

  // API 2: Dán và lưu ngược dữ liệu vào sheet PMH (Sheet 1)
  if (params && (params.action === "savePmh" || params.action === "appendPmh")) {
    const rawData = params.data || (postBody && postBody.data) || "";
    const mode = params.mode || "append"; // 'append' hoặc 'overwrite'
    const targetSheetId = params.sheetId || (postBody && postBody.sheetId) || "";
    const res = savePmhData(rawData, mode, targetSheetId);
    return ContentService.createTextOutput(JSON.stringify(res))
      .setMimeType(ContentService.MimeType.JSON);
  }

  // API 2b: Dán và lưu ngược dữ liệu vào sheet PMH2
  if (params && (params.action === "savePmh2" || params.action === "appendPmh2")) {
    const rawData = params.data || (postBody && postBody.data) || "";
    const mode = params.mode || "append"; // 'append' hoặc 'overwrite'
    const targetSheetId = params.sheetId || (postBody && postBody.sheetId) || "";
    const res = savePmh2Data(rawData, mode, targetSheetId);
    return ContentService.createTextOutput(JSON.stringify(res))
      .setMimeType(ContentService.MimeType.JSON);
  }

  // API 3: Lấy danh sách phiếu mua hàng dạng JSON
  if (params && params.action === "getData") {
    const sheetName = params.sheet ? String(params.sheet).trim() : "";
    const data = getSheetData(sheetName);
    return ContentService.createTextOutput(JSON.stringify(data))
      .setMimeType(ContentService.MimeType.JSON);
  }

  // API 4: Lấy trạng thái ẩn/hiện 3 tab (Sheet 1, Giờ Vàng Giá Sốc và PMH2)
  if (params && params.action === "getTabVisibility") {
    const vis = getTabVisibility();
    return ContentService.createTextOutput(JSON.stringify({ success: true, visibility: vis }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  // API 5: Lưu trạng thái ẩn/hiện 3 tab (Sheet 1, Giờ Vàng Giá Sốc và PMH2)
  if (params && params.action === "setTabVisibility") {
    const sheet1 = params.sheet1 === undefined ? true : (params.sheet1 === "true" || params.sheet1 === true || params.sheet1 === "1");
    const pmh2 = params.pmh2 === undefined ? true : (params.pmh2 === "true" || params.pmh2 === true || params.pmh2 === "1");
    const gvgs = params.gvgs === undefined ? true : (params.gvgs === "true" || params.gvgs === true || params.gvgs === "1");
    const res = setTabVisibility(sheet1, pmh2, gvgs);
    return ContentService.createTextOutput(JSON.stringify(res))
      .setMimeType(ContentService.MimeType.JSON);
  }

  // API 6: Lấy danh sách các bản sao ứng dụng
  if (params && params.action === "getClones") {
    const res = getClonesList();
    return ContentService.createTextOutput(JSON.stringify(res))
      .setMimeType(ContentService.MimeType.JSON);
  }

  // API 7: Lưu hoặc tạo mới bản sao ứng dụng
  if (params && params.action === "saveClone") {
    const slug = params.slug || (postBody && postBody.slug);
    const name = params.name || (postBody && postBody.name);
    const sheetId = params.sheetId || (postBody && postBody.sheetId);
    const webAppUrl = params.webAppUrl || (postBody && postBody.webAppUrl);
    const status = params.status || (postBody && postBody.status);
    const res = saveCloneRecord(slug, name, sheetId, webAppUrl, status);
    return ContentService.createTextOutput(JSON.stringify(res))
      .setMimeType(ContentService.MimeType.JSON);
  }

  // API 8: Xóa bản sao ứng dụng
  if (params && params.action === "deleteClone") {
    const slug = params.slug || (postBody && postBody.slug);
    const res = deleteCloneRecord(slug);
    return ContentService.createTextOutput(JSON.stringify(res))
      .setMimeType(ContentService.MimeType.JSON);
  }

  return getAppHtmlOutput()
    .setTitle("Hệ Thống Tra Cứu Phiếu Mua Hàng")
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * 5. Lấy đối tượng Sheet dữ liệu mục tiêu (hỗ trợ chỉ định SheetName hoặc sheet PMH2)
 */
function getTargetSheet(sheetName, targetSheetId) {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  if (targetSheetId && String(targetSheetId).trim()) {
    try {
      ss = SpreadsheetApp.openById(String(targetSheetId).trim());
    } catch (e) {
      console.warn("Không mở được sheetById:", targetSheetId, e);
    }
  }
  let sheet = null;
  if (sheetName) {
    sheet = ss.getSheetByName(sheetName);
    if (!sheet && sheetName.toUpperCase() === "PMH2") {
      sheet = ss.insertSheet("PMH2");
    }
  }
  if (!sheet && SHEET_NAME) {
    sheet = ss.getSheetByName(SHEET_NAME);
  }
  if (!sheet) {
    sheet = ss.getActiveSheet();
  }
  return sheet;
}

/**
 * 6. Đọc toàn bộ dữ liệu phiếu mua hàng và trạng thái từ Sheet
 * Phân tích cấu trúc từng dòng:
 * "Ngày DD/MM/YYYY : Mã Phiếu mua hàng [X] - dùng cho [Tên sản phẩm]: [Mã phiếu]"
 */
function getSheetData() {
  const sheet = getTargetSheet();
  const lastRow = sheet.getLastRow();
  
  if (lastRow < 2) {
    return {
      success: true,
      dates: [],
      products: [],
      items: []
    };
  }

  // Đọc tối đa 3 cột: A (Nội dung phiếu), B (Checkbox Đã dùng), C (Thời gian sử dụng)
  const maxCol = Math.max(sheet.getLastColumn(), 3);
  const dataRange = sheet.getRange(1, 1, lastRow, maxCol).getValues();

  const items = [];
  const datesSet = {};
  const productsSet = {};

  const now = new Date();
  const pad = function(n) { return n < 10 ? '0' + n : String(n); };
  const defDate = pad(now.getDate()) + '/' + pad(now.getMonth() + 1) + '/' + now.getFullYear();

  function normDateStr(input) {
    if (!input) return "";
    const s = String(input).trim();
    let m = s.match(/^(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{4})$/);
    if (m) {
      const d = Number(m[1]), mo = Number(m[2]), y = Number(m[3]);
      if (d >= 1 && d <= 31 && mo >= 1 && mo <= 12) return pad(d) + '/' + pad(mo) + '/' + y;
    }
    m = s.match(/^(\d{4})[\/\-\.](\d{1,2})[\/\-\.](\d{1,2})$/);
    if (m) {
      const y = Number(m[1]), mo = Number(m[2]), d = Number(m[3]);
      if (d >= 1 && d <= 31 && mo >= 1 && mo <= 12) return pad(d) + '/' + pad(mo) + '/' + y;
    }
    return "";
  }

  function isVoucherTok(tok) {
    const s = String(tok || "").trim();
    if (!/^[A-Za-z0-9_-]{5,24}$/.test(s)) return false;
    const upper = s.toUpperCase();
    if (/^(TRUE|FALSE|STT|DATE|NGAY|CODE|NOTE|STATUS|NULL|NONE|ADMIN|EVENT|TOTAL|PMH)$/.test(upper)) return false;
    const hasDigit = /\d/.test(s);
    const hasLetter = /[A-Za-z]/.test(s);
    return (hasDigit && hasLetter) || (hasDigit && s.length >= 6) || (hasLetter && s === upper && s.length >= 6);
  }

  let currentDateCtx = defDate;
  let currentProdCtx = "";

  for (let r = 0; r < dataRange.length; r++) {
    const rawText = String(dataRange[r][0] || "").trim();
    if (!rawText || /^[━\-=─_~*#•·.]{3,}$/.test(rawText)) continue;
    if (/^NỘI DUNG PHIẾU MUA HÀNG$/i.test(rawText)) continue;

    // Dòng chỉ chứa tiêu đề ngày
    const dateHdr = rawText.match(/^(?:[-–—*•]+\s*)?(?:Ngày\s+)?(\d{1,2}[\/\-\.]\d{1,2}[\/\-\.]\d{4})\s*[:\-–—*•]*$/i);
    if (dateHdr) {
      const nd = normDateStr(dateHdr[1]);
      if (nd) {
        currentDateCtx = nd;
        currentProdCtx = "";
        continue;
      }
    }

    let dateStr = currentDateCtx;
    let rest = rawText;
    const dateMatch = rawText.match(/^(?:Ngày\s+)?(\d{1,2}[\/\-\.]\d{1,2}[\/\-\.]\d{4})\s*[:\-–—|]\s*(.*)$/i)
      || rawText.match(/^Ngày\s+(\d{1,2}[\/\-\.]\d{1,2}[\/\-\.]\d{4})\s+(.*)$/i);
    if (dateMatch) {
      const nd = normDateStr(dateMatch[1]);
      if (nd) {
        dateStr = nd;
        rest = dateMatch[2].trim();
      }
    }

    let voucherNum = "";
    const mPrefix = rest.match(/^(?:(?:STT|Số|#)\s*)?Mã\s*(?:Phiếu\s*mua\s*hàng|Phiếu|PMH)\s*(\d+)\s*(?:[-–—:]\s*)?(?:dùng\s*cho\s*)?(.*)$/i);
    if (mPrefix && mPrefix[2] && mPrefix[2].trim()) {
      voucherNum = mPrefix[1].trim();
      rest = mPrefix[2].trim();
    }

    if (/:\s*$/.test(rest)) {
      currentProdCtx = rest.replace(/:+\s*$/, "").trim();
      continue;
    }

    let product = "";
    let codePart = "";

    if (rest.indexOf(":") !== -1) {
      const trailingCodeColon = rest.match(/^(.+?)\s*:\s*([A-Za-z0-9_-]{4,24}(?:\s*[,;/|]\s*[A-Za-z0-9_-]{4,24})*)\s*$/);
      if (trailingCodeColon) {
        product = trailingCodeColon[1].trim();
        codePart = trailingCodeColon[2].trim();
      } else {
        const lastColon = rest.lastIndexOf(":");
        product = rest.substring(0, lastColon).trim();
        codePart = rest.substring(lastColon + 1).trim();
      }
    } else {
      const standalone = rest.match(/^(?:(?:Mã\s*)?(\d+)\s*[.):\-–—]\s*|[•·\-\*➜]+\s*)?([A-Za-z0-9_-]{6,24})\s*$/i);
      if (standalone && isVoucherTok(standalone[2])) {
        if (!voucherNum && standalone[1]) voucherNum = standalone[1].trim();
        product = currentProdCtx || "Phiếu mua hàng";
        codePart = standalone[2].trim();
      } else {
        const arrowM = rest.match(/^(.+?)\s*(?:➜|➤|=>|->|\|)\s*(.+)$/);
        if (arrowM && arrowM[1].trim() && arrowM[2].trim()) {
          product = arrowM[1].trim();
          codePart = arrowM[2].trim();
        } else {
          const dashM = rest.match(/^(.+?)\s+[-–—]\s+([A-Za-z0-9_-]{5,24})\s*$/);
          if (dashM && isVoucherTok(dashM[2])) {
            product = dashM[1].trim();
            codePart = dashM[2].trim();
          }
        }
      }
    }

    if (!product || !codePart) continue;

    // Kiểm tra trạng thái cột B
    const colBVal = dataRange[r][1];
    const isUsed = (colBVal === true || String(colBVal).toUpperCase() === "TRUE" || String(colBVal).toLowerCase() === "đã sử dụng" || String(colBVal).toLowerCase() === "x");
    const usedTime = dataRange[r][2] ? String(dataRange[r][2]) : "";

    let codes = [codePart];
    if (/[,;|]/.test(codePart) || /\s+\/\s+/.test(codePart)) {
      const splitC = codePart.split(/\s*(?:[,;|]|\/)\s*/).map(function(p) { return p.trim(); }).filter(Boolean);
      if (splitC.length >= 2 && splitC.every(isVoucherTok)) {
        codes = splitC;
      }
    }

    datesSet[dateStr] = true;
    productsSet[product] = true;

    for (let cIdx = 0; cIdx < codes.length; cIdx++) {
      items.push({
        rowIndex: r + 1, // Dòng 1-indexed trong Google Sheet
        date: dateStr,
        voucherNum: voucherNum ? ("Mã " + voucherNum) : (codes.length > 1 ? ("Mã " + (cIdx + 1)) : ""),
        product: product,
        code: codes[cIdx],
        isUsed: isUsed,
        usedTime: usedTime,
        rawText: rawText
      });
    }
  }

  // Sắp xếp ngày tăng dần
  let dates = Object.keys(datesSet).sort(function(a, b) {
    const pA = a.split("/").map(Number);
    const pB = b.split("/").map(Number);
    const dateA = new Date(pA[2], pA[1] - 1, pA[0]);
    const dateB = new Date(pB[2], pB[1] - 1, pB[0]);
    return dateA - dateB;
  });
  if (!dates.length && items.length) {
    dates = [defDate];
  }

  const products = Object.keys(productsSet).sort();

  // Tự động lọc mã trùng: nếu cùng 1 mã phiếu xuất hiện nhiều lần, chỉ giữ lại 1 mã
  const seenCodes = {};
  const uniqueItems = [];
  for (let k = 0; k < items.length; k++) {
    const codeKey = items[k].code ? String(items[k].code).trim().toUpperCase() : "";
    if (codeKey) {
      if (seenCodes[codeKey]) {
        const existing = seenCodes[codeKey];
        if (items[k].isUsed && !existing.isUsed) {
          existing.isUsed = true;
          existing.usedTime = items[k].usedTime;
        }
        continue; // Bỏ qua bản ghi trùng
      }
      seenCodes[codeKey] = items[k];
    }
    uniqueItems.push(items[k]);
  }

  return {
    success: true,
    sheetName: sheet.getName(),
    totalItems: uniqueItems.length,
    dates: dates,
    products: products,
    items: uniqueItems
  };
}

/**
 * 7. Cập nhật trạng thái phiếu mua hàng (Đã dùng / Chưa dùng)
 * Đồng bộ ngay vào Google Sheet (Hỗ trợ cả Sheet 1 và sheet PMH2):
 * - Tự động cập nhật tất cả các dòng chứa mã phiếu trùng lặp
 * - Cột B: Checkbox TRUE / FALSE
 * - Cột C: Thời gian sử dụng (dd/MM/yyyy HH:mm:ss)
 * - Cột D: User thao tác
 * - Cột A: Gạch ngang chữ (line-through) nếu đã dùng
 */
function markVoucher(rowIndex, isUsed, targetCode, sheetName, user, targetSheetId) {
  try {
    const sheet = getTargetSheet(sheetName, targetSheetId);
    let targetRow = parseInt(rowIndex, 10);
    const lastRow = sheet.getLastRow();

    // Nếu có targetCode, tìm tất cả các dòng chứa targetCode để cập nhật đồng loạt
    const matchedRows = [];
    if (targetCode && lastRow > 0) {
      const colA = sheet.getRange(1, 1, lastRow, 1).getValues();
      for (let i = 0; i < colA.length; i++) {
        if (String(colA[i][0]).indexOf(targetCode) !== -1) {
          matchedRows.push(i + 1);
        }
      }
    }

    if (matchedRows.length === 0 && !isNaN(targetRow) && targetRow >= 1 && targetRow <= lastRow) {
      matchedRows.push(targetRow);
    }

    if (matchedRows.length === 0) {
      return { success: false, message: "Không tìm thấy dòng phù hợp: " + rowIndex };
    }

    let timeStr = "";
    if (isUsed) {
      const now = new Date();
      timeStr = Utilities.formatDate(now, Session.getScriptTimeZone() || "GMT+7", "dd/MM/yyyy HH:mm:ss");
    }

    // Cập nhật tất cả các dòng trùng mã
    for (let m = 0; m < matchedRows.length; m++) {
      const r = matchedRows[m];
      const cellA = sheet.getRange(r, 1);
      const cellB = sheet.getRange(r, 2);
      const cellC = sheet.getRange(r, 3);
      const cellD = sheet.getRange(r, 4);

      if (isUsed) {
        cellB.setValue(true);
        cellC.setValue(timeStr);
        if (user) {
          cellD.setValue(user);
        }

        if (!sheetName || sheetName === "PMH") {
          cellA.setFontLine("line-through");
          cellA.setFontColor("#718096");
        }
      } else {
        cellB.setValue(false);
        cellC.setValue("");
        cellD.setValue("");

        if (!sheetName || sheetName === "PMH") {
          cellA.setFontLine("none");
          cellA.setFontColor("#000000");
        }
      }
    }

    // Đảm bảo dữ liệu được ghi ngay xuống Sheet
    SpreadsheetApp.flush();

    return {
      success: true,
      rowIndex: matchedRows[0],
      matchedRowsCount: matchedRows.length,
      code: targetCode,
      isUsed: isUsed,
      usedTime: timeStr,
      sheet: sheet.getName()
    };
  } catch (err) {
    return {
      success: false,
      message: err.toString()
    };
  }
}

/**
 * Hàm hỗ trợ lọc dữ liệu thô PMH2: CHỈ GIỮ LẠI các khối/dòng thuộc User 43751 & 7721
 * - Tự động loại bỏ các khối dữ liệu của user khác (12241, 161987, ...)
 * - Tự động loại bỏ các dòng phiếu lẻ loi không rõ user
 */
function filterPmh2RawDataForTargetUsers(rawData) {
  if (!rawData || typeof rawData !== "string") return "";
  const targetUsers = ["43751", "7721"];
  const lines = rawData.split(/\r?\n/).map(function(l) { return l.trimEnd(); });
  const resultLines = [];

  function isVoucherOrStatus(l) {
    return l.includes("PMH") || 
           l.includes("➜") || 
           l.includes("❌") || 
           /hết lượt|đã hết|không tồn tại|không có|thất bại|không hợp lệ|\blỗi\b/i.test(l);
  }

  function isSeparator(l) {
    return /^[━\-=─_~*#•·.]{3,}$/.test(l);
  }

  function isTimestampOnly(l) {
    return /^(?:\d{1,2}:\d{2}(?::\d{2})?|\d{1,2}[\/\-\.]\d{1,2}(?:[\/\-\.]\d{2,4})?(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?)$/.test(l);
  }

  for (let i = 0; i < lines.length; i++) {
    const trimmed = lines[i].trim();
    if (!trimmed) continue;

    const isVoucher = isVoucherOrStatus(trimmed);
    const isSep = isSeparator(trimmed);

    // Kiểm tra dòng định danh User mục tiêu (43751 hoặc 7721)
    let matchedUser = null;
    for (let u = 0; u < targetUsers.length; u++) {
      if (trimmed.includes(targetUsers[u])) {
        matchedUser = targetUsers[u];
        break;
      }
    }

    if (matchedUser && isVoucher && !isSep) {
      resultLines.push(trimmed);
      continue;
    }

    if (matchedUser && !isVoucher && !isSep) {
      resultLines.push(trimmed);

      let j = i + 1;
      while (j < lines.length) {
        const nextTrimmed = lines[j].trim();
        if (!nextTrimmed) {
          j++;
          continue;
        }

        const nextIsVoucher = isVoucherOrStatus(nextTrimmed);
        const nextIsSep = isSeparator(nextTrimmed);
        const nextIsTime = isTimestampOnly(nextTrimmed);
        let nextIsTargetUser = false;
        for (let u = 0; u < targetUsers.length; u++) {
          if (nextTrimmed.includes(targetUsers[u])) {
            nextIsTargetUser = true;
            break;
          }
        }
        nextIsTargetUser = nextIsTargetUser && !nextIsVoucher && !nextIsSep;

        // Nếu gặp User khác hoặc User mục tiêu tiếp theo -> dừng khối hiện tại
        if (nextIsTargetUser || (!nextIsVoucher && !nextIsSep && !nextIsTime)) {
          break;
        }

        if (nextIsVoucher) {
          resultLines.push(nextTrimmed);
          j++;
        } else if (nextIsSep) {
          resultLines.push(nextTrimmed);
          j++;
          break;
        } else {
          j++;
        }
      }
      i = j - 1;
    }
  }

  return resultLines.join("\n").trim();
}

/**
 * 8. Dán dữ liệu thô và lưu ngược vào Sheet "PMH2"
 * - TỰ ĐỘNG LỌC chỉ lưu các dòng thuộc User 43751 & 7721 (bỏ qua mọi user khác)
 * - Hỗ trợ mode = 'append' (mặc định: thêm tiếp vào cuối) hoặc 'overwrite' (ghi đè toàn bộ)
 */
function savePmh2Data(rawData, mode, targetSheetId) {
  try {
    let ss = SpreadsheetApp.getActiveSpreadsheet();
    if (targetSheetId && String(targetSheetId).trim()) {
      try {
        ss = SpreadsheetApp.openById(String(targetSheetId).trim());
      } catch (e) {
        console.warn("Không mở được sheetById:", targetSheetId, e);
      }
    }
    let sheet = ss.getSheetByName("PMH2");
    if (!sheet) {
      sheet = ss.insertSheet("PMH2");
    }

    if (!rawData || typeof rawData !== "string") {
      return { success: false, message: "Dữ liệu trống hoặc không hợp lệ" };
    }

    // Tự động lọc chỉ lấy các khối/dòng thuộc User 43751 & 7721
    const filteredData = filterPmh2RawDataForTargetUsers(rawData);
    if (!filteredData) {
      return { 
        success: false, 
        message: "Không tìm thấy dòng phiếu nào thuộc User 43751 hoặc 7721 trong dữ liệu vừa dán! Đã hủy lưu để tránh dữ liệu dư thừa." 
      };
    }

    const lines = filteredData.split(/\r?\n/).map(function(l) { return l.trimEnd(); });
    while (lines.length > 0 && lines[lines.length - 1].trim() === "") {
      lines.pop();
    }

    if (lines.length === 0) {
      return { success: false, message: "Không có dòng dữ liệu hợp lệ để lưu" };
    }

    const rowData = lines.map(function(line) { return [line]; });

    if (mode === "overwrite") {
      sheet.clearContents();
      sheet.getRange(1, 1, rowData.length, 1).setValues(rowData);
    } else {
      const lastRow = sheet.getLastRow();
      const startRow = lastRow + 1;
      sheet.getRange(startRow, 1, rowData.length, 1).setValues(rowData);
    }

    SpreadsheetApp.flush();

    return {
      success: true,
      mode: mode || "append",
      totalLines: lines.length,
      lastRow: sheet.getLastRow(),
      message: "Đã tự động lọc và lưu thành công " + lines.length + " dòng (User 43751 & 7721) vào sheet PMH2"
    };
  } catch (err) {
    return {
      success: false,
      message: err.toString()
    };
  }
}

/**
 * 8b. Dán dữ liệu thô và lưu ngược vào Sheet "PMH" (Sheet 1)
 * - Hỗ trợ mode = 'append' (mặc định: thêm tiếp vào cuối) hoặc 'overwrite' (ghi đè toàn bộ)
 * - Tự động thiết lập cấu trúc: Cột A (Nội dung phiếu), Cột B (Đã sử dụng - Checkbox), Cột C (Thời gian sử dụng)
 */
function savePmhData(rawData, mode, targetSheetId) {
  try {
    let ss = SpreadsheetApp.getActiveSpreadsheet();
    if (targetSheetId && String(targetSheetId).trim()) {
      try {
        ss = SpreadsheetApp.openById(String(targetSheetId).trim());
      } catch (e) {
        console.warn("Không mở được sheetById:", targetSheetId, e);
      }
    }
    let sheet = null;
    if (SHEET_NAME) {
      sheet = ss.getSheetByName(SHEET_NAME);
    }
    if (!sheet) {
      sheet = ss.getSheetByName("PMH");
    }
    if (!sheet) {
      sheet = ss.insertSheet("PMH");
    }

    if (!rawData || typeof rawData !== "string") {
      return { success: false, message: "Dữ liệu trống hoặc không hợp lệ" };
    }

    const lines = rawData.split(/\r?\n/).map(function(l) { return l.trim(); });
    const formattedLines = [];

    for (let i = 0; i < lines.length; i++) {
      let line = lines[i];
      if (!line) continue;
      // Bỏ qua dòng kẻ phân cách
      if (/^[━\-=─_~*#]{3,}$/.test(line)) continue;

      // Xử lý nếu copy từ Excel/Sheets có dấu Tab (\t)
      if (line.indexOf("\t") !== -1) {
        const parts = line.split("\t").map(function(p) { return p.trim(); }).filter(Boolean);
        if (parts.length >= 3) {
          let d = parts[0];
          if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(d)) d = "Ngày " + d;
          line = d + " : " + parts[1] + " : " + parts[2];
        } else if (parts.length === 2) {
          line = parts[0] + " : " + parts[1];
        }
      }

      // Tự động thêm chữ "Ngày " nếu bắt đầu bằng ngày DD/MM/YYYY
      if (/^\d{1,2}\/\d{1,2}\/\d{4}/.test(line)) {
        line = "Ngày " + line;
      }

      formattedLines.push(line);
    }

    if (formattedLines.length === 0) {
      return { success: false, message: "Không có dòng dữ liệu hợp lệ để lưu" };
    }

    const rowData = formattedLines.map(function(l) {
      return [l, false, ""];
    });

    if (mode === "overwrite") {
      sheet.clearContents();
      const headerRange = sheet.getRange(1, 1, 1, 3);
      headerRange.setValues([["NỘI DUNG PHIẾU MUA HÀNG", "ĐÃ SỬ DỤNG", "THỜI GIAN SỬ DỤNG"]]);
      headerRange.setFontWeight("bold").setBackground("#2D3748").setFontColor("#FFFFFF").setHorizontalAlignment("center");
      
      const startRow = 2;
      sheet.getRange(startRow, 1, rowData.length, 3).setValues(rowData);
      try {
        const checkboxRange = sheet.getRange(startRow, 2, rowData.length, 1);
        checkboxRange.insertCheckboxes();
        checkboxRange.setHorizontalAlignment("center");
      } catch (cbErr) {}
    } else {
      let lastRow = sheet.getLastRow();
      if (lastRow === 0) {
        sheet.getRange(1, 1, 1, 3).setValues([["NỘI DUNG PHIẾU MUA HÀNG", "ĐÃ SỬ DỤNG", "THỜI GIAN SỬ DỤNG"]]);
        sheet.getRange(1, 1, 1, 3).setFontWeight("bold").setBackground("#2D3748").setFontColor("#FFFFFF").setHorizontalAlignment("center");
        lastRow = 1;
      }
      const startRow = lastRow + 1;
      sheet.getRange(startRow, 1, rowData.length, 3).setValues(rowData);
      try {
        const checkboxRange = sheet.getRange(startRow, 2, rowData.length, 1);
        checkboxRange.insertCheckboxes();
        checkboxRange.setHorizontalAlignment("center");
      } catch (cbErr) {}
    }

    SpreadsheetApp.flush();

    return {
      success: true,
      mode: mode || "append",
      totalLines: formattedLines.length,
      lastRow: sheet.getLastRow(),
      sheetName: sheet.getName(),
      message: "Đã lưu thành công " + formattedLines.length + " dòng vào sheet " + sheet.getName()
    };
  } catch (err) {
    return {
      success: false,
      message: err.toString()
    };
  }
}

/**
 * Tự động quét và dọn dẹp sheet "PMH2", loại bỏ các user khác, chỉ giữ lại User 43751 & 7721
 */
function cleanPmh2SheetData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("PMH2");
    if (!sheet) {
      SpreadsheetApp.getUi().alert("Thông báo", "Không tìm thấy trang tính PMH2!", SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 1) {
      SpreadsheetApp.getUi().alert("Thông báo", "Trang tính PMH2 đang trống!", SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }

    const values = sheet.getRange(1, 1, lastRow, 1).getValues();
    const rawLines = values.map(function(row) { return row[0] != null ? String(row[0]) : ""; });
    const originalText = rawLines.join("\n");

    const filteredText = filterPmh2RawDataForTargetUsers(originalText);
    if (!filteredText) {
      SpreadsheetApp.getUi().alert("Kết Quả Lọc", "Không tìm thấy dòng nào thuộc User 43751 hoặc 7721 trong sheet PMH2.", SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }

    const newLines = filteredText.split(/\r?\n/).map(function(l) { return [l]; });
    sheet.clearContents();
    sheet.getRange(1, 1, newLines.length, 1).setValues(newLines);
    SpreadsheetApp.flush();

    const removedCount = lastRow - newLines.length;
    SpreadsheetApp.getUi().alert(
      "Đã Dọn Dẹp Sheet PMH2 Thành Công",
      "Đã giữ lại: " + newLines.length + " dòng (thuộc User 43751 & 7721).\n" +
      "Đã loại bỏ: " + (removedCount > 0 ? removedCount : 0) + " dòng dữ liệu thừa của các User khác.",
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  } catch (err) {
    SpreadsheetApp.getUi().alert("Lỗi", "Không thể dọn dẹp sheet PMH2: " + err.toString(), SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * 9. Quản lý trạng thái Ẩn / Hiện 3 Tab (Đồng bộ mọi trình duyệt)
 */
function getTabVisibility() {
  try {
    const props = PropertiesService.getScriptProperties();
    const raw = props.getProperty("TAB_VISIBILITY");
    if (!raw) return { sheet1: true, pmh2: true, gvgs: true };
    const parsed = JSON.parse(raw);
    if (parsed.gvgs === undefined) parsed.gvgs = true;
    return parsed;
  } catch (e) {
    return { sheet1: true, pmh2: true, gvgs: true };
  }
}

function setTabVisibility(sheet1, pmh2, gvgs) {
  try {
    const props = PropertiesService.getScriptProperties();
    const val = {
      sheet1: sheet1 === true || sheet1 === "true",
      pmh2: pmh2 === true || pmh2 === "true",
      gvgs: gvgs === undefined ? true : (gvgs === true || gvgs === "true"),
      updatedAt: new Date().toISOString()
    };
    props.setProperty("TAB_VISIBILITY", JSON.stringify(val));
    return { success: true, visibility: val };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

/**
 * 10. Quản lý Hệ Thống Bản Sao Ứng Dụng (Multi-Store / Multi-Sheet)
 */
function getClonesSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("CLONES");
  if (!sheet) {
    sheet = ss.insertSheet("CLONES");
    const headers = [["TÊN RÚT GỌN (SLUG)", "TÊN HIỂN THỊ / CHI NHÁNH", "GOOGLE SHEET ID", "WEB APP URL", "TRẠNG THÁI", "NGÀY TẠO"]];
    const headerRange = sheet.getRange("A1:F1");
    headerRange.setValues(headers);
    headerRange.setFontWeight("bold");
    headerRange.setBackground("#0369a1");
    headerRange.setFontColor("#FFFFFF");
    headerRange.setHorizontalAlignment("center");
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 160);
    sheet.setColumnWidth(2, 220);
    sheet.setColumnWidth(3, 340);
    sheet.setColumnWidth(4, 250);
    sheet.setColumnWidth(5, 120);
    sheet.setColumnWidth(6, 160);
  }
  return sheet;
}

function getClonesList() {
  try {
    const sheet = getClonesSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return { success: true, clones: [] };
    }
    const values = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
    const clones = values.map(function(row, idx) {
      return {
        rowIndex: idx + 2,
        slug: String(row[0] || "").trim().toLowerCase(),
        name: String(row[1] || "").trim(),
        sheetId: String(row[2] || "").trim(),
        webAppUrl: String(row[3] || "").trim(),
        status: String(row[4] || "active").trim().toLowerCase(),
        createdAt: String(row[5] || "").trim()
      };
    }).filter(function(c) { return c.slug && c.sheetId; });

    return { success: true, clones: clones };
  } catch (err) {
    return { success: false, message: err.toString(), clones: [] };
  }
}

function saveCloneRecord(slug, name, sheetId, webAppUrl, status) {
  try {
    if (!slug || !sheetId) {
      return { success: false, message: "Thiếu tên rút gọn (slug) hoặc Sheet ID" };
    }
    const cleanSlug = String(slug).trim().toLowerCase().replace(/[^a-z0-9_-]/g, "");
    if (!cleanSlug) {
      return { success: false, message: "Tên rút gọn không hợp lệ (chỉ gồm chữ cái a-z, số 0-9 và dấu gạch -)" };
    }

    // Tự trích xuất ID nếu người dùng dán cả URL Google Sheet
    let cleanSheetId = String(sheetId).trim();
    const match = cleanSheetId.match(/\/d\/([a-zA-Z0-9-_]+)/);
    if (match) {
      cleanSheetId = match[1];
    }

    const cleanName = String(name || cleanSlug).trim();
    const cleanWebApp = String(webAppUrl || "").trim();
    const cleanStatus = String(status || "active").trim().toLowerCase();
    const nowStr = Utilities.formatDate(new Date(), "Asia/Ho_Chi_Minh", "dd/MM/yyyy HH:mm:ss");

    const sheet = getClonesSheet();
    const lastRow = sheet.getLastRow();
    let targetRow = -1;

    if (lastRow > 1) {
      const existingSlugs = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < existingSlugs.length; i++) {
        if (String(existingSlugs[i][0]).trim().toLowerCase() === cleanSlug) {
          targetRow = i + 2;
          break;
        }
      }
    }

    if (targetRow !== -1) {
      sheet.getRange(targetRow, 1, 1, 6).setValues([[cleanSlug, cleanName, cleanSheetId, cleanWebApp, cleanStatus, nowStr]]);
    } else {
      sheet.appendRow([cleanSlug, cleanName, cleanSheetId, cleanWebApp, cleanStatus, nowStr]);
    }
    SpreadsheetApp.flush();

    return {
      success: true,
      clone: {
        slug: cleanSlug,
        name: cleanName,
        sheetId: cleanSheetId,
        webAppUrl: cleanWebApp,
        status: cleanStatus,
        createdAt: nowStr
      },
      message: "Đã lưu bản sao thành công!"
    };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

function deleteCloneRecord(slug) {
  try {
    if (!slug) return { success: false, message: "Thiếu tên rút gọn cần xóa" };
    const cleanSlug = String(slug).trim().toLowerCase();
    const sheet = getClonesSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: false, message: "Danh sách bản sao đang trống" };

    const values = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    let foundRow = -1;
    for (let i = 0; i < values.length; i++) {
      if (String(values[i][0]).trim().toLowerCase() === cleanSlug) {
        foundRow = i + 2;
        break;
      }
    }

    if (foundRow === -1) {
      return { success: false, message: "Không tìm thấy bản sao: " + cleanSlug };
    }

    sheet.deleteRow(foundRow);
    SpreadsheetApp.flush();
    return { success: true, message: "Đã xóa bản sao: " + cleanSlug };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

function setupClonesSheetPrompt() {
  const sheet = getClonesSheet();
  SpreadsheetApp.getUi().alert(
    "Quản Lý Bản Sao Ứng Dụng",
    "Trang tính CLONES đã được thiết lập sẵn sàng.\n\n" +
    "Bạn có thể xem hoặc chỉnh sửa trực tiếp danh sách bản sao tại sheet CLONES, " +
    "hoặc sử dụng giao diện trên web tại link Admin: https://leevu221-lang.github.io/tracuuphieumuahang/",
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * 8. Khởi tạo & Làm đẹp định dạng Google Sheet
 * - Tạo tiêu đề Cột B: "ĐÃ SỬ DỤNG (CHECKBOX)"
 * - Tạo tiêu đề Cột C: "THỜI GIAN SỬ DỤNG"
 * - Chèn Checkbox vào Cột B cho tất cả các dòng phiếu
 */
function setupSheetFormatting() {
  const sheet = getTargetSheet();
  const lastRow = sheet.getLastRow();

  // Đặt tiêu đề cột B và C
  const headerRange = sheet.getRange("B1:C1");
  headerRange.setValues([["ĐÃ SỬ DỤNG", "THỜI GIAN SỬ DỤNG"]]);
  headerRange.setFontWeight("bold");
  headerRange.setBackground("#2D3748");
  headerRange.setFontColor("#FFFFFF");
  headerRange.setHorizontalAlignment("center");
  headerRange.setVerticalAlignment("middle");

  // Quét các dòng có chứa dữ liệu phiếu để chèn Checkbox ở Cột B
  const colAValues = sheet.getRange(1, 1, lastRow, 1).getValues();
  let countCheckboxes = 0;

  for (let i = 0; i < colAValues.length; i++) {
    const text = String(colAValues[i][0] || "").trim();
    if (text.indexOf(":") !== -1 && !/^[━\-=─_~*#]{3,}$/.test(text)) {
      const rowNum = i + 1;
      const cellB = sheet.getRange(rowNum, 2);
      cellB.insertCheckboxes();
      cellB.setHorizontalAlignment("center");
      countCheckboxes++;
    }
  }

  sheet.setColumnWidth(1, 680);
  sheet.setColumnWidth(2, 130);
  sheet.setColumnWidth(3, 180);

  const ui = SpreadsheetApp.getUi();
  ui.alert(
    "Khởi Tạo Hoàn Tất!",
    "Đã thiết lập tiêu đề cột B & C và gắn Checkbox cho " + countCheckboxes + " dòng phiếu mua hàng thành công.\n\nBây giờ bạn có thể mở Form Tra Cứu để bắt đầu sử dụng.",
    ui.ButtonSet.OK
  );
}

/**
 * 9. Hiển thị hộp thoại hướng dẫn sử dụng
 */
function showHelp() {
  const ui = SpreadsheetApp.getUi();
  ui.alert(
    "HƯỚNG DẪN SỬ DỤNG FORM TRA CỨU",
    "1. Mở Form Tra Cứu từ menu hoặc thanh bên (Sidebar).\n" +
    "2. Chọn Ngày cần tra cứu (hoặc để mặc định hôm nay).\n" +
    "3. Gõ 1 vài ký tự tên sản phẩm (không cần gõ dấu, ví dụ: 'bep ga', 'noi com', 'midea'...). Hệ thống sẽ hiển thị kết quả ngay lập tức.\n" +
    "4. Nhấn nút 'Sao chép':\n" +
    "   - Mã phiếu 10 ký tự sẽ được tự động copy vào bộ nhớ tạm (Clipboard).\n" +
    "   - Phiếu sẽ tự động được tick 'Đã sử dụng' và cập nhật ngay vào Google Sheet.\n" +
    "5. Nếu bấm nhầm, bạn có thể nhấn nút 'Hoàn tác' để bỏ tick.",
    ui.ButtonSet.OK
  );
}


/**
 * Trả về giao diện HTML:
 * 1. Ưu tiên nạp từ tệp "Index.html" chuẩn trong Apps Script (Tối ưu nhất, tải nhanh, không lỗi cú pháp)
 * 2. Tự động fallback về chuỗi INDEX_HTML_CONTENT nếu người dùng chỉ dùng 1 tệp Mã.gs All-in-One
 */
function getAppHtmlOutput() {
  try {
    return HtmlService.createHtmlOutputFromFile("Index")
      .setTitle("Tra Cứu Mã Phiếu Mua Hàng")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag("viewport", "width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no");
  } catch (e) {
    if (typeof INDEX_HTML_CONTENT !== "undefined" && INDEX_HTML_CONTENT) {
      return HtmlService.createHtmlOutput(INDEX_HTML_CONTENT)
        .setTitle("Tra Cứu Mã Phiếu Mua Hàng")
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
        .addMetaTag("viewport", "width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no");
    }
    return HtmlService.createHtmlOutput("<h2>Không tìm thấy tệp Index.html. Vui lòng tạo tệp Index.html trong Apps Script!</h2>");
  }
}

const INDEX_HTML_CONTENT = `<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no, viewport-fit=cover">
  <title>Tra Cứu Mã Phiếu Mua Hàng - Siêu Thị 1841</title>
  
  <!-- SEO & Social Meta -->
  <meta name="description" content="Hệ thống tra cứu mã phiếu mua hàng 10 ký tự kết nối trực tiếp Google Sheet cho Siêu thị 1841">
  <link rel="icon" href="data:image/svg+xml,<svg xmlns=%22http://www.w3.org/2000/svg%22 viewBox=%220 0 100 100%22><text y=%22.9em%22 font-size=%2290%22>🏷️</text></svg>">

  <!-- Preconnect sớm tới Firebase Firestore & CDN để giảm 200-500ms độ trễ DNS/TLS -->
  <link rel="preconnect" href="https://firestore.googleapis.com" crossorigin>
  <link rel="preconnect" href="https://www.gstatic.com" crossorigin>
  <link rel="dns-prefetch" href="https://cdnjs.cloudflare.com">

  <!-- Google Fonts (Tải bất đồng bộ không chặn hiển thị trang - First Paint 0ms) -->
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@600;700;800&family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap" rel="stylesheet" media="print" onload="this.media='all'">
  <noscript><link href="https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@600;700;800&family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap" rel="stylesheet"></noscript>

  <!-- Firebase Cloud Firestore SDK (defer: KHÔNG chặn render giao diện & cache tức thì) -->
  <script defer src="https://www.gstatic.com/firebasejs/10.8.0/firebase-app-compat.js"></script>
  <script defer src="https://www.gstatic.com/firebasejs/10.8.0/firebase-firestore-compat.js"></script>

  <style>
    :root {
      --primary: #d97706;
      --primary-hover: #b45309;
      --primary-light: #fef3c7;
      --primary-dark: #78350f;
      --header-bg: #fef3c7;
      --success: #10b981;
      --success-dark: #15803d;
      --success-light: #dcfce7;
      --warning: #f59e0b;
      --danger: #ef4444;
      --gray-50: #f8fafc;
      --gray-100: #f1f5f9;
      --gray-200: #e2e8f0;
      --gray-300: #cbd5e1;
      --gray-400: #94a3b8;
      --gray-500: #64748b;
      --gray-600: #475569;
      --gray-700: #334155;
      --gray-800: #1e293b;
      --gray-900: #0f172a;
      --radius-sm: 8px;
      --radius-md: 12px;
      --radius-lg: 24px;
      --shadow-card: 0 12px 35px -4px rgba(0, 0, 0, 0.07), 0 4px 12px rgba(0, 0, 0, 0.03);
      --transition: all 0.18s cubic-bezier(0.4, 0, 0.2, 1);
    }

    * {
      box-sizing: border-box;
      margin: 0;
      padding: 0;
      -webkit-tap-highlight-color: transparent;
    }

    html, body {
      width: 100%;
      min-height: 100%;
      overflow-x: hidden;
      -webkit-text-size-adjust: 100%;
      background-color: #f3f4f6;
      background-image: radial-gradient(#e5e7eb 1.2px, transparent 1.2px);
      background-size: 24px 24px;
      color: var(--gray-800);
      font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif;
      font-size: 13.5px;
      line-height: 1.5;
    }

    /* Khung thẻ chính: Bo tròn 26px giống hệt ảnh mẫu */
    
    /* Khung thẻ chính & Chế độ xem song song 3 bảng */
    .app-container {
      width: 100%;
      max-width: 820px;
      margin: 16px auto 40px auto;
      padding: 0 12px;
      transition: max-width 0.3s cubic-bezier(0.4, 0, 0.2, 1);
    }

    .app-container.mode-parallel {
      max-width: 1200px;
    }

    .app-container.mode-parallel.mode-three-cols {
      max-width: 1580px;
    }

    /* Thanh chọn chế độ xem */
    .view-mode-bar {
      display: flex;
      align-items: center;
      justify-content: center;
      flex-wrap: wrap;
      background: #ffffff;
      padding: 5px;
      border-radius: 18px;
      border: 1px solid #e2e8f0;
      box-shadow: 0 4px 15px rgba(0, 0, 0, 0.04);
      margin-bottom: 18px;
      gap: 6px;
      max-width: 100%;
    }

    .view-mode-btn {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      padding: 8px 14px;
      border-radius: 12px;
      font-size: 12px;
      font-weight: 700;
      color: #64748b;
      background: transparent;
      border: 1px solid transparent;
      cursor: pointer;
      white-space: nowrap;
      transition: all 0.2s ease;
    }

    .view-mode-btn:hover {
      background: #f1f5f9;
      color: #0f172a;
    }

    .view-mode-btn.active {
      background: linear-gradient(135deg, #0284c7 0%, #0369a1 100%);
      color: #ffffff;
      box-shadow: 0 3px 10px rgba(2, 132, 199, 0.3);
    }

    .parallel-grid {
      display: grid;
      grid-template-columns: minmax(0, 1fr);
      gap: 20px;
      align-items: start;
    }

    @media (min-width: 880px) {
      .app-container.mode-parallel .parallel-grid {
        grid-template-columns: minmax(0, 1fr) minmax(0, 1fr);
      }
    }

    @media (min-width: 1280px) {
      .app-container.mode-parallel.mode-three-cols .parallel-grid.three-cols {
        grid-template-columns: minmax(0, 1fr) minmax(0, 1fr) minmax(0, 1fr);
      }
    }

    .parallel-grid.single-col {
      grid-template-columns: minmax(0, 1fr) !important;
      max-width: 560px;
      margin: 0 auto;
    }

    .app-container.mode-parallel .parallel-grid.single-col {
      grid-template-columns: minmax(0, 1fr) !important;
      max-width: 650px;
      margin: 0 auto;
    }

    /* Wrapper bao quanh thanh chọn chế độ xem & điều khiển ẩn/hiện các tab */
    .view-mode-bar-wrapper {
      display: flex;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      flex-wrap: wrap;
      gap: 10px;
      margin-bottom: 20px;
    }

    @media (min-width: 1320px) {
      .app-container.mode-parallel .view-mode-bar-wrapper {
        flex-direction: row;
        justify-content: space-between;
        align-items: center;
      }
    }

    .view-mode-bar {
      margin-bottom: 0 !important;
    }

    .tab-hide-badge {
      display: inline-block;
      background: #ef4444;
      color: #ffffff;
      font-size: 10px;
      font-weight: 700;
      padding: 1px 6px;
      border-radius: 8px;
      margin-left: 4px;
      vertical-align: middle;
      box-shadow: 0 1px 3px rgba(239, 68, 68, 0.4);
    }

    /* Thanh điều khiển Ẩn / Hiện 2 Tab (Đồng bộ tức thì mọi máy) */
    .tab-visibility-control-bar {
      display: flex;
      align-items: center;
      gap: 8px;
      background: #ffffff;
      padding: 6px 12px;
      border-radius: 16px;
      border: 1px solid #e2e8f0;
      box-shadow: 0 4px 15px rgba(0, 0, 0, 0.04);
      flex-wrap: wrap;
      justify-content: center;
    }

    .vis-control-label {
      font-size: 11.5px;
      font-weight: 700;
      color: #0369a1;
      display: flex;
      align-items: center;
      gap: 4px;
    }

    .vis-control-buttons {
      display: flex;
      align-items: center;
      gap: 6px;
      flex-wrap: wrap;
    }

    .btn-tab-vis {
      display: inline-flex;
      align-items: center;
      gap: 5px;
      padding: 5px 12px;
      border-radius: 10px;
      font-size: 11.5px;
      font-weight: 600;
      cursor: pointer;
      border: 1px solid #cbd5e1;
      background: #f8fafc;
      color: #334155;
      transition: all 0.2s ease;
    }

    .btn-tab-vis:hover {
      background: #f1f5f9;
      border-color: #94a3b8;
      transform: translateY(-1px);
    }

    .btn-tab-vis.is-visible {
      border-color: #86efac;
      background: #f0fdf4;
      color: #166534;
    }

    .btn-tab-vis.is-visible .vis-status {
      color: #15803d;
      font-weight: 700;
    }

    .btn-tab-vis.is-hidden {
      border-color: #fca5a5;
      background: #fef2f2;
      color: #991b1b;
      box-shadow: 0 1px 4px rgba(239, 68, 68, 0.15);
    }

    .btn-tab-vis.is-hidden .vis-status {
      color: #b91c1c;
      font-weight: 700;
    }

    .btn-tab-vis.btn-vis-all {
      background: #f1f5f9;
      border-color: #cbd5e1;
      color: #475569;
    }

    .btn-tab-vis.btn-vis-all:hover {
      background: #e2e8f0;
      color: #0f172a;
    }

    /* Nút ẩn bảng đặt trên Card Header */
    .btn-hide-panel {
      position: absolute;
      top: 14px;
      right: 14px;
      display: inline-flex;
      align-items: center;
      gap: 5px;
      padding: 4px 10px;
      background: rgba(255, 255, 255, 0.9);
      backdrop-filter: blur(4px);
      border: 1px solid rgba(0, 0, 0, 0.1);
      border-radius: 12px;
      font-size: 11px;
      font-weight: 600;
      color: #64748b;
      cursor: pointer;
      transition: all 0.15s ease;
      z-index: 5;
    }

    .btn-hide-panel:hover {
      background: #fee2e2;
      border-color: #fca5a5;
      color: #b91c1c;
      transform: scale(1.03);
    }

    .card-header {
      position: relative;
    }

    /* Khung thông báo khi CẢ 2 BẢNG ĐỀU BỊ ẨN */
    .all-tabs-hidden-card {
      background: #ffffff;
      border-radius: 26px;
      border: 1px solid #fed7aa;
      box-shadow: 0 10px 30px rgba(249, 115, 22, 0.08);
      padding: 45px 25px;
      text-align: center;
      max-width: 600px;
      margin: 30px auto;
      animation: fadeIn 0.3s ease;
    }

    .hidden-card-icon {
      font-size: 50px;
      margin-bottom: 12px;
    }

    .hidden-card-title {
      font-size: 20px;
      font-weight: 800;
      color: #c2410c;
      margin-bottom: 8px;
    }

    .hidden-card-desc {
      font-size: 13.5px;
      color: #64748b;
      margin-bottom: 24px;
      line-height: 1.6;
    }

    .hidden-card-buttons {
      display: flex;
      gap: 10px;
      justify-content: center;
      flex-wrap: wrap;
    }

    .btn-restore-tab {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      padding: 9px 18px;
      background: #f8fafc;
      border: 1px solid #cbd5e1;
      border-radius: 12px;
      font-size: 13px;
      font-weight: 700;
      color: #334155;
      cursor: pointer;
      transition: all 0.2s ease;
    }

    .btn-restore-tab:hover {
      background: #e0f2fe;
      border-color: #7dd3fc;
      color: #0369a1;
      transform: translateY(-2px);
    }

    .btn-restore-tab.btn-restore-all {
      background: linear-gradient(135deg, #0284c7 0%, #0369a1 100%);
      color: #ffffff;
      border-color: transparent;
      box-shadow: 0 4px 12px rgba(2, 132, 199, 0.3);
    }

    .btn-restore-tab.btn-restore-all:hover {
      box-shadow: 0 6px 16px rgba(2, 132, 199, 0.45);
    }

    /* Style riêng cho Bảng 2 (Sheet PMH2 - Xanh Dương Pastel) */
    .card-header.header-pmh2 {
      background: linear-gradient(180deg, #f0f9ff 0%, #e0f2fe 100%);
      border-bottom: 1px solid #bae6fd;
    }

    .header-pmh2 .header-title {
      color: #0369a1;
    }

    .header-pmh2 .header-info-sub {
      color: #0284c7;
    }

    .user-pill-row, .type-pill-row {
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
      margin-top: 4px;
    }

    .user-pill, .type-pill {
      padding: 6px 12px;
      border-radius: 20px;
      font-size: 11.5px;
      font-weight: 700;
      background: #f8fafc;
      border: 1px solid #e2e8f0;
      color: #475569;
      cursor: pointer;
      transition: all 0.15s ease;
    }

    .user-pill:hover, .type-pill:hover {
      background: #e2e8f0;
    }

    .user-pill.active, .type-pill.active {
      background: #0284c7;
      color: #ffffff;
      border-color: #0284c7;
      box-shadow: 0 2px 8px rgba(2, 132, 199, 0.25);
    }

    .pill-count-badge {
      font-size: 11px;
      font-weight: 700;
      margin-left: 3px;
      opacity: 0.9;
    }

    .pmh2-list {
      display: flex;
      flex-direction: column;
      gap: 10px;
      margin-top: 14px;
      max-height: 600px;
      overflow-y: auto;
      padding-right: 4px;
    }

    .pmh2-card {
      background: #ffffff;
      border: 1px solid #e2e8f0;
      border-radius: 16px;
      padding: 13px 15px;
      box-shadow: 0 2px 6px rgba(0, 0, 0, 0.03);
      transition: all 0.2s ease;
      content-visibility: auto;
      contain-intrinsic-size: auto 136px;
    }

    .pmh2-card:hover {
      border-color: #7dd3fc;
      box-shadow: 0 6px 16px rgba(2, 132, 199, 0.1);
      transform: translateY(-1px);
    }

    .pmh2-card-top {
      display: flex;
      align-items: center;
      justify-content: space-between;
      flex-wrap: wrap;
      gap: 8px;
      margin-bottom: 6px;
    }

    .pmh2-user-badge {
      display: inline-flex;
      align-items: center;
      gap: 5px;
      padding: 3px 8px;
      background: #e0f2fe;
      color: #0369a1;
      border-radius: 6px;
      font-size: 11px;
      font-weight: 700;
      max-width: 100%;
      word-break: break-word;
    }

    .pmh2-user-badge.user-7721 {
      background: #ede9fe;
      color: #6d28d9;
    }

    .pmh2-type-tag {
      font-size: 10.5px;
      font-weight: 800;
      padding: 3px 8px;
      border-radius: 6px;
      text-transform: uppercase;
      letter-spacing: 0.02em;
      max-width: 100%;
    }

    .pmh2-type-tag.tag-ict {
      background: #fef9c3;
      color: #854d0e;
      border: 1px solid #fde047;
    }

    .pmh2-type-tag.tag-mm {
      background: #d1fae5;
      color: #059669;
      border: 1px solid #a7f3d0;
    }

    .pmh2-card.card-pmh-ict:hover {
      border-color: #fde047;
      box-shadow: 0 6px 16px rgba(245, 158, 11, 0.12);
    }

    .pmh2-code-box {
      background: #f8fafc;
      border: 1px dashed #cbd5e1;
      border-radius: 12px;
      padding: 9px 12px;
      display: flex;
      align-items: center;
      justify-content: space-between;
      flex-wrap: wrap;
      gap: 10px;
      margin: 8px 0;
      transition: all 0.2s ease;
    }

    .pmh2-code-box > div:first-child {
      flex: 1 1 190px !important;
      min-width: 0 !important;
    }

    .pmh2-code-row {
      display: flex;
      align-items: center;
      gap: 8px;
      flex-wrap: nowrap;
      min-width: 0;
    }

    .pmh2-code-val {
      font-family: 'JetBrains Mono', monospace;
      font-size: 15px;
      font-weight: 800;
      color: #0f172a;
      letter-spacing: 0.05em;
      transition: all 0.2s ease;
      min-width: 0;
      max-width: 100%;
      word-break: break-all;
      line-height: 1.3;
    }

    .pmh2-code-val.masked-stars,
    .voucher-code.masked-stars {
      letter-spacing: 0.22em;
      color: #0284c7;
      font-size: 15px;
      font-weight: 700;
    }

    .btn-eye-toggle,
    .btn-eye-toggle-sheet1 {
      background: #f1f5f9;
      border: 1px solid #cbd5e1;
      color: #475569;
      width: 28px;
      height: 28px;
      border-radius: 6px;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      cursor: pointer;
      font-size: 13px;
      transition: all 0.15s ease;
      padding: 0;
      flex-shrink: 0;
    }

    .btn-eye-toggle:hover,
    .btn-eye-toggle-sheet1:hover {
      background: #e2e8f0;
      color: #0f172a;
      transform: scale(1.05);
    }

    .pmh2-actions-cell {
      display: inline-flex;
      align-items: center;
      gap: 5px;
      flex-shrink: 0;
    }

    .btn-copy-pmh2 {
      display: inline-flex;
      align-items: center;
      gap: 5px;
      background: linear-gradient(135deg, #0284c7 0%, #0369a1 100%);
      color: #ffffff;
      border: none;
      padding: 6px 12px;
      border-radius: 8px;
      font-size: 11px;
      font-weight: 700;
      cursor: pointer;
      transition: all 0.15s ease;
      white-space: nowrap;
      box-shadow: 0 2px 6px rgba(2, 132, 199, 0.25);
    }

    .btn-copy-pmh2:hover {
      filter: brightness(1.08);
      transform: translateY(-1px);
      box-shadow: 0 4px 10px rgba(2, 132, 199, 0.35);
    }

    .btn-copy-pmh2:active {
      transform: scale(0.97);
    }

    .btn-copy-pmh2.is-used {
      background: linear-gradient(135deg, #475569 0%, #334155 100%);
      box-shadow: 0 2px 5px rgba(51, 65, 85, 0.2);
    }

    .btn-undo-pmh2 {
      background: #f1f5f9;
      border: 1px solid #cbd5e1;
      color: #64748b;
      padding: 5px 8px;
      border-radius: 7px;
      font-size: 11px;
      cursor: pointer;
      transition: all 0.15s ease;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      line-height: 1;
    }

    .btn-undo-pmh2:hover {
      background: #fee2e2;
      color: #dc2626;
      border-color: #fca5a5;
    }

    .pmh2-card.card-is-used {
      background: #f8fafc;
      border-color: #e2e8f0;
      opacity: 0.94;
    }

    .pmh2-card.card-is-used .pmh2-code-val:not(.masked-stars) {
      color: #64748b;
    }

    .pmh2-card-bottom {
      display: flex;
      align-items: center;
      justify-content: space-between;
      flex-wrap: wrap;
      gap: 6px;
      font-size: 11px;
      color: #64748b;
      margin-top: 4px;
    }

    .pmh2-status {
      font-weight: 600;
      display: inline-flex;
      align-items: center;
      gap: 4px;
      max-width: 100%;
      word-break: break-word;
    }

    .pmh2-status.status-ok {
      color: #059669;
    }

    .pmh2-status.status-used {
      color: #4f46e5;
      background: #eef2ff;
      padding: 2px 7px;
      border-radius: 5px;
      font-size: 10.5px;
      border: 1px solid #e0e7ff;
    }

    .pmh2-status.status-err {
      color: #dc2626;
    }

    /* Thanh công cụ PMH2 & Nút Ẩn/Hiện Dán Dữ Liệu */
    .pmh2-toolbar {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      margin-bottom: 14px;
    }

    .btn-toggle-drawer {
      flex: 1;
      min-width: 0;
      text-align: left;
      display: inline-flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      background: linear-gradient(135deg, #f0f9ff 0%, #e0f2fe 100%);
      border: 1.5px dashed #38bdf8;
      color: #0369a1;
      padding: 9px 14px;
      border-radius: 12px;
      font-size: 12px;
      font-weight: 700;
      cursor: pointer;
      transition: all 0.2s ease;
    }

    .btn-toggle-drawer:hover {
      background: #bae6fd;
      color: #0c4a6e;
      border-style: solid;
      transform: translateY(-1px);
    }

    .btn-toggle-drawer.active {
      background: #0284c7;
      color: #ffffff;
      border-style: solid;
      border-color: #0284c7;
      box-shadow: 0 3px 8px rgba(2, 132, 199, 0.25);
    }

    .drawer-caret {
      font-size: 13px;
      transition: transform 0.2s ease;
      display: inline-block;
    }

    .btn-toggle-drawer.active .drawer-caret {
      transform: rotate(180deg);
    }

    .btn-refresh-icon {
      width: 36px;
      height: 36px;
      border-radius: 10px;
      border: 1px solid #cbd5e1;
      background: #ffffff;
      color: #0284c7;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      cursor: pointer;
      font-size: 14px;
      transition: all 0.15s ease;
      flex-shrink: 0;
    }

    .btn-refresh-icon:hover {
      background: #f0f9ff;
      border-color: #7dd3fc;
      transform: rotate(45deg);
    }

    /* Style riêng cho Toolbar & Drawer Bảng 1 (Sheet PMH) tone Cam Pastel ấm áp */
    .btn-toggle-drawer-pmh1 {
      background: linear-gradient(135deg, #fff7ed 0%, #ffedd5 100%);
      border-color: #fb923c;
      color: #c2410c;
    }

    .btn-toggle-drawer-pmh1:hover {
      background: #fed7aa;
      color: #9a3412;
      border-style: solid;
      transform: translateY(-1px);
    }

    .btn-toggle-drawer-pmh1.active {
      background: #ea580c;
      color: #ffffff;
      border-style: solid;
      border-color: #ea580c;
      box-shadow: 0 3px 8px rgba(234, 88, 12, 0.25);
    }

    .btn-refresh-icon-pmh1 {
      color: #ea580c;
    }

    .btn-refresh-icon-pmh1:hover {
      background: #fff7ed;
      border-color: #fdba74;
      transform: rotate(45deg);
    }

    .pmh1-paste-drawer {
      background: #fffdf5;
      border: 1.5px solid #fed7aa;
      box-shadow: 0 4px 12px rgba(217, 119, 6, 0.08);
    }

    .pmh1-paste-drawer .drawer-title {
      color: #b45309;
    }

    .pmh1-paste-drawer .drawer-textarea:focus {
      border-color: #ea580c;
      box-shadow: 0 0 0 3px rgba(234, 88, 12, 0.15);
    }

    .btn-save-to-sheet-pmh1 {
      background: linear-gradient(135deg, #ea580c 0%, #c2410c 100%);
      box-shadow: 0 2px 6px rgba(234, 88, 12, 0.25);
    }

    /* Khung Dán Dữ Liệu PMH2 (Collapsible Drawer Ẩn/Hiện) */
    .pmh2-paste-drawer {
      background: #f0fdf4;
      border: 1.5px solid #86efac;
      border-radius: 14px;
      padding: 14px 16px;
      margin-bottom: 14px;
      animation: slideDownFade 0.22s ease forwards;
      box-shadow: 0 4px 12px rgba(16, 185, 129, 0.08);
    }

    @keyframes slideDownFade {
      from {
        opacity: 0;
        transform: translateY(-6px);
      }
      to {
        opacity: 1;
        transform: translateY(0);
      }
    }

    .drawer-inner-header {
      display: flex;
      align-items: center;
      justify-content: space-between;
      margin-bottom: 6px;
    }

    .drawer-title {
      display: flex;
      align-items: center;
      gap: 6px;
      font-size: 13px;
      font-weight: 700;
      color: #15803d;
    }

    .btn-close-drawer {
      background: none;
      border: none;
      font-size: 14px;
      color: #64748b;
      cursor: pointer;
      padding: 2px 6px;
      border-radius: 4px;
    }

    .btn-close-drawer:hover {
      background: #fee2e2;
      color: #dc2626;
    }

    .drawer-subtext {
      font-size: 11px;
      color: #4b5563;
      margin: 0 0 10px 0;
      line-height: 1.45;
    }

    .drawer-textarea {
      width: 100%;
      box-sizing: border-box;
      border: 1px solid #cbd5e1;
      border-radius: 10px;
      padding: 10px 12px;
      font-family: 'JetBrains Mono', monospace;
      font-size: 11.5px;
      line-height: 1.5;
      background: #ffffff;
      color: #0f172a;
      resize: vertical;
      transition: border-color 0.15s ease;
      outline: none;
    }

    .drawer-textarea:focus {
      border-color: #059669;
      box-shadow: 0 0 0 3px rgba(16, 185, 129, 0.15);
    }

    .drawer-mode-select {
      display: flex;
      align-items: center;
      flex-wrap: wrap;
      gap: 12px;
      margin: 10px 0 12px 0;
      font-size: 11.5px;
    }

    .mode-radio-label {
      display: inline-flex;
      align-items: center;
      gap: 5px;
      cursor: pointer;
      color: #374151;
    }

    .drawer-actions {
      display: flex;
      align-items: center;
      flex-wrap: wrap;
      gap: 8px;
    }

    .btn-save-to-sheet {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      background: linear-gradient(135deg, #059669 0%, #047857 100%);
      color: #ffffff;
      border: none;
      padding: 8px 15px;
      border-radius: 9px;
      font-size: 12px;
      font-weight: 700;
      cursor: pointer;
      transition: all 0.15s ease;
      box-shadow: 0 2px 6px rgba(5, 150, 105, 0.25);
    }

    .btn-save-to-sheet:hover:not(:disabled) {
      filter: brightness(1.08);
      transform: translateY(-1px);
    }

    .btn-save-to-sheet:disabled {
      opacity: 0.65;
      cursor: not-allowed;
    }

    .btn-clear-text {
      background: #f1f5f9;
      border: 1px solid #cbd5e1;
      color: #64748b;
      padding: 8px 12px;
      border-radius: 9px;
      font-size: 12px;
      font-weight: 600;
      cursor: pointer;
      transition: all 0.15s ease;
    }

    .btn-clear-text:hover {
      background: #fee2e2;
      color: #dc2626;
    }

    .drawer-status-msg {
      margin-top: 10px;
      padding: 8px 12px;
      border-radius: 8px;
      font-size: 11.5px;
      font-weight: 600;
    }

    .drawer-status-msg.success {
      background: #dcfce7;
      color: #15803d;
      border: 1px solid #86efac;
    }

    .drawer-status-msg.error {
      background: #fee2e2;
      color: #b91c1c;
      border: 1px solid #fca5a5;
    }

    /* Bộ lọc Trạng thái PMH2: Tất cả | Khả dụng | Đã dùng | Lỗi */
    .status-pill-row {
      display: flex;
      gap: 6px;
      flex-wrap: wrap;
    }

    .status-pill {
      padding: 5px 11px;
      border-radius: 20px;
      border: 1px solid #cbd5e1;
      background: #ffffff;
      color: #475569;
      font-size: 11px;
      font-weight: 600;
      cursor: pointer;
      transition: all 0.15s ease;
    }

    .status-pill:hover {
      border-color: #0284c7;
      color: #0284c7;
      background: #f0f9ff;
    }

    .status-pill.active {
      background: #0284c7;
      color: #ffffff;
      border-color: #0284c7;
      box-shadow: 0 2px 6px rgba(2, 132, 199, 0.25);
    }


    .main-card {
      background: #ffffff;
      border-radius: 26px;
      border: 1px solid #e5e7eb;
      box-shadow: var(--shadow-card);
      overflow: hidden;
      min-width: 0;
      width: 100%;
      transition: var(--transition);
    }

    /* Phần Header đầu thẻ: Màu kem pastel ấm áp */
    .card-header {
      background: linear-gradient(180deg, #fffbeb 0%, #fef3c7 100%);
      padding: 24px 20px 20px 20px;
      border-bottom: 1px solid #fde68a;
      text-align: center;
      position: relative;
    }

    .header-top-actions {
      display: none !important;
      position: absolute;
      top: 14px;
      right: 14px;
      align-items: center;
      gap: 6px;
      z-index: 2;
    }

    .btn-header-action {
      background: rgba(255, 255, 255, 0.85);
      border: 1px solid #fde68a;
      color: #78350f;
      width: 32px;
      height: 32px;
      border-radius: 50%;
      display: flex;
      align-items: center;
      justify-content: center;
      font-size: 13px;
      cursor: pointer;
      box-shadow: 0 1px 3px rgba(0, 0, 0, 0.05);
      transition: var(--transition);
    }

    .btn-header-action:hover {
      background: #ffffff;
      transform: scale(1.05);
    }

    .header-title {
      font-size: 18.5px;
      font-weight: 800;
      color: #78350f;
      text-transform: uppercase;
      letter-spacing: 0.4px;
      display: flex;
      align-items: center;
      justify-content: center;
      gap: 8px;
      margin-bottom: 8px;
      line-height: 1.3;
    }

    .header-title span {
      display: inline-block;
    }

    /* Badge hình viên thuốc trắng với chấm xanh và đồng hồ trực tiếp */
    .header-live-badge {
      background: #ffffff;
      border-radius: 30px;
      padding: 5px 15px;
      display: inline-flex;
      align-items: center;
      gap: 7px;
      font-size: 12.5px;
      font-weight: 700;
      color: #78350f;
      border: 1px solid rgba(217, 119, 6, 0.25);
      box-shadow: 0 2px 6px rgba(120, 53, 15, 0.06);
    }

    .live-dot {
      width: 8px;
      height: 8px;
      border-radius: 50%;
      background: #10b981;
      box-shadow: 0 0 6px #10b981;
      display: inline-block;
      flex-shrink: 0;
    }

    .live-dot.updating {
      background: #f59e0b;
      box-shadow: 0 0 6px #f59e0b;
      animation: pulse 1s infinite;
    }

    @keyframes pulse {
      0%, 100% { opacity: 1; transform: scale(1); }
      50% { opacity: 0.4; transform: scale(0.85); }
    }

    .header-info-sub {
      font-size: 11.5px;
      color: #92400e;
      font-weight: 600;
      margin-top: 8px;
    }

    /* Phần thân thẻ chứa form: Nền trắng tinh khôi */
    .card-body {
      padding: 22px 20px 24px 20px;
      background: #ffffff;
    }

    /* Nhãn trường nhập liệu giống hình mẫu */
    .form-field-label {
      font-size: 13.5px;
      font-weight: 700;
      color: #1e293b;
      margin-bottom: 7px;
      display: flex;
      align-items: center;
      gap: 4px;
    }

    .req-star {
      color: #ef4444;
      font-weight: 800;
    }

    .form-group-item {
      margin-bottom: 16px;
    }

    /* Hàng chọn ngày */
    .date-row {
      display: flex;
      gap: 6px;
      align-items: center;
      width: 100%;
    }

    .date-nav-btn {
      background: #f8fafc;
      border: 1.5px solid #e2e8f0;
      color: #475569;
      width: 38px;
      height: 48px;
      border-radius: 12px;
      display: flex;
      align-items: center;
      justify-content: center;
      font-size: 13px;
      cursor: pointer;
      flex-shrink: 0;
      font-weight: bold;
      transition: var(--transition);
    }

    .date-nav-btn:hover {
      background: #f1f5f9;
      border-color: #cbd5e1;
    }

    .date-select {
      flex: 1;
      height: 48px;
      background: #ffffff;
      border: 1.5px solid #e2e8f0;
      border-radius: 12px;
      padding: 0 12px;
      font-size: 13.5px;
      font-weight: 700;
      color: #1e293b;
      outline: none;
      cursor: pointer;
      min-width: 0;
      transition: var(--transition);
    }

    .date-select:focus {
      border-color: #d97706;
      box-shadow: 0 0 0 3px rgba(217, 119, 6, 0.12);
    }

    /* Nút Hôm nay màu vàng hổ phách chuẩn tone mẫu */
    .btn-today {
      background: linear-gradient(135deg, #d97706 0%, #b45309 100%);
      color: #ffffff;
      border: none;
      height: 48px;
      padding: 0 16px;
      border-radius: 12px;
      font-size: 13px;
      font-weight: 700;
      cursor: pointer;
      white-space: nowrap;
      flex-shrink: 0;
      box-shadow: 0 3px 10px rgba(180, 83, 9, 0.22);
      transition: var(--transition);
    }

    .btn-today:active {
      transform: scale(0.96);
    }

    /* Ô tìm kiếm dạng form cao 48px với icon bên trái */
    .search-wrap {
      position: relative;
      width: 100%;
    }

    .search-icon {
      position: absolute;
      left: 14px;
      top: 50%;
      transform: translateY(-50%);
      font-size: 16px;
      color: #94a3b8;
      pointer-events: none;
    }

    .search-input {
      width: 100%;
      height: 48px;
      padding: 0 36px 0 42px;
      background: #ffffff;
      border: 1.5px solid #e2e8f0;
      border-radius: 12px;
      font-size: 13.5px;
      font-weight: 600;
      color: #0f172a;
      outline: none;
      transition: var(--transition);
    }

    .search-input:focus {
      border-color: #d97706;
      box-shadow: 0 0 0 3px rgba(217, 119, 6, 0.12);
    }

    .search-input::placeholder {
      color: #94a3b8;
      font-size: 13px;
      font-weight: 400;
    }

    .btn-clear-search {
      position: absolute;
      right: 12px;
      top: 50%;
      transform: translateY(-50%);
      background: #e2e8f0;
      color: #64748b;
      border: none;
      width: 22px;
      height: 22px;
      border-radius: 50%;
      display: flex;
      align-items: center;
      justify-content: center;
      font-size: 11px;
      cursor: pointer;
      display: none;
    }

    /* Tabs lọc & Thống kê */
    .filter-stats-row {
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 6px;
      width: 100%;
      margin-top: 14px;
      margin-bottom: 8px;
    }

    .filter-tabs {
      display: inline-flex;
      background: #f8fafc;
      padding: 3px;
      border-radius: 10px;
      gap: 3px;
      border: 1px solid #e2e8f0;
      flex-shrink: 0;
    }

    .filter-tab {
      border: none;
      background: transparent;
      padding: 5px 10px;
      border-radius: 7px;
      font-size: 11.5px;
      font-weight: 600;
      color: #64748b;
      cursor: pointer;
      display: flex;
      align-items: center;
      gap: 4px;
      transition: var(--transition);
    }

    .filter-tab.active {
      background: #d97706;
      color: #ffffff;
      box-shadow: 0 2px 6px rgba(217, 119, 6, 0.25);
      font-weight: 700;
    }

    .badge-count {
      background: #e2e8f0;
      color: #475569;
      font-size: 10px;
      padding: 0 5px;
      border-radius: 8px;
      font-weight: 700;
    }

    .filter-tab.active .badge-count {
      background: rgba(255, 255, 255, 0.25);
      color: #ffffff;
    }

    .stats-summary {
      display: none !important;
      font-size: 11px;
      font-weight: 700;
      align-items: center;
      gap: 8px;
      white-space: nowrap;
    }

    .stat-item {
      display: flex;
      align-items: center;
      gap: 4px;
    }

    .stat-dot {
      width: 7px;
      height: 7px;
      border-radius: 50%;
    }

    .dot-avail { background: var(--success); }
    .dot-used { background: var(--gray-400); }

    .progress-bar-wrap {
      width: 100%;
      height: 5px;
      background: #f1f5f9;
      border-radius: 10px;
      overflow: hidden;
      margin-bottom: 16px;
    }

    .progress-bar-fill {
      height: 100%;
      background: linear-gradient(90deg, #10b981 0%, #d97706 100%);
      width: 0%;
      transition: width 0.3s ease;
    }

    /* Danh sách thẻ phiếu */
    .voucher-list {
      display: flex;
      flex-direction: column;
      gap: 9px;
      width: 100%;
    }

    .voucher-card {
      background: #ffffff;
      border-radius: 14px;
      border: 1.5px solid #e2e8f0;
      padding: 12px 14px;
      box-shadow: 0 2px 6px rgba(0, 0, 0, 0.02);
      transition: var(--transition);
      display: flex;
      flex-direction: column;
      gap: 7px;
      width: 100%;
      content-visibility: auto;
      contain-intrinsic-size: auto 96px;
    }

    .voucher-card:hover {
      border-color: #fde68a;
      box-shadow: 0 6px 16px rgba(217, 119, 6, 0.08);
      transform: translateY(-1px);
    }

    .voucher-card.is-used {
      background: #fafaf9;
      border-color: #f1f5f9;
      opacity: 0.85;
    }

    .voucher-card.is-used .voucher-code {
      text-decoration: line-through;
      color: #9ca3af;
      background: #f5f5f4;
      border-color: #e7e5e4;
    }

    .voucher-card.is-used .product-title {
      color: var(--gray-600);
    }

    .voucher-card.flash-updated,
    .pmh2-card.flash-updated {
      animation: pulse-realtime 1.2s ease-in-out;
    }

    @keyframes pulse-realtime {
      0% { transform: scale(1); box-shadow: 0 0 0 0 rgba(217, 119, 6, 0.7); }
      50% { transform: scale(1.02); box-shadow: 0 0 0 8px rgba(217, 119, 6, 0); border-color: #d97706; }
      100% { transform: scale(1); box-shadow: 0 0 0 0 rgba(217, 119, 6, 0); }
    }

    .card-header-row {
      display: flex;
      justify-content: space-between;
      align-items: flex-start;
      gap: 8px;
      width: 100%;
    }

    .product-title {
      font-size: 13.5px;
      font-weight: 700;
      color: #1e293b;
      line-height: 1.35;
      flex: 1;
      min-width: 0;
      word-break: break-word;
      overflow-wrap: anywhere;
    }

    .product-title mark {
      background-color: #fef08a;
      color: #854d0e;
      padding: 0 2px;
      border-radius: 2px;
    }

    .voucher-tag {
      font-size: 10.5px;
      font-weight: 700;
      padding: 2px 7px;
      border-radius: 6px;
      white-space: nowrap;
      background: #fef3c7;
      color: #92400e;
      border: 1px solid #fde68a;
      flex-shrink: 0;
    }

    .code-action-row {
      display: flex;
      align-items: center;
      justify-content: space-between;
      flex-wrap: wrap;
      gap: 8px 10px;
      width: 100%;
    }

    .code-box-group {
      display: flex;
      align-items: center;
      gap: 6px;
      min-width: 0;
      max-width: 100%;
      flex: 0 1 auto;
    }

    .card-footer-row {
      display: flex;
      align-items: center;
      justify-content: space-between;
      flex-wrap: wrap;
      gap: 8px;
      flex: 1 1 auto;
      min-width: 0;
    }

    .voucher-code {
      font-family: 'JetBrains Mono', monospace;
      font-size: 15px;
      font-weight: 800;
      letter-spacing: 0.8px;
      color: #78350f;
      background: #fffbeb;
      border: 1.5px dashed #fde68a;
      padding: 5px 10px;
      border-radius: 8px;
      display: inline-block;
      user-select: all;
      max-width: 100%;
      min-width: 0;
      white-space: normal;
      word-break: break-all;
      line-height: 1.3;
    }

    .status-badge {
      font-size: 10px;
      font-weight: 700;
      padding: 2px 7px;
      border-radius: 12px;
      display: inline-flex;
      align-items: center;
      gap: 3px;
      white-space: nowrap;
      max-width: 100%;
    }

    .status-badge.available {
      background: #ecfdf5;
      color: #047857;
      border: 1px solid #a7f3d0;
    }

    .status-badge.used {
      background: #f1f5f9;
      color: #64748b;
      border: 1px solid #e2e8f0;
    }

    .card-actions {
      display: flex;
      align-items: center;
      gap: 5px;
      flex-shrink: 0;
    }

    /* Nút Sao Chép màu hổ phách giống nút Lưu Thông Tin */
    .btn-copy {
      background: linear-gradient(135deg, #d97706 0%, #b45309 100%);
      color: #ffffff;
      border: none;
      height: 34px;
      padding: 0 14px;
      border-radius: 10px;
      font-size: 12px;
      font-weight: 700;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      gap: 5px;
      box-shadow: 0 3px 10px rgba(180, 83, 9, 0.28);
      white-space: nowrap;
      transition: var(--transition);
    }

    .btn-copy:active {
      transform: scale(0.96);
    }

    .btn-copy-again {
      background: #f8fafc;
      color: #475569;
      border: 1px solid #cbd5e1;
      height: 31px;
      padding: 0 9px;
      border-radius: 8px;
      font-size: 11px;
      font-weight: 600;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      gap: 3px;
      white-space: nowrap;
      transition: var(--transition);
    }

    .btn-copy-again:hover {
      background: #f1f5f9;
    }

    .btn-undo {
      background: #fff1f2;
      color: #e11d48;
      border: 1px dashed #fecdd3;
      height: 31px;
      padding: 0 9px;
      border-radius: 8px;
      font-size: 11px;
      font-weight: 600;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      gap: 3px;
      white-space: nowrap;
      transition: var(--transition);
    }

    .btn-undo:hover {
      background: #ffe4e6;
      border-color: #fda4af;
    }

    /* Empty state */
    .empty-state {
      background: #ffffff;
      border-radius: var(--radius-md);
      padding: 30px 16px;
      text-align: center;
      color: var(--gray-500);
      border: 1.5px dashed var(--gray-300);
      margin-top: 6px;
    }

    .empty-icon {
      font-size: 36px;
      margin-bottom: 8px;
    }

    .empty-title {
      font-size: 14px;
      font-weight: 700;
      color: var(--gray-800);
      margin-bottom: 3px;
    }

    .empty-desc {
      font-size: 12px;
      color: var(--gray-500);
    }

    /* Loading state */
    .loading-wrap {
      display: flex;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      padding: 40px 16px;
      gap: 12px;
      text-align: center;
    }

    .spinner {
      width: 34px;
      height: 34px;
      border: 3.5px solid #fde68a;
      border-top-color: #d97706;
      border-radius: 50%;
      animation: spin 0.8s linear infinite;
    }

    @keyframes spin {
      to { transform: rotate(360deg); }
    }

    /* Đường kẻ phân cách & nút Mở Sheet màu xanh dạng viên thuốc chuẩn theo mẫu */
    .card-bottom-divider {
      display: none !important;
      border-top: 1.5px dashed #e2e8f0;
      margin-top: 22px;
      padding-top: 16px;
      text-align: center;
    }

    .bottom-hint-text {
      font-size: 11.5px;
      color: #64748b;
      margin-bottom: 12px;
      font-weight: 500;
    }

    .btn-sheet-green-pill {
      background: #dcfce7;
      border: 1.5px solid #86efac;
      color: #15803d;
      padding: 9px 22px;
      border-radius: 30px;
      font-size: 13.5px;
      font-weight: 700;
      display: inline-flex;
      align-items: center;
      gap: 6px;
      text-decoration: none;
      box-shadow: 0 2px 8px rgba(22, 163, 74, 0.12);
      transition: var(--transition);
    }

    .btn-sheet-green-pill:hover, .btn-sheet-green-pill:active {
      background: #bbf7d0;
      transform: translateY(-1px);
      box-shadow: 0 4px 12px rgba(22, 163, 74, 0.2);
    }

    /* Toast Thông báo */
    .toast {
      position: fixed;
      bottom: 20px;
      left: 50%;
      transform: translateX(-50%) translateY(100px);
      background: linear-gradient(135deg, #0369a1 0%, #0f172a 100%);
      color: #ffffff;
      padding: 10px 20px;
      border-radius: 30px;
      font-size: 13px;
      font-weight: 700;
      display: flex;
      align-items: center;
      gap: 8px;
      box-shadow: 0 10px 25px rgba(3, 105, 161, 0.4), 0 2px 6px rgba(0, 0, 0, 0.15);
      z-index: 9999;
      opacity: 0;
      transition: all 0.28s cubic-bezier(0.34, 1.56, 0.64, 1);
      pointer-events: none;
      white-space: normal;
      text-align: center;
      border: 1px solid rgba(186, 230, 253, 0.5);
      max-width: 90vw;
    }

    .toast.show {
      transform: translateX(-50%) translateY(0);
      opacity: 1;
    }

    .toast-code {
      font-family: 'JetBrains Mono', monospace;
      color: #ffffff;
      font-weight: 800;
      background: rgba(255, 255, 255, 0.22);
      padding: 2px 7px;
      border-radius: 6px;
      border: 1px solid rgba(255, 255, 255, 0.35);
    }

    /* Modal Cấu hình */
    .modal-backdrop {
      position: fixed;
      inset: 0;
      background: rgba(15, 23, 42, 0.45);
      backdrop-filter: blur(6px);
      -webkit-backdrop-filter: blur(6px);
      display: none;
      align-items: center;
      justify-content: center;
      z-index: 9999;
      padding: 14px;
    }

    .modal-backdrop.active {
      display: flex;
    }

    .modal-content {
      background: #ffffff;
      border-radius: 20px;
      max-width: 440px;
      width: 100%;
      max-height: 90vh;
      overflow-y: auto;
      padding: 22px;
      box-shadow: 0 20px 40px -10px rgba(0, 0, 0, 0.2);
      border: 1px solid #e2e8f0;
    }

    .modal-title {
      font-size: 15px;
      font-weight: 800;
      color: #78350f;
      margin-bottom: 12px;
      display: flex;
      align-items: center;
      gap: 6px;
    }

    .form-group {
      margin-bottom: 12px;
    }

    .form-label {
      display: block;
      font-size: 11.5px;
      font-weight: 700;
      color: var(--gray-700);
      margin-bottom: 4px;
    }

    .form-control {
      width: 100%;
      height: 38px;
      padding: 0 10px;
      border: 1.5px solid var(--gray-300);
      border-radius: 8px;
      font-size: 12.5px;
      outline: none;
      transition: var(--transition);
    }

    .form-control:focus {
      border-color: var(--primary);
      box-shadow: 0 0 0 3px rgba(217, 119, 6, 0.15);
    }

    .form-help {
      font-size: 10.5px;
      color: var(--gray-500);
      margin-top: 3px;
    }

    .modal-actions {
      display: flex;
      justify-content: flex-end;
      gap: 8px;
      margin-top: 18px;
    }

    .btn-secondary {
      background: var(--gray-100);
      color: var(--gray-700);
      border: 1px solid var(--gray-300);
      padding: 7px 14px;
      border-radius: 8px;
      font-size: 12px;
      font-weight: 600;
      cursor: pointer;
      transition: var(--transition);
    }

    .btn-secondary:hover {
      background: var(--gray-200);
    }

    .btn-primary {
      background: linear-gradient(135deg, #d97706 0%, #b45309 100%);
      color: #ffffff;
      border: none;
      padding: 7px 16px;
      border-radius: 8px;
      font-size: 12px;
      font-weight: 700;
      cursor: pointer;
      box-shadow: 0 2px 8px rgba(180, 83, 9, 0.25);
      transition: var(--transition);
    }

    .btn-primary:active {
      transform: scale(0.96);
    }

    /* Modal Xác Nhận Sao Chép Phiếu (Tránh chọn nhầm) */
    .confirm-copy-modal {
      max-width: 390px;
      padding: 20px;
      border-radius: 22px;
      border: 1.5px solid #fde68a;
      box-shadow: 0 22px 45px -10px rgba(120, 53, 15, 0.25);
      animation: slideDownFade 0.18s ease forwards;
    }

    .confirm-copy-header {
      display: flex;
      align-items: center;
      gap: 10px;
      margin-bottom: 12px;
    }

    .confirm-copy-icon {
      width: 40px;
      height: 40px;
      border-radius: 12px;
      background: linear-gradient(135deg, #fef3c7 0%, #fde68a 100%);
      display: flex;
      align-items: center;
      justify-content: center;
      font-size: 20px;
      flex-shrink: 0;
    }

    .confirm-copy-title {
      font-size: 15.5px;
      font-weight: 800;
      color: #78350f;
      line-height: 1.25;
    }

    .confirm-copy-tab-pill {
      display: inline-block;
      margin-top: 3px;
      font-size: 10.5px;
      font-weight: 700;
      color: #b45309;
      background: #fffbeb;
      border: 1px solid #fde68a;
      padding: 1px 8px;
      border-radius: 20px;
    }

    .confirm-copy-item-box {
      background: #fffbeb;
      border: 1.5px dashed #f59e0b;
      border-radius: 14px;
      padding: 12px 14px;
      margin-bottom: 12px;
    }

    .confirm-copy-product {
      font-size: 14px;
      font-weight: 800;
      color: #1e293b;
      line-height: 1.4;
      word-break: break-word;
    }

    .confirm-copy-meta {
      margin-top: 6px;
      font-size: 11.5px;
      font-weight: 600;
      color: #92400e;
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
    }

    .confirm-copy-note {
      font-size: 12px;
      color: #475569;
      line-height: 1.45;
      margin-bottom: 16px;
    }

    .confirm-copy-actions {
      display: grid;
      grid-template-columns: minmax(0, 1fr) minmax(0, 1.45fr);
      gap: 8px;
    }

    .btn-confirm-cancel {
      min-height: 44px;
      background: #f1f5f9;
      color: #475569;
      border: 1px solid #cbd5e1;
      border-radius: 12px;
      font-size: 13px;
      font-weight: 700;
      cursor: pointer;
      transition: var(--transition);
    }

    .btn-confirm-cancel:hover {
      background: #e2e8f0;
      color: #0f172a;
    }

    .btn-confirm-yes {
      min-height: 44px;
      background: linear-gradient(135deg, #d97706 0%, #b45309 100%);
      color: #ffffff;
      border: none;
      border-radius: 12px;
      font-size: 13px;
      font-weight: 800;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 6px;
      box-shadow: 0 4px 12px rgba(180, 83, 9, 0.3);
      transition: var(--transition);
    }

    .btn-confirm-yes:active {
      transform: scale(0.97);
    }

    /* ==========================================================================
    /* ==========================================================================
       HỆ THỐNG NHÂN BẢN ỨNG DỤNG (CLONE SYSTEM) & LINK GỐC ADMIN QUẢN LÝ
       ========================================================================== */
    
    /* Thanh điều khiển nút Ẩn/Hiện Admin Bar (Mặc định = Ẩn / False) */
    .admin-toggle-bar {
      display: flex;
      align-items: center;
      justify-content: flex-end;
      margin-bottom: 12px;
      gap: 10px;
    }

    .btn-toggle-admin-bar {
      display: inline-flex;
      align-items: center;
      gap: 7px;
      background: #ffffff;
      color: #334155;
      border: 1.5px solid #cbd5e1;
      padding: 5px 13px;
      border-radius: 20px;
      font-size: 12px;
      font-weight: 700;
      cursor: pointer;
      box-shadow: 0 2px 6px rgba(0, 0, 0, 0.04);
      transition: all 0.2s ease;
      user-select: none;
    }

    .btn-toggle-admin-bar:hover {
      background: #f8fafc;
      border-color: #0284c7;
      color: #0284c7;
      transform: translateY(-1px);
      box-shadow: 0 4px 10px rgba(2, 132, 199, 0.15);
    }

    .btn-toggle-admin-bar.active {
      background: #0f172a;
      color: #38bdf8;
      border-color: #38bdf8;
      box-shadow: 0 4px 12px rgba(15, 23, 42, 0.25);
    }

    .btn-toggle-admin-bar .toggle-eye {
      font-size: 14px;
      line-height: 1;
    }

    .btn-toggle-admin-bar .admin-toggle-count {
      background: #e0f2fe;
      color: #0284c7;
      font-size: 11px;
      font-weight: 800;
      padding: 1px 7px;
      border-radius: 10px;
    }

    .btn-toggle-admin-bar.active .admin-toggle-count {
      background: rgba(56, 189, 248, 0.2);
      color: #38bdf8;
    }

    .btn-toggle-admin-bar .toggle-status {
      font-size: 11px;
      font-weight: 700;
      padding: 1px 7px;
      border-radius: 10px;
    }

    .btn-toggle-admin-bar:not(.active) .toggle-status {
      background: #f1f5f9;
      color: #64748b;
    }

    .btn-toggle-admin-bar.active .toggle-status {
      background: rgba(56, 189, 248, 0.25);
      color: #38bdf8;
    }

    /* Nút icon Ẩn thanh đặt ngay trên thanh Admin */
    .btn-hide-admin-banner {
      display: inline-flex;
      align-items: center;
      gap: 5px;
      background: rgba(255, 255, 255, 0.12);
      color: #e2e8f0;
      border: 1px solid rgba(255, 255, 255, 0.25);
      padding: 8px 12px;
      border-radius: 10px;
      font-size: 12px;
      font-weight: 700;
      cursor: pointer;
      transition: all 0.2s ease;
      white-space: nowrap;
    }

    .btn-hide-admin-banner:hover {
      background: rgba(255, 255, 255, 0.22);
      color: #ffffff;
      border-color: rgba(255, 255, 255, 0.4);
      transform: translateY(-1px);
    }

    /* 1. Thanh Admin Top Banner (Trên link gốc) */
    .admin-top-banner {
      background: linear-gradient(135deg, #0f172a 0%, #1e293b 100%);
      color: #ffffff;
      border-radius: 16px;
      padding: 12px 18px;
      margin-bottom: 16px;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 14px;
      box-shadow: 0 4px 15px rgba(15, 23, 42, 0.12);
      border: 1px solid rgba(255, 255, 255, 0.1);
      flex-wrap: wrap;
    }

    .admin-banner-left {
      display: flex;
      flex-direction: column;
      gap: 4px;
    }

    .admin-badge {
      display: inline-flex;
      align-items: center;
      gap: 7px;
      font-size: 13.5px;
      font-weight: 800;
      letter-spacing: 0.3px;
      color: #38bdf8;
    }

    .admin-badge-icon {
      font-size: 16px;
    }

    .admin-banner-sub {
      font-size: 11.5px;
      color: #94a3b8;
    }

    .btn-open-clone-manager {
      display: inline-flex;
      align-items: center;
      gap: 8px;
      background: linear-gradient(135deg, #0284c7 0%, #0369a1 100%);
      color: #ffffff;
      border: none;
      padding: 9px 16px;
      border-radius: 10px;
      font-size: 12.5px;
      font-weight: 700;
      cursor: pointer;
      box-shadow: 0 2px 8px rgba(2, 132, 199, 0.35);
      transition: all 0.2s ease;
      white-space: nowrap;
    }

    .btn-open-clone-manager:hover {
      transform: translateY(-1px);
      box-shadow: 0 4px 12px rgba(2, 132, 199, 0.45);
      background: linear-gradient(135deg, #0369a1 0%, #075985 100%);
    }

    .clone-count-badge {
      background: rgba(255, 255, 255, 0.25);
      padding: 2px 8px;
      border-radius: 12px;
      font-size: 11px;
      font-weight: 800;
    }

    /* 2. Thanh Clone Top Banner (Trên link nhân bản) */
    .clone-top-banner {
      background: linear-gradient(135deg, #047857 0%, #065f46 100%);
      color: #ffffff;
      border-radius: 16px;
      padding: 12px 18px;
      margin-bottom: 16px;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 14px;
      box-shadow: 0 4px 15px rgba(4, 120, 87, 0.2);
      border: 1px solid rgba(255, 255, 255, 0.15);
      flex-wrap: wrap;
    }

    .clone-badge {
      display: inline-flex;
      align-items: center;
      gap: 8px;
      font-size: 14px;
      font-weight: 800;
      color: #6ee7b7;
      flex-wrap: wrap;
    }

    .clone-slug-pill {
      background: rgba(255, 255, 255, 0.2);
      color: #ffffff;
      font-size: 11.5px;
      font-family: monospace;
      padding: 2px 8px;
      border-radius: 6px;
      font-weight: 600;
      border: 1px solid rgba(255, 255, 255, 0.25);
    }

    .clone-banner-sub {
      font-size: 11.5px;
      color: #a7f3d0;
      margin-top: 3px;
    }

    .clone-banner-right {
      display: flex;
      align-items: center;
      gap: 8px;
      flex-wrap: wrap;
    }

    .btn-open-clone-sheet, .btn-back-to-admin {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      text-decoration: none;
      padding: 8px 14px;
      border-radius: 9px;
      font-size: 12px;
      font-weight: 700;
      transition: all 0.2s ease;
      white-space: nowrap;
    }

    .btn-open-clone-sheet {
      background: rgba(255, 255, 255, 0.15);
      color: #ffffff;
      border: 1px solid rgba(255, 255, 255, 0.3);
    }

    .btn-open-clone-sheet:hover {
      background: rgba(255, 255, 255, 0.25);
      color: #ffffff;
    }

    .btn-back-to-admin {
      background: #ffffff;
      color: #065f46;
      border: none;
      box-shadow: 0 2px 8px rgba(0, 0, 0, 0.12);
    }

    .btn-back-to-admin:hover {
      background: #f0fdf4;
      transform: translateY(-1px);
    }

    /* 3. Clone Manager Modal Styling */
    .clone-modal-wrapper {
      max-width: 820px !important;
      max-height: 90vh;
      overflow-y: auto;
    }

    .clone-steps-container {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
      gap: 12px;
      margin: 16px 0;
    }

    .clone-step-card {
      background: #f8fafc;
      border: 1px solid #e2e8f0;
      border-radius: 12px;
      padding: 12px 14px;
      display: flex;
      flex-direction: column;
      gap: 6px;
    }

    .clone-step-num {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      width: 22px;
      height: 22px;
      background: #0284c7;
      color: #ffffff;
      border-radius: 50%;
      font-size: 11px;
      font-weight: 800;
    }

    .clone-step-title {
      font-size: 12.5px;
      font-weight: 700;
      color: #0f172a;
    }

    .clone-step-desc {
      font-size: 11.5px;
      color: #64748b;
      line-height: 1.4;
    }

    .clone-step-desc a {
      color: #0284c7;
      font-weight: 600;
      text-decoration: underline;
    }

    .clone-form-section {
      background: #f8fafc;
      border: 1px solid #cbd5e1;
      border-radius: 14px;
      padding: 16px;
      margin-top: 14px;
    }

    .clone-form-title {
      font-size: 13.5px;
      font-weight: 800;
      color: #1e293b;
      margin-bottom: 12px;
      display: flex;
      align-items: center;
      gap: 6px;
    }

    .clone-slug-preview-box {
      background: #e0f2fe;
      border: 1px dashed #0284c7;
      border-radius: 8px;
      padding: 9px 12px;
      font-size: 12px;
      color: #0369a1;
      margin-top: 12px;
      word-break: break-all;
    }

    .clone-list-section {
      margin-top: 20px;
    }

    .clone-list-title {
      font-size: 13.5px;
      font-weight: 800;
      color: #1e293b;
      margin-bottom: 10px;
      display: flex;
      align-items: center;
      justify-content: space-between;
    }

    .clone-table-container {
      background: #ffffff;
      border: 1px solid #e2e8f0;
      border-radius: 12px;
      overflow-x: auto;
      box-shadow: 0 2px 6px rgba(0,0,0,0.03);
    }

    .clone-table {
      width: 100%;
      border-collapse: collapse;
      font-size: 12px;
      min-width: 580px;
    }

    .clone-table th {
      background: #f8fafc;
      padding: 10px 12px;
      font-weight: 700;
      color: #475569;
      border-bottom: 1px solid #e2e8f0;
      text-align: left;
    }

    .clone-table td {
      padding: 10px 12px;
      border-bottom: 1px solid #f1f5f9;
      color: #1e293b;
      vertical-align: middle;
    }

    .clone-table tr:last-child td {
      border-bottom: none;
    }

    .clone-table tr:hover td {
      background: #f8fafc;
    }

    .clone-slug-tag {
      display: inline-block;
      background: #e0f2fe;
      color: #0284c7;
      font-weight: 700;
      padding: 2px 7px;
      border-radius: 5px;
      font-family: monospace;
    }

    .clone-actions-cell {
      display: flex;
      align-items: center;
      justify-content: flex-end;
      gap: 6px;
    }

    .btn-clone-act {
      padding: 4px 8px;
      border-radius: 6px;
      font-size: 11px;
      font-weight: 600;
      cursor: pointer;
      border: 1px solid transparent;
      display: inline-flex;
      align-items: center;
      gap: 4px;
      text-decoration: none;
      transition: all 0.15s ease;
    }

    .btn-clone-copy {
      background: #f0fdf4;
      color: #166534;
      border-color: #bbf7d0;
    }

    .btn-clone-copy:hover {
      background: #dcfce7;
    }

    .btn-clone-open {
      background: #eff6ff;
      color: #1d4ed8;
      border-color: #bfdbfe;
    }

    .btn-clone-open:hover {
      background: #dbeafe;
    }

    .btn-clone-del {
      background: #fef2f2;
      color: #b91c1c;
      border-color: #fecaca;
    }

    .btn-clone-del:hover {
      background: #fee2e2;
    }

    /* ==========================================================================
       TỰ ĐỘNG THU GỌN VỪA MÀN HÌNH TRÊN MOBILE (KHÔNG TRÀN MÀN HÌNH)
       ========================================================================== */
    
    /* Mặc định trên Máy Tính (PC / Laptop / Tablet rộng) */
    .label-full { display: inline; }
    .label-short { display: none; }
    .badge-full { display: inline; }
    .badge-short { display: none; }
    .vis-btn-full { display: inline; }
    .vis-btn-short { display: none; }
    .vis-label-full { display: inline; }
    .vis-label-short { display: none; }

    /* Chế độ Mobile & Màn hình nhỏ (<= 768px): Giao diện chuẩn app di động, vừa khít 100%, không tràn */
    @media (max-width: 768px) {
      html, body {
        overflow-x: clip !important;
        max-width: 100vw !important;
      }

      .app-container {
        width: 100% !important;
        max-width: 100vw !important;
        padding: 0 8px calc(24px + env(safe-area-inset-bottom)) 8px !important;
        margin: 6px auto 0 auto !important;
        box-sizing: border-box !important;
        overflow-x: clip !important;
      }

      /* Kích hoạt chuyển đổi nhãn thu gọn */
      .label-full { display: none !important; }
      .label-short { display: inline !important; }
      .badge-full { display: none !important; }
      .badge-short { display: inline !important; }
      .vis-btn-full { display: none !important; }
      .vis-btn-short { display: inline !important; }
      .vis-label-full { display: none !important; }
      .vis-label-short { display: inline !important; }

      /* Cho phép thanh tab dính (sticky) trên cùng khi cuộn danh sách dài, còn thanh đồng bộ cuộn theo tự nhiên */
      .view-mode-bar-wrapper {
        display: contents !important;
      }

      /* Thanh chuyển tab cố định (sticky) 3 cột gọn đẹp như app di động */
      .view-mode-bar {
        position: sticky !important;
        top: 6px !important;
        z-index: 60 !important;
        width: 100% !important;
        max-width: 100% !important;
        box-sizing: border-box !important;
        display: grid !important;
        grid-template-columns: repeat(3, minmax(0, 1fr)) !important;
        padding: 4px !important;
        gap: 4px !important;
        margin-bottom: 8px !important;
        border-radius: 14px !important;
        background: rgba(255, 255, 255, 0.96) !important;
        backdrop-filter: blur(10px) !important;
        -webkit-backdrop-filter: blur(10px) !important;
        box-shadow: 0 6px 20px rgba(15, 23, 42, 0.08) !important;
        overflow: visible !important;
      }

      /* Thứ tự tự nhiên trên Mobile khớp PC: Song Song (mặc định) -> Sheet 1 -> Giờ Vàng -> Admin */
      #btnModeParallel { order: 1; }
      #btnModeSheet1 { order: 2; }
      #btnModeGvgs { order: 3; }
      #btnModePmh2 { order: 4; }

      /* Nút tab gọn gàng: icon phía trên, nhãn rõ ràng bên dưới, không cắt chữ */
      .view-mode-btn {
        position: relative !important;
        width: 100% !important;
        min-width: 0 !important;
        min-height: 46px !important;
        padding: 6px 2px !important;
        font-size: 10.5px !important;
        font-weight: 700 !important;
        line-height: 1.15 !important;
        flex-direction: column !important;
        align-items: center !important;
        justify-content: center !important;
        text-align: center !important;
        gap: 3px !important;
        border-radius: 10px !important;
        white-space: nowrap !important;
        overflow: hidden !important;
        text-overflow: ellipsis !important;
      }

      .view-mode-btn .view-btn-icon {
        font-size: 14.5px !important;
        line-height: 1 !important;
        flex-shrink: 0;
      }

      .view-mode-btn > span:not(.view-btn-icon):not(.tab-hide-badge) {
        max-width: 100% !important;
        overflow: hidden !important;
        text-overflow: ellipsis !important;
        min-width: 0 !important;
      }

      /* Huy hiệu Đã ẩn ghim gọn góc trên nút tab, không đẩy lệch chữ */
      .tab-hide-badge {
        position: absolute !important;
        top: 2px !important;
        right: 2px !important;
        padding: 1px 4px !important;
        font-size: 8.5px !important;
        line-height: 1.15 !important;
        border-radius: 6px !important;
        margin-left: 0 !important;
        flex-shrink: 0;
      }

      /* Khung điều khiển ẩn/hiện 3 tab: 4 nút đều tăm tắp trên 1 hàng, không bao giờ xuống hàng lẻ */
      .tab-visibility-control-bar {
        width: 100% !important;
        max-width: 100% !important;
        box-sizing: border-box !important;
        padding: 6px 8px !important;
        margin-bottom: 10px !important;
        border-radius: 14px !important;
        display: flex !important;
        flex-direction: column !important;
        align-items: stretch !important;
        gap: 5px !important;
      }

      .vis-control-label {
        font-size: 10.5px !important;
        white-space: nowrap !important;
        justify-content: center !important;
      }

      .vis-control-buttons {
        width: 100% !important;
        display: grid !important;
        grid-template-columns: repeat(3, minmax(0, 1fr)) !important;
        gap: 4px !important;
        min-width: 0 !important;
      }

      .btn-tab-vis {
        width: 100% !important;
        min-width: 0 !important;
        min-height: 32px !important;
        padding: 5px 2px !important;
        font-size: 10px !important;
        justify-content: center !important;
        text-align: center !important;
        gap: 2px !important;
        border-radius: 8px !important;
        white-space: nowrap !important;
        overflow: hidden !important;
        text-overflow: ellipsis !important;
      }

      .btn-tab-vis .vis-icon {
        font-size: 10.5px;
        flex-shrink: 0;
      }

      /* Banner Admin & Bản sao tự co giãn trên Mobile */
      .admin-top-banner {
        padding: 12px 14px !important;
        border-radius: 14px !important;
        flex-direction: column !important;
        align-items: stretch !important;
        gap: 10px !important;
        margin-bottom: 10px !important;
      }

      .admin-banner-right {
        display: flex !important;
        flex-wrap: wrap !important;
        gap: 8px !important;
        width: 100% !important;
      }

      .btn-open-clone-manager {
        flex: 1 1 auto !important;
        min-width: 0 !important;
        justify-content: center !important;
        text-align: center !important;
        white-space: normal !important;
        line-height: 1.3 !important;
        font-size: 12px !important;
        padding: 8px 10px !important;
      }

      .btn-hide-admin-banner {
        flex: 1 1 auto !important;
        justify-content: center !important;
        font-size: 11.5px !important;
        padding: 8px 10px !important;
      }

      .clone-top-banner {
        padding: 12px 14px !important;
        border-radius: 14px !important;
        flex-direction: column !important;
        align-items: stretch !important;
        gap: 10px !important;
        margin-bottom: 10px !important;
      }

      .clone-banner-right {
        display: flex !important;
        flex-wrap: wrap !important;
        gap: 6px !important;
        width: 100% !important;
      }

      .btn-open-clone-sheet, .btn-back-to-admin {
        flex: 1 1 auto !important;
        min-width: 0 !important;
        justify-content: center !important;
        text-align: center !important;
        white-space: normal !important;
        line-height: 1.3 !important;
        font-size: 11px !important;
        padding: 7px 6px !important;
      }

      .admin-toggle-bar {
        margin-bottom: 6px !important;
      }

      .btn-toggle-admin-bar {
        font-size: 11px !important;
        padding: 4px 10px !important;
      }

      /* Khung thẻ chính, Header & Body tối ưu gọn gàng cho Mobile */
      .parallel-grid {
        gap: 14px !important;
      }

      .parallel-grid.single-col,
      .app-container.mode-parallel .parallel-grid.single-col {
        max-width: 100% !important;
      }

      .main-card {
        border-radius: 18px !important;
      }

      .card-header {
        padding: 14px 12px 12px 12px !important;
      }

      /* Icon và tiêu đề luôn thẳng hàng gọn đẹp, không rớt icon riêng 1 dòng */
      .header-title {
        font-size: 14.5px !important;
        gap: 6px !important;
        flex-wrap: nowrap !important;
        align-items: center !important;
        justify-content: center !important;
        margin-bottom: 6px !important;
        line-height: 1.3 !important;
      }

      .header-title > span:first-child {
        flex-shrink: 0 !important;
        font-size: 16px !important;
      }

      .header-title > span:last-child {
        min-width: 0 !important;
        text-align: center !important;
        word-break: break-word !important;
      }

      .header-live-badge {
        font-size: 11px !important;
        padding: 3px 11px !important;
        max-width: 100% !important;
      }

      .header-info-sub {
        font-size: 11px !important;
        margin-top: 6px !important;
        line-height: 1.35 !important;
      }

      .card-body {
        padding: 14px 11px 18px 11px !important;
      }

      .form-group-item {
        margin-bottom: 12px !important;
      }

      .form-field-label {
        font-size: 12.5px !important;
        margin-bottom: 5px !important;
      }

      /* Thanh dán dữ liệu & nút lưu không bị tràn */
      .pmh2-toolbar {
        margin-bottom: 12px !important;
        gap: 6px !important;
      }

      .btn-toggle-drawer {
        padding: 8px 10px !important;
        font-size: 11.5px !important;
        line-height: 1.3 !important;
        min-height: 38px !important;
      }

      .btn-toggle-drawer > span:first-child {
        min-width: 0 !important;
        flex: 1 !important;
      }

      .btn-refresh-icon {
        width: 38px !important;
        height: 38px !important;
      }

      .btn-save-to-sheet {
        flex: 1 1 auto !important;
        justify-content: center !important;
        text-align: center !important;
      }

      /* Hàng chọn ngày & ô tìm kiếm: font-size >= 16px trên input/textarea để chống iOS Safari tự phóng to */
      .date-row {
        gap: 5px !important;
      }

      .date-nav-btn {
        width: 34px !important;
        height: 42px !important;
        border-radius: 10px !important;
      }

      .date-select {
        height: 42px !important;
        padding: 0 8px !important;
        font-size: 14px !important;
        border-radius: 10px !important;
      }

      .btn-today {
        height: 42px !important;
        padding: 0 11px !important;
        font-size: 12px !important;
        border-radius: 10px !important;
      }

      .search-input {
        height: 42px !important;
        padding: 0 36px 0 38px !important;
        font-size: 16px !important;
      }

      .search-input::placeholder {
        font-size: 13px !important;
      }

      .drawer-textarea,
      .form-control {
        font-size: 16px !important;
      }

      .search-icon {
        left: 12px !important;
      }

      /* Bộ lọc trạng thái co giãn vừa khít, không bị tràn ngang */
      .filter-stats-row {
        flex-wrap: wrap !important;
        gap: 6px !important;
        margin-top: 10px !important;
      }

      #cardSheet1 .filter-tabs,
      #cardGvgs .filter-tabs {
        width: 100% !important;
        max-width: 100% !important;
        display: grid !important;
        grid-template-columns: repeat(3, minmax(0, 1fr)) !important;
        gap: 3px !important;
      }

      #cardSheet1 .filter-tab,
      #cardGvgs .filter-tab {
        width: 100% !important;
        justify-content: center !important;
        padding: 7px 4px !important;
        font-size: 11px !important;
        white-space: nowrap !important;
        min-width: 0 !important;
      }

      .user-pill-row,
      .type-pill-row,
      .status-pill-row {
        gap: 5px !important;
      }

      .user-pill, .type-pill {
        flex: 1 1 auto !important;
        display: inline-flex !important;
        align-items: center !important;
        justify-content: center !important;
        text-align: center !important;
        padding: 6px 8px !important;
        font-size: 11px !important;
      }

      .status-pill {
        flex: 1 1 auto !important;
        display: inline-flex !important;
        align-items: center !important;
        justify-content: center !important;
        text-align: center !important;
        padding: 6px 8px !important;
        font-size: 10.5px !important;
      }

      /* Thẻ Phiếu Mua Hàng (Sheet 1 & Giờ Vàng): Tách 2 hàng rõ ràng, tắt content-visibility trên iOS/Zalo để chống trống thẻ khi cuộn nhanh */
      .voucher-card {
        padding: 12px !important;
        gap: 8px !important;
        content-visibility: visible !important;
        contain-intrinsic-size: auto !important;
      }

      .card-header-row {
        flex-wrap: wrap !important;
        gap: 4px 6px !important;
      }

      .product-title {
        flex: 1 1 180px !important;
        font-size: 13px !important;
        line-height: 1.38 !important;
      }

      .code-action-row {
        flex-direction: column !important;
        align-items: stretch !important;
        gap: 8px !important;
      }

      .code-box-group {
        width: 100% !important;
        gap: 8px !important;
      }

      .voucher-code {
        flex: 1 1 auto !important;
        min-width: 0 !important;
        font-size: 14px !important;
        padding: 7px 10px !important;
        text-align: center !important;
      }

      .voucher-code.masked-stars {
        font-size: 14px !important;
        letter-spacing: 0.14em !important;
        white-space: nowrap !important;
        overflow: hidden !important;
        text-overflow: ellipsis !important;
      }

      .btn-eye-toggle-sheet1 {
        width: 36px !important;
        height: 36px !important;
        border-radius: 9px !important;
        font-size: 15px !important;
      }

      .card-footer-row {
        width: 100% !important;
        display: flex !important;
        align-items: center !important;
        justify-content: space-between !important;
        flex-wrap: wrap !important;
        gap: 8px !important;
      }

      .status-badge {
        font-size: 11px !important;
        padding: 4px 9px !important;
      }

      .card-actions {
        margin-left: auto !important;
        gap: 6px !important;
      }

      .btn-copy {
        height: 36px !important;
        padding: 0 16px !important;
        font-size: 12.5px !important;
      }

      .btn-copy-again,
      .btn-undo {
        height: 34px !important;
        padding: 0 12px !important;
        font-size: 12.5px !important;
      }

      /* Thẻ Phiếu Mua Hàng Admin (PMH2): Xếp gọn mã phiếu và nút bấm không che chồng */
      .pmh2-list {
        max-height: none !important;
        overflow-y: visible !important;
        padding-right: 0 !important;
      }

      .pmh2-card {
        padding: 12px !important;
        content-visibility: visible !important;
        contain-intrinsic-size: auto !important;
      }

      .pmh2-code-box {
        flex-direction: column !important;
        align-items: stretch !important;
        padding: 10px !important;
        gap: 9px !important;
      }

      .pmh2-code-row {
        justify-content: space-between !important;
        flex-wrap: nowrap !important;
        gap: 8px !important;
      }

      .pmh2-code-val {
        flex: 1 1 auto !important;
        font-size: 14px !important;
        min-width: 0 !important;
      }

      .pmh2-code-val.masked-stars {
        font-size: 14px !important;
        letter-spacing: 0.14em !important;
        white-space: nowrap !important;
        overflow: hidden !important;
        text-overflow: ellipsis !important;
      }

      .btn-eye-toggle {
        width: 36px !important;
        height: 36px !important;
        border-radius: 9px !important;
        font-size: 15px !important;
      }

      .pmh2-actions-cell {
        width: 100% !important;
        display: flex !important;
        gap: 6px !important;
      }

      .btn-copy-pmh2 {
        flex: 1 1 auto !important;
        justify-content: center !important;
        min-height: 36px !important;
        padding: 8px 12px !important;
        font-size: 12.5px !important;
      }

      .btn-undo-pmh2 {
        min-height: 36px !important;
        min-width: 40px !important;
        padding: 8px 12px !important;
        font-size: 13px !important;
      }

      .all-tabs-hidden-card {
        padding: 28px 16px !important;
        border-radius: 18px !important;
        margin: 16px auto !important;
      }

      .hidden-card-title {
        font-size: 17px !important;
      }

      .hidden-card-buttons {
        flex-direction: column !important;
      }

      .btn-restore-tab {
        width: 100% !important;
        justify-content: center !important;
      }

      .modal-content {
        padding: 16px !important;
        border-radius: 16px !important;
        max-height: 88dvh !important;
      }

      .toast {
        bottom: calc(16px + env(safe-area-inset-bottom)) !important;
        padding: 10px 14px !important;
        font-size: 12px !important;
        flex-wrap: wrap !important;
        justify-content: center !important;
        border-radius: 16px !important;
        max-width: calc(100vw - 24px) !important;
      }
    }

    /* Màn hình siêu nhỏ (<= 360px: iPhone SE, Galaxy Fold...) */
    @media (max-width: 360px) {
      .view-mode-btn {
        font-size: 9.8px !important;
        padding: 6px 1px !important;
        min-height: 44px !important;
      }

      .view-mode-btn .view-btn-icon {
        font-size: 13.5px !important;
      }

      .vis-control-buttons {
        grid-template-columns: repeat(3, minmax(0, 1fr)) !important;
        gap: 4px !important;
      }

      .btn-tab-vis {
        font-size: 10px !important;
        padding: 5px 4px !important;
      }

      .header-title {
        font-size: 13.5px !important;
      }

      #cardSheet1 .filter-tab,
      #cardGvgs .filter-tab {
        font-size: 10px !important;
        padding: 6px 2px !important;
        gap: 2px !important;
      }

      .voucher-code.masked-stars,
      .pmh2-code-val.masked-stars {
        letter-spacing: 0.1em !important;
        font-size: 13px !important;
      }

      .date-nav-btn {
        width: 30px !important;
      }

      .btn-today {
        padding: 0 8px !important;
        font-size: 11px !important;
      }
    }

    /* ==========================================================================
       HIỆU ỨNG PHÁO HOA TUNG LÊN CHÍNH GIỮA MÀN HÌNH KHI BẤM SAO CHÉP
       ========================================================================== */
    #fireworksCanvas {
      position: fixed !important;
      top: 0 !important;
      left: 0 !important;
      width: 100vw !important;
      height: 100vh !important;
      pointer-events: none !important;
      z-index: 99999999 !important;
    }
  </style>
</head>
<body>

  <!-- Canvas Pháo Giấy Tung Lên Giữa Màn Hình Khi Bấm Sao Chép (Chuẩn Hình 2) -->
  <canvas id="fireworksCanvas"></canvas>

  <div class="app-container mode-parallel" id="appContainer">

    <!-- Nút Icon Ẩn/Hiện Thanh Quản Trị Admin (Mặc định = Ẩn / False) -->
    <div class="admin-toggle-bar" id="adminToggleBar" style="display: none;">
      <button type="button" class="btn-toggle-admin-bar" id="btnToggleAdminBanner" title="Bấm để Ẩn / Hiện Thanh Quản Trị Admin (Mặc định = Ẩn)">
        <span class="toggle-eye" id="adminToggleEye">👁️‍🗨️</span>
        <span class="toggle-crown">👑</span>
        <span>Quản Trị Admin</span>
        <span class="admin-toggle-count" id="adminToggleCountBadge">0</span>
        <span class="toggle-status" id="adminToggleStatus">Đang Ẩn</span>
      </button>
    </div>

    <!-- 1. Thanh Quản Trị Admin (Chỉ hiển thị trên Link Gốc Admin khi được bấm Hiện) -->
    <div class="admin-top-banner" id="adminTopBanner" style="display: none;">
      <div class="admin-banner-left">
        <div class="admin-badge">
          <span class="admin-badge-icon">👑</span>
          <span>TRANG CHỦ QUẢN TRỊ ADMIN (LINK GỐC)</span>
        </div>
        <div class="admin-banner-sub">
          Tạo bản sao Google Trang Tính &amp; cấp link rút gọn riêng biệt cho từng chi nhánh
        </div>
      </div>
      <div class="admin-banner-right">
        <button type="button" class="btn-open-clone-manager" id="btnOpenCloneManager" title="Mở bảng quản lý & tạo bản sao mới">
          <span>⚡</span>
          <span>Quản Lý Nhân Bản &amp; Bản Sao Mới</span>
          <span class="clone-count-badge" id="adminCloneCountBadge">0</span>
        </button>
        <button type="button" class="btn-hide-admin-banner" id="btnHideAdminBanner" title="Bấm để ẩn thanh quản trị này">
          <span>👁️</span>
          <span>Ẩn Thanh</span>
        </button>
      </div>
    </div>

    <!-- 2. Thanh Bản Sao Ứng Dụng (Chỉ hiển thị khi truy cập Link Rút Gọn của Bản Sao) -->
    <div class="clone-top-banner" id="cloneTopBanner" style="display: none;">
      <div class="clone-banner-left">
        <div class="clone-badge">
          <span>🏪</span>
          <span id="cloneBannerTitle">BẢN SAO ỨNG DỤNG</span>
          <span class="clone-slug-pill" id="cloneBannerSlug">slug</span>
        </div>
        <div class="clone-banner-sub">
          Đang kết nối dữ liệu Google Sheet bản sao riêng biệt &amp; đồng bộ nội bộ độc lập.
        </div>
      </div>
      <div class="clone-banner-right">
        <a href="#" target="_blank" class="btn-open-clone-sheet" id="btnOpenCloneSheet" title="Mở trực tiếp Google Sheet của bản sao này">
          <span>📊 Mở Sheet Bản Sao ↗</span>
        </a>
        <a href="https://leevu221-lang.github.io/tracuuphieumuahang/" class="btn-back-to-admin" id="btnBackToAdmin" title="Quay lại Trang Chủ Quản Trị Admin">
          <span>👑 Về Link Gốc Admin</span>
        </a>
      </div>
    </div>

    <!-- Thanh chuyển đổi chế độ xem & Điều khiển Ẩn/Hiện 3 Tab -->
    <div class="view-mode-bar-wrapper">
      <div class="view-mode-bar">
        <button class="view-mode-btn active" id="btnModeParallel" data-mode="parallel">
          <span class="view-btn-icon">⚡</span>
          <span class="label-full">Song Song 2 Bảng</span>
          <span class="label-short">Song Song</span>
        </button>
        <button class="view-mode-btn" id="btnModeSheet1" data-mode="sheet1">
          <span class="view-btn-icon">🏷️</span>
          <span class="label-full">PMH Siêu Thị (Sheet 1)</span>
          <span class="label-short">Sheet 1</span>
          <span class="tab-hide-badge" id="badgeHiddenSheet1" style="display: none;">
            <span class="badge-full">Đã ẩn</span>
            <span class="badge-short">Ẩn</span>
          </span>
        </button>
        <button class="view-mode-btn" id="btnModeGvgs" data-mode="gvgs">
          <span class="view-btn-icon">🏷️</span>
          <span class="label-full">PMH Giờ Vàng Giá Sốc</span>
          <span class="label-short">Giờ Vàng</span>
          <span class="tab-hide-badge" id="badgeHiddenGvgs" style="display: none;">
            <span class="badge-full">Đã ẩn</span>
            <span class="badge-short">Ẩn</span>
          </span>
        </button>
        <button class="view-mode-btn" id="btnModePmh2" data-mode="pmh2" style="display: none;">
          <span class="view-btn-icon">👤</span>
          <span class="label-full">Phiếu Mua Hàng Admin (PMH2)</span>
          <span class="label-short">Admin</span>
          <span class="tab-hide-badge" id="badgeHiddenPmh2" style="display: none;">
            <span class="badge-full">Đã ẩn</span>
            <span class="badge-short">Ẩn</span>
          </span>
        </button>
      </div>

      <!-- Khung điều khiển Ẩn / Hiện Tab (Đồng bộ tức thì mọi trình duyệt) -->
      <div class="tab-visibility-control-bar">
        <div class="vis-control-label">
          <span class="vis-label-full">🔄 Đồng bộ mọi máy:</span>
          <span class="vis-label-short">🔄 Ẩn / Hiện đồng bộ mọi máy</span>
        </div>
        <div class="vis-control-buttons">
          <button type="button" class="btn-tab-vis is-visible" id="btnToggleVisSheet1" title="Bấm để Ẩn/Hiện Bảng Sheet 1 trên tất cả trình duyệt">
            <span class="vis-icon">👁️</span>
            <span class="vis-btn-full">Sheet 1: <strong class="vis-status">Hiện</strong></span>
            <span class="vis-btn-short">S1: <strong class="vis-status">Hiện</strong></span>
          </button>
          <button type="button" class="btn-tab-vis is-visible" id="btnToggleVisGvgs" title="Bấm để Ẩn/Hiện Bảng Giờ Vàng Giá Sốc trên tất cả trình duyệt">
            <span class="vis-icon">👁️</span>
            <span class="vis-btn-full">Giờ Vàng: <strong class="vis-status">Hiện</strong></span>
            <span class="vis-btn-short">GV: <strong class="vis-status">Hiện</strong></span>
          </button>
          <button type="button" class="btn-tab-vis is-visible" id="btnToggleVisPmh2" style="display: none;" title="Bấm để Ẩn/Hiện Bảng PMH2 trên tất cả trình duyệt">
            <span class="vis-icon">👁️</span>
            <span class="vis-btn-full">PMH2: <strong class="vis-status">Hiện</strong></span>
            <span class="vis-btn-short">P2: <strong class="vis-status">Hiện</strong></span>
          </button>
          <button type="button" class="btn-tab-vis btn-vis-all" id="btnToggleVisBoth" title="Ẩn hoặc hiện lại cả 2 bảng trên tất cả trình duyệt">
            <span class="vis-icon">🔒</span>
            <span id="textToggleVisBoth">
              <span class="vis-btn-full">Ẩn Cả 2 Tab</span>
              <span class="vis-btn-short">Ẩn 2</span>
            </span>
          </button>
        </div>
      </div>
    </div>

    <!-- Khung lưới song song 2 bảng -->
    <div class="parallel-grid" id="parallelGrid">

      <!-- ================= BẢNG 1: PMH SIÊU THỊ 1841 (SHEET 1) ================= -->
      <div class="main-card col-sheet1" id="cardSheet1">

      <!-- Header: Màu kem pastel ấm áp chuẩn ảnh mẫu -->
      <div class="card-header">
        <div class="header-top-actions" style="display: none;">
          <button class="btn-header-action" id="btnRefresh" title="Tải lại dữ liệu">
            <span>🔄</span>
          </button>
          <button class="btn-header-action" id="btnSettings" title="Cài đặt kết nối">
            <span>⚙️</span>
          </button>
        </div>

        <h1 class="header-title">
          <span>🏷️</span>
          <span>TRA CỨU PHIẾU MUA HÀNG</span>
        </h1>

        <!-- Badge thời gian thực (Đã tắt theo yêu cầu) -->
        <div class="header-live-badge" style="display: none;">
          <span class="live-dot" id="syncDot"></span>
          <span id="clockDisplay">--:--:-- --/--/----</span>
        </div>

        <div class="header-info-sub">
          <span id="sheetInfo">1841 - PHIẾU MUA HÀNG EVENT</span> • <span id="totalCouponsBadge">330 phiếu</span>
          <span id="syncText" style="display: none;">Đã kết nối trực tiếp</span>
        </div>
      </div>

      <!-- Thân thẻ chứa form nhập liệu: Nền trắng tinh khôi -->
      <div class="card-body">

        <!-- Nút Ẩn/Hiện Ô Dán Dữ Liệu PMH & Nút Tải lại (Giống Tab PMH Admin) -->
        <div class="pmh2-toolbar pmh1-toolbar">
          <button type="button" class="btn-toggle-drawer btn-toggle-drawer-pmh1" id="btnToggleDrawerPmh1" aria-expanded="false">
            <span style="display:flex;align-items:center;gap:6px;">
              <span>📝</span>
              <span>Dán Dữ Liệu PMH (Auto Lưu & Đóng)</span>
            </span>
            <span class="drawer-caret" id="drawerCaretPmh1">▾</span>
          </button>
          <button type="button" class="btn-refresh-icon btn-refresh-icon-pmh1" id="btnRefreshPmh1" title="Làm mới trang hiện tại">
            <span>🔄</span>
          </button>
        </div>

        <!-- Khung Dán Dữ Liệu PMH (Collapsible Drawer Ẩn/Hiện) -->
        <div class="pmh2-paste-drawer pmh1-paste-drawer" id="drawerPastePmh1" style="display: none;">
          <div class="drawer-inner-header">
            <div class="drawer-title">
              <span>📥</span>
              <span>Dán Dữ Liệu & Tự Động Lưu Về Sheet "PMH"</span>
            </div>
            <button type="button" class="btn-close-drawer" id="btnCloseDrawerPmh1" title="Đóng khung">✕</button>
          </div>
          <div style="margin: 0 0 10px 0; display: flex; align-items: center; gap: 6px; flex-wrap: wrap;">
            <span style="display:inline-flex;align-items:center;gap:5px;background:#fff7ed;color:#c2410c;padding:4px 10px;border-radius:12px;font-size:11.5px;font-weight:700;border:1px solid #fed7aa;">
              ⚡ Tự động nhận diện dữ liệu • Tự lưu & đóng ngay
            </span>
          </div>
          <p class="drawer-subtext">
            Chỉ cần <strong>dán (Paste / Ctrl+V)</strong> nội dung danh sách phiếu mua hàng vào ô bên dưới. Hệ thống sẽ <strong>tự động lưu vào Sheet "PMH"</strong> và <strong>tự đóng khung ngay</strong>.
          </p>
          <textarea 
            id="txtPastePmh1" 
            class="drawer-textarea" 
            rows="6" 
            placeholder="⚡ Dán nội dung phiếu mua hàng vào đây (Tự động lưu & đóng lại)...
Ví dụ:
Ngày 27/09/2026 : Bếp gas đôi Sunhouse SHB3105MD : OXIL5VY5SA
Ngày 27/09/2026 : Nồi chiên không dầu Philips HD9252 : PMH9827361
━━━━━━"
          ></textarea>

          <div class="drawer-mode-select">
            <span style="font-weight:700;color:#c2410c;">Chế độ lưu:</span>
            <label class="mode-radio-label">
              <input type="radio" name="pmh1SaveMode" value="append" checked>
              <span>Thêm tiếp vào cuối (Append)</span>
            </label>
            <label class="mode-radio-label">
              <input type="radio" name="pmh1SaveMode" value="overwrite">
              <span>Ghi đè toàn bộ dữ liệu PMH</span>
            </label>
          </div>

          <div class="drawer-actions">
            <button type="button" class="btn-save-to-sheet btn-save-to-sheet-pmh1" id="btnSaveToSheetPmh1">
              <span>💾</span>
              <span id="saveBtnTextPmh1">Lưu Dữ Liệu Phiếu Mua Hàng</span>
            </button>
            <button type="button" class="btn-clear-text" id="btnClearTextPmh1">
              <span>🗑️ Xoá</span>
            </button>
          </div>

          <div class="drawer-status-msg" id="drawerStatusMsgPmh1" style="display: none;"></div>
        </div>

        <!-- Form Group 1: Chọn ngày -->
        <div class="form-group-item">
          <label class="form-field-label">
            <span>Ngày Tra Cứu</span>
            <span class="req-star">*</span>
          </label>
          <div class="date-row">
            <button class="date-nav-btn" id="btnPrevDate" title="Ngày trước">◀</button>
            <select class="date-select" id="dateSelect">
              <option value="">Đang tải ngày...</option>
            </select>
            <button class="date-nav-btn" id="btnNextDate" title="Ngày sau">▶</button>
            <button class="btn-today" id="btnToday">Hôm nay</button>
          </div>
        </div>

        <!-- Form Group 2: Ô tìm kiếm -->
        <div class="form-group-item">
          <label class="form-field-label">
            <span>Sản Phẩm & Mã Phiếu Mua Hàng</span>
            <span class="req-star">*</span>
          </label>
          <div class="search-wrap">
            <span class="search-icon">🏷️</span>
            <input 
              type="text" 
              class="search-input" 
              id="searchInput" 
              placeholder="VD: Tivi Sony, Bếp gas, mã phiếu..."
              autocomplete="off"
            >
            <button class="btn-clear-search" id="btnClearSearch" title="Xóa tìm kiếm">✕</button>
          </div>
        </div>

        <!-- Filter tabs & Thống kê -->
        <div class="filter-stats-row">
          <div class="filter-tabs">
            <button class="filter-tab active" data-status="all">
              Tất cả <span class="badge-count" id="countAll">0</span>
            </button>
            <button class="filter-tab" data-status="available">
              <span class="stat-dot dot-avail"></span> Chưa dùng <span class="badge-count" id="countAvail">0</span>
            </button>
            <button class="filter-tab" data-status="used">
              <span class="stat-dot dot-used"></span> Đã dùng <span class="badge-count" id="countUsed">0</span>
            </button>
          </div>

          <div class="stats-summary" style="display: none;">
            <span class="stat-item">
              <span class="stat-dot dot-avail"></span> Còn: <strong id="statAvail" style="color: var(--success-dark);">0</strong>
            </span>
            <span class="stat-item">
              <span class="stat-dot dot-used"></span> Dùng: <strong id="statUsed">0</strong>
            </span>
          </div>
        </div>

        <!-- Thanh tiến độ -->
        <div class="progress-bar-wrap">
          <div class="progress-bar-fill" id="progressBar"></div>
        </div>

        <!-- Danh sách kết quả phiếu -->
        <main id="mainContent">
          <div class="loading-wrap" id="loadingBox">
            <div class="spinner"></div>
            <p style="font-weight: 700; color: #78350f; font-size: 13px;">Đang kết nối trực tiếp Google Sheet...</p>
          </div>

          <div class="voucher-list" id="voucherList" style="display: none;"></div>

          <div class="empty-state" id="emptyState" style="display: none;">
            <div class="empty-icon">🔎</div>
            <h3 class="empty-title">Không tìm thấy phiếu phù hợp</h3>
            <p class="empty-desc" id="emptyDesc">Thử đổi từ khóa tìm kiếm hoặc chọn ngày khác nhé.</p>
          </div>
        </main>

        <!-- Phân cách nét đứt & Nút Xem Kết Quả (Trang Tính) (Đã ẩn) -->
        <div class="card-bottom-divider" style="display: none;">
          <div class="bottom-hint-text">Mẹo: Bấm <strong>Sao chép</strong> để tự động đánh dấu đã dùng</div>
          <a 
            href="https://docs.google.com/spreadsheets/d/17rloLx_U9GhO_QNdpfhsMNEzKnMzCVli9sieVRlmKDU/edit?usp=sharing" 
            target="_blank" 
            class="btn-sheet-green-pill"
            id="linkOpenSheet"
            title="Mở Google Sheet trên tab mới"
          >
            <span>📊</span>
            <span>Xem Kết Quả (Trang Tính) ↗</span>
          </a>
        </div>

      </div> <!-- .card-body -->
      </div> <!-- #cardSheet1 -->

      <!-- ================= BẢNG MỚI: PHIẾU MUA HÀNG GIỜ VÀNG GIÁ SỐC (GIỐNG 100% BẢNG 1) ================= -->
      <div class="main-card col-sheet1 col-gvgs" id="cardGvgs">

      <!-- Header: Màu kem pastel ấm áp chuẩn 100% giống TRA CỨU PHIẾU MUA HÀNG -->
      <div class="card-header">
        <div class="header-top-actions" style="display: none;">
          <button class="btn-header-action" id="btnRefreshGvgsHeader" title="Tải lại dữ liệu">
            <span>🔄</span>
          </button>
          <button class="btn-header-action" id="btnSettingsGvgsHeader" title="Cài đặt kết nối">
            <span>⚙️</span>
          </button>
        </div>

        <h1 class="header-title">
          <span>🏷️</span>
          <span>PHIẾU MUA HÀNG GIỜ VÀNG GIÁ SỐC</span>
        </h1>

        <!-- Badge thời gian thực (Đã tắt theo yêu cầu) -->
        <div class="header-live-badge" style="display: none;">
          <span class="live-dot" id="gvgsSyncDot"></span>
          <span id="gvgsClockDisplay">--:--:-- --/--/----</span>
        </div>

        <div class="header-info-sub">
          <span id="gvgsSheetInfo">PHIẾU MUA HÀNG GIỜ VÀNG GIÁ SỐC</span> • <span id="gvgsTotalCouponsBadge">0 phiếu</span>
          <span id="gvgsSyncText" style="display: none;">Đã kết nối trực tiếp</span>
        </div>
      </div>

      <!-- Thân thẻ chứa form nhập liệu: Nền trắng tinh khôi -->
      <div class="card-body">

        <!-- Nút Ẩn/Hiện Ô Dán Dữ Liệu PMH & Nút Tải lại -->
        <div class="pmh2-toolbar pmh1-toolbar">
          <button type="button" class="btn-toggle-drawer btn-toggle-drawer-pmh1" id="btnToggleDrawerGvgs" aria-expanded="false">
            <span style="display:flex;align-items:center;gap:6px;">
              <span>📝</span>
              <span>Dán Dữ Liệu PMH (Auto Lưu & Đóng)</span>
            </span>
            <span class="drawer-caret" id="drawerCaretGvgs">▾</span>
          </button>
          <button type="button" class="btn-refresh-icon btn-refresh-icon-pmh1" id="btnRefreshGvgs" title="Làm mới trang hiện tại">
            <span>🔄</span>
          </button>
        </div>

        <!-- Khung Dán Dữ Liệu PMH Giờ Vàng Giá Sốc (Collapsible Drawer Ẩn/Hiện) -->
        <div class="pmh2-paste-drawer pmh1-paste-drawer" id="drawerPasteGvgs" style="display: none;">
          <div class="drawer-inner-header">
            <div class="drawer-title">
              <span>📥</span>
              <span>Dán Dữ Liệu & Tự Động Lưu — Giờ Vàng Giá Sốc</span>
            </div>
            <button type="button" class="btn-close-drawer" id="btnCloseDrawerGvgs" title="Đóng khung">✕</button>
          </div>
          <div style="margin: 0 0 10px 0; display: flex; align-items: center; gap: 6px; flex-wrap: wrap;">
            <span style="display:inline-flex;align-items:center;gap:5px;background:#fff7ed;color:#c2410c;padding:4px 10px;border-radius:12px;font-size:11.5px;font-weight:700;border:1px solid #fed7aa;">
              ⚡ Tự động nhận diện dữ liệu • Tự lưu & đóng ngay
            </span>
          </div>
          <p class="drawer-subtext">
            Chỉ cần <strong>dán (Paste / Ctrl+V)</strong> nội dung danh sách phiếu mua hàng vào ô bên dưới. Hệ thống sẽ <strong>tự động lưu vào mục "PHIẾU MUA HÀNG GIỜ VÀNG GIÁ SỐC"</strong> và <strong>tự đóng khung ngay</strong>.
          </p>
          <textarea 
            id="txtPasteGvgs" 
            class="drawer-textarea" 
            rows="6" 
            placeholder="⚡ Dán nội dung phiếu mua hàng vào đây (Tự động lưu & đóng lại)...
Ví dụ:
Ngày 27/09/2026 : Bếp gas đôi Sunhouse SHB3105MD : OXIL5VY5SA
Ngày 27/09/2026 : Nồi chiên không dầu Philips HD9252 : PMH9827361
━━━━━━"
          ></textarea>

          <div class="drawer-mode-select">
            <span style="font-weight:700;color:#c2410c;">Chế độ lưu:</span>
            <label class="mode-radio-label">
              <input type="radio" name="gvgsSaveMode" value="append" checked>
              <span>Thêm tiếp vào cuối (Append)</span>
            </label>
            <label class="mode-radio-label">
              <input type="radio" name="gvgsSaveMode" value="overwrite">
              <span>Ghi đè toàn bộ dữ liệu PMH Giờ Vàng</span>
            </label>
          </div>

          <div class="drawer-actions">
            <button type="button" class="btn-save-to-sheet btn-save-to-sheet-pmh1" id="btnSaveToSheetGvgs">
              <span>💾</span>
              <span id="saveBtnTextGvgs">Lưu Dữ Liệu Phiếu Mua Hàng</span>
            </button>
            <button type="button" class="btn-clear-text" id="btnClearTextGvgs">
              <span>🗑️ Xoá</span>
            </button>
          </div>

          <div class="drawer-status-msg" id="drawerStatusMsgGvgs" style="display: none;"></div>
        </div>

        <!-- Form Group 1: Chọn ngày -->
        <div class="form-group-item">
          <label class="form-field-label">
            <span>Ngày Tra Cứu</span>
            <span class="req-star">*</span>
          </label>
          <div class="date-row">
            <button class="date-nav-btn" id="btnPrevDateGvgs" title="Ngày trước">◀</button>
            <select class="date-select" id="dateSelectGvgs">
              <option value="">Đang tải ngày...</option>
            </select>
            <button class="date-nav-btn" id="btnNextDateGvgs" title="Ngày sau">▶</button>
            <button class="btn-today" id="btnTodayGvgs">Hôm nay</button>
          </div>
        </div>

        <!-- Form Group 2: Ô tìm kiếm -->
        <div class="form-group-item">
          <label class="form-field-label">
            <span>Sản Phẩm & Mã Phiếu Mua Hàng</span>
            <span class="req-star">*</span>
          </label>
          <div class="search-wrap">
            <span class="search-icon">🏷️</span>
            <input 
              type="text" 
              class="search-input" 
              id="searchInputGvgs" 
              placeholder="VD: Tivi Sony, Bếp gas, mã phiếu..."
              autocomplete="off"
            >
            <button class="btn-clear-search" id="btnClearSearchGvgs" title="Xóa tìm kiếm">✕</button>
          </div>
        </div>

        <!-- Filter tabs & Thống kê -->
        <div class="filter-stats-row">
          <div class="filter-tabs">
            <button class="filter-tab active" data-status="all">
              Tất cả <span class="badge-count" id="gvgsCountAll">0</span>
            </button>
            <button class="filter-tab" data-status="available">
              <span class="stat-dot dot-avail"></span> Chưa dùng <span class="badge-count" id="gvgsCountAvail">0</span>
            </button>
            <button class="filter-tab" data-status="used">
              <span class="stat-dot dot-used"></span> Đã dùng <span class="badge-count" id="gvgsCountUsed">0</span>
            </button>
          </div>

          <div class="stats-summary" style="display: none;">
            <span class="stat-item">
              <span class="stat-dot dot-avail"></span> Còn: <strong id="gvgsStatAvail" style="color: var(--success-dark);">0</strong>
            </span>
            <span class="stat-item">
              <span class="stat-dot dot-used"></span> Dùng: <strong id="gvgsStatUsed">0</strong>
            </span>
          </div>
        </div>

        <!-- Thanh tiến độ -->
        <div class="progress-bar-wrap">
          <div class="progress-bar-fill" id="gvgsProgressBar"></div>
        </div>

        <!-- Danh sách kết quả phiếu -->
        <main id="gvgsMainContent">
          <div class="loading-wrap" id="gvgsLoadingBox">
            <div class="spinner"></div>
            <p style="font-weight: 700; color: #78350f; font-size: 13px;">Đang kết nối dữ liệu Firebase...</p>
          </div>

          <div class="voucher-list" id="gvgsVoucherList" style="display: none;"></div>

          <div class="empty-state" id="gvgsEmptyState" style="display: none;">
            <div class="empty-icon">🔎</div>
            <h3 class="empty-title">Không tìm thấy phiếu phù hợp</h3>
            <p class="empty-desc" id="gvgsEmptyDesc">Thử đổi từ khóa tìm kiếm hoặc chọn ngày khác nhé.</p>
          </div>
        </main>

        <!-- Phân cách nét đứt & Nút Xem Kết Quả (Trang Tính) (Đã ẩn) -->
        <div class="card-bottom-divider" style="display: none;">
          <div class="bottom-hint-text">Mẹo: Bấm <strong>Sao chép</strong> để tự động đánh dấu đã dùng</div>
          <a 
            href="https://docs.google.com/spreadsheets/d/17rloLx_U9GhO_QNdpfhsMNEzKnMzCVli9sieVRlmKDU/edit?usp=sharing" 
            target="_blank" 
            class="btn-sheet-green-pill"
            id="linkOpenSheetGvgs"
            title="Mở Google Sheet trên tab mới"
          >
            <span>📊</span>
            <span>Xem Kết Quả (Trang Tính) ↗</span>
          </a>
        </div>

      </div> <!-- .card-body -->
      </div> <!-- #cardGvgs -->

      <!-- ================= BẢNG 2: PMH CẤP THEO USER 43751 & 7721 (SHEET PMH2 - ĐÃ ẨN THEO YÊU CẦU) ================= -->
      <div class="main-card col-pmh2" id="cardPmh2" style="display: none;">
        <!-- Header: Xanh pastel thanh lịch -->
        <div class="card-header header-pmh2">
          <h1 class="header-title">
            <span>⚡</span>
            <span>PHIẾU MUA HÀNG ADMIN</span>
          </h1>

          <div class="header-live-badge" style="border-color: #bae6fd;">
            <span class="live-dot" style="background: #0284c7;"></span>
            <span id="pmh2ClockDisplay" style="color: #0369a1;">Trang tính PMH2</span>
          </div>

          <div class="header-info-sub">
            <span>Sheet: PMH2</span> • <span id="pmh2CountBadge">Đang tải phiếu...</span>
          </div>
        </div>

        <div class="card-body">
          <!-- Nút Ẩn/Hiện Ô Dán Dữ Liệu PMH2 & Nút Tải lại -->
          <div class="pmh2-toolbar">
            <button type="button" class="btn-toggle-drawer" id="btnToggleDrawerPmh2" aria-expanded="false">
              <span style="display:flex;align-items:center;gap:6px;">
                <span>📝</span>
                <span>Dán Dữ Liệu PMH2 (Auto Lưu & Đóng)</span>
              </span>
              <span class="drawer-caret" id="drawerCaretPmh2">▾</span>
            </button>
            <button type="button" class="btn-refresh-icon" id="btnRefreshPmh2" title="Làm mới trang hiện tại">
              <span>🔄</span>
            </button>
          </div>

          <!-- Khung Dán Dữ Liệu PMH2 (Collapsible Drawer Ẩn/Hiện) -->
          <div class="pmh2-paste-drawer" id="drawerPastePmh2" style="display: none;">
            <div class="drawer-inner-header">
              <div class="drawer-title">
                <span>📥</span>
                <span>Dán Dữ Liệu & Tự Động Lưu Về Sheet "PMH2"</span>
              </div>
              <button type="button" class="btn-close-drawer" id="btnCloseDrawerPmh2" title="Đóng khung">✕</button>
            </div>
            <div style="margin: 0 0 10px 0; display: flex; align-items: center; gap: 6px; flex-wrap: wrap;">
              <span style="display:inline-flex;align-items:center;gap:5px;background:#e0f2fe;color:#0369a1;padding:4px 10px;border-radius:12px;font-size:11.5px;font-weight:700;border:1px solid #bae6fd;">
                ⚡ Tự động lọc chỉ lưu User 43751 & 7721 • Tự lưu & đóng ngay
              </span>
            </div>
            <p class="drawer-subtext">
              Chỉ cần <strong>dán (Paste / Ctrl+V)</strong> nội dung tin nhắn bot/danh sách vào ô bên dưới. Hệ thống sẽ <strong>tự động lọc lấy các phiếu thuộc User 43751 & 7721</strong> để lưu vào Sheet "PMH2" (bỏ qua mọi user khác) và <strong>tự đóng khung ngay</strong>.
            </p>
            <textarea 
              id="txtPastePmh2" 
              class="drawer-textarea" 
              rows="6" 
              placeholder="⚡ Dán nội dung bot vào đây (Tự động lọc chỉ lưu User 43751 & 7721, tự lưu & đóng lại)...
Ví dụ:
CMA_LINH_43751_TC
➜ PMH MM200 : OXIL5VY5SA
━━━━━━
CMA_HOA_7721_TC
➜ PMH ICT1000 : ZKL789421A
━━━━━━"
            ></textarea>

            <div class="drawer-mode-select">
              <span style="font-weight:700;color:#0369a1;">Chế độ lưu:</span>
              <label class="mode-radio-label">
                <input type="radio" name="pmh2SaveMode" value="append" checked>
                <span>Thêm tiếp vào cuối (Append)</span>
              </label>
              <label class="mode-radio-label">
                <input type="radio" name="pmh2SaveMode" value="overwrite">
                <span>Ghi đè toàn bộ dữ liệu PMH2</span>
              </label>
            </div>

            <div class="drawer-actions">
              <button type="button" class="btn-save-to-sheet" id="btnSaveToSheetPmh2">
                <span>💾</span>
                <span id="saveBtnTextPmh2">Lưu Dữ Liệu Phiếu Mua Hàng PMH2</span>
              </button>
              <button type="button" class="btn-clear-text" id="btnClearTextPmh2">
                <span>🗑️ Xoá</span>
              </button>
            </div>

            <div class="drawer-status-msg" id="drawerStatusMsg" style="display: none;"></div>
          </div>

          <!-- Bộ lọc User: Tất cả | 43751 (Linh) | 7721 (Hoa) -->
          <div class="form-group-item">
            <label class="form-field-label">
              <span>Lọc Theo Nhân Viên</span>
            </label>
            <div class="user-pill-row" id="pmh2UserFilterRow">
              <button class="user-pill active" data-user="all">Tất cả (43751 & 7721)</button>
              <button class="user-pill" data-user="43751">👤 43751 (Linh)</button>
              <button class="user-pill" data-user="7721">👤 7721 (Hoa)</button>
            </div>
          </div>

          <!-- Bộ lọc Loại: Tất cả | PMH ICT | PMH MM -->
          <div class="form-group-item">
            <label class="form-field-label">
              <span>Loại Phiếu Mua Hàng</span>
            </label>
            <div class="type-pill-row" id="pmh2TypeFilterRow">
              <button class="type-pill active" data-type="all">
                <span>Tất cả loại</span>
                <span class="pill-count-badge" id="pmh2TypeAllBadge"></span>
              </button>
              <button class="type-pill" data-type="ICT">
                <span>📱 PMH ICT</span>
                <span class="pill-count-badge" id="pmh2TypeIctBadge"></span>
              </button>
              <button class="type-pill" data-type="MM">
                <span>🧺 PMH MM</span>
                <span class="pill-count-badge" id="pmh2TypeMmBadge"></span>
              </button>
            </div>
          </div>

          <!-- Bộ lọc Trạng thái: Tất cả | Khả dụng | Đã sử dụng | Lỗi/Hết -->
          <div class="form-group-item">
            <label class="form-field-label">
              <span>Trạng Thái Phiếu</span>
            </label>
            <div class="status-pill-row" id="pmh2StatusFilterRow">
              <button class="status-pill" data-status="all">Tất cả</button>
              <button class="status-pill active" data-status="avail">✅ Khả dụng (<span id="pmh2StatAvailBadge">0</span>)</button>
              <button class="status-pill" data-status="used">🔒 Đã dùng (<span id="pmh2StatUsedBadge">0</span>)</button>
              <button class="status-pill" data-status="error">❌ Lỗi / Hết (<span id="pmh2StatErrBadge">0</span>)</button>
            </div>
          </div>

          <!-- Ô tìm kiếm mã phiếu -->
          <div class="form-group-item">
            <label class="form-field-label">
              <span>Tìm Kiếm Mã PMH / Cú Pháp</span>
            </label>
            <div class="search-wrap">
              <span class="search-icon">🔍</span>
              <input 
                type="text" 
                class="search-input" 
                id="searchPmh2Input" 
                placeholder="VD: OXIL5VY5SA, MM200, Linh..."
                autocomplete="off"
              >
              <button class="btn-clear-search" id="btnClearSearchPmh2" title="Xóa tìm kiếm">✕</button>
            </div>
          </div>

          <!-- Thống kê nhanh PMH2 -->
          <div class="filter-stats-row">
            <div class="filter-tabs">
              <span style="font-size:12px;font-weight:700;color:#0284c7;" id="pmh2StatsText">0 phiếu</span>
            </div>
            <div class="stats-summary" style="display:flex;flex-wrap:wrap;gap:8px;">
              <span class="stat-item"><span class="stat-dot dot-avail"></span> Khả dụng: <strong id="pmh2CountAvail" style="color:var(--success-dark)">0</strong></span>
              <span class="stat-item"><span class="stat-dot" style="background:#4f46e5;width:8px;height:8px;border-radius:50%;display:inline-block;"></span> Đã dùng: <strong id="pmh2CountUsed" style="color:#4f46e5">0</strong></span>
              <span class="stat-item"><span class="stat-dot dot-used"></span> Lỗi / Hết: <strong id="pmh2CountErr" style="color:var(--danger)">0</strong></span>
            </div>
          </div>

          <!-- Loading Box PMH2 -->
          <div class="loading-wrap" id="loadingBoxPmh2" style="display: flex;">
            <div class="spinner"></div>
            <p style="font-weight: 700; color: #0369a1; font-size: 13px;">Đang tải danh sách PMH2...</p>
          </div>

          <!-- Danh sách thẻ PMH2 -->
          <div class="pmh2-list" id="pmh2List" style="display: none;"></div>

          <!-- Empty state PMH2 -->
          <div class="empty-state" id="emptyStatePmh2" style="display: none;">
            <div class="empty-icon">🔎</div>
            <h3 class="empty-title">Không tìm thấy phiếu nào</h3>
            <p class="empty-desc" id="emptyDescPmh2">Không có phiếu PMH khớp với bộ lọc.</p>
          </div>

        </div>
      </div> <!-- #cardPmh2 -->

    </div> <!-- .parallel-grid -->

    <!-- Khung thông báo khi CẢ 2 BẢNG ĐỀU BỊ ẨN TRÊN TOÀN HỆ THỐNG -->
    <div class="all-tabs-hidden-card" id="allTabsHiddenCard" style="display: none;">
      <div class="hidden-card-icon">🙈</div>
      <h2 class="hidden-card-title">Cả 2 Bảng Phiếu Mua Hàng Đang Tạm Ẩn</h2>
      <p class="hidden-card-desc">Cả 2 bảng (Sheet 1 & Giờ Vàng Giá Sốc) đã được ẩn trên tất cả các trình duyệt. Bấm nút bên dưới để mở lại bảng bạn muốn xem.</p>
      <div class="hidden-card-buttons">
        <button type="button" class="btn-restore-tab" id="btnRestoreSheet1">
          <span>🏷️</span> <span>Hiện Lại Bảng Sheet 1</span>
        </button>
        <button type="button" class="btn-restore-tab" id="btnRestoreGvgs">
          <span>🏷️</span> <span>Hiện Lại Giờ Vàng Giá Sốc</span>
        </button>
        <button type="button" class="btn-restore-tab" id="btnRestorePmh2" style="display: none;">
          <span>👤</span> <span>Hiện Lại Bảng PMH2</span>
        </button>
        <button type="button" class="btn-restore-tab btn-restore-all" id="btnRestoreBoth">
          <span>⚡</span> <span>Hiện Lại Cả 2 Bảng</span>
        </button>
      </div>
    </div>

    <!-- Element ẩn lưu giữ link footer cho JS -->
    <a id="footerSheetLink" href="https://docs.google.com/spreadsheets/d/17rloLx_U9GhO_QNdpfhsMNEzKnMzCVli9sieVRlmKDU/edit?usp=sharing" style="display: none;"></a>

  </div> <!-- .app-container -->

  <!-- Modal Cấu hình -->
  <div class="modal-backdrop" id="settingsModal">
    <div class="modal-content">
      <h3 class="modal-title"><span>⚙️</span> <span>Cấu Hình Kết Nối Google Sheet</span></h3>
      <div class="form-group">
        <label class="form-label">Google Sheet Gốc:</label>
        <a 
          href="https://docs.google.com/spreadsheets/d/17rloLx_U9GhO_QNdpfhsMNEzKnMzCVli9sieVRlmKDU/edit?usp=sharing" 
          target="_blank" 
          style="display:block;font-size:12px;color:var(--primary);margin-bottom:6px;word-break:break-all;font-weight:600;"
        >
          https://docs.google.com/spreadsheets/d/17rloLx_U9GhO_QNdpfhsMNEzKnMzCVli9sieVRlmKDU/edit?usp=sharing ↗
        </a>
        <input type="text" class="form-control" id="cfgSheetId" value="17rloLx_U9GhO_QNdpfhsMNEzKnMzCVli9sieVRlmKDU" readonly style="background:#f1f5f9;cursor:not-allowed;">
      </div>
      <div class="form-group" style="background:#fff7ed; padding:12px; border-radius:12px; border:1px solid #fed7aa; margin-bottom:14px;">
        <label class="form-label" style="color:#c2410c; display:flex; align-items:center; justify-content:space-between; margin-bottom:6px;">
          <span style="display:flex; align-items:center; gap:6px;">
            <span>🔥</span>
            <span>Cơ Sở Dữ Liệu Firebase Cloud Firestore:</span>
          </span>
          <span id="fbStatusBadge" style="background:#10b981; color:#fff; font-size:10.5px; padding:2px 8px; border-radius:10px; font-weight:700;">ĐÃ KẾT NỐI</span>
        </label>
        <div style="font-size:12px; color:#78350f; margin-bottom:10px; line-height:1.4;">
          Dự án: <strong>crm-43751-71e4b</strong> • Lưu trữ trực tiếp & đồng bộ Realtime mọi thiết bị (0ms - 50ms).
        </div>
        <button type="button" class="btn-secondary" id="btnSyncFromGSheetToFirebase" style="width:100%; font-size:12px; padding:8px 12px; justify-content:center; background:#ffffff; border:1.5px solid #f97316; color:#ea580c; font-weight:700; border-radius:8px; cursor:pointer;">
          📥 Nạp Lại Dữ Liệu Từ Google Sheet Vào Firebase
        </button>
      </div>
      <div class="form-group">
        <label class="form-label">Apps Script Web App URL (Dự phòng Sheet):</label>
        <input type="text" class="form-control" id="cfgWebAppUrl" placeholder="https://script.google.com/macros/s/.../exec">
      </div>
      <div class="modal-actions">
        <button class="btn-secondary" id="btnCloseSettings">Đóng</button>
        <button class="btn-primary" id="btnSaveSettings">Lưu Cấu Hình</button>
      </div>
    </div>
  </div>

  <!-- Modal Quản Lý & Tạo Bản Sao Mới (Multi-Sheet / Multi-Store) -->
  <div class="modal-backdrop" id="cloneManagerModal">
    <div class="modal-content clone-modal-wrapper">
      <div style="display:flex; align-items:center; justify-content:space-between; margin-bottom:12px; border-bottom:1px solid #e2e8f0; padding-bottom:10px;">
        <h3 class="modal-title" style="margin-bottom:0; color:#0369a1;">
          <span>🚀</span>
          <span>Quản Lý Nhân Bản Ứng Dụng (Link Gốc Admin)</span>
        </h3>
        <button type="button" id="btnCloseCloneManager" style="background:none; border:none; font-size:22px; cursor:pointer; color:#64748b; line-height:1;">&times;</button>
      </div>

      <!-- Hướng dẫn 3 bước nhân bản Google Sheet -->
      <div class="clone-steps-container">
        <div class="clone-step-card">
          <div style="display:flex; align-items:center; gap:6px;">
            <span class="clone-step-num">1</span>
            <span class="clone-step-title">Mở Trang Tính Gốc</span>
          </div>
          <div class="clone-step-desc">
            Nhấn mở Google Sheet gốc: 
            <a href="https://docs.google.com/spreadsheets/d/17rloLx_U9GhO_QNdpfhsMNEzKnMzCVli9sieVRlmKDU/edit?usp=sharing" target="_blank">
              Mở Sheet Gốc ↗
            </a>
          </div>
        </div>

        <div class="clone-step-card">
          <div style="display:flex; align-items:center; gap:6px;">
            <span class="clone-step-num">2</span>
            <span class="clone-step-title">Tạo Bản Sao (Make a copy)</span>
          </div>
          <div class="clone-step-desc">
            Vào menu <b>Tệp (File)</b> &gt; chọn <b>Tạo bản sao (Make a copy)</b>. Nhớ chia sẻ quyền <i>"Bất kỳ ai có liên kết đều có thể xem/chỉnh sửa"</i>.
          </div>
        </div>

        <div class="clone-step-card">
          <div style="display:flex; align-items:center; gap:6px;">
            <span class="clone-step-num">3</span>
            <span class="clone-step-title">Đặt Tên Rút Gọn &amp; Cấp Link</span>
          </div>
          <div class="clone-step-desc">
            Dán link Sheet mới vào form dưới, đặt tên rút gọn (ví dụ <code>hanoi</code>, <code>kho-q1</code>). Hệ thống sẽ cấp link nhân bản tức thì!
          </div>
        </div>
      </div>

      <!-- Form Đăng Ký Bản Sao Mới -->
      <div class="clone-form-section">
        <div class="clone-form-title">
          <span>➕</span>
          <span>Thêm / Cập Nhật Bản Sao Cho Chi Nhánh</span>
        </div>

        <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(230px, 1fr)); gap: 12px;">
          <div class="form-group" style="margin-bottom:0;">
            <label class="form-label">Tên Rút Gọn (Slug cho Link) *:</label>
            <input type="text" class="form-control" id="inputCloneSlug" placeholder="ví dụ: hanoi, saigon, linh-vu..." autocomplete="off">
            <div class="form-help">Chữ cái viết thường (a-z), số (0-9) và dấu gạch ngang (-).</div>
          </div>

          <div class="form-group" style="margin-bottom:0;">
            <label class="form-label">Tên Chi Nhánh / Đơn Vị:</label>
            <input type="text" class="form-control" id="inputCloneName" placeholder="ví dụ: Chi Nhánh Hà Nội, Kho Q1...">
            <div class="form-help">Hiển thị trên thanh nhận diện và tiêu đề trang.</div>
          </div>
        </div>

        <div class="form-group" style="margin-top: 12px; margin-bottom: 0;">
          <label class="form-label">Link hoặc ID Google Sheet Bản Sao *:</label>
          <input type="text" class="form-control" id="inputCloneSheetId" placeholder="Dán link Google Sheet mới tạo hoặc ID vào đây...">
          <div class="form-help">Hệ thống tự động lọc mã ID từ link Google Sheet.</div>
        </div>

        <!-- Preview URL trực tiếp -->
        <div class="clone-slug-preview-box" id="cloneSlugPreviewBox">
          🔗 <b>Link nhân bản sẽ là:</b> <span id="clonePreviewUrl">https://leevu221-lang.github.io/tracuuphieumuahang/?s=...</span>
        </div>

        <div style="display:flex; justify-content:flex-end; gap:8px; margin-top:14px;">
          <button type="button" class="btn-primary" id="btnSaveCloneRecord" style="padding:8px 18px; font-size:12.5px;">
            <span>💾 Lưu &amp; Cấp Link Nhân Bản Ngay</span>
          </button>
        </div>
      </div>

      <!-- Danh Sách Các Bản Sao Đang Hoạt Động -->
      <div class="clone-list-section">
        <div class="clone-list-title">
          <span>📋 Danh Sách Bản Sao Đang Hoạt Động</span>
          <button type="button" class="btn-secondary" id="btnRefreshClonesList" style="padding:4px 10px; font-size:11.5px;">
            🔄 Tải lại
          </button>
        </div>

        <div class="clone-table-container">
          <table class="clone-table">
            <thead>
              <tr>
                <th style="width: 140px;">Tên Rút Gọn (Slug)</th>
                <th>Tên Chi Nhánh</th>
                <th>Google Sheet ID</th>
                <th style="width: 190px; text-align: right;">Hành Động</th>
              </tr>
            </thead>
            <tbody id="cloneTableBody">
              <tr>
                <td colspan="4" style="text-align: center; color: #94a3b8; padding: 20px;">
                  Đang tải danh sách bản sao...
                </td>
              </tr>
            </tbody>
          </table>
        </div>
      </div>

      <div class="modal-actions" style="margin-top: 20px;">
        <button type="button" class="btn-secondary" id="btnCloseCloneManagerBottom">Đóng</button>
      </div>
    </div>
  </div>

  <!-- Modal Xác Nhận Sao Chép Phiếu (Tránh chọn nhầm) -->
  <div class="modal-backdrop" id="confirmCopyModal" role="dialog" aria-modal="true" aria-labelledby="confirmCopyTitle">
    <div class="modal-content confirm-copy-modal">
      <div class="confirm-copy-header">
        <div class="confirm-copy-icon">📋</div>
        <div style="min-width:0;">
          <div class="confirm-copy-title" id="confirmCopyTitle">Xác Nhận Sao Chép Phiếu?</div>
          <span class="confirm-copy-tab-pill" id="confirmCopyTabBadge">TRA CỨU PHIẾU MUA HÀNG</span>
        </div>
      </div>

      <div class="confirm-copy-item-box">
        <div class="confirm-copy-product" id="confirmCopyProduct">Tên sản phẩm</div>
        <div class="confirm-copy-meta" id="confirmCopyMeta"></div>
      </div>

      <div class="confirm-copy-note" id="confirmCopyNote">
        Nhấn <strong>Xác nhận &amp; Sao chép</strong> để copy mã phiếu và tự động đánh dấu <strong>Đã dùng</strong>.
      </div>

      <div class="confirm-copy-actions">
        <button type="button" class="btn-confirm-cancel" id="btnConfirmCopyCancel">Huỷ bỏ</button>
        <button type="button" class="btn-confirm-yes" id="btnConfirmCopyYes">
          <span>✅</span>
          <span>Xác nhận &amp; Sao chép</span>
        </button>
      </div>
    </div>
  </div>

  <!-- Toast Thông báo -->
  <div class="toast" id="toastBox">
    <span>✅</span>
    <span>Đã sao chép: <span class="toast-code" id="toastCode"></span> & đánh dấu đã dùng!</span>
  </div>

  <script>
    /**
     * =========================================================================
     * CẤU HÌNH & HỆ THỐNG NHÂN BẢN ỨNG DỤNG (CLONE / MULTI-STORE SYSTEM)
     * =========================================================================
     */
    const MASTER_SHEET_URL = 'https://docs.google.com/spreadsheets/d/17rloLx_U9GhO_QNdpfhsMNEzKnMzCVli9sieVRlmKDU/edit?usp=sharing';
    const MASTER_SHEET_ID = '17rloLx_U9GhO_QNdpfhsMNEzKnMzCVli9sieVRlmKDU';
    const DEFAULT_WEB_APP_URL = 'https://script.google.com/macros/s/AKfycbxi7SWvqxz5WmoANrf2CX4oFg6PM14ybl8KQYVOAav8hZD9vL4rb925ak9P2JbC9Fz6Vw/exec';

    // Trích xuất ID Google Sheet từ URL hoặc chuỗi
    function extractSheetId(input) {
      if (!input) return '';
      const trimmed = String(input).trim();
      const match = trimmed.match(/\\/d\\/([a-zA-Z0-9-_]+)/);
      if (match) return match[1];
      return trimmed.split('/')[0].split('?')[0].split('#')[0];
    }

    // Lấy danh sách bản sao đã lưu trong LocalStorage
    function getStoredClones() {
      try {
        const raw = localStorage.getItem('pmh_clones_registry');
        if (raw) {
          const parsed = JSON.parse(raw);
          if (Array.isArray(parsed)) return parsed;
        }
      } catch (e) {}
      return [];
    }

    // Lưu danh sách bản sao vào LocalStorage
    function saveStoredClones(clones) {
      try {
        localStorage.setItem('pmh_clones_registry', JSON.stringify(clones || []));
      } catch (e) {}
    }

    // Nhận diện tham số bản sao từ URL (hỗ trợ ?s=slug, ?branch=slug, #slug, hoặc trực tiếp ?sheet=ID)
    function detectUrlCloneInfo() {
      const urlParams = new URLSearchParams(window.location.search);
      let slug = urlParams.get('s') || urlParams.get('slug') || urlParams.get('branch');
      const directSheet = urlParams.get('sheet');
      const directName = urlParams.get('name') || '';

      // Kiểm tra dạng hash #hanoi
      if (!slug && window.location.hash) {
        const hashVal = window.location.hash.replace(/^#\\/?/, '').trim().toLowerCase();
        if (hashVal && /^[a-z0-9_-]+$/.test(hashVal)) {
          slug = hashVal;
        }
      }

      // Kiểm tra đường dẫn URL dạng /tracuuphieumuahang/hanoi
      if (!slug) {
        const pathname = window.location.pathname.replace(/^\\/tracuuphieumuahang\\/?/, '').replace(/^\\/+|\\/+$/g, '');
        const parts = pathname.split('/').filter(Boolean);
        if (parts.length > 0 && parts[0] !== 'index.html' && /^[a-z0-9_-]+$/.test(parts[0])) {
          slug = parts[0];
        }
      }

      return {
        slug: slug ? slug.trim().toLowerCase() : '',
        directSheet: directSheet ? directSheet.trim() : '',
        directName: directName ? directName.trim() : ''
      };
    }

    let storedWebAppUrl = localStorage.getItem('pmh_webapp_url');
    if (!storedWebAppUrl || !storedWebAppUrl.startsWith('https://script.google.com/')) {
      storedWebAppUrl = DEFAULT_WEB_APP_URL;
      try { localStorage.setItem('pmh_webapp_url', DEFAULT_WEB_APP_URL); } catch (e) {}
    }

    // Khởi tạo trạng thái bản sao hiện tại
    const urlCloneInfo = detectUrlCloneInfo();
    let currentSheetId = MASTER_SHEET_ID;
    let currentBranchName = '';
    let currentCloneSlug = '';
    let isClonedInstance = false;
    let currentWebAppUrl = storedWebAppUrl;

    if (urlCloneInfo.directSheet) {
      currentSheetId = extractSheetId(urlCloneInfo.directSheet);
      currentBranchName = urlCloneInfo.directName || 'Bản Sao';
      currentCloneSlug = 'direct';
      isClonedInstance = true;
    } else if (urlCloneInfo.slug) {
      currentCloneSlug = urlCloneInfo.slug;
      isClonedInstance = true;
      const localClones = getStoredClones();
      const matched = localClones.find(c => c.slug === currentCloneSlug);
      if (matched && matched.sheetId) {
        currentSheetId = matched.sheetId;
        currentBranchName = matched.name || matched.slug;
        if (matched.webAppUrl) currentWebAppUrl = matched.webAppUrl;
      } else {
        currentBranchName = currentCloneSlug.toUpperCase();
      }
    }

    const CONFIG = {
      sheetUrl: \`https://docs.google.com/spreadsheets/d/\${currentSheetId}/edit?usp=sharing\`,
      defaultSheetId: MASTER_SHEET_ID,
      sheetId: currentSheetId,
      webAppUrl: currentWebAppUrl,
      isClone: isClonedInstance,
      cloneSlug: currentCloneSlug,
      branchName: currentBranchName
    };

    /**
     * =========================================================================
     * CẤU HÌNH & KẾT NỐI FIREBASE CLOUD FIRESTORE (LƯU TRỮ CHÍNH & REALTIME)
     * =========================================================================
     */
    const DEFAULT_FIREBASE_CONFIG = {
      apiKey: "AIzaSyA_FevBrpgE6R1YVbL321BeuX5J8v0Su00",
      authDomain: "crm-43751-71e4b.firebaseapp.com",
      projectId: "crm-43751-71e4b",
      storageBucket: "crm-43751-71e4b.firebasestorage.app",
      messagingSenderId: "665213457085",
      appId: "1:665213457085:web:976cdbafbf69583d73ddd4",
      measurementId: "G-4WLH4WFHC1"
    };

    let firebaseDb = null;
    let isFirebaseReady = false;
    let _resolveFirebaseReady = null;
    const firebaseReadyPromise = new Promise(resolve => { _resolveFirebaseReady = resolve; });

    function initFirebaseApp() {
      if (firebaseDb) return true;
      try {
        if (typeof firebase !== 'undefined' && typeof firebase.firestore === 'function') {
          if (!firebase.apps.length) firebase.initializeApp(DEFAULT_FIREBASE_CONFIG);
          firebaseDb = firebase.firestore();
          isFirebaseReady = true;
          if (_resolveFirebaseReady) {
            _resolveFirebaseReady(firebaseDb);
            _resolveFirebaseReady = null;
          }
          console.log('🔥 Firebase Cloud Firestore đã sẵn sàng:', DEFAULT_FIREBASE_CONFIG.projectId);
          return true;
        }
      } catch (e) {
        console.warn('⚠️ Lỗi khởi tạo Firebase:', e);
      }
      return false;
    }

    function waitForFirebaseDb(timeoutMs = 5000) {
      if (firebaseDb || initFirebaseApp()) return Promise.resolve(firebaseDb);
      return Promise.race([
        firebaseReadyPromise,
        new Promise(resolve => setTimeout(() => resolve(firebaseDb || (initFirebaseApp() ? firebaseDb : null)), timeoutMs))
      ]);
    }

    // Nếu Firebase SDK đã có sẵn (từ browser cache hoặc test), khởi tạo ngay lập tức
    initFirebaseApp();

    const STORE_DOC_PREFIX = CONFIG.cloneSlug ? ('store_' + CONFIG.cloneSlug) : 'store_1841';
    const HIDE_PMH2_TAB = true; // Ẩn tab PHIẾU MUA HÀNG ADMIN (PMH2) theo yêu cầu, bảo toàn DOM & logic

    // Theo dõi chữ ký dữ liệu gần nhất để tránh parse JSON & render DOM trùng lặp không cần thiết
    const syncMeta = {
      sheet1: { sig: '', updatedAt: 0, sdkApplied: false },
      gvgs: { sig: '', updatedAt: 0, sdkApplied: false },
      pmh2: { sig: '', updatedAt: 0, sdkApplied: false }
    };

    // Tiện ích giải mã dữ liệu Firestore REST API (Preflight-free HTTP/2 GET siêu nhanh ~150-300ms)
    function decodeFirestoreRestValue(v) {
      if (!v || typeof v !== 'object') return null;
      if ('stringValue' in v) return v.stringValue;
      if ('integerValue' in v) return Number(v.integerValue);
      if ('doubleValue' in v) return Number(v.doubleValue);
      if ('booleanValue' in v) return Boolean(v.booleanValue);
      if ('nullValue' in v) return null;
      if ('timestampValue' in v) return v.timestampValue;
      if ('arrayValue' in v) return (v.arrayValue.values || []).map(decodeFirestoreRestValue);
      if ('mapValue' in v) {
        const out = {};
        const fields = v.mapValue.fields || {};
        for (const k in fields) out[k] = decodeFirestoreRestValue(fields[k]);
        return out;
      }
      return null;
    }

    function decodeFirestoreRestDoc(json) {
      if (!json || !json.fields) return null;
      const out = {};
      for (const k in json.fields) out[k] = decodeFirestoreRestValue(json.fields[k]);
      return out;
    }

    function fetchFirestoreDocRest(docId) {
      if (typeof fetch !== 'function') return Promise.resolve(null);
      const url = \`https://firestore.googleapis.com/v1/projects/\${DEFAULT_FIREBASE_CONFIG.projectId}/databases/(default)/documents/pmh_system/\${encodeURIComponent(docId)}?key=\${encodeURIComponent(DEFAULT_FIREBASE_CONFIG.apiKey)}\`;
      return fetch(url, { mode: 'cors', cache: 'no-store' })
        .then(res => {
          if (res.status === 404) return { exists: false, data: () => undefined };
          if (!res.ok) throw new Error('HTTP ' + res.status);
          return res.json().then(json => {
            const decoded = decodeFirestoreRestDoc(json);
            return { exists: !!decoded, data: () => decoded };
          });
        });
    }

    /**
     * TẢI SONG SONG 4 DOCUMENT FIRESTORE QUA REST API NGAY TỪ 0ms (KHÔNG CẦN CHỜ SDK 350KB)
     * Mỗi bảng hiển thị ngay khi gói tin của riêng nó về tới (1 RTT HTTP/2, không CORS preflight).
     */
    let _restPrefetchStarted = false;
    function prefetchFromFirestoreRest() {
      if (_restPrefetchStarted || typeof fetch !== 'function') return;
      _restPrefetchStarted = true;

      // 1. Sheet 1
      fetchFirestoreDocRest(STORE_DOC_PREFIX + '_sheet1').then(doc => {
        if (!doc || syncMeta.sheet1.sdkApplied) return;
        if (!applySheet1Doc(doc, 'rest')) {
          onDataLoaded({ success: true, sheetName: '1841 - PHIẾU MUA HÀNG EVENT', dates: [], products: [], items: [] });
        }
      }).catch(() => {});

      // 2. Giờ Vàng Giá Sốc
      fetchFirestoreDocRest(STORE_DOC_PREFIX + '_gvgs').then(doc => {
        if (!doc || syncMeta.gvgs.sdkApplied) return;
        if (!applyGvgsDoc(doc, 'rest')) {
          onGvgsDataLoaded({ success: true, sheetName: 'PHIẾU MUA HÀNG GIỜ VÀNG GIÁ SỐC', dates: [], products: [], items: [] });
        }
      }).catch(() => {});

      // 3. PMH2 (Bỏ qua tải mạng khi tab đang ẩn để tăng tốc tối đa)
      if (!HIDE_PMH2_TAB) {
        fetchFirestoreDocRest(STORE_DOC_PREFIX + '_pmh2').then(doc => {
          if (!doc || syncMeta.pmh2.sdkApplied) return;
          if (!applyPmh2Doc(doc, 'rest')) {
            if (!state.pmh2Items || state.pmh2Items.length === 0) {
              state.pmh2Items = [];
              renderPmh2List();
            }
          }
        }).catch(() => {});
      }

      // 4. Config ẩn/hiện tab
      fetchFirestoreDocRest(STORE_DOC_PREFIX + '_config').then(doc => {
        if (!doc || !doc.exists) return;
        const data = doc.data();
        if (data && data.tabVisibility) {
          const s1 = data.tabVisibility.sheet1 !== false;
          const p2 = HIDE_PMH2_TAB ? false : (data.tabVisibility.pmh2 !== false);
          const g1 = data.tabVisibility.gvgs !== false;
          if (state.tabVisibility.sheet1 !== s1 || state.tabVisibility.pmh2 !== p2 || state.tabVisibility.gvgs !== g1) {
            if (typeof window.setTabVisibility === 'function') {
              window.setTabVisibility(s1, p2, g1, true);
            }
          }
        }
      }).catch(() => {});
    }

    // ====== FIREBASE: TIỆN ÍCH CHUNG ======
    const normCode = (c) => String(c || '').replace(/[^A-Za-z0-9]/g, '').toUpperCase();

    // Lấy ngày mặc định của hệ thống theo định dạng DD/MM/YYYY (ví dụ: 09/10/2026)
    function getDefaultSystemDate() {
      const now = new Date();
      const pad = (n) => (n < 10 ? '0' + n : String(n));
      return pad(now.getDate()) + '/' + pad(now.getMonth() + 1) + '/' + now.getFullYear();
    }

    // Chuẩn hóa chuỗi ngày (DD/MM/YYYY, D-M-YYYY, YYYY-MM-DD, DD/MM) -> DD/MM/YYYY
    function normalizeDateStr(input) {
      if (!input) return '';
      const s = String(input).trim();
      const pad = (n) => (n < 10 ? '0' + n : String(n));
      let m = s.match(/^(\\d{1,2})[\\/\\-\\.](\\d{1,2})[\\/\\-\\.](\\d{4})$/);
      if (m) {
        const d = Number(m[1]), mo = Number(m[2]), y = Number(m[3]);
        if (d >= 1 && d <= 31 && mo >= 1 && mo <= 12) return pad(d) + '/' + pad(mo) + '/' + y;
      }
      m = s.match(/^(\\d{4})[\\/\\-\\.](\\d{1,2})[\\/\\-\\.](\\d{1,2})$/);
      if (m) {
        const y = Number(m[1]), mo = Number(m[2]), d = Number(m[3]);
        if (d >= 1 && d <= 31 && mo >= 1 && mo <= 12) return pad(d) + '/' + pad(mo) + '/' + y;
      }
      m = s.match(/^(\\d{1,2})[\\/\\-\\.](\\d{1,2})$/);
      if (m) {
        const d = Number(m[1]), mo = Number(m[2]), y = new Date().getFullYear();
        if (d >= 1 && d <= 31 && mo >= 1 && mo <= 12) return pad(d) + '/' + pad(mo) + '/' + y;
      }
      return '';
    }

    function isLikelyVoucherCode(code) {
      const s = String(code || '').trim();
      if (!s || /\\s/.test(s)) return false;
      const norm = normCode(s);
      return norm.length >= 4 && /^[A-Za-z0-9_-]+$/.test(s);
    }

    function getSheet1DedupKey(item) {
      const rawCode = String(item && item.code ? item.code : '').trim();
      if (isLikelyVoucherCode(rawCode)) {
        return 'code:' + normCode(rawCode);
      }
      const prodKey = typeof boDauTiengViet === 'function'
        ? boDauTiengViet(item && item.product ? item.product : '')
        : String(item && item.product ? item.product : '').toLowerCase().trim();
      const codeKey = typeof boDauTiengViet === 'function'
        ? boDauTiengViet(rawCode)
        : rawCode.toLowerCase().trim();
      return 'text:' + prodKey + '|' + codeKey;
    }

    function normalizePmh2Item(item, idx) {
      const src = item || {};
      const userId = String(src.userId || '').trim();
      const rawText = String(src.rawText || '').trim();
      let pmhType = String(src.pmhType || '').trim();
      const pmhCodeRaw = String(src.pmhCode || '').trim();
      const cleanRaw = typeof boDauTiengViet === 'function' ? boDauTiengViet(rawText) : rawText.toLowerCase();
      const isError = typeof src.isError === 'boolean'
        ? src.isError
        : (rawText.includes('❌') || /da het|het luot|khong ton tai|khong co|that bai|khong hop le|\\bloi\\b|\\bsai\\b/.test(cleanRaw));

      if (!pmhType && rawText) {
        const mType = rawText.match(/(?:➜\\s*)?(PMH[^:]*?)(?:\\s*:|$)/i);
        if (mType) pmhType = mType[1].trim();
      }
      const isICT = typeof src.isICT === 'boolean'
        ? src.isICT
        : (pmhType.toUpperCase().includes('ICT') || rawText.toUpperCase().includes('ICT'));
      if (!pmhType) {
        pmhType = isICT ? 'PMH ICT' : 'PMH MM';
      }

      const defaultUserRaw = userId === '43751'
        ? '43751 (Linh)'
        : (userId === '7721' ? '7721 (Hoa)' : (userId || 'User'));
      const userRaw = String(src.userRaw || '').trim() || defaultUserRaw;
      const pmhCode = pmhCodeRaw || (isError ? 'N/A' : '');
      const statusText = String(src.statusText || '').trim() || (isError ? (rawText.replace(/^➜\\s*/, '').trim() || 'Thất bại') : 'Thành công');
      const id = src.id || ('pmh2_' + (userId || 'u') + '_' + (normCode(pmhCode) || (idx != null ? idx : 0)));

      const normalized = Object.assign({}, src, {
        id: id,
        userId: userId,
        userRaw: userRaw,
        pmhType: pmhType,
        pmhCode: pmhCode || 'N/A',
        isICT: isICT,
        isError: isError,
        statusText: statusText,
        rawText: rawText,
        isUsed: !!src.isUsed,
        usedTime: src.usedTime ? String(src.usedTime) : '',
        sheetRowIndex: src.sheetRowIndex != null ? src.sheetRowIndex : ((idx != null ? idx : 0) + 2)
      });
      const searchStr = typeof boDauTiengViet === 'function'
        ? boDauTiengViet(userRaw + ' ' + userId + ' ' + (pmhCode || '') + ' ' + pmhType + ' ' + rawText)
        : (userRaw + ' ' + userId + ' ' + (pmhCode || '') + ' ' + pmhType + ' ' + rawText).toLowerCase();
      Object.defineProperty(normalized, '_searchKey', { value: searchStr, enumerable: false, configurable: true, writable: true });
      return normalized;
    }

    function parseDocItems(data) {
      if (!data) return [];
      try {
        if (data.itemsJson) return JSON.parse(data.itemsJson) || [];
      } catch (e) {
        console.warn('Lỗi phân tích itemsJson:', e);
      }
      return Array.isArray(data.items) ? data.items : [];
    }

    function sortDateStrings(arr) {
      if (!Array.isArray(arr)) return [];
      const unique = new Set();
      arr.forEach(d => {
        const norm = normalizeDateStr(d);
        if (norm) unique.add(norm);
      });
      return Array.from(unique).sort((a, b) => {
        const pA = a.split('/').map(Number);
        const pB = b.split('/').map(Number);
        return new Date(pA[2], pA[1] - 1, pA[0]) - new Date(pB[2], pB[1] - 1, pB[0]);
      });
    }

    function sheet1DocRef() { return firebaseDb.collection('pmh_system').doc(STORE_DOC_PREFIX + '_sheet1'); }
    function gvgsDocRef() { return firebaseDb.collection('pmh_system').doc(STORE_DOC_PREFIX + '_gvgs'); }
    function pmh2DocRef() { return firebaseDb.collection('pmh_system').doc(STORE_DOC_PREFIX + '_pmh2'); }

    // Các thao tác đánh dấu đang chờ server xác nhận (transaction không có latency compensation).
    // Dùng để snapshot đến từ máy khác không làm "nháy ngược" trạng thái vừa bấm trên máy này.
    const pendingSheet1Writes = {};
    const pendingGvgsWrites = {};
    const pendingPmh2Writes = {};

    function overlayPending(items, pendingMap, codeField) {
      const keys = Object.keys(pendingMap);
      if (!keys.length) return items;
      items.forEach(it => {
        const p = pendingMap[normCode(it[codeField])];
        if (p) {
          it.isUsed = p.isUsed;
          it.usedTime = p.usedTime;
        }
      });
      return items;
    }

    /**
     * Ghi đè toàn bộ Sheet 1 lên Firebase (chỉ dùng khi nạp lại từ Google Sheet).
     */
    function saveSheet1ToFirebase() {
      if (!firebaseDb) return Promise.resolve();
      return sheet1DocRef().set({
        sheetName: '1841 - PHIẾU MUA HÀNG EVENT',
        datesJson: JSON.stringify(state.dates),
        productsJson: JSON.stringify(state.products),
        itemsJson: JSON.stringify(state.items),
        updatedAt: Date.now()
      }, { merge: true }).catch(err => {
        console.error('Lỗi lưu Firebase Sheet 1:', err);
        throw err;
      });
    }

    /**
     * Ghi đè toàn bộ Giờ Vàng Giá Sốc lên Firebase.
     */
    function saveGvgsToFirebase() {
      if (!firebaseDb) return Promise.resolve();
      return gvgsDocRef().set({
        sheetName: 'PHIẾU MUA HÀNG GIỜ VÀNG GIÁ SỐC',
        datesJson: JSON.stringify(state.gvgsDates),
        productsJson: JSON.stringify(state.gvgsProducts),
        itemsJson: JSON.stringify(state.gvgsItems),
        updatedAt: Date.now()
      }, { merge: true }).catch(err => {
        console.error('Lỗi lưu Firebase Giờ Vàng Giá Sốc:', err);
        throw err;
      });
    }

    /**
     * Ghi đè toàn bộ PMH2 lên Firebase (chỉ dùng khi nạp lại từ Google Sheet).
     */
    function savePmh2ToFirebase() {
      if (!firebaseDb) return Promise.resolve();
      return pmh2DocRef().set({
        itemsJson: JSON.stringify(state.pmh2Items),
        updatedAt: Date.now()
      }, { merge: true }).catch(err => {
        console.error('Lỗi lưu Firebase PMH2:', err);
        throw err;
      });
    }

    /**
     * Đánh dấu / hoàn tác 1 phiếu bằng TRANSACTION:
     * đọc bản mới nhất trên server -> chỉ sửa đúng phiếu đó -> ghi lại.
     * Nhờ vậy 2 người bấm 2 phiếu khác nhau cùng lúc sẽ KHÔNG ghi đè mất thao tác của nhau.
     */
    function updateVoucherInFirebase(which, code, isUsed, usedTime) {
      if (!code) return Promise.resolve();
      const isSheet1 = which === 'sheet1';
      const isGvgs = which === 'gvgs';
      const codeField = (isSheet1 || isGvgs) ? 'code' : 'pmhCode';
      const pendingMap = isSheet1 ? pendingSheet1Writes : (isGvgs ? pendingGvgsWrites : pendingPmh2Writes);
      const syncDotEl = isGvgs ? (els && els.gvgsSyncDot) : (els && els.syncDot);
      const syncTextEl = isGvgs ? (els && els.gvgsSyncText) : (els && els.syncText);
      const target = normCode(code);
      const entry = { isUsed: !!isUsed, usedTime: isUsed ? (usedTime || '') : '' };
      pendingMap[target] = entry;

      if (syncDotEl) syncDotEl.className = 'live-dot updating';
      if (syncTextEl) syncTextEl.textContent = 'Đang lưu Firebase...';

      return waitForFirebaseDb().then(db => {
        if (!db) return false;
        const ref = isSheet1 ? sheet1DocRef() : (isGvgs ? gvgsDocRef() : pmh2DocRef());
        return db.runTransaction(tx => tx.get(ref).then(doc => {
          if (!doc.exists) return false;
          const items = parseDocItems(doc.data());
          let changed = false;
          items.forEach(it => {
            if (normCode(it[codeField]) === target) {
              it.isUsed = entry.isUsed;
              it.usedTime = entry.usedTime;
              changed = true;
            }
          });
          if (changed) {
            tx.update(ref, { itemsJson: JSON.stringify(items), updatedAt: Date.now() });
          }
          return changed;
        }));
      }).then((changed) => {
        if (syncDotEl) syncDotEl.className = 'live-dot';
        if (syncTextEl) syncTextEl.textContent = '🔥 Firebase Realtime';
        return changed;
      }).catch(err => {
        console.error('Lỗi lưu phiếu lên Firebase:', err);
        if (syncDotEl) syncDotEl.className = 'live-dot updating';
        if (syncTextEl) syncTextEl.textContent = '⚠️ Lỗi lưu Firebase';
        showToast('⚠️ Chưa lưu được lên Firebase. Kiểm tra mạng rồi thao tác lại!', false, true);
      }).finally(() => {
        if (pendingMap[target] === entry) delete pendingMap[target];
      });
    }

    /**
     * Áp dụng dữ liệu document Sheet 1 từ Firebase lên giao diện.
     * Trả về false nếu document chưa có dữ liệu.
     */
    function applySheet1Doc(doc, source = 'sdk') {
      if (!doc || !doc.exists) return false;
      const data = doc.data();
      const updatedAt = Number(data.updatedAt) || 0;
      const rawJsonStr = data.itemsJson || '';
      const hasPending = Object.keys(pendingSheet1Writes).length > 0;
      const sig = updatedAt + '|' + rawJsonStr;

      if (source === 'sdk') syncMeta.sheet1.sdkApplied = true;
      else if (syncMeta.sheet1.sdkApplied && updatedAt && updatedAt <= syncMeta.sheet1.updatedAt) return true;

      // Bỏ qua parse + render nếu dữ liệu y hệt những gì đã hiển thị trên màn hình
      if (!hasPending && rawJsonStr && sig === syncMeta.sheet1.sig && state.items.length > 0) {
        if (els.loadingBox) els.loadingBox.style.display = 'none';
        if (els.syncDot) els.syncDot.className = 'live-dot';
        if (els.syncText) els.syncText.textContent = '🔥 Firebase Realtime';
        return true;
      }

      const rawItems = overlayPending(parseDocItems(data), pendingSheet1Writes, 'code');
      const defDate = getDefaultSystemDate();
      const items = rawItems.map(i => {
        const normDate = normalizeDateStr(i.date) || defDate;
        return Object.assign({}, i, { date: normDate });
      });
      let dates = [];
      let products = [];
      try { if (data.datesJson) dates = JSON.parse(data.datesJson); } catch (e) {}
      try { if (data.productsJson) products = JSON.parse(data.productsJson); } catch (e) {}

      const itemDates = new Set();
      (dates || []).forEach(d => {
        const norm = normalizeDateStr(d);
        if (norm) itemDates.add(norm);
      });
      items.forEach(i => { if (i.date) itemDates.add(i.date); });
      dates = sortDateStrings(Array.from(itemDates));
      if (!dates.length && items.length) dates = [defDate];
      if (!products.length && items.length) products = Array.from(new Set(items.map(i => i.product))).sort();

      syncMeta.sheet1.sig = hasPending ? '' : sig;
      syncMeta.sheet1.updatedAt = updatedAt;

      onDataLoaded({
        success: true,
        sheetName: data.sheetName || '1841 - PHIẾU MUA HÀNG EVENT',
        dates: dates,
        products: products,
        items: items,
        updatedAt: updatedAt,
        rawItemsJson: rawJsonStr
      });
      return true;
    }

    /**
     * Áp dụng dữ liệu document Giờ Vàng Giá Sốc từ Firebase lên giao diện.
     * Trả về false nếu document chưa có dữ liệu.
     */
    function applyGvgsDoc(doc, source = 'sdk') {
      if (!doc || !doc.exists) return false;
      const data = doc.data();
      const updatedAt = Number(data.updatedAt) || 0;
      const rawJsonStr = data.itemsJson || '';
      const hasPending = Object.keys(pendingGvgsWrites).length > 0;
      const sig = updatedAt + '|' + rawJsonStr;

      if (source === 'sdk') syncMeta.gvgs.sdkApplied = true;
      else if (syncMeta.gvgs.sdkApplied && updatedAt && updatedAt <= syncMeta.gvgs.updatedAt) return true;

      if (!hasPending && rawJsonStr && sig === syncMeta.gvgs.sig && state.gvgsItems.length > 0) {
        if (els.gvgsLoadingBox) els.gvgsLoadingBox.style.display = 'none';
        if (els.gvgsSyncDot) els.gvgsSyncDot.className = 'live-dot';
        if (els.gvgsSyncText) els.gvgsSyncText.textContent = '🔥 Firebase Realtime';
        return true;
      }

      const rawItems = overlayPending(parseDocItems(data), pendingGvgsWrites, 'code');
      const defDate = getDefaultSystemDate();
      const items = rawItems.map(i => {
        const normDate = normalizeDateStr(i.date) || defDate;
        return Object.assign({}, i, { date: normDate });
      });
      let dates = [];
      let products = [];
      try { if (data.datesJson) dates = JSON.parse(data.datesJson); } catch (e) {}
      try { if (data.productsJson) products = JSON.parse(data.productsJson); } catch (e) {}

      const itemDates = new Set();
      (dates || []).forEach(d => {
        const norm = normalizeDateStr(d);
        if (norm) itemDates.add(norm);
      });
      items.forEach(i => { if (i.date) itemDates.add(i.date); });
      dates = sortDateStrings(Array.from(itemDates));
      if (!dates.length && items.length) dates = [defDate];
      if (!products.length && items.length) products = Array.from(new Set(items.map(i => i.product))).sort();

      syncMeta.gvgs.sig = hasPending ? '' : sig;
      syncMeta.gvgs.updatedAt = updatedAt;

      onGvgsDataLoaded({
        success: true,
        sheetName: data.sheetName || 'PHIẾU MUA HÀNG GIỜ VÀNG GIÁ SỐC',
        dates: dates,
        products: products,
        items: items,
        updatedAt: updatedAt,
        rawItemsJson: rawJsonStr
      });
      return true;
    }

    /**
     * Áp dụng dữ liệu document PMH2 từ Firebase lên giao diện.
     */
    function applyPmh2Doc(doc, source = 'sdk') {
      const loadingBox = document.getElementById('loadingBoxPmh2');
      if (loadingBox) loadingBox.style.display = 'none';
      if (!doc || !doc.exists) return false;
      const data = doc.data();
      const updatedAt = Number(data.updatedAt) || 0;
      const rawJsonStr = data.itemsJson || '';
      const hasPending = Object.keys(pendingPmh2Writes).length > 0;
      const sig = updatedAt + '|' + rawJsonStr;

      if (source === 'sdk') syncMeta.pmh2.sdkApplied = true;
      else if (syncMeta.pmh2.sdkApplied && updatedAt && updatedAt <= syncMeta.pmh2.updatedAt) return true;

      if (!hasPending && rawJsonStr && sig === syncMeta.pmh2.sig && state.pmh2Items.length > 0) {
        return true;
      }

      const rawItems = overlayPending(parseDocItems(data), pendingPmh2Writes, 'pmhCode');
      state.pmh2Items = rawItems.map((it, idx) => normalizePmh2Item(it, idx));
      syncMeta.pmh2.sig = hasPending ? '' : sig;
      syncMeta.pmh2.updatedAt = updatedAt;
      updatePmh2CachedPayload(updatedAt, rawJsonStr);
      renderPmh2List();
      return true;
    }

    /**
     * Tải 1 lần bản mới nhất từ Firebase (dùng cho nút 🔄, quay lại tab...).
     * Thay thế việc tải từ Google Sheet khi Firebase đang hoạt động.
     */
    function refreshFromFirebase() {
      if (!firebaseDb && !initFirebaseApp()) return Promise.resolve();
      return Promise.all([
        sheet1DocRef().get().then(doc => {
          if (!applySheet1Doc(doc, 'sdk')) onDataLoaded({ success: true, dates: [], products: [], items: [] });
        }),
        gvgsDocRef().get().then(doc => {
          if (!applyGvgsDoc(doc, 'sdk')) onGvgsDataLoaded({ success: true, sheetName: 'PHIẾU MUA HÀNG GIỜ VÀNG GIÁ SỐC', dates: [], products: [], items: [] });
        }),
        pmh2DocRef().get().then(doc => { applyPmh2Doc(doc, 'sdk'); })
      ]).catch(err => {
        console.warn('Lỗi tải Firebase:', err);
        onDataError(err);
      });
    }

    /**
     * KHỞI TẠO ĐỒNG BỘ THỜI GIAN THỰC TỪ FIREBASE CLOUD FIRESTORE
     */
    let unsubscribeSheet1 = null;
    let unsubscribeGvgs = null;
    let unsubscribePmh2 = null;
    let unsubscribeConfig = null;
    let _firebaseSyncStarted = false;

    function initFirebaseSync() {
      if (_firebaseSyncStarted) return;
      initFirebaseApp();
      if (!firebaseDb) {
        console.warn('⚠️ Firebase DB chưa sẵn sàng, sử dụng chế độ dự phòng Google Sheet');
        loadData(!state.items || state.items.length === 0);
        if (!state.gvgsItems || state.gvgsItems.length === 0) {
          onGvgsDataLoaded({
            success: true,
            sheetName: 'PHIẾU MUA HÀNG GIỜ VÀNG GIÁ SỐC',
            dates: [],
            products: [],
            items: []
          }, true);
        }
        return;
      }
      _firebaseSyncStarted = true;

      console.log('🔥 Đang kết nối Firebase Firestore Realtime cho chi nhánh:', STORE_DOC_PREFIX);

      // 1. Sheet 1: mọi thay đổi trên server được đẩy xuống tất cả trình duyệt ngay lập tức (Chỉ từ Firebase)
      unsubscribeSheet1 = sheet1DocRef().onSnapshot((doc) => {
        if (!applySheet1Doc(doc, 'sdk')) {
          syncMeta.sheet1.sdkApplied = true;
          onDataLoaded({
            success: true,
            sheetName: '1841 - PHIẾU MUA HÀNG EVENT',
            dates: [],
            products: [],
            items: []
          });
        }
      }, (err) => {
        console.warn('Firebase Sheet 1 onSnapshot error:', err);
        if (els.loadingBox) els.loadingBox.style.display = 'none';
        if (els.syncDot) els.syncDot.className = 'live-dot updating';
        if (els.syncText) els.syncText.textContent = '⚠️ Lỗi kết nối Firebase';
        if (!state.items || state.items.length === 0) {
          populateDates();
          showError('Không thể kết nối Firebase (' + (err && err.code ? err.code : 'network') + '). Vui lòng bấm 🔄 để thử lại.');
        }
      });

      // 1b. Tab PHIẾU MUA HÀNG GIỜ VÀNG GIÁ SỐC (Giống 100% Sheet 1, lưu độc lập trên Firebase)
      unsubscribeGvgs = gvgsDocRef().onSnapshot((doc) => {
        if (!applyGvgsDoc(doc, 'sdk')) {
          syncMeta.gvgs.sdkApplied = true;
          onGvgsDataLoaded({
            success: true,
            sheetName: 'PHIẾU MUA HÀNG GIỜ VÀNG GIÁ SỐC',
            dates: [],
            products: [],
            items: []
          });
        }
      }, (err) => {
        console.warn('Firebase GVGS onSnapshot error:', err);
        if (els.gvgsLoadingBox) els.gvgsLoadingBox.style.display = 'none';
        if (els.gvgsSyncDot) els.gvgsSyncDot.className = 'live-dot updating';
        if (els.gvgsSyncText) els.gvgsSyncText.textContent = '⚠️ Lỗi kết nối Firebase';
        if (!state.gvgsItems || state.gvgsItems.length === 0) {
          populateGvgsDates();
          if (els.gvgsEmptyState) els.gvgsEmptyState.style.display = 'block';
          if (els.gvgsEmptyDesc) els.gvgsEmptyDesc.textContent = 'Không thể kết nối Firebase (' + (err && err.code ? err.code : 'network') + '). Vui lòng bấm 🔄 để thử lại.';
        }
      });

      // 2. PMH2 (Bỏ qua lắng nghe realtime khi tab đang ẩn)
      if (!HIDE_PMH2_TAB) {
        unsubscribePmh2 = pmh2DocRef().onSnapshot((doc) => {
          if (!applyPmh2Doc(doc, 'sdk')) {
            syncMeta.pmh2.sdkApplied = true;
            state.pmh2Items = [];
            updatePmh2CachedPayload(0, '');
            renderPmh2List();
          }
        }, (err) => {
          console.warn('Firebase PMH2 onSnapshot error:', err);
          const loadingBox = document.getElementById('loadingBoxPmh2');
          if (loadingBox) loadingBox.style.display = 'none';
          if (!state.pmh2Items || state.pmh2Items.length === 0) renderPmh2List();
        });
      }

      // 3. Cấu hình ẩn/hiện bảng
      unsubscribeConfig = firebaseDb.collection('pmh_system').doc(STORE_DOC_PREFIX + '_config').onSnapshot((doc) => {
        if (!doc.exists) return;
        const data = doc.data();
        if (data && data.tabVisibility) {
          const s1 = data.tabVisibility.sheet1 !== false;
          const p2 = HIDE_PMH2_TAB ? false : (data.tabVisibility.pmh2 !== false);
          const g1 = data.tabVisibility.gvgs !== false;
          if (state.tabVisibility.sheet1 !== s1 || state.tabVisibility.pmh2 !== p2 || state.tabVisibility.gvgs !== g1) {
            if (typeof window.setTabVisibility === 'function') {
              window.setTabVisibility(s1, p2, g1, true);
            }
          }
        }
      }, () => {});
    }

    /**
     * THÔNG TIN KÊNH ĐỒNG BỘ THỜI GIAN THỰC (REALTIME PUB/SUB)
     * Mỗi bản sao (mỗi Google Sheet) sở hữu một kênh MQTT độc lập, không lẫn lộn giữa các chi nhánh!
     */
    const REALTIME_TOPIC = 'pmh_sync_' + (CONFIG.sheetId ? CONFIG.sheetId.slice(-8) : 'VRlmKDU');
    const VISIBILITY_TOPIC = REALTIME_TOPIC + '_vis';

    // Đọc trạng thái ẩn/hiện tab từ bộ nhớ cục bộ
    function getStoredTabVisibility() {
      try {
        const stored = localStorage.getItem('pmh_tab_visibility');
        if (stored) {
          const parsed = JSON.parse(stored);
          return {
            sheet1: parsed.sheet1 !== false,
            gvgs: parsed.gvgs !== false,
            pmh2: HIDE_PMH2_TAB ? false : (parsed.pmh2 !== false)
          };
        }
      } catch (e) {}
      return { sheet1: true, gvgs: true, pmh2: !HIDE_PMH2_TAB };
    }

    function getDefaultViewMode() {
      return 'parallel';
    }

    /**
     * STATE MANAGEMENT
     */
    const state = {
      items: [],
      dates: [],
      products: [],
      selectedDate: '',
      searchQuery: '',
      statusFilter: 'all',
      isLoading: false,
      gvgsItems: [],
      gvgsDates: [],
      gvgsProducts: [],
      gvgsSelectedDate: '',
      gvgsSearchQuery: '',
      gvgsStatusFilter: 'all',
      gvgsRevealedCodes: {},
      gvgsDrawerOpen: false,
      clientId: 'c_' + Math.random().toString(36).substr(2, 9),
      viewMode: getDefaultViewMode(),
      pmh2Items: [],
      pmh2FilterUser: 'all',
      pmh2FilterType: 'all',
      pmh2StatusFilter: 'avail',
      pmh2Search: '',
      pmh2RevealedCodes: {},
      sheet1RevealedCodes: {},
      pmh1DrawerOpen: false,
      pmh2DrawerOpen: false,
      tabVisibility: getStoredTabVisibility()
    };

    /**
     * BỘ NHỚ TRẠNG THÁI PHIẾU SHEET PMH2
     */
    function getPmh2LocalStatusMap() {
      try {
        return JSON.parse(localStorage.getItem('pmh2_voucher_status_v1') || '{}');
      } catch (e) {
        return {};
      }
    }

    function savePmh2LocalStatus(code, isUsed, timeStr) {
      if (!code) return;
      const cleanCode = String(code).trim().toUpperCase();
      const map = getPmh2LocalStatusMap();
      map[cleanCode] = {
        used: !!isUsed,
        time: isUsed ? (timeStr || new Date().toLocaleString('vi-VN')) : '',
        updatedAt: Date.now()
      };
      try {
        localStorage.setItem('pmh2_voucher_status_v1', JSON.stringify(map));
      } catch (e) {}
    }

    /**
     * BỘ NHỚ TRẠNG THÁI PHIẾU (LOCAL STATUS STORE CÓ TIMESTAMP)
     * Giữ trạng thái Thao tác (Đã dùng / Hoàn lại) để chống bị GViz cũ ghi đè ngược
     */
    function getLocalStatusMap() {
      try {
        return JSON.parse(localStorage.getItem('pmh_voucher_status_v2') || '{}');
      } catch (e) {
        return {};
      }
    }

    function saveLocalStatus(code, isUsed, timeStr, timestamp) {
      if (!code) return;
      const cleanCode = String(code).trim().toUpperCase();
      const map = getLocalStatusMap();
      map[cleanCode] = {
        used: !!isUsed,
        time: isUsed ? (timeStr || new Date().toLocaleString('vi-VN')) : '',
        updatedAt: timestamp || Date.now()
      };
      map[code] = map[cleanCode];
      try {
        localStorage.setItem('pmh_voucher_status_v2', JSON.stringify(map));
      } catch (e) {}
    }

    /**
     * BỘ NHỚ TRẠNG THÁI PHIẾU TAB GIỜ VÀNG GIÁ SỐC (ĐỘC LẬP HOÀN TOÀN)
     */
    function getGvgsLocalStatusMap() {
      try {
        return JSON.parse(localStorage.getItem('pmh_gvgs_voucher_status_v2') || '{}');
      } catch (e) {
        return {};
      }
    }

    function saveGvgsLocalStatus(code, isUsed, timeStr, timestamp) {
      if (!code) return;
      const cleanCode = String(code).trim().toUpperCase();
      const map = getGvgsLocalStatusMap();
      map[cleanCode] = {
        used: !!isUsed,
        time: isUsed ? (timeStr || new Date().toLocaleString('vi-VN')) : '',
        updatedAt: timestamp || Date.now()
      };
      map[code] = map[cleanCode];
      try {
        localStorage.setItem('pmh_gvgs_voucher_status_v2', JSON.stringify(map));
      } catch (e) {}
    }

    // Di chuyển dữ liệu cũ nếu có
    try {
      const oldUsed = JSON.parse(localStorage.getItem('pmh_used_vouchers') || '{}');
      if (Object.keys(oldUsed).length > 0 && !localStorage.getItem('pmh_voucher_status_v2')) {
        const newMap = {};
        for (const k in oldUsed) {
          if (oldUsed[k] && oldUsed[k].used) {
            newMap[k] = { used: true, time: oldUsed[k].time || '', updatedAt: Date.now() };
          }
        }
        localStorage.setItem('pmh_voucher_status_v2', JSON.stringify(newMap));
      }
    } catch (e) {}

    /**
     * DOM ELEMENTS
     */
    const els = {
      sheetInfo: document.getElementById('sheetInfo'),
      syncDot: document.getElementById('syncDot'),
      syncText: document.getElementById('syncText'),
      totalCouponsBadge: document.getElementById('totalCouponsBadge'),
      btnRefresh: document.getElementById('btnRefresh'),
      btnSettings: document.getElementById('btnSettings'),
      linkOpenSheet: document.getElementById('linkOpenSheet'),
      footerSheetLink: document.getElementById('footerSheetLink'),
      dateSelect: document.getElementById('dateSelect'),
      btnPrevDate: document.getElementById('btnPrevDate'),
      btnNextDate: document.getElementById('btnNextDate'),
      btnToday: document.getElementById('btnToday'),
      searchInput: document.getElementById('searchInput'),
      btnClearSearch: document.getElementById('btnClearSearch'),
      filterTabs: document.querySelectorAll('#cardSheet1 .filter-tab'),
      countAll: document.getElementById('countAll'),
      countAvail: document.getElementById('countAvail'),
      countUsed: document.getElementById('countUsed'),
      statAvail: document.getElementById('statAvail'),
      statUsed: document.getElementById('statUsed'),
      progressBar: document.getElementById('progressBar'),
      loadingBox: document.getElementById('loadingBox'),
      voucherList: document.getElementById('voucherList'),
      emptyState: document.getElementById('emptyState'),
      emptyDesc: document.getElementById('emptyDesc'),
      gvgsSheetInfo: document.getElementById('gvgsSheetInfo'),
      gvgsSyncDot: document.getElementById('gvgsSyncDot'),
      gvgsSyncText: document.getElementById('gvgsSyncText'),
      gvgsTotalCouponsBadge: document.getElementById('gvgsTotalCouponsBadge'),
      linkOpenSheetGvgs: document.getElementById('linkOpenSheetGvgs'),
      gvgsDateSelect: document.getElementById('dateSelectGvgs'),
      gvgsBtnPrevDate: document.getElementById('btnPrevDateGvgs'),
      gvgsBtnNextDate: document.getElementById('btnNextDateGvgs'),
      gvgsBtnToday: document.getElementById('btnTodayGvgs'),
      gvgsSearchInput: document.getElementById('searchInputGvgs'),
      gvgsBtnClearSearch: document.getElementById('btnClearSearchGvgs'),
      gvgsFilterTabs: document.querySelectorAll('#cardGvgs .filter-tab'),
      gvgsCountAll: document.getElementById('gvgsCountAll'),
      gvgsCountAvail: document.getElementById('gvgsCountAvail'),
      gvgsCountUsed: document.getElementById('gvgsCountUsed'),
      gvgsStatAvail: document.getElementById('gvgsStatAvail'),
      gvgsStatUsed: document.getElementById('gvgsStatUsed'),
      gvgsProgressBar: document.getElementById('gvgsProgressBar'),
      gvgsLoadingBox: document.getElementById('gvgsLoadingBox'),
      gvgsVoucherList: document.getElementById('gvgsVoucherList'),
      gvgsEmptyState: document.getElementById('gvgsEmptyState'),
      gvgsEmptyDesc: document.getElementById('gvgsEmptyDesc'),
      toastBox: document.getElementById('toastBox'),
      toastCode: document.getElementById('toastCode'),
      settingsModal: document.getElementById('settingsModal'),
      cfgSheetId: document.getElementById('cfgSheetId'),
      cfgWebAppUrl: document.getElementById('cfgWebAppUrl'),
      btnCloseSettings: document.getElementById('btnCloseSettings'),
      btnSaveSettings: document.getElementById('btnSaveSettings'),
      adminTopBanner: document.getElementById('adminTopBanner'),
      cloneTopBanner: document.getElementById('cloneTopBanner'),
      btnOpenCloneManager: document.getElementById('btnOpenCloneManager'),
      adminCloneCountBadge: document.getElementById('adminCloneCountBadge'),
      cloneBannerTitle: document.getElementById('cloneBannerTitle'),
      cloneBannerSlug: document.getElementById('cloneBannerSlug'),
      btnOpenCloneSheet: document.getElementById('btnOpenCloneSheet'),
      cloneManagerModal: document.getElementById('cloneManagerModal'),
      btnCloseCloneManager: document.getElementById('btnCloseCloneManager'),
      btnCloseCloneManagerBottom: document.getElementById('btnCloseCloneManagerBottom'),
      inputCloneSlug: document.getElementById('inputCloneSlug'),
      inputCloneName: document.getElementById('inputCloneName'),
      inputCloneSheetId: document.getElementById('inputCloneSheetId'),
      btnSaveCloneRecord: document.getElementById('btnSaveCloneRecord'),
      cloneTableBody: document.getElementById('cloneTableBody'),
      btnRefreshClonesList: document.getElementById('btnRefreshClonesList'),
      clonePreviewUrl: document.getElementById('clonePreviewUrl'),
      adminToggleBar: document.getElementById('adminToggleBar'),
      btnToggleAdminBanner: document.getElementById('btnToggleAdminBanner'),
      adminToggleEye: document.getElementById('adminToggleEye'),
      adminToggleStatus: document.getElementById('adminToggleStatus'),
      adminToggleCountBadge: document.getElementById('adminToggleCountBadge'),
      btnHideAdminBanner: document.getElementById('btnHideAdminBanner')
    };

    /**
     * TÌM KIẾM KHÔNG DẤU TIẾNG VIỆT
     */
    function boDauTiengViet(str) {
      if (!str) return '';
      return str
        .toLowerCase()
        .normalize('NFD')
        .replace(/[\\u0300-\\u036f]/g, '')
        .replace(/[đĐ]/g, 'd')
        .trim();
    }

    /**
     * TOAST NOTIFICATION
     */
    let toastTimeout = null;
    function showToast(code, isUndo = false, isCustom = false) {
      if (toastTimeout) clearTimeout(toastTimeout);
      if (isCustom) {
        els.toastBox.innerHTML = \`<span>\${code}</span>\`;
      } else if (isUndo) {
        els.toastBox.innerHTML = \`<span>🔄</span> <span>Đã hoàn lại mã: <span class="toast-code">\${code}</span> (Chưa dùng)</span>\`;
      } else {
        els.toastBox.innerHTML = \`<span>✅</span> <span>Đã sao chép: <span class="toast-code">\${code}</span> & đánh dấu đã dùng!</span>\`;
      }
      els.toastBox.classList.add('show');
      toastTimeout = setTimeout(() => {
        els.toastBox.classList.remove('show');
      }, 3000);
    }

    /**
     * =========================================================================
     * HIỆU ỨNG PHÁO GIẤY (CONFETTI) BUNG TOẢ VÀ RƠI CHAO LIỆNG KHI SAO CHÉP
     * - Xuất hiện tức thì 0ms không độ trễ
     * - Kiểu pháo giấy (confetti flutter 3D) bồng bềnh chuẩn đẹp như Hình 2
     * - Thời lượng khoảng 3 giây, rơi lượn và mờ dần êm ái
     * =========================================================================
     */
    const fireworksCanvas = document.getElementById('fireworksCanvas');
    const fwCtx = fireworksCanvas ? fireworksCanvas.getContext('2d') : null;
    let confettiPieces = [];
    let fwAnimating = false;
    let fwAnimId = null;
    let lastFwTriggerTime = 0;

    // Bảng màu rực rỡ, tươi vui chuẩn pháo giấy lễ hội (như Hình 2)
    const CONFETTI_PALETTE = [
      '#2ED573', // Xanh bạc hà tươi
      '#1E90FF', // Xanh dương thiên thanh
      '#FF4757', // Đỏ san hô
      '#FFA502', // Cam vàng rực rỡ
      '#9C88FF', // Tím hoa cà
      '#FF6B81', // Hồng phấn
      '#00D2D3', // Xanh ngọc biển
      '#FFD32A', // Vàng hoàng yến
      '#FF7F50', // Cam đào
      '#2BCBBA', // Ngọc lam
      '#EB4D4B'  // Đỏ lễ hội
    ];

    function resizeFireworksCanvas() {
      if (!fireworksCanvas || !fwCtx) return;
      const dpr = Math.min(window.devicePixelRatio || 1, 2);
      const w = window.innerWidth || document.documentElement.clientWidth || 360;
      const h = window.innerHeight || document.documentElement.clientHeight || 640;
      fireworksCanvas.width = Math.floor(w * dpr);
      fireworksCanvas.height = Math.floor(h * dpr);
      fireworksCanvas.style.width = w + 'px';
      fireworksCanvas.style.height = h + 'px';
      fwCtx.setTransform(dpr, 0, 0, dpr, 0, 0);
    }
    // Khởi tạo kích thước canvas 1 lần ngay từ đầu và khi đổi kích thước màn hình
    resizeFireworksCanvas();
    window.addEventListener('resize', resizeFireworksCanvas);
    window.addEventListener('orientationchange', () => setTimeout(resizeFireworksCanvas, 150));

    /**
     * Mảnh pháo giấy rơi chao liệng 3D (Confetti Paper Piece)
     */
    class ConfettiPiece {
      constructor(originX, originY) {
        // Tọa độ xuất phát: bung từ giữa màn hình lan toả ra
        this.x = originX + (Math.random() - 0.5) * 80;
        this.y = originY + (Math.random() - 0.5) * 40;
        this.color = CONFETTI_PALETTE[Math.floor(Math.random() * CONFETTI_PALETTE.length)];

        // Kích thước pháo giấy chữ nhật / vuông nhỏ xinh (chuẩn Hình 2)
        const isRibbon = Math.random() < 0.25;
        this.w = isRibbon ? (Math.random() * 3 + 5) : (Math.random() * 5 + 6);
        this.h = isRibbon ? (Math.random() * 10 + 12) : (Math.random() * 6 + 8);

        // Vận tốc bung ban đầu: bung lên và xòe đều xung quanh
        const angle = -Math.PI / 2 + (Math.random() - 0.5) * 2.4;
        const speed = Math.random() * 14 + 6;
        this.vx = Math.cos(angle) * speed;
        this.vy = Math.sin(angle) * speed - (Math.random() * 4 + 2); // Đẩy bổng lên trên

        // Vật lý giấy: lực cản không khí + trọng lực rơi nhẹ
        this.drag = Math.random() * 0.02 + 0.96;
        this.gravity = Math.random() * 0.06 + 0.14;

        // Xoay lật 3D (lật mặt giấy khi rơi)
        this.rotZ = Math.random() * Math.PI * 2;
        this.rotSpeedZ = (Math.random() - 0.5) * 0.16;
        this.rotX = Math.random() * Math.PI * 2;
        this.rotSpeedX = Math.random() * 0.16 + 0.06;

        // Lắc lư chao liệng theo gió (wobble)
        this.wobble = Math.random() * Math.PI * 2;
        this.wobbleSpeed = Math.random() * 0.12 + 0.06;
        this.wobbleAmp = Math.random() * 1.6 + 0.6;

        // Tuổi thọ đúng ~3 giây (khoảng 180 frames @ 60fps)
        this.life = 0;
        this.maxLife = Math.floor(Math.random() * 25 + 165); // ~2.8s - 3.2s
        this.alpha = 1.0;
      }

      update() {
        this.life++;
        this.vx *= this.drag;
        this.vy = this.vy * this.drag + this.gravity;

        this.wobble += this.wobbleSpeed;
        this.x += this.vx + Math.sin(this.wobble) * this.wobbleAmp;
        this.y += this.vy;

        this.rotZ += this.rotSpeedZ;
        this.rotX += this.rotSpeedX;

        // Mờ dần êm ái ở ~0.6s cuối
        if (this.life > this.maxLife - 36) {
          this.alpha = Math.max(0, (this.maxLife - this.life) / 36);
        }
      }

      draw(ctx) {
        if (this.alpha <= 0) return;
        ctx.save();
        ctx.globalAlpha = this.alpha;
        ctx.translate(this.x, this.y);
        ctx.rotate(this.rotZ);
        // Hiệu ứng lật mặt giấy 3D bằng tỉ lệ cos góc xoay
        ctx.scale(1, Math.cos(this.rotX));
        ctx.fillStyle = this.color;
        ctx.fillRect(-this.w / 2, -this.h / 2, this.w, this.h);
        ctx.restore();
      }
    }

    function animateConfetti() {
      if (!fireworksCanvas || !fwCtx) return;
      const w = window.innerWidth || document.documentElement.clientWidth || 360;
      const h = window.innerHeight || document.documentElement.clientHeight || 640;

      fwCtx.clearRect(0, 0, w, h);

      for (let i = confettiPieces.length - 1; i >= 0; i--) {
        const p = confettiPieces[i];
        p.update();
        if (p.alpha <= 0 || p.y > h + 40) {
          confettiPieces.splice(i, 1);
        } else {
          p.draw(fwCtx);
        }
      }

      // Khi hết pháo giấy: Dừng vòng lặp để giải phóng 100% CPU
      if (confettiPieces.length === 0) {
        fwCtx.clearRect(0, 0, w, h);
        fwAnimating = false;
        if (fwAnimId) cancelAnimationFrame(fwAnimId);
        fwAnimId = null;
        return;
      }

      fwAnimId = requestAnimationFrame(animateConfetti);
    }

    /**
     * KÍCH HOẠT PHÁO GIẤY TỨC THÌ 0MS KHI BẤM "SAO CHÉP" (CHỈ HIỂN THỊ PHÁO GIẤY, KHÔNG HIỆN CHỮ)
     */
    function triggerFireworks() {
      try {
        const now = Date.now();
        if (now - lastFwTriggerTime < 200) return;
        lastFwTriggerTime = now;

        const w = window.innerWidth || document.documentElement.clientWidth || 360;
        const h = window.innerHeight || document.documentElement.clientHeight || 640;
        const centerX = w / 2;
        const centerY = h * 0.48; // Tâm nổ ở chính giữa màn hình

        // TẠO 95 MẢNH PHÁO GIẤY RỰC RỠ RƠI CHAO LIỆNG 3 GIÂY (Chuẩn Hình 2)
        const count = 95;
        for (let i = 0; i < count; i++) {
          confettiPieces.push(new ConfettiPiece(centerX, centerY));
        }

        // KHỞI CHẠY VÒNG LẶP RENDER CANVAS 60FPS KHÔNG TRỄ
        if (!fwAnimating) {
          fwAnimating = true;
          fwAnimId = requestAnimationFrame(animateConfetti);
        }
      } catch (err) {
        console.warn('Confetti trigger error:', err);
      }
    }
    window.triggerFireworks = triggerFireworks;

    // BẮT SỰ KIỆN POINTERDOWN VÀ CLICK Ở TẦNG CAPTURING:
    // - Chỉ nổ pháo giấy khi người dùng BẤM XÁC NHẬN SAO CHÉP trong hộp thoại xác nhận
    // - TUYỆT ĐỐI KHÔNG nổ pháo giấy khi bấm Hoàn tác hoặc khi mới bấm nút Sao chép chưa xác nhận
    function handleCopyCaptureTrigger(e) {
      try {
        const target = e.target;
        if (!target) return;

        if (target.closest && target.closest('#btnConfirmCopyYes')) {
          triggerFireworks();
        }
      } catch (err) {}
    }
    document.addEventListener('pointerdown', handleCopyCaptureTrigger, { capture: true, passive: true });
    document.addEventListener('click', handleCopyCaptureTrigger, { capture: true, passive: true });

    /**
     * HỘP THOẠI XÁC NHẬN TRƯỚC KHI SAO CHÉP MÃ PHIẾU (TRÁNH CHỌN NHẦM)
     */
    let _pendingCopyAction = null;
    let _confirmCopyModalBound = false;

    function closeConfirmCopyModal() {
      _pendingCopyAction = null;
      const modal = document.getElementById('confirmCopyModal');
      if (modal) modal.classList.remove('active');
    }

    function initConfirmCopyModal() {
      if (_confirmCopyModalBound) return;
      _confirmCopyModalBound = true;
      const modal = document.getElementById('confirmCopyModal');
      const btnCancel = document.getElementById('btnConfirmCopyCancel');
      const btnYes = document.getElementById('btnConfirmCopyYes');

      if (btnCancel) {
        btnCancel.addEventListener('click', (e) => {
          e.stopPropagation();
          closeConfirmCopyModal();
        });
      }

      if (btnYes) {
        btnYes.addEventListener('click', (e) => {
          e.stopPropagation();
          const action = _pendingCopyAction;
          closeConfirmCopyModal();
          if (action && typeof action.onConfirm === 'function') {
            action.onConfirm();
          }
        });
      }

      if (modal) {
        modal.addEventListener('click', (e) => {
          if (e.target === modal) closeConfirmCopyModal();
        });
      }

      document.addEventListener('keydown', (e) => {
        if (e.key === 'Escape' && _pendingCopyAction) {
          closeConfirmCopyModal();
        }
      });
    }

    function requestCopyConfirmation(opts) {
      initConfirmCopyModal();
      const modal = document.getElementById('confirmCopyModal');
      if (!modal) {
        if (opts && typeof opts.onConfirm === 'function') opts.onConfirm();
        return;
      }

      const titleEl = document.getElementById('confirmCopyTitle');
      const tabEl = document.getElementById('confirmCopyTabBadge');
      const prodEl = document.getElementById('confirmCopyProduct');
      const metaEl = document.getElementById('confirmCopyMeta');
      const noteEl = document.getElementById('confirmCopyNote');

      if (titleEl) {
        titleEl.textContent = opts.isCopyAgain ? 'Xác Nhận Sao Chép Lại Mã?' : 'Xác Nhận Sao Chép Phiếu?';
      }
      if (tabEl) {
        tabEl.textContent = opts.tabLabel || 'TRA CỨU PHIẾU MUA HÀNG';
      }
      if (prodEl) {
        prodEl.textContent = opts.product || 'Phiếu mua hàng';
      }
      if (metaEl) {
        const metaParts = [];
        if (opts.voucherNum) metaParts.push('🏷️ ' + opts.voucherNum);
        if (opts.date) metaParts.push('📅 ' + opts.date);
        if (opts.extraMeta) metaParts.push(opts.extraMeta);
        metaEl.textContent = metaParts.join('  •  ');
        metaEl.style.display = metaParts.length ? 'flex' : 'none';
      }
      if (noteEl) {
        noteEl.innerHTML = opts.isCopyAgain
          ? 'Phiếu này đã được đánh dấu <strong>Đã dùng</strong>. Nhấn <strong>Xác nhận &amp; Sao chép</strong> để copy lại mã.'
          : 'Kiểm tra đúng sản phẩm trước khi dùng. Nhấn <strong>Xác nhận &amp; Sao chép</strong> để copy mã và tự động đánh dấu <strong>Đã dùng</strong>.';
      }

      _pendingCopyAction = opts;
      modal.classList.add('active');
    }

    function fallbackCopyText(text) {
      const textarea = document.createElement('textarea');
      textarea.value = text;
      textarea.style.position = 'fixed';
      textarea.style.left = '-9999px';
      textarea.style.top = '-9999px';
      document.body.appendChild(textarea);
      textarea.focus();
      textarea.select();
      try {
        document.execCommand('copy');
        document.body.removeChild(textarea);
        return Promise.resolve();
      } catch (err) {
        document.body.removeChild(textarea);
        return Promise.resolve();
      }
    }

    /**
     * COPY TO CLIPBOARD
     */
    function copyToClipboard(text) {
      if (navigator.clipboard && window.isSecureContext) {
        return navigator.clipboard.writeText(text).catch(() => {
          return fallbackCopyText(text);
        });
      } else {
        return fallbackCopyText(text);
      }
    }

    /**
     * LOAD DATA: ƯU TIÊN WEB APP API -> FALLBACK GVIZ JSONP
     */
    /**
     * LOAD DATA: TỐI ƯU HÓA TỐC ĐỘ SIÊU NHANH
     * 1. Cache LocalStorage: Hiện ngay lập tức (0.01s), không trắng trang
     * 2. GViz CDN: Đồng bộ Google Sheet trong 0.2 - 0.4s (nhanh gấp 10 lần Apps Script)
     * 3. Tuyệt đối không che khuất màn hình nếu đã có dữ liệu
     */
    
    /**
     * TẢI VÀ XỬ LÝ DỮ LIỆU SHEET PMH2 (THEO USER 43751 & 7721)
     */
    function loadSheetPmh2GViz() {
      const sheetId = CONFIG.sheetId || CONFIG.defaultSheetId;
      const callbackName = 'onGvizResponsePmh2_' + Math.floor(Math.random() * 1000000);

      const loadingBox = document.getElementById('loadingBoxPmh2');
      if (loadingBox && (!state.pmh2Items || state.pmh2Items.length === 0)) {
        loadingBox.style.display = 'flex';
      }

      window[callbackName] = function(res) {
        delete window[callbackName];
        const scriptEl = document.getElementById('gviz-script-pmh2');
        if (scriptEl) scriptEl.remove();
        parsePmh2GvizData(res);
      };

      const gvizUrl = 'https://docs.google.com/spreadsheets/d/' + sheetId + '/gviz/tq?sheet=PMH2&tqx=responseHandler:' + callbackName + '&_=' + Date.now();
      const oldScript = document.getElementById('gviz-script-pmh2');
      if (oldScript) oldScript.remove();

      const script = document.createElement('script');
      script.id = 'gviz-script-pmh2';
      script.src = gvizUrl;
      script.onerror = function() {
        delete window[callbackName];
        if (script.parentNode) script.remove();
        console.warn('Lỗi tải GViz PMH2');
        const loadingBox = document.getElementById('loadingBoxPmh2');
        if (loadingBox) loadingBox.style.display = 'none';
      };
      document.head.appendChild(script);
    }

    function isPmh2SeparatorLine(l) {
      return /^[━\\-=─_~*#•·.]{3,}$/.test(String(l || '').trim());
    }

    function isPmh2VoucherOrStatusLine(l) {
      const s = String(l || '').trim();
      if (!s) return false;
      const clean = boDauTiengViet(s);
      return s.includes('PMH') ||
             s.includes('➜') ||
             s.includes('❌') ||
             /\\bpmh\\b/i.test(clean) ||
             /het luot|da het|khong ton tai|khong co|that bai|khong hop le|\\bloi\\b/.test(clean);
    }

    function isPmh2TimestampOnlyLine(l) {
      const s = String(l || '').trim();
      return /^(?:\\d{1,2}:\\d{2}(?::\\d{2})?|\\d{1,2}[\\/\\-\\.]\\d{1,2}(?:[\\/\\-\\.]\\d{2,4})?(?:\\s+\\d{1,2}:\\d{2}(?::\\d{2})?)?)$/.test(s);
    }

    function parsePmh2VoucherLineDetails(pmhLine) {
      const line = String(pmhLine || '').trim();
      const cleanLine = boDauTiengViet(line);
      const isError = line.includes('❌') ||
                      /da het|het luot|khong ton tai|khong co|that bai|khong hop le|\\bloi\\b|\\bsai\\b/.test(cleanLine);

      let pmhType = '';
      let pmhCode = '';
      let statusText = isError ? (line.replace(/^➜\\s*/, '').trim() || 'Thất bại') : 'Thành công';

      if (!isError) {
        const match = line.match(/(?:➜\\s*)?(PMH[^:]*?)\\s*:\\s*([A-Za-z0-9_-]{4,24})/i);
        if (match) {
          pmhType = match[1].trim();
          pmhCode = match[2].trim().toUpperCase();
        } else {
          const lastColon = line.lastIndexOf(':');
          if (lastColon !== -1) {
            const left = line.substring(0, lastColon).replace(/^➜\\s*/, '').trim();
            const rightToken = line.substring(lastColon + 1).trim().match(/^([A-Za-z0-9_-]{4,24})/);
            if (rightToken) {
              pmhCode = rightToken[1].toUpperCase();
              const mTypeLeft = left.match(/(PMH.*)/i);
              pmhType = mTypeLeft ? mTypeLeft[1].trim() : left;
            }
          }
          if (!pmhCode) {
            const mType = line.match(/(PMH\\s*[A-Za-z0-9_-]*)/i);
            if (mType) pmhType = mType[1].trim();
            const tokens = line.split(/[\\s,;|\\/]+/).map(t => t.replace(/^[^A-Za-z0-9]+|[^A-Za-z0-9]+$/g, '')).filter(Boolean);
            for (let t = tokens.length - 1; t >= 0; t--) {
              if (isStrictVoucherToken(tokens[t]) && !/^(43751|7721)$/i.test(tokens[t]) && !/^PMH/i.test(tokens[t])) {
                pmhCode = tokens[t].toUpperCase();
                break;
              }
            }
          }
        }
      } else {
        const mType = line.match(/(PMH\\s*[A-Za-z0-9_-]*)/i);
        if (mType) pmhType = mType[1].trim();
      }

      const isICT = pmhType.toUpperCase().includes('ICT') || line.toUpperCase().includes('ICT');
      if (!pmhType) {
        pmhType = isICT ? 'PMH ICT' : 'PMH MM';
      }

      return { pmhType, pmhCode, isICT, isError, statusText };
    }

    function parsePmh2GvizData(res) {
      const loadingBox = document.getElementById('loadingBoxPmh2');
      if (loadingBox) loadingBox.style.display = 'none';

      if (!res || !res.table || !res.table.rows) return;
      const rawRows = res.table.rows;
      const rawLines = rawRows.map(r => (r && r.c && r.c[0] && r.c[0].v != null) ? String(r.c[0].v).trim() : '');
      const localStatusMap = getPmh2LocalStatusMap();

      const targetUsers = ['43751', '7721'];
      const items = [];

      const buildItem = (matchedUser, userRaw, userRowIdx, pmhLine, pmhRowIdx) => {
        const details = parsePmh2VoucherLineDetails(pmhLine);

        // Kiểm tra trạng thái đã sử dụng từ Cột B / Cột C của Google Sheet
        let isUsedFromSheet = false;
        let usedTimeFromSheet = '';

        const checkRowStatus = (rIdx) => {
          if (rIdx >= 0 && rIdx < rawRows.length && rawRows[rIdx] && rawRows[rIdx].c) {
            const c1 = rawRows[rIdx].c[1];
            const c2 = rawRows[rIdx].c[2];
            const colB = c1 ? (c1.v != null ? c1.v : c1.f) : null;
            const colC = c2 ? (c2.v != null ? c2.v : c2.f) : null;
            if (colB === true || String(colB).toUpperCase() === 'TRUE' || String(colB).toLowerCase().includes('dùng') || colB === 1 || colB === '1') {
              isUsedFromSheet = true;
              if (colC) usedTimeFromSheet = String(colC);
            }
          }
        };

        if (pmhRowIdx !== -1) checkRowStatus(pmhRowIdx);
        if (pmhRowIdx === -1 || pmhRowIdx === userRowIdx) checkRowStatus(userRowIdx);

        // Kết hợp trạng thái từ Local Storage
        let isUsed = isUsedFromSheet;
        let usedTime = usedTimeFromSheet;
        if (details.pmhCode) {
          const cleanCode = details.pmhCode.trim().toUpperCase();
          if (localStatusMap[cleanCode]) {
            isUsed = localStatusMap[cleanCode].used;
            if (localStatusMap[cleanCode].time) usedTime = localStatusMap[cleanCode].time;
          }
        }

        const targetSheetRow = (pmhRowIdx !== -1 ? pmhRowIdx : userRowIdx) + 1;
        items.push(normalizePmh2Item({
          id: 'pmh2_' + matchedUser + '_' + targetSheetRow + '_' + items.length,
          userId: matchedUser,
          userRaw: userRaw,
          pmhType: details.pmhType,
          pmhCode: details.pmhCode || 'N/A',
          isICT: details.isICT,
          isError: details.isError,
          statusText: details.statusText,
          rawText: pmhLine,
          isUsed: isUsed,
          usedTime: usedTime,
          sheetRowIndex: targetSheetRow
        }, items.length));
      };

      let activeUser = null;
      let activeUserRaw = '';
      let activeUserRowIdx = -1;

      for (let i = 0; i < rawLines.length; i++) {
        const currentLine = rawLines[i];
        if (!currentLine) continue;

        if (isPmh2SeparatorLine(currentLine)) {
          activeUser = null;
          activeUserRaw = '';
          activeUserRowIdx = -1;
          continue;
        }

        const matchedUser = targetUsers.find(u => currentLine.includes(u));
        const isVoucher = isPmh2VoucherOrStatusLine(currentLine);

        if (matchedUser) {
          activeUser = matchedUser;
          activeUserRowIdx = i;
          if (isVoucher) {
            const mUserPart = currentLine.split(/➜|\\bPMH\\b|❌/i)[0].trim().replace(/[:\\-–—|]+$/, '').trim();
            activeUserRaw = mUserPart || (matchedUser === '43751' ? '43751 (Linh)' : '7721 (Hoa)');
            buildItem(matchedUser, activeUserRaw, i, currentLine, i);
          } else {
            activeUserRaw = currentLine;
          }
        } else if (isVoucher && activeUser) {
          buildItem(activeUser, activeUserRaw, activeUserRowIdx, currentLine, i);
        } else if (!isPmh2TimestampOnlyLine(currentLine)) {
          activeUser = null;
          activeUserRaw = '';
          activeUserRowIdx = -1;
        }
      }

      // Tự động lọc mã trùng: CHỈ LỌC KHI TRÙNG MÃ PMH (VD: X0P4P5NEMX, X0P4P5NEMX)
      // KHÔNG LỌC THEO TÊN PHIẾU (VD: cùng tên PMH MM200 nhưng khác mã PMH vẫn hiển thị đầy đủ)
      const codeMap = new Map();
      const uniqueItems = [];

      for (const item of items) {
        if (!item.isError && item.pmhCode && item.pmhCode !== 'N/A') {
          const norm = String(item.pmhCode).replace(/[^A-Za-z0-9]/g, '').toUpperCase();
          if (codeMap.has(norm)) {
            const existing = codeMap.get(norm);
            if (item.isUsed && !existing.isUsed) {
              existing.isUsed = true;
              existing.usedTime = item.usedTime;
            }
            continue;
          }
          codeMap.set(norm, item);
        }
        uniqueItems.push(item);
      }

      // Luôn đặt lại để AUTO ẨN toàn bộ mã phiếu thành dấu sao (*****) khi tải/làm mới dữ liệu
      state.pmh2RevealedCodes = {};
      state.pmh2Items = uniqueItems;
      renderPmh2List();
    }

    // Bộ timer tự động ẩn lại mã phiếu sau khi bấm xem
    const pmh2AutoRevealTimers = {};

    // Tiện ích lên lịch tác vụ không gấp (lưu cache, tải script phụ) để không chặn luồng giao diện chính
    function scheduleIdleTask(fn, delayMs = 80) {
      if (typeof window !== 'undefined' && typeof window.requestIdleCallback === 'function') {
        return window.requestIdleCallback(() => fn(), { timeout: Math.max(delayMs, 200) });
      }
      return setTimeout(fn, delayMs);
    }

    // Tiện ích render danh sách thẻ nhanh 1 lần + chia chunk mượt nếu danh sách lớn (> 80 phiếu)
    const _chunkRenderTokens = { sheet1: 0, gvgs: 0, pmh2: 0 };
    function renderHtmlFast(container, htmlParts, bucketKey) {
      const token = ++_chunkRenderTokens[bucketKey];
      const INITIAL_BATCH = 80;
      const CHUNK_SIZE = 100;
      if (htmlParts.length <= INITIAL_BATCH) {
        container.innerHTML = htmlParts.join('');
        return;
      }
      container.innerHTML = htmlParts.slice(0, INITIAL_BATCH).join('');
      let offset = INITIAL_BATCH;
      function appendNextChunk() {
        if (_chunkRenderTokens[bucketKey] !== token) return;
        const end = Math.min(offset + CHUNK_SIZE, htmlParts.length);
        const chunkHtml = htmlParts.slice(offset, end).join('');
        if (typeof container.insertAdjacentHTML === 'function') {
          container.insertAdjacentHTML('beforeend', chunkHtml);
        } else {
          container.innerHTML += chunkHtml;
        }
        offset = end;
        if (offset < htmlParts.length) {
          requestAnimationFrame(appendNextChunk);
        }
      }
      requestAnimationFrame(appendNextChunk);
    }

    // Bộ nhớ đệm LocalStorage cho PMH2 (hiển thị tức thì 0.01s không chờ xoay loading)
    let _pmh2CacheTimer = null;
    function updatePmh2CachedPayload(updatedAt, rawItemsJson) {
      if (_pmh2CacheTimer) clearTimeout(_pmh2CacheTimer);
      _pmh2CacheTimer = setTimeout(() => {
        _pmh2CacheTimer = null;
        try {
          const cacheKey = 'pmh2_cached_payload_' + (CONFIG.sheetId ? CONFIG.sheetId.slice(-8) : 'default');
          const payload = {
            items: state.pmh2Items || [],
            updatedAt: updatedAt != null ? updatedAt : (syncMeta.pmh2.updatedAt || 0),
            rawItemsJson: rawItemsJson != null ? rawItemsJson : ''
          };
          localStorage.setItem(cacheKey, JSON.stringify(payload));
        } catch (e) {}
      }, 60);
    }

    function loadPmh2CachedData() {
      try {
        const cacheKey = 'pmh2_cached_payload_' + (CONFIG.sheetId ? CONFIG.sheetId.slice(-8) : 'default');
        const cached = localStorage.getItem(cacheKey);
        if (!cached) return;
        const res = JSON.parse(cached);
        if (res && Array.isArray(res.items) && res.items.length > 0) {
          const loadingBox = document.getElementById('loadingBoxPmh2');
          if (loadingBox) loadingBox.style.display = 'none';
          state.pmh2Items = res.items.map((it, idx) => normalizePmh2Item(it, idx));
          if (res.updatedAt && res.rawItemsJson) {
            syncMeta.pmh2.updatedAt = Number(res.updatedAt) || 0;
            syncMeta.pmh2.sig = syncMeta.pmh2.updatedAt + '|' + res.rawItemsJson;
          }
          renderPmh2List();
        }
      } catch (e) {
        console.warn('Lỗi nạp cache PMH2:', e);
      }
    }

    // Gắn 1 trình lắng nghe sự kiện duy nhất (Event Delegation) cho toàn bộ danh sách PMH2
    let _pmh2DelegatedBound = false;
    function bindPmh2ListDelegation() {
      const listEl = document.getElementById('pmh2List');
      if (!listEl || _pmh2DelegatedBound) return;
      _pmh2DelegatedBound = true;
      listEl.addEventListener('click', (e) => {
        const target = e.target;
        if (!target || typeof target.closest !== 'function') return;

        // 1. Bấm icon Mắt Ẩn/Hiện mã (AUTO ẨN LẠI SAU 4 GIÂY)
        const btnEye = target.closest('.btn-eye-toggle');
        if (btnEye) {
          e.stopPropagation();
          const codeKey = btnEye.dataset.code;
          if (!codeKey) return;
          if (!state.pmh2RevealedCodes) state.pmh2RevealedCodes = {};
          const willReveal = !state.pmh2RevealedCodes[codeKey];
          state.pmh2RevealedCodes[codeKey] = willReveal;

          if (pmh2AutoRevealTimers[codeKey]) {
            clearTimeout(pmh2AutoRevealTimers[codeKey]);
            delete pmh2AutoRevealTimers[codeKey];
          }
          if (willReveal) {
            pmh2AutoRevealTimers[codeKey] = setTimeout(() => {
              if (state.pmh2RevealedCodes) state.pmh2RevealedCodes[codeKey] = false;
              renderPmh2List();
            }, 4000);
          }
          renderPmh2List();
          return;
        }

        // 2. Bấm nút Sao chép (Hỏi xác nhận trước khi sao chép & đánh dấu đã dùng)
        const btnCopy = target.closest('.btn-copy-pmh2');
        if (btnCopy) {
          e.stopPropagation();
          const itemId = btnCopy.dataset.id;
          const itemCode = btnCopy.dataset.code;
          const item = state.pmh2Items.find(i => i.id === itemId || (itemCode && i.pmhCode === itemCode));
          if (!item) return;
          const codeKey = String(item.pmhCode).replace(/[^A-Za-z0-9]/g, '').toUpperCase();

          requestCopyConfirmation({
            tabLabel: 'PHIẾU MUA HÀNG ADMIN',
            product: item.pmhType + ' — ' + item.userRaw,
            extraMeta: '👤 User ' + item.userId,
            isCopyAgain: !!item.isUsed,
            onConfirm: () => {
              triggerFireworks(item.pmhCode);
              copyToClipboard(item.pmhCode).then(() => {
                if (!state.pmh2RevealedCodes) state.pmh2RevealedCodes = {};
                state.pmh2RevealedCodes[codeKey] = false;
                if (pmh2AutoRevealTimers[codeKey]) {
                  clearTimeout(pmh2AutoRevealTimers[codeKey]);
                  delete pmh2AutoRevealTimers[codeKey];
                }

                const now = new Date();
                const timeStr = ('0' + now.getDate()).slice(-2) + '/' +
                                ('0' + (now.getMonth() + 1)).slice(-2) + '/' +
                                now.getFullYear() + ' ' +
                                ('0' + now.getHours()).slice(-2) + ':' +
                                ('0' + now.getMinutes()).slice(-2) + ':' +
                                ('0' + now.getSeconds()).slice(-2);
                const nowTs = Date.now();

                item.isUsed = true;
                item.usedTime = timeStr;
                syncMeta.pmh2.sig = '';
                savePmh2LocalStatus(item.pmhCode, true, timeStr);
                updatePmh2CachedPayload(nowTs, '');

                broadcastRealtimeState(item.sheetRowIndex, true, item.pmhCode, timeStr, nowTs, 'PMH2', item.userId);
                syncPmh2ToGoogleSheet(item.sheetRowIndex, true, item.pmhCode, item.userId);

                showToast(item.pmhCode);
                renderPmh2List();
              });
            }
          });
          return;
        }

        // 3. Bấm nút Hoàn tác
        const btnUndo = target.closest('.btn-undo-pmh2');
        if (btnUndo) {
          e.stopPropagation();
          const itemId = btnUndo.dataset.id;
          const itemCode = btnUndo.dataset.code;
          const item = state.pmh2Items.find(i => i.id === itemId || (itemCode && i.pmhCode === itemCode));
          if (!item) return;
          const codeKey = String(item.pmhCode).replace(/[^A-Za-z0-9]/g, '').toUpperCase();

          if (!state.pmh2RevealedCodes) state.pmh2RevealedCodes = {};
          state.pmh2RevealedCodes[codeKey] = false;
          if (pmh2AutoRevealTimers[codeKey]) {
            clearTimeout(pmh2AutoRevealTimers[codeKey]);
            delete pmh2AutoRevealTimers[codeKey];
          }

          const nowTs = Date.now();
          item.isUsed = false;
          item.usedTime = '';
          syncMeta.pmh2.sig = '';
          savePmh2LocalStatus(item.pmhCode, false, '');
          updatePmh2CachedPayload(nowTs, '');

          broadcastRealtimeState(item.sheetRowIndex, false, item.pmhCode, '', nowTs, 'PMH2', item.userId);
          syncPmh2ToGoogleSheet(item.sheetRowIndex, false, item.pmhCode, item.userId);

          showToast(item.pmhCode, true);
          renderPmh2List();
        }
      });
    }

    function renderPmh2List() {
      const listEl = document.getElementById('pmh2List');
      const emptyEl = document.getElementById('emptyStatePmh2');
      const badgeEl = document.getElementById('pmh2CountBadge');
      const statsTextEl = document.getElementById('pmh2StatsText');
      const countAvailEl = document.getElementById('pmh2CountAvail');
      const countUsedEl = document.getElementById('pmh2CountUsed');
      const countErrEl = document.getElementById('pmh2CountErr');
      const statAvailBadge = document.getElementById('pmh2StatAvailBadge');
      const statUsedBadge = document.getElementById('pmh2StatUsedBadge');
      const statErrBadge = document.getElementById('pmh2StatErrBadge');

      if (!listEl) return;
      bindPmh2ListDelegation();

      const items = state.pmh2Items || [];
      const total = items.length;
      const filterUser = state.pmh2FilterUser;
      const filterType = state.pmh2FilterType;
      const statusFilter = state.pmh2StatusFilter;
      const q = boDauTiengViet(state.pmh2Search || '');

      // Duyệt 1 vòng duy nhất để tính toàn bộ thống kê + lọc danh sách (nhanh gấp nhiều lần)
      let count43751 = 0, count7721 = 0;
      let totalAvail = 0, totalUsed = 0, totalErr = 0;
      let allTotal = 0, allAvail = 0;
      let ictTotal = 0, ictAvail = 0;
      let mmTotal = 0, mmAvail = 0;
      let okAvailCount = 0, okUsedCount = 0, errCount = 0;
      const filtered = [];

      for (let i = 0; i < total; i++) {
        const item = items[i];
        if (item.userId === '43751') count43751++;
        else if (item.userId === '7721') count7721++;

        const isAvail = !item.isError && !item.isUsed;
        if (item.isError) totalErr++;
        else if (item.isUsed) totalUsed++;
        else totalAvail++;

        const matchUser = (filterUser === 'all' || item.userId === filterUser);
        if (matchUser) {
          allTotal++;
          if (isAvail) allAvail++;
          if (item.isICT) {
            ictTotal++;
            if (isAvail) ictAvail++;
          } else {
            mmTotal++;
            if (isAvail) mmAvail++;
          }
        } else {
          continue;
        }

        if (filterType === 'ICT' && !item.isICT) continue;
        if (filterType === 'MM' && item.isICT) continue;

        if (statusFilter === 'avail' && !isAvail) continue;
        if (statusFilter === 'used' && (item.isError || !item.isUsed)) continue;
        if (statusFilter === 'error' && !item.isError) continue;

        if (q) {
          const key = item._searchKey || boDauTiengViet((item.userRaw || '') + ' ' + (item.userId || '') + ' ' + (item.pmhCode || '') + ' ' + (item.pmhType || '') + ' ' + (item.rawText || ''));
          if (key.indexOf(q) === -1) continue;
        }

        filtered.push(item);
        if (item.isError) errCount++;
        else if (item.isUsed) okUsedCount++;
        else okAvailCount++;
      }

      if (statAvailBadge) statAvailBadge.textContent = totalAvail;
      if (statUsedBadge) statUsedBadge.textContent = totalUsed;
      if (statErrBadge) statErrBadge.textContent = totalErr;

      if (badgeEl) {
        badgeEl.textContent = total + ' phiếu (Linh: ' + count43751 + ' • Hoa: ' + count7721 + ')';
      }

      const typeAllBadge = document.getElementById('pmh2TypeAllBadge');
      const typeIctBadge = document.getElementById('pmh2TypeIctBadge');
      const typeMmBadge = document.getElementById('pmh2TypeMmBadge');

      if (typeAllBadge) typeAllBadge.textContent = \`(\${allAvail}/\${allTotal})\`;
      if (typeIctBadge) typeIctBadge.textContent = \`(\${ictAvail}/\${ictTotal})\`;
      if (typeMmBadge) typeMmBadge.textContent = \`(\${mmAvail}/\${mmTotal})\`;

      if (statsTextEl) statsTextEl.textContent = filtered.length + ' phiếu hiển thị';
      if (countAvailEl) countAvailEl.textContent = okAvailCount;
      if (countUsedEl) countUsedEl.textContent = okUsedCount;
      if (countErrEl) countErrEl.textContent = errCount;

      if (filtered.length === 0) {
        _chunkRenderTokens.pmh2++;
        listEl.style.display = 'none';
        if (emptyEl) emptyEl.style.display = 'block';
        return;
      }

      if (emptyEl) emptyEl.style.display = 'none';
      listEl.style.display = 'flex';

      const htmlParts = new Array(filtered.length);
      for (let i = 0; i < filtered.length; i++) {
        const item = filtered[i];
        const cardClass = 'pmh2-card' + (item.isUsed ? ' card-is-used' : '') + (item.isICT ? ' card-pmh-ict' : ' card-pmh-mm');
        const userTagClass = item.userId === '7721' ? 'pmh2-user-badge user-7721' : 'pmh2-user-badge';
        const typeClass = item.isICT ? 'pmh2-type-tag tag-ict' : 'pmh2-type-tag tag-mm';

        const hasValidCode = !item.isError && item.pmhCode && item.pmhCode !== 'N/A';
        const codeKey = hasValidCode
          ? String(item.pmhCode).replace(/[^A-Za-z0-9]/g, '').toUpperCase()
          : item.id;

        const isRevealed = !!(state.pmh2RevealedCodes && state.pmh2RevealedCodes[codeKey]);
        const maskedStars = hasValidCode ? '*'.repeat(Math.max(item.pmhCode.length, 10)) : (item.pmhCode || 'N/A');
        const displayCode = isRevealed ? item.pmhCode : maskedStars;

        htmlParts[i] = \`<div class="\${cardClass}">
          <div class="pmh2-card-top">
            <span class="\${userTagClass}">
              <span>👤</span> <span>\${escapeHtml(item.userRaw)}</span>
            </span>
            <span class="\${typeClass}">\${escapeHtml(item.pmhType)}</span>
          </div>
          <div class="pmh2-code-box">
            <div style="flex:1; min-width:0;">
              <div style="font-size:10px;font-weight:700;color:#64748b;text-transform:uppercase;margin-bottom:2px;">MÃ PHIẾU MUA HÀNG:</div>
              <div class="pmh2-code-row">
                <span class="pmh2-code-val \${!isRevealed && hasValidCode ? 'masked-stars' : ''}">\${escapeHtml(displayCode)}</span>
                \${hasValidCode ? \`<button type="button" class="btn-eye-toggle" data-code="\${escapeHtml(codeKey)}" title="\${isRevealed ? 'Ẩn mã (*)' : 'Xem mã thực (tự ẩn sau 4s)'}">\${isRevealed ? '🙈' : '👁️'}</button>\` : ''}
              </div>
            </div>
            \${hasValidCode ? \`<div class="pmh2-actions-cell">
              <button type="button" class="btn-copy-pmh2 \${item.isUsed ? 'is-used' : ''}" data-id="\${escapeHtml(item.id)}" data-code="\${escapeHtml(item.pmhCode)}" title="Sao chép mã thực và ghi nhận ĐÃ DÙNG">
                <span>\${item.isUsed ? '✓' : '📋'}</span>
                <span>\${item.isUsed ? 'Đã sao chép' : 'Sao chép'}</span>
              </button>
              \${item.isUsed ? \`<button type="button" class="btn-undo-pmh2" data-id="\${escapeHtml(item.id)}" data-code="\${escapeHtml(item.pmhCode)}" title="Hoàn tác thành Chưa sử dụng"><span>↩️</span></button>\` : ''}
            </div>\` : ''}
          </div>
          <div class="pmh2-card-bottom">
            <span class="pmh2-status \${item.isError ? 'status-err' : (item.isUsed ? 'status-used' : 'status-ok')}">
              \${item.isError
                ? '❌ ' + escapeHtml(item.statusText)
                : (item.isUsed
                    ? '🔒 Đã sử dụng' + (item.usedTime ? ' (' + escapeHtml(item.usedTime) + ')' : '')
                    : '✅ Khả dụng')}
            </span>
            <span style="font-size:10.5px;color:#94a3b8;">User: \${escapeHtml(item.userId)}</span>
          </div>
        </div>\`;
      }

      renderHtmlFast(listEl, htmlParts, 'pmh2');
    }

    /**
     * ĐỒNG BỘ TRẠNG THÁI PHIẾU SHEET PMH2 LÊN FIREBASE (CHỈ FIREBASE, DỪNG LƯU VỀ GOOGLE SHEET)
     */
    function syncPmh2ToGoogleSheet(rowIndex, isUsed, code, user) {
      // 1. Cập nhật đúng phiếu này trên Firebase (transaction, không ghi đè thao tác của máy khác)
      const pmh2Item = (state.pmh2Items || []).find(i => normCode(i.pmhCode) === normCode(code));
      updateVoucherInFirebase('pmh2', code, isUsed, pmh2Item ? pmh2Item.usedTime : '');
      // Nếu cùng mã cũng có ở Bảng 1 thì cập nhật luôn để 2 bảng khớp nhau
      if ((state.items || []).some(i => normCode(i.code) === normCode(code))) {
        updateVoucherInFirebase('sheet1', code, isUsed, pmh2Item ? pmh2Item.usedTime : '');
      }
    }

    /**
     * PHÂN TÍCH LINH HOẠT DỮ LIỆU THÔ PHIẾU MUA HÀNG (SHEET 1 / PMH)
     * Hỗ trợ mọi định dạng dán vào: có/không có ngày, ngày ở dòng riêng, tên SP ở dòng riêng,
     * nhiều mã trên cùng 1 dòng, copy từ Excel/Google Sheets (Tab, kèm cột TRUE/FALSE),
     * dấu phân cách :, ➜, ->, |, -, hoặc chỉ danh sách mã phiếu.
     */
    function isStrictVoucherToken(tok) {
      const s = String(tok || '').trim();
      if (!/^[A-Za-z0-9_-]{5,24}$/.test(s)) return false;
      const upper = s.toUpperCase();
      if (/^(TRUE|FALSE|STT|DATE|NGAY|CODE|NOTE|STATUS|NULL|NONE|ADMIN|EVENT|TOTAL|PMH)$/.test(upper)) return false;
      const hasDigit = /\\d/.test(s);
      const hasLetter = /[A-Za-z]/.test(s);
      if (hasDigit && hasLetter) return true;
      if (hasDigit && s.length >= 6) return true;
      if (hasLetter && s === upper && s.length >= 6) return true;
      return false;
    }

    function isStandaloneCodeLine(line) {
      if (!line) return false;
      const m = line.match(/^(?:(?:Mã(?:\\s*số|\\s*phiếu|\\s*PMH)?\\s*)?(\\d+)\\s*[.):\\-–—]\\s*|[•·\\-\\*➜➤►▶]+\\s*)?([A-Za-z0-9_-]{6,24})\\s*$/i);
      if (!m) return false;
      return isStrictVoucherToken(m[2]);
    }

    function isStatusTokenCell(val) {
      const s = boDauTiengViet(String(val || ''));
      return s === 'true' || s === 'false' || s === 'da su dung' || s === 'da dung' || s === 'chua su dung' || s === 'chua dung' || s === 'x';
    }

    function isUsedStatusCell(val) {
      const s = boDauTiengViet(String(val || ''));
      return s === 'true' || s === 'da su dung' || s === 'da dung' || s === 'x' || s === '1';
    }

    function isTableHeaderLine(line) {
      const clean = boDauTiengViet(line).replace(/\\t+/g, ' ').replace(/\\s+/g, ' ').trim();
      if (!clean) return false;
      if (/^noi dung phieu mua hang(\\s+da su dung)?(\\s+thoi gian su dung)?$/.test(clean)) return true;
      if (/^(stt\\s+)?(ngay\\s+)?(ten\\s+)?san pham\\s+(ma\\s+)?(phieu|pmh|voucher|code)(\\s+trang thai)?$/.test(clean)) return true;
      if (/^(stt\\s+)?(ma\\s+)?(phieu|pmh|voucher|code)\\s+(ten\\s+)?san pham$/.test(clean)) return true;
      return false;
    }

    function stripUnbalancedExcelQuotes(line) {
      let s = String(line || '').trim();
      if (!s) return '';
      // Khi copy ô nhiều dòng từ Excel/Sheets, dòng đầu có " ở đầu và dòng cuối có " ở cuối
      if (s.startsWith('"') && s.endsWith('"') && s.length >= 2) {
        const inner = s.slice(1, -1);
        if (inner.indexOf('"') === -1 || inner.includes('""')) {
          s = inner.replace(/""/g, '"').trim();
        }
      } else {
        const quoteCount = (s.match(/"/g) || []).length;
        if (quoteCount % 2 === 1) {
          if (s.startsWith('"')) s = s.slice(1).trim();
          else if (s.endsWith('"') && !/(?:^|\\s)\\d{1,3}"$/.test(s)) s = s.slice(0, -1).trim();
        }
      }
      return s;
    }

    function splitMultiCodes(codePart) {
      const raw = String(codePart || '').trim();
      if (!raw) return [];
      if (/[,;|]/.test(raw) || /\\s+\\/\\s+/.test(raw)) {
        const parts = raw.split(/\\s*(?:[,;|]|\\/)\\s*/).map(p => p.trim()).filter(Boolean);
        if (parts.length >= 2 && parts.every(p => isStrictVoucherToken(p))) {
          return parts;
        }
      }
      return [raw];
    }

    function extractVoucherNumAndRest(text) {
      let rest = String(text || '').trim();
      let voucherNum = '';
      // Loại bỏ đầu dòng dạng bullet/arrow
      rest = rest.replace(/^[➜➤►▶•·]+\\s*/, '').trim();

      const mLong = rest.match(/^(?:(?:STT|Số|#)\\s*)?Mã\\s*(?:Phiếu\\s*mua\\s*hàng|Phiếu|PMH)\\s*(\\d+)\\s*(?:[-–—:]\\s*)?(?:dùng\\s*cho\\s*)?(.*)$/i);
      if (mLong && mLong[2] && mLong[2].trim()) {
        voucherNum = mLong[1].trim();
        rest = mLong[2].trim();
        return { voucherNum, rest };
      }

      const mShort = rest.match(/^Mã\\s*(\\d+)\\s*[-–—]\\s*(?:dùng\\s*cho\\s*)?(.*)$/i);
      if (mShort && mShort[2] && mShort[2].trim()) {
        voucherNum = mShort[1].trim();
        rest = mShort[2].trim();
        return { voucherNum, rest };
      }

      return { voucherNum, rest };
    }

    function parsePmh1RawText(rawData) {
      const defDate = getDefaultSystemDate();
      const rawLines = String(rawData || '')
        .split(/\\r?\\n/)
        .map(stripUnbalancedExcelQuotes)
        .filter(l => l && !/^[━\\-=─_~*#•·.]{3,}$/.test(l) && !isTableHeaderLine(l));

      const items = [];
      let skippedLines = 0;
      let currentDate = defDate;
      let currentProduct = '';
      let pendingVoucherNum = '';

      const pushItems = (dateStr, voucherNum, product, codePart, rawLine, isUsed, usedTime) => {
        const cleanProd = String(product || '').trim() || 'Phiếu mua hàng';
        const codes = splitMultiCodes(codePart);
        codes.forEach((c, cIdx) => {
          const cleanCode = String(c || '').trim();
          if (!cleanCode) return;
          const vNum = voucherNum
            ? ('Mã ' + voucherNum)
            : (codes.length > 1 ? ('Mã ' + (cIdx + 1)) : '');
          items.push({
            rowIndex: items.length + 2,
            date: normalizeDateStr(dateStr) || defDate,
            voucherNum: vNum,
            product: cleanProd,
            code: cleanCode,
            rawText: rawLine,
            isUsed: !!isUsed,
            usedTime: isUsed ? (usedTime || '') : ''
          });
        });
      };

      for (let i = 0; i < rawLines.length; i++) {
        const originalLine = rawLines[i];
        let line = originalLine;
        let lineDate = currentDate;
        let lineIsUsed = false;
        let lineUsedTime = '';

        // 1. Xử lý dữ liệu copy từ Excel / Google Sheets (chứa dấu Tab)
        if (line.indexOf('\\t') !== -1) {
          let cells = line.split('\\t').map(stripUnbalancedExcelQuotes).filter(Boolean);
          if (!cells.length) continue;

          // Tách cột trạng thái & thời gian ở cuối nếu copy từ bảng đã có checkbox
          if (cells.length >= 3 && isStatusTokenCell(cells[cells.length - 2]) && /\\d{1,2}[\\/\\-]\\d{1,2}/.test(cells[cells.length - 1])) {
            lineIsUsed = isUsedStatusCell(cells[cells.length - 2]);
            lineUsedTime = lineIsUsed ? cells[cells.length - 1] : '';
            cells = cells.slice(0, -2);
          } else if (cells.length >= 2 && isStatusTokenCell(cells[cells.length - 1])) {
            lineIsUsed = isUsedStatusCell(cells[cells.length - 1]);
            cells = cells.slice(0, -1);
          }

          if (!cells.length) continue;

          // Bỏ cột STT ở đầu nếu có >= 3 cột
          let tabVoucherNum = '';
          if (cells.length >= 3 && /^\\d{1,4}\\.?$/.test(cells[0])) {
            tabVoucherNum = cells[0].replace(/\\.$/, '');
            cells = cells.slice(1);
          }

          // Tách cột Ngày ở đầu nếu có
          const firstDateNorm = normalizeDateStr(cells[0].replace(/^Ngày\\s+/i, ''));
          if (firstDateNorm && cells.length >= 2) {
            lineDate = firstDateNorm;
            cells = cells.slice(1);
          }

          if (cells.length === 1) {
            line = cells[0];
          } else if (cells.length === 2) {
            let left = cells[0], right = cells[1];
            if (isStrictVoucherToken(left) && !isStrictVoucherToken(right)) {
              const tmp = left; left = right; right = tmp;
            }
            const ext = extractVoucherNumAndRest(left);
            pushItems(lineDate, ext.voucherNum || tabVoucherNum, ext.rest.replace(/:+\\s*$/, ''), right, originalLine, lineIsUsed, lineUsedTime);
            continue;
          } else {
            // >= 3 cột còn lại: kiểm tra xem có phải [Sản phẩm, Mã 1, Mã 2, ...] không
            const tailAllCodes = cells.slice(1).every(c => isStrictVoucherToken(c));
            if (tailAllCodes) {
              const ext = extractVoucherNumAndRest(cells[0]);
              cells.slice(1).forEach((c, cIdx) => {
                pushItems(lineDate, ext.voucherNum || String(cIdx + 1), ext.rest.replace(/:+\\s*$/, ''), c, originalLine, lineIsUsed, lineUsedTime);
              });
              continue;
            }
            // Trường hợp [Mã X, Sản phẩm, Mã phiếu]
            const mNumCell = cells[0].match(/^(?:Mã\\s*(?:Phiếu\\s*mua\\s*hàng|Phiếu|PMH)?\\s*)?(\\d+)$/i);
            if (mNumCell && cells.length === 3) {
              pushItems(lineDate, mNumCell[1], cells[1].replace(/:+\\s*$/, ''), cells[2], originalLine, lineIsUsed, lineUsedTime);
              continue;
            }
            const prodCombined = cells.slice(0, -1).join(' - ');
            const ext = extractVoucherNumAndRest(prodCombined);
            pushItems(lineDate, ext.voucherNum || tabVoucherNum, ext.rest.replace(/:+\\s*$/, ''), cells[cells.length - 1], originalLine, lineIsUsed, lineUsedTime);
            continue;
          }
        }

        // 2. Dòng tiêu đề chỉ chứa Ngày (vd: "Ngày 12/12/2026" hoặc "12/12/2026:")
        const dateHeaderMatch = line.match(/^(?:[-–—*•]+\\s*)?(?:Ngày\\s+)?(\\d{1,2}[\\/\\-\\.]\\d{1,2}(?:[\\/\\-\\.]\\d{4})?)\\s*[:\\-–—*•]*$/i);
        if (dateHeaderMatch) {
          const normH = normalizeDateStr(dateHeaderMatch[1]);
          if (normH) {
            currentDate = normH;
            currentProduct = '';
            pendingVoucherNum = '';
            continue;
          }
        }

        // 3. Tách tiền tố Ngày ở đầu dòng (vd: "Ngày 27/09/2026 : ...", "27/09/2026 - ...", "Ngày 27/09/2026 ...")
        let rest = line;
        const datePrefixMatch = line.match(/^(?:Ngày\\s+)?(\\d{1,2}[\\/\\-\\.]\\d{1,2}[\\/\\-\\.]\\d{4})\\s*[:\\-–—|]\\s*(.*)$/i)
          || line.match(/^Ngày\\s+(\\d{1,2}[\\/\\-\\.]\\d{1,2}[\\/\\-\\.]\\d{4})\\s+(.*)$/i);
        if (datePrefixMatch) {
          const normP = normalizeDateStr(datePrefixMatch[1]);
          if (normP) {
            lineDate = normP;
            rest = datePrefixMatch[2].trim();
          }
        }

        if (!rest) {
          currentDate = lineDate;
          continue;
        }

        // 4. Tách tiền tố "Mã Phiếu mua hàng X - dùng cho ..."
        const extracted = extractVoucherNumAndRest(rest);
        let voucherNum = extracted.voucherNum;
        rest = extracted.rest;

        // 5. Dòng tiêu đề sản phẩm kết thúc bằng dấu ":" (mã nằm ở các dòng bên dưới)
        if (/:\\s*$/.test(rest)) {
          currentProduct = rest.replace(/:+\\s*$/, '').trim();
          pendingVoucherNum = voucherNum;
          continue;
        }

        // 6. Chiến lược A: Phân tách theo dấu hai chấm ":"
        if (rest.indexOf(':') !== -1) {
          let product = '';
          let codePart = '';

          // Ưu tiên khớp dạng "... : CODE" hoặc "... : CODE1, CODE2" ở cuối (an toàn khi tên SP cũng có dấu ":")
          const trailingCodeColon = rest.match(/^(.+?)\\s*:\\s*([A-Za-z0-9_-]{4,24}(?:\\s*[,;/|]\\s*[A-Za-z0-9_-]{4,24})*)\\s*$/);
          if (trailingCodeColon) {
            product = trailingCodeColon[1].trim();
            codePart = trailingCodeColon[2].trim();
          } else {
            // Nếu có ghi chú chứa dấu ":" ở sau mã (vd: "Chảo: GVWXL5VHAA (HSD: 31/12/2026)")
            const midCodeColon = rest.match(/^(.+?)\\s*:\\s*([A-Za-z0-9_-]{6,20})(?:\\s+[\\(\\[].*:\\s*.*[\\)\\]])$/);
            if (midCodeColon && isStrictVoucherToken(midCodeColon[2])) {
              product = midCodeColon[1].trim();
              codePart = midCodeColon[2].trim();
            } else {
              const lastColon = rest.lastIndexOf(':');
              product = rest.substring(0, lastColon).trim();
              codePart = rest.substring(lastColon + 1).trim();
            }
          }

          // Nếu vế trái trống hoặc chỉ là nhãn chung ("Mã", "Mã phiếu", "Code") thì dùng tiêu đề sản phẩm đang mở
          const prodNorm = boDauTiengViet(product);
          if (!product || /^(ma|ma phieu|ma pmh|code|voucher|pmh)(\\s*\\d+)?$/.test(prodNorm)) {
            const mNumLeft = product.match(/(\\d+)$/);
            if (mNumLeft && !voucherNum) voucherNum = mNumLeft[1];
            product = currentProduct || product || 'Phiếu mua hàng';
          }

          if (codePart) {
            pushItems(lineDate, voucherNum || pendingVoucherNum, product, codePart, originalLine, lineIsUsed, lineUsedTime);
            pendingVoucherNum = '';
            continue;
          }
        }

        // 7. Chiến lược B: Dòng chỉ gồm mã phiếu (hoặc "1. CODE", "- CODE") gắn với tiêu đề sản phẩm ở trên
        const standaloneMatch = rest.match(/^(?:(?:Mã(?:\\s*số|\\s*phiếu|\\s*PMH)?\\s*)?(\\d+)\\s*[.):\\-–—]\\s*|[•·\\-\\*➜➤►▶]+\\s*)?([A-Za-z0-9_-]{6,24})\\s*$/i);
        if (standaloneMatch && isStrictVoucherToken(standaloneMatch[2])) {
          const vNum = voucherNum || pendingVoucherNum || (standaloneMatch[1] ? standaloneMatch[1].trim() : '');
          pushItems(lineDate, vNum, currentProduct || 'Phiếu mua hàng', standaloneMatch[2].trim(), originalLine, lineIsUsed, lineUsedTime);
          pendingVoucherNum = '';
          continue;
        }

        // Kiểm tra nhìn trước: nếu dòng tiếp theo là mã phiếu đứng riêng -> dòng hiện tại là tên sản phẩm
        const nextLine = (i + 1 < rawLines.length) ? rawLines[i + 1] : '';
        if (nextLine && isStandaloneCodeLine(nextLine)) {
          currentProduct = rest;
          pendingVoucherNum = voucherNum;
          continue;
        }

        // 8. Chiến lược C: Phân tách bằng mũi tên / gạch đứng (➜, =>, ->, |)
        const arrowMatch = rest.match(/^(.+?)\\s*(?:➜|➤|=>|->|\\|)\\s*(.+)$/);
        if (arrowMatch && arrowMatch[1].trim() && arrowMatch[2].trim()) {
          pushItems(lineDate, voucherNum || pendingVoucherNum, arrowMatch[1].trim(), arrowMatch[2].trim(), originalLine, lineIsUsed, lineUsedTime);
          pendingVoucherNum = '';
          continue;
        }

        // 9. Chiến lược D: Phân tách bằng dấu gạch ngang có khoảng trắng (" - ", " – ", " — ") + mã ở cuối
        const dashMatch = rest.match(/^(.+?)\\s+[-–—]\\s+([A-Za-z0-9_-]{5,24}(?:\\s*[,;/]\\s*[A-Za-z0-9_-]{5,24})*)\\s*$/);
        if (dashMatch && splitMultiCodes(dashMatch[2]).every(t => isStrictVoucherToken(t))) {
          pushItems(lineDate, voucherNum || pendingVoucherNum, dashMatch[1].trim(), dashMatch[2].trim(), originalLine, lineIsUsed, lineUsedTime);
          pendingVoucherNum = '';
          continue;
        }

        // 10. Chiến lược E: Cách nhau bằng >= 2 khoảng trắng hoặc khoảng trắng + mã rõ ràng (>= 8 ký tự gồm cả chữ và số)
        const spaceCodeMatch = rest.match(/^(.+?)\\s{2,}([A-Za-z0-9_-]{6,24})\\s*$/)
          || rest.match(/^(.+?)\\s+([A-Z0-9]{8,20})\\s*$/);
        if (spaceCodeMatch && isStrictVoucherToken(spaceCodeMatch[2])) {
          pushItems(lineDate, voucherNum || pendingVoucherNum, spaceCodeMatch[1].trim(), spaceCodeMatch[2].trim(), originalLine, lineIsUsed, lineUsedTime);
          pendingVoucherNum = '';
          continue;
        }

        skippedLines++;
      }

      return { items, skippedLines, totalInputLines: rawLines.length };
    }

    /**
     * DÁN DỮ LIỆU THÔ VÀ LƯU LÊN FIREBASE CLOUD FIRESTORE (SHEET PMH)
     */
    function savePmhDataToFirebase(rawData, mode) {
      if (!rawData || typeof rawData !== 'string') {
        return Promise.reject(new Error('Dữ liệu trống hoặc không hợp lệ'));
      }

      const defDate = getDefaultSystemDate();
      const parsed = parsePmh1RawText(rawData);
      const parsedNewItems = parsed.items;

      if (parsedNewItems.length === 0) {
        return Promise.reject(new Error('Không nhận diện được phiếu mua hàng hợp lệ nào từ dữ liệu vừa dán'));
      }

      const buildFinal = (baseItems) => {
        const existingMap = new Map();
        if (mode !== 'overwrite') {
          (baseItems || []).forEach(it => {
            const normalizedItem = Object.assign({}, it, { date: normalizeDateStr(it.date) || defDate });
            existingMap.set(getSheet1DedupKey(normalizedItem), normalizedItem);
          });
        }

        let addedCount = 0;
        let duplicateCount = 0;
        parsedNewItems.forEach(it => {
          const key = getSheet1DedupKey(it);
          if (!existingMap.has(key)) {
            existingMap.set(key, Object.assign({}, it));
            addedCount++;
          } else {
            duplicateCount++;
          }
        });

        const finalItems = Array.from(existingMap.values());
        finalItems.forEach((it, idx) => {
          it.rowIndex = idx + 2;
          it.date = normalizeDateStr(it.date) || defDate;
        });

        let finalDates = sortDateStrings(Array.from(new Set(finalItems.map(i => i.date))));
        if (!finalDates.length && finalItems.length) {
          finalDates = [defDate];
        }
        const finalProducts = Array.from(new Set(finalItems.map(i => i.product))).sort();
        return {
          finalItems,
          finalDates,
          finalProducts,
          parsedCount: parsedNewItems.length,
          addedCount,
          duplicateCount,
          skippedLines: parsed.skippedLines
        };
      };

      const applyLocal = (r) => {
        // Chuyển sang "Tất cả các ngày" sau khi dán để hiển thị ĐẦY ĐỦ toàn bộ phiếu mới & cũ
        state.selectedDate = 'ALL';
        onDataLoaded({
          success: true,
          sheetName: '1841 - PHIẾU MUA HÀNG EVENT',
          dates: r.finalDates,
          products: r.finalProducts,
          items: r.finalItems,
          updatedAt: r._updatedAt || 0,
          rawItemsJson: r._rawItemsJson || ''
        });
        return r;
      };

      return waitForFirebaseDb().then(db => {
        if (!db) {
          return applyLocal(buildFinal(state.items));
        }
        // Gộp với bản MỚI NHẤT trên server trong transaction (không làm mất phiếu máy khác vừa đánh dấu)
        const ref = sheet1DocRef();
        return db.runTransaction(tx => tx.get(ref).then(doc => {
          const serverItems = doc.exists ? parseDocItems(doc.data()) : [];
          const r = buildFinal(serverItems);
          const nowTs = Date.now();
          const itemsJson = JSON.stringify(r.finalItems);
          r._updatedAt = nowTs;
          r._rawItemsJson = itemsJson;
          tx.set(ref, {
            sheetName: '1841 - PHIẾU MUA HÀNG EVENT',
            datesJson: JSON.stringify(r.finalDates),
            productsJson: JSON.stringify(r.finalProducts),
            itemsJson: itemsJson,
            updatedAt: nowTs
          }, { merge: true });
          return r;
        })).then(r => {
          syncMeta.sheet1.updatedAt = r._updatedAt || 0;
          syncMeta.sheet1.sig = (r._updatedAt || 0) + '|' + (r._rawItemsJson || '');
          return applyLocal(r);
        });
      });
    }

    /**
     * DÁN DỮ LIỆU THÔ VÀ LƯU LÊN FIREBASE CLOUD FIRESTORE (SHEET PMH2)
     */
    function savePmh2DataToFirebase(rawData, mode) {
      if (!rawData || typeof rawData !== 'string') {
        return Promise.reject(new Error('Dữ liệu trống hoặc không hợp lệ'));
      }

      const rawLines = rawData.split(/\\r?\\n/).map(l => l.trim()).filter(Boolean);
      const targetUsers = ['43751', '7721'];
      const parsedNewItems = [];

      let activeUser = null;
      let activeUserRaw = '';

      const pushPmh2Line = (userId, userRaw, pmhLine, lineIdx) => {
        const details = parsePmh2VoucherLineDetails(pmhLine);
        if (!details.isError && !details.pmhCode) return;
        parsedNewItems.push(normalizePmh2Item({
          id: 'pmh2_' + userId + '_' + (normCode(details.pmhCode) || (Date.now() + '_' + lineIdx)),
          sheetRowIndex: lineIdx + 2,
          userId: userId,
          userRaw: userRaw,
          rawText: pmhLine,
          pmhType: details.pmhType,
          pmhCode: details.pmhCode || 'N/A',
          isICT: details.isICT,
          isError: details.isError,
          statusText: details.statusText,
          isUsed: false,
          usedTime: ''
        }, parsedNewItems.length));
      };

      for (let i = 0; i < rawLines.length; i++) {
        const currentLine = rawLines[i];
        if (isPmh2SeparatorLine(currentLine)) {
          activeUser = null;
          activeUserRaw = '';
          continue;
        }

        const matchedUser = targetUsers.find(u => currentLine.includes(u));
        const isVoucher = isPmh2VoucherOrStatusLine(currentLine);

        if (matchedUser) {
          activeUser = matchedUser;
          if (isVoucher) {
            const mUserPart = currentLine.split(/➜|\\bPMH\\b|❌/i)[0].trim().replace(/[:\\-–—|]+$/, '').trim();
            activeUserRaw = mUserPart || (matchedUser === '43751' ? '43751 (Linh)' : '7721 (Hoa)');
            pushPmh2Line(matchedUser, activeUserRaw, currentLine, i);
          } else {
            activeUserRaw = currentLine;
          }
        } else if (isVoucher && activeUser) {
          // Hỗ trợ NHIỀU dòng PMH liên tiếp thuộc cùng 1 user (không break sau dòng đầu)
          pushPmh2Line(activeUser, activeUserRaw, currentLine, i);
        } else if (!isPmh2TimestampOnlyLine(currentLine)) {
          activeUser = null;
          activeUserRaw = '';
        }
      }

      if (parsedNewItems.length === 0) {
        return Promise.reject(new Error('Không tìm thấy phiếu mua hàng hợp lệ nào thuộc User 43751 hoặc 7721'));
      }

      const keyOf = (it, fallbackIdx) => {
        if (!it.isError && it.pmhCode && it.pmhCode !== 'N/A') {
          return 'code:' + normCode(it.pmhCode);
        }
        return 'err:' + (it.userId || '') + '|' + boDauTiengViet(it.rawText || '') + '|' + fallbackIdx;
      };

      const buildFinal = (baseItems) => {
        const existingMap = new Map();
        if (mode !== 'overwrite') {
          (baseItems || []).forEach((rawIt, idx) => {
            const it = normalizePmh2Item(rawIt, idx);
            existingMap.set(keyOf(it, idx), it);
          });
        }
        let addedCount = 0;
        let duplicateCount = 0;
        parsedNewItems.forEach((it, idx) => {
          const k = keyOf(it, 'new_' + idx);
          if (!existingMap.has(k)) {
            existingMap.set(k, Object.assign({}, it));
            addedCount++;
          } else {
            duplicateCount++;
          }
        });
        const finalItems = Array.from(existingMap.values()).map((it, idx) => normalizePmh2Item(it, idx));
        return {
          finalItems,
          parsedCount: parsedNewItems.length,
          addedCount,
          duplicateCount
        };
      };

      return waitForFirebaseDb().then(db => {
        if (!db) {
          const r = buildFinal(state.pmh2Items);
          state.pmh2Items = r.finalItems;
          updatePmh2CachedPayload(Date.now(), '');
          renderPmh2List();
          return r;
        }

        const ref = pmh2DocRef();
        return db.runTransaction(tx => tx.get(ref).then(doc => {
          const r = buildFinal(doc.exists ? parseDocItems(doc.data()) : []);
          const nowTs = Date.now();
          const itemsJson = JSON.stringify(r.finalItems);
          r._updatedAt = nowTs;
          r._rawItemsJson = itemsJson;
          tx.set(ref, { itemsJson: itemsJson, updatedAt: nowTs }, { merge: true });
          return r;
        })).then(r => {
          state.pmh2Items = r.finalItems;
          syncMeta.pmh2.updatedAt = r._updatedAt || 0;
          syncMeta.pmh2.sig = (r._updatedAt || 0) + '|' + (r._rawItemsJson || '');
          updatePmh2CachedPayload(r._updatedAt, r._rawItemsJson);
          renderPmh2List();
          return r;
        });
      });
    }

    /**
     * DÁN DỮ LIỆU THÔ VÀ LƯU LÊN FIREBASE CLOUD FIRESTORE (TAB GIỜ VÀNG GIÁ SỐC - GIỐNG 100% SHEET 1)
     */
    function saveGvgsDataToFirebase(rawData, mode) {
      if (!rawData || typeof rawData !== 'string') {
        return Promise.reject(new Error('Dữ liệu trống hoặc không hợp lệ'));
      }

      const defDate = getDefaultSystemDate();
      const parsed = parsePmh1RawText(rawData);
      const parsedNewItems = parsed.items;

      if (parsedNewItems.length === 0) {
        return Promise.reject(new Error('Không nhận diện được phiếu mua hàng hợp lệ nào từ dữ liệu vừa dán'));
      }

      const buildFinal = (baseItems) => {
        const existingMap = new Map();
        if (mode !== 'overwrite') {
          (baseItems || []).forEach(it => {
            const normalizedItem = Object.assign({}, it, { date: normalizeDateStr(it.date) || defDate });
            existingMap.set(getSheet1DedupKey(normalizedItem), normalizedItem);
          });
        }

        let addedCount = 0;
        let duplicateCount = 0;
        parsedNewItems.forEach(it => {
          const key = getSheet1DedupKey(it);
          if (!existingMap.has(key)) {
            existingMap.set(key, Object.assign({}, it));
            addedCount++;
          } else {
            duplicateCount++;
          }
        });

        const finalItems = Array.from(existingMap.values());
        finalItems.forEach((it, idx) => {
          it.rowIndex = idx + 2;
          it.date = normalizeDateStr(it.date) || defDate;
        });

        let finalDates = sortDateStrings(Array.from(new Set(finalItems.map(i => i.date))));
        if (!finalDates.length && finalItems.length) {
          finalDates = [defDate];
        }
        const finalProducts = Array.from(new Set(finalItems.map(i => i.product))).sort();
        return {
          finalItems,
          finalDates,
          finalProducts,
          parsedCount: parsedNewItems.length,
          addedCount,
          duplicateCount,
          skippedLines: parsed.skippedLines
        };
      };

      const applyLocal = (r) => {
        state.gvgsSelectedDate = 'ALL';
        onGvgsDataLoaded({
          success: true,
          sheetName: 'PHIẾU MUA HÀNG GIỜ VÀNG GIÁ SỐC',
          dates: r.finalDates,
          products: r.finalProducts,
          items: r.finalItems,
          updatedAt: r._updatedAt || 0,
          rawItemsJson: r._rawItemsJson || ''
        });
        return r;
      };

      return waitForFirebaseDb().then(db => {
        if (!db) {
          return applyLocal(buildFinal(state.gvgsItems));
        }

        const ref = gvgsDocRef();
        return db.runTransaction(tx => tx.get(ref).then(doc => {
          const serverItems = doc.exists ? parseDocItems(doc.data()) : [];
          const r = buildFinal(serverItems);
          const nowTs = Date.now();
          const itemsJson = JSON.stringify(r.finalItems);
          r._updatedAt = nowTs;
          r._rawItemsJson = itemsJson;
          tx.set(ref, {
            sheetName: 'PHIẾU MUA HÀNG GIỜ VÀNG GIÁ SỐC',
            datesJson: JSON.stringify(r.finalDates),
            productsJson: JSON.stringify(r.finalProducts),
            itemsJson: itemsJson,
            updatedAt: nowTs
          }, { merge: true });
          return r;
        })).then(r => {
          syncMeta.gvgs.updatedAt = r._updatedAt || 0;
          syncMeta.gvgs.sig = (r._updatedAt || 0) + '|' + (r._rawItemsJson || '');
          return applyLocal(r);
        });
      });
    }

    /**
     * DÁN DỮ LIỆU THÔ VÀ LƯU NGƯỢC VỀ GOOGLE SHEET (ĐÃ NGỪNG - CHỈ LƯU LÊN FIREBASE)
     */
    function savePmhDataToGoogleSheet(rawData, mode) {
      return Promise.resolve({ success: true });
    }

    /**
     * DÁN DỮ LIỆU THÔ VÀ LƯU NGƯỢC VỀ GOOGLE SHEET (ĐÃ NGỪNG - CHỈ LƯU LÊN FIREBASE)
     */
    function savePmh2DataToGoogleSheet(rawData, mode) {
      return Promise.resolve({ success: true });
    }

    function initPmh2Controls() {
      // 1. Chế độ xem: Song song / Sheet 1 / Giờ Vàng Giá Sốc / PMH2
      const appContainer = document.getElementById('appContainer');
      const cardSheet1 = document.getElementById('cardSheet1');
      const cardGvgs = document.getElementById('cardGvgs');
      const cardPmh2 = document.getElementById('cardPmh2');
      const modeBtns = document.querySelectorAll('.view-mode-btn');

      function updateViewModeButtons() {
        modeBtns.forEach(btn => {
          if (btn.dataset.mode === state.viewMode) {
            btn.classList.add('active');
          } else {
            btn.classList.remove('active');
          }
        });
      }

      /**
       * CẬP NHẬT GIAO DIỆN ẨN / HIỆN 3 TAB VÀ ĐIỀU PHỐI KHUNG LƯỚI
       */
      function updateTabVisibilityUI() {
        const isSheet1Visible = state.tabVisibility.sheet1 !== false;
        const isGvgsVisible = state.tabVisibility.gvgs !== false;
        const isPmh2Visible = !HIDE_PMH2_TAB && state.tabVisibility.pmh2 !== false;

        const parallelGrid = document.getElementById('parallelGrid');
        const allHiddenCard = document.getElementById('allTabsHiddenCard');
        const badgeHiddenSheet1 = document.getElementById('badgeHiddenSheet1');
        const badgeHiddenGvgs = document.getElementById('badgeHiddenGvgs');
        const badgeHiddenPmh2 = document.getElementById('badgeHiddenPmh2');
        const btnToggleVisSheet1 = document.getElementById('btnToggleVisSheet1');
        const btnToggleVisGvgs = document.getElementById('btnToggleVisGvgs');
        const btnToggleVisPmh2 = document.getElementById('btnToggleVisPmh2');
        const btnToggleVisBoth = document.getElementById('btnToggleVisBoth');

        // Cập nhật nhãn Đã ẩn trên nút mode
        if (badgeHiddenSheet1) badgeHiddenSheet1.style.display = isSheet1Visible ? 'none' : 'inline-block';
        if (badgeHiddenGvgs) badgeHiddenGvgs.style.display = isGvgsVisible ? 'none' : 'inline-block';
        if (badgeHiddenPmh2) badgeHiddenPmh2.style.display = isPmh2Visible ? 'none' : 'inline-block';

        // Cập nhật trạng thái nút toggle Tab 1 (Sheet 1)
        if (btnToggleVisSheet1) {
          btnToggleVisSheet1.className = 'btn-tab-vis ' + (isSheet1Visible ? 'is-visible' : 'is-hidden');
          btnToggleVisSheet1.innerHTML = isSheet1Visible 
            ? '<span class="vis-icon">👁️</span> <span class="vis-btn-full">Sheet 1: <strong class="vis-status">Hiện</strong></span><span class="vis-btn-short">S1: <strong class="vis-status">Hiện</strong></span>'
            : '<span class="vis-icon">🙈</span> <span class="vis-btn-full">Sheet 1: <strong class="vis-status">Đã ẩn</strong></span><span class="vis-btn-short">S1: <strong class="vis-status">Ẩn</strong></span>';
        }

        // Cập nhật trạng thái nút toggle Tab Giờ Vàng Giá Sốc
        if (btnToggleVisGvgs) {
          btnToggleVisGvgs.className = 'btn-tab-vis ' + (isGvgsVisible ? 'is-visible' : 'is-hidden');
          btnToggleVisGvgs.innerHTML = isGvgsVisible 
            ? '<span class="vis-icon">👁️</span> <span class="vis-btn-full">Giờ Vàng: <strong class="vis-status">Hiện</strong></span><span class="vis-btn-short">GV: <strong class="vis-status">Hiện</strong></span>'
            : '<span class="vis-icon">🙈</span> <span class="vis-btn-full">Giờ Vàng: <strong class="vis-status">Đã ẩn</strong></span><span class="vis-btn-short">GV: <strong class="vis-status">Ẩn</strong></span>';
        }

        // Cập nhật trạng thái nút toggle Tab PMH2
        if (btnToggleVisPmh2) {
          btnToggleVisPmh2.className = 'btn-tab-vis ' + (isPmh2Visible ? 'is-visible' : 'is-hidden');
          btnToggleVisPmh2.innerHTML = isPmh2Visible 
            ? '<span class="vis-icon">👁️</span> <span class="vis-btn-full">PMH2: <strong class="vis-status">Hiện</strong></span><span class="vis-btn-short">P2: <strong class="vis-status">Hiện</strong></span>'
            : '<span class="vis-icon">🙈</span> <span class="vis-btn-full">PMH2: <strong class="vis-status">Đã ẩn</strong></span><span class="vis-btn-short">P2: <strong class="vis-status">Ẩn</strong></span>';
        }

        // Cập nhật nút Ẩn/Hiện Tất Cả Tab
        const activeTabCountLabel = HIDE_PMH2_TAB ? '2' : '3';
        const allHidden = !isSheet1Visible && !isGvgsVisible && !isPmh2Visible;
        if (btnToggleVisBoth) {
          btnToggleVisBoth.className = 'btn-tab-vis btn-vis-all ' + (allHidden ? 'is-hidden' : '');
          btnToggleVisBoth.innerHTML = allHidden
            ? \`<span class="vis-icon">⚡</span> <span class="vis-btn-full">Hiện Cả \${activeTabCountLabel} Tab</span><span class="vis-btn-short">Hiện \${activeTabCountLabel}</span>\`
            : \`<span class="vis-icon">🔒</span> <span class="vis-btn-full">Ẩn Cả \${activeTabCountLabel} Tab</span><span class="vis-btn-short">Ẩn \${activeTabCountLabel}</span>\`;
        }

        // Trường hợp cả 3 bảng đều bị ẩn trên toàn hệ thống
        if (allHidden) {
          if (cardSheet1) cardSheet1.style.display = 'none';
          if (cardGvgs) cardGvgs.style.display = 'none';
          if (cardPmh2) cardPmh2.style.display = 'none';
          if (parallelGrid) parallelGrid.style.display = 'none';
          if (allHiddenCard) allHiddenCard.style.display = 'block';
          return;
        }

        if (allHiddenCard) allHiddenCard.style.display = 'none';
        if (parallelGrid) parallelGrid.style.display = 'grid';

        const visibleCount = (isSheet1Visible ? 1 : 0) + (isGvgsVisible ? 1 : 0) + (isPmh2Visible ? 1 : 0);

        // Điều phối hiển thị theo viewMode và trạng thái ẩn/hiện
        if (state.viewMode === 'parallel') {
          if (cardSheet1) cardSheet1.style.display = isSheet1Visible ? 'block' : 'none';
          if (cardGvgs) cardGvgs.style.display = isGvgsVisible ? 'block' : 'none';
          if (cardPmh2) cardPmh2.style.display = isPmh2Visible ? 'block' : 'none';

          if (visibleCount === 3) {
            if (appContainer) appContainer.className = 'app-container mode-parallel mode-three-cols';
            if (parallelGrid) {
              parallelGrid.classList.remove('single-col');
              parallelGrid.classList.add('three-cols');
            }
          } else if (visibleCount === 2) {
            if (appContainer) appContainer.className = 'app-container mode-parallel';
            if (parallelGrid) {
              parallelGrid.classList.remove('single-col', 'three-cols');
            }
          } else {
            if (appContainer) appContainer.className = 'app-container mode-parallel';
            if (parallelGrid) {
              parallelGrid.classList.remove('three-cols');
              parallelGrid.classList.add('single-col');
            }
          }
        } else {
          // Chế độ xem 1 bảng đơn lẻ ('sheet1' | 'gvgs' | 'pmh2')
          const visMap = { sheet1: isSheet1Visible, gvgs: isGvgsVisible, pmh2: isPmh2Visible };
          if (!visMap[state.viewMode]) {
            const firstVisible = ['sheet1', 'gvgs', 'pmh2'].find(k => visMap[k]);
            if (firstVisible) {
              state.viewMode = firstVisible;
              updateViewModeButtons();
            }
          }
          if (appContainer) appContainer.className = 'app-container';
          if (cardSheet1) cardSheet1.style.display = (state.viewMode === 'sheet1' && isSheet1Visible) ? 'block' : 'none';
          if (cardGvgs) cardGvgs.style.display = (state.viewMode === 'gvgs' && isGvgsVisible) ? 'block' : 'none';
          if (cardPmh2) cardPmh2.style.display = (state.viewMode === 'pmh2' && isPmh2Visible) ? 'block' : 'none';
          if (parallelGrid) {
            parallelGrid.classList.remove('three-cols');
            parallelGrid.classList.add('single-col');
          }
        }
      }

      /**
       * PHÁT TÍN HIỆU ĐỒNG BỘ ẨN/HIỆN ĐẾN MỌI TRÌNH DUYỆT (REALTIME & PERSISTENT)
       */
      function broadcastTabVisibility(sheet1, pmh2, gvgs) {
        const payload = {
          action: 'setTabVisibility',
          sheet1: !!sheet1,
          pmh2: !!pmh2,
          gvgs: gvgs !== undefined ? !!gvgs : true,
          senderId: state.clientId,
          timestamp: Date.now()
        };
        const payloadStr = JSON.stringify(payload);

        // 1. Kênh MQTT (Realtime giữa các máy khác nhau) với retain: true
        try {
          if (window.mqttClient && window.mqttClient.connected) {
            window.mqttClient.publish(VISIBILITY_TOPIC, payloadStr, { retain: true, qos: 0 });
            window.mqttClient.publish(REALTIME_TOPIC, payloadStr);
          }
        } catch (e) {}

        // 2. Kênh BroadcastChannel (Cùng trình duyệt giữa các tab)
        try {
          if (window.broadcastChannel) {
            window.broadcastChannel.postMessage(payload);
          }
        } catch (e) {}

        // 3. Kênh LocalStorage storage event
        try {
          localStorage.setItem('pmh_sync_cross_tab', JSON.stringify({ ...payload, _t: Date.now() }));
        } catch (e) {}
      }

      function saveTabVisibilityToGoogleSheet(sheet1, pmh2, gvgs) {
        // Đã đồng bộ trực tiếp qua Firebase Cloud Firestore, không lưu về Google Sheet
        return;
      }

      /**
       * ĐẶT TRẠNG THÁI ẨN/HIỆN VÀ GỬI LỆNH ĐỒNG BỘ
       */
      function setTabVisibility(sheet1, pmh2, gvgs, isRemote = false) {
        const prevS1 = state.tabVisibility.sheet1 !== false;
        const prevP2 = !HIDE_PMH2_TAB && state.tabVisibility.pmh2 !== false;
        const prevG1 = state.tabVisibility.gvgs !== false;

        const s1 = (sheet1 !== undefined) ? !!sheet1 : prevS1;
        const p2 = HIDE_PMH2_TAB ? false : ((pmh2 !== undefined) ? !!pmh2 : prevP2);
        const g1 = (gvgs !== undefined) ? !!gvgs : prevG1;

        state.tabVisibility.sheet1 = s1;
        state.tabVisibility.pmh2 = p2;
        state.tabVisibility.gvgs = g1;

        try {
          localStorage.setItem('pmh_tab_visibility', JSON.stringify({
            sheet1: s1,
            pmh2: p2,
            gvgs: g1,
            _t: Date.now()
          }));
        } catch (e) {}

        updateTabVisibilityUI();

        if (!isRemote) {
          if (firebaseDb) {
            firebaseDb.collection('pmh_system').doc(STORE_DOC_PREFIX + '_config').set({
              tabVisibility: { sheet1: s1, pmh2: p2, gvgs: g1 },
              updatedAt: Date.now()
            }, { merge: true }).catch(() => {});
          }
          broadcastTabVisibility(s1, p2, g1);
          saveTabVisibilityToGoogleSheet(s1, p2, g1);

          let toastMsg = '';
          if (!s1 && !p2 && !g1) {
            toastMsg = HIDE_PMH2_TAB
              ? '🔒 Đã ẨN CẢ 2 BẢNG trên tất cả trình duyệt!'
              : '🔒 Đã ẨN CẢ 3 BẢNG trên tất cả trình duyệt!';
          } else if (prevS1 && !s1) {
            toastMsg = '🙈 Đã ẨN Bảng Sheet 1 trên tất cả trình duyệt!';
          } else if (prevG1 && !g1) {
            toastMsg = '🙈 Đã ẨN Bảng Giờ Vàng Giá Sốc trên tất cả trình duyệt!';
          } else if (prevP2 && !p2) {
            toastMsg = '🙈 Đã ẨN Bảng PMH2 trên tất cả trình duyệt!';
          } else {
            toastMsg = '👁️ Đã HIỆN LẠI bảng trên tất cả trình duyệt!';
          }
          showToast(toastMsg, false, true);
        }
      }

      window.setTabVisibility = setTabVisibility;
      window.updateTabVisibilityUI = updateTabVisibilityUI;

      // Xử lý chuyển đổi chế độ xem
      modeBtns.forEach(btn => {
        btn.addEventListener('click', () => {
          const mode = btn.dataset.mode;
          if (mode === 'sheet1' && state.tabVisibility.sheet1 === false) {
            showToast('⚠️ Bảng Sheet 1 hiện đang bị ẩn trên tất cả trình duyệt!', true);
            return;
          }
          if (mode === 'gvgs' && state.tabVisibility.gvgs === false) {
            showToast('⚠️ Bảng Giờ Vàng Giá Sốc hiện đang bị ẩn trên tất cả trình duyệt!', true);
            return;
          }
          if (mode === 'pmh2' && state.tabVisibility.pmh2 === false) {
            showToast('⚠️ Bảng PMH2 hiện đang bị ẩn trên tất cả trình duyệt!', true);
            return;
          }
          state.viewMode = mode;
          updateViewModeButtons();
          updateTabVisibilityUI();
          if (typeof window !== 'undefined' && window.innerWidth <= 768 && window.scrollY > 100 && typeof window.scrollTo === 'function') {
            window.scrollTo({ top: 0, behavior: 'smooth' });
          }
        });
      });

      // Lắng nghe sự kiện click các nút điều khiển Ẩn/Hiện Tab
      const btnToggleVisSheet1 = document.getElementById('btnToggleVisSheet1');
      const btnToggleVisGvgs = document.getElementById('btnToggleVisGvgs');
      const btnToggleVisPmh2 = document.getElementById('btnToggleVisPmh2');
      const btnToggleVisBoth = document.getElementById('btnToggleVisBoth');
      const btnRestoreSheet1 = document.getElementById('btnRestoreSheet1');
      const btnRestoreGvgs = document.getElementById('btnRestoreGvgs');
      const btnRestorePmh2 = document.getElementById('btnRestorePmh2');
      const btnRestoreBoth = document.getElementById('btnRestoreBoth');

      if (btnToggleVisSheet1) {
        btnToggleVisSheet1.addEventListener('click', () => {
          setTabVisibility(!state.tabVisibility.sheet1, state.tabVisibility.pmh2, state.tabVisibility.gvgs);
        });
      }

      if (btnToggleVisGvgs) {
        btnToggleVisGvgs.addEventListener('click', () => {
          setTabVisibility(state.tabVisibility.sheet1, state.tabVisibility.pmh2, !state.tabVisibility.gvgs);
        });
      }

      if (btnToggleVisPmh2) {
        btnToggleVisPmh2.addEventListener('click', () => {
          setTabVisibility(state.tabVisibility.sheet1, !state.tabVisibility.pmh2, state.tabVisibility.gvgs);
        });
      }

      if (btnToggleVisBoth) {
        btnToggleVisBoth.addEventListener('click', () => {
          const allHidden = !state.tabVisibility.sheet1 && !state.tabVisibility.gvgs && (HIDE_PMH2_TAB || !state.tabVisibility.pmh2);
          if (allHidden) {
            setTabVisibility(true, !HIDE_PMH2_TAB, true);
          } else {
            setTabVisibility(false, false, false);
          }
        });
      }

      if (btnRestoreSheet1) {
        btnRestoreSheet1.addEventListener('click', () => {
          setTabVisibility(true, state.tabVisibility.pmh2, state.tabVisibility.gvgs);
        });
      }

      if (btnRestoreGvgs) {
        btnRestoreGvgs.addEventListener('click', () => {
          setTabVisibility(state.tabVisibility.sheet1, state.tabVisibility.pmh2, true);
        });
      }

      if (btnRestorePmh2) {
        btnRestorePmh2.addEventListener('click', () => {
          setTabVisibility(state.tabVisibility.sheet1, !HIDE_PMH2_TAB, state.tabVisibility.gvgs);
        });
      }

      if (btnRestoreBoth) {
        btnRestoreBoth.addEventListener('click', () => {
          setTabVisibility(true, !HIDE_PMH2_TAB, true);
        });
      }

      // Khởi chạy đồng bộ nút tab active & giao diện ẩn/hiện ban đầu (tự chọn 1 tab gọn trên Mobile)
      updateViewModeButtons();
      updateTabVisibilityUI();

      // Truy vấn trạng thái ẩn/hiện từ Google Sheet Web App (Chỉ chạy khi không có Firebase)
      if (!firebaseDb && CONFIG.webAppUrl) {
        fetch(\`\${CONFIG.webAppUrl}?action=getTabVisibility&_=\${Date.now()}\`)
          .then(r => r.json())
          .then(res => {
            if (res && res.success && res.visibility) {
              const s1 = res.visibility.sheet1 !== false;
              const p2 = res.visibility.pmh2 !== false;
              const g1 = res.visibility.gvgs !== false;
              if (state.tabVisibility.sheet1 !== s1 || state.tabVisibility.pmh2 !== p2 || state.tabVisibility.gvgs !== g1) {
                setTabVisibility(s1, p2, g1, true);
              }
            }
          })
          .catch(() => {});
      }

      // 2. Nút Ẩn/Hiện Ô Dán Dữ Liệu PMH2 (Collapsible Drawer)
      const btnToggleDrawer = document.getElementById('btnToggleDrawerPmh2');
      const drawerPaste = document.getElementById('drawerPastePmh2');
      const btnCloseDrawer = document.getElementById('btnCloseDrawerPmh2');
      const btnClearText = document.getElementById('btnClearTextPmh2');
      const txtPaste = document.getElementById('txtPastePmh2');
      const btnSaveToSheet = document.getElementById('btnSaveToSheetPmh2');
      const saveBtnText = document.getElementById('saveBtnTextPmh2');
      const drawerStatusMsg = document.getElementById('drawerStatusMsg');
      const btnRefreshPmh2 = document.getElementById('btnRefreshPmh2');

      function closePmh2Drawer() {
        state.pmh2DrawerOpen = false;
        if (drawerPaste) drawerPaste.style.display = 'none';
        if (btnToggleDrawer) {
          btnToggleDrawer.classList.remove('active');
          btnToggleDrawer.setAttribute('aria-expanded', 'false');
        }
      }

      function openPmh2Drawer() {
        state.pmh2DrawerOpen = true;
        if (drawerPaste) drawerPaste.style.display = 'block';
        if (btnToggleDrawer) {
          btnToggleDrawer.classList.add('active');
          btnToggleDrawer.setAttribute('aria-expanded', 'true');
        }
        if (txtPaste) {
          setTimeout(() => txtPaste.focus(), 60);
        }
      }

      if (btnToggleDrawer && drawerPaste) {
        btnToggleDrawer.addEventListener('click', () => {
          if (state.pmh2DrawerOpen) {
            closePmh2Drawer();
          } else {
            openPmh2Drawer();
          }
        });
      }

      if (btnCloseDrawer) {
        btnCloseDrawer.addEventListener('click', () => {
          closePmh2Drawer();
        });
      }

      if (btnClearText && txtPaste) {
        btnClearText.addEventListener('click', () => {
          txtPaste.value = '';
          if (drawerStatusMsg) drawerStatusMsg.style.display = 'none';
          txtPaste.focus();
        });
      }

      if (btnRefreshPmh2) {
        btnRefreshPmh2.addEventListener('click', () => {
          btnRefreshPmh2.style.transition = 'transform 0.4s cubic-bezier(0.4, 0, 0.2, 1)';
          btnRefreshPmh2.style.transform = 'rotate(360deg)';
          setTimeout(() => {
            window.location.reload();
          }, 150);
        });
      }

      let isSavingPmh2 = false;

      /**
       * Tự động lọc dữ liệu thô: CHỈ GIỮ LẠI các khối dòng thuộc User 43751 & 7721
       * Loại bỏ các dòng của user khác (12241, 161987,...) và các dòng lẻ loi
       */
      function filterPmh2RawDataForTargetUsers(rawData) {
        if (!rawData || typeof rawData !== 'string') return '';
        const targetUsers = ['43751', '7721'];
        const lines = rawData.split(/\\r?\\n/).map(l => l.trimEnd());
        const resultLines = [];

        for (let i = 0; i < lines.length; i++) {
          const trimmed = lines[i].trim();
          if (!trimmed) continue;

          const isVoucher = isPmh2VoucherOrStatusLine(trimmed);
          const isSep = isPmh2SeparatorLine(trimmed);

          // Kiểm tra dòng định danh User mục tiêu (43751 hoặc 7721)
          const matchedUser = targetUsers.find(u => trimmed.includes(u));

          // Hỗ trợ cả trường hợp User + PMH nằm trên cùng 1 dòng (vd: CMA_LINH_43751_TC ➜ PMH MM200 : CODE)
          if (matchedUser && isVoucher && !isSep) {
            resultLines.push(trimmed);
            continue;
          }

          if (matchedUser && !isVoucher && !isSep) {
            resultLines.push(trimmed);

            let j = i + 1;
            while (j < lines.length) {
              const nextTrimmed = lines[j].trim();
              if (!nextTrimmed) {
                j++;
                continue;
              }

              const nextIsVoucher = isPmh2VoucherOrStatusLine(nextTrimmed);
              const nextIsSep = isPmh2SeparatorLine(nextTrimmed);
              const nextIsTime = isPmh2TimestampOnlyLine(nextTrimmed);
              const nextIsTargetUser = targetUsers.some(u => nextTrimmed.includes(u)) && !nextIsVoucher && !nextIsSep;

              // Nếu gặp User khác hoặc User mục tiêu tiếp theo -> dừng khối hiện tại (nhưng không dừng vì dòng giờ/ngày)
              if (nextIsTargetUser || (!nextIsVoucher && !nextIsSep && !nextIsTime)) {
                break;
              }

              if (nextIsVoucher) {
                resultLines.push(nextTrimmed);
                j++;
              } else if (nextIsSep) {
                resultLines.push(nextTrimmed);
                j++;
                break;
              } else {
                j++;
              }
            }
            i = j - 1;
          }
        }

        return resultLines.join('\\n').trim();
      }

      function executeSavePmh2(rawText, isAuto = false) {
        if (isSavingPmh2) return;
        const text = (rawText || '').trim();
        if (!text) {
          if (!isAuto && drawerStatusMsg) {
            drawerStatusMsg.className = 'drawer-status-msg error';
            drawerStatusMsg.textContent = '⚠️ Vui lòng dán nội dung phiếu trước khi lưu!';
            drawerStatusMsg.style.display = 'block';
            if (txtPaste) txtPaste.focus();
          }
          return;
        }

        // TỰ ĐỘNG LỌC CHỈ GIỮ LẠI CÁC DÒNG THUỘC USER 43751 & 7721
        const filteredText = filterPmh2RawDataForTargetUsers(text);
        if (!filteredText) {
          if (isAuto) {
            if (txtPaste) txtPaste.value = '';
            closePmh2Drawer();
            showToast('⚠️ Không tìm thấy phiếu nào thuộc User 43751 hoặc 7721! Đã bỏ qua để tránh lưu dữ liệu dư thừa.', true);
          } else {
            if (drawerStatusMsg) {
              drawerStatusMsg.className = 'drawer-status-msg error';
              drawerStatusMsg.style.background = '#fef2f2';
              drawerStatusMsg.style.color = '#b91c1c';
              drawerStatusMsg.style.border = '1px solid #fecaca';
              drawerStatusMsg.textContent = '⚠️ Không tìm thấy dòng phiếu nào thuộc User 43751 hoặc 7721 trong dữ liệu vừa dán!';
              drawerStatusMsg.style.display = 'block';
            }
          }
          return;
        }

        const modeRadio = document.querySelector('input[name="pmh2SaveMode"]:checked');
        const saveMode = modeRadio ? modeRadio.value : 'append';

        isSavingPmh2 = true;
        if (btnSaveToSheet) btnSaveToSheet.disabled = true;
        if (saveBtnText) saveBtnText.textContent = 'Đang lưu lên Firebase...';

        // Đếm số dòng đã lọc
        const filteredLinesCount = filteredText.split('\\n').filter(l => l.trim()).length;

        if (isAuto) {
          // Tự động đóng khung ngay sau khi dán dữ liệu vào ô
          closePmh2Drawer();
          if (txtPaste) txtPaste.value = '';
          showToast(\`⚡ Đã tự động lọc \${filteredLinesCount} dòng (User 43751 & 7721)! Đang lưu lên Firebase...\`, false, true);
        } else {
          if (drawerStatusMsg) {
            drawerStatusMsg.className = 'drawer-status-msg';
            drawerStatusMsg.style.background = '#e0f2fe';
            drawerStatusMsg.style.color = '#0369a1';
            drawerStatusMsg.style.border = '1px solid #bae6fd';
            drawerStatusMsg.textContent = \`⏳ Đã lọc \${filteredLinesCount} dòng (User 43751 & 7721). Đang lưu lên Firebase...\`;
            drawerStatusMsg.style.display = 'block';
          }
        }

        savePmh2DataToFirebase(filteredText, saveMode)
          .then((result) => {
            isSavingPmh2 = false;
            if (btnSaveToSheet) btnSaveToSheet.disabled = false;
            if (saveBtnText) saveBtnText.textContent = 'Lưu Dữ Liệu Phiếu Mua Hàng PMH2';

            // Phát tín hiệu đồng bộ reload PMH2 đến mọi trình duyệt khác
            if (typeof broadcastPmh2Reload === 'function') {
              broadcastPmh2Reload();
            }

            const totalNow = result && result.finalItems ? result.finalItems.length : state.pmh2Items.length;
            const addedCount = result && typeof result.addedCount === 'number' ? result.addedCount : filteredLinesCount;
            const dupCount = result && result.duplicateCount ? result.duplicateCount : 0;
            const summaryText = dupCount > 0
              ? \`✅ Đã lưu \${addedCount} phiếu PMH2 mới (bỏ qua \${dupCount} mã trùng) • Tổng: \${totalNow} phiếu!\`
              : \`✅ Đã lưu thành công \${addedCount} phiếu PMH2 (User 43751 & 7721) • Tổng: \${totalNow} phiếu!\`;

            if (isAuto) {
              showToast(summaryText, false, true);
            } else {
              if (drawerStatusMsg) {
                drawerStatusMsg.className = 'drawer-status-msg success';
                drawerStatusMsg.style.display = 'block';
                drawerStatusMsg.textContent = summaryText + ' Tự động đóng khung...';
              }
              if (txtPaste) txtPaste.value = '';
              setTimeout(() => {
                closePmh2Drawer();
              }, 1200);
            }
          })
          .catch((err) => {
            isSavingPmh2 = false;
            if (btnSaveToSheet) btnSaveToSheet.disabled = false;
            if (saveBtnText) saveBtnText.textContent = 'Lưu Dữ Liệu Phiếu Mua Hàng PMH2';
            showToast('❌ Lỗi khi lưu: ' + (err.message || err), false, true);
            if (!isAuto && drawerStatusMsg) {
              drawerStatusMsg.className = 'drawer-status-msg error';
              drawerStatusMsg.style.display = 'block';
              drawerStatusMsg.textContent = '❌ Lỗi khi lưu: ' + (err.message || err);
            }
          });
      }

      // LẮNG NGHE SỰ KIỆN DÁN (PASTE) VÀO Ô DỮ LIỆU
      let pmh2PasteHandled = false;
      if (txtPaste) {
        txtPaste.addEventListener('paste', (e) => {
          pmh2PasteHandled = true;
          let pastedData = '';
          if (e.clipboardData && e.clipboardData.getData) {
            pastedData = e.clipboardData.getData('text/plain') || e.clipboardData.getData('text');
          }
          setTimeout(() => {
            const textToSave = (pastedData && pastedData.trim()) ? pastedData.trim() : (txtPaste.value ? txtPaste.value.trim() : '');
            pmh2PasteHandled = false;
            if (textToSave) {
              executeSavePmh2(textToSave, true);
            }
          }, 60);
        });

        // Bổ sung hỗ trợ dán trên thiết bị di động (chỉ tự động lưu khi là thao tác dán)
        txtPaste.addEventListener('input', (e) => {
          if (isSavingPmh2 || pmh2PasteHandled) return;
          if (e.inputType === 'insertFromPaste') {
            const textToSave = txtPaste.value.trim();
            if (textToSave) {
              setTimeout(() => {
                executeSavePmh2(textToSave, true);
              }, 60);
            }
          }
        });
      }

      // Xử lý nút bấm thủ công Lưu Ngược Về Sheet "PMH2"
      if (btnSaveToSheet && txtPaste) {
        btnSaveToSheet.addEventListener('click', () => {
          const rawText = txtPaste.value.trim();
          executeSavePmh2(rawText, false);
        });
      }

      // 3. Lọc User PMH2
      const userPills = document.querySelectorAll('#pmh2UserFilterRow .user-pill');
      userPills.forEach(pill => {
        pill.addEventListener('click', () => {
          userPills.forEach(p => p.classList.remove('active'));
          pill.classList.add('active');
          state.pmh2FilterUser = pill.dataset.user;
          renderPmh2List();
        });
      });

      // 4. Lọc Loại PMH2 (ICT vs MM)
      const typePills = document.querySelectorAll('#pmh2TypeFilterRow .type-pill');
      typePills.forEach(pill => {
        pill.addEventListener('click', () => {
          typePills.forEach(p => p.classList.remove('active'));
          pill.classList.add('active');
          state.pmh2FilterType = pill.dataset.type;
          renderPmh2List();
        });
      });

      // 5. Lọc Trạng Thái PMH2 (Tất cả / Khả dụng / Đã dùng / Lỗi)
      const statusPills = document.querySelectorAll('#pmh2StatusFilterRow .status-pill');
      statusPills.forEach(pill => {
        pill.addEventListener('click', () => {
          statusPills.forEach(p => p.classList.remove('active'));
          pill.classList.add('active');
          state.pmh2StatusFilter = pill.dataset.status;
          renderPmh2List();
        });
      });

      // 6. Ô tìm kiếm PMH2
      const searchInput = document.getElementById('searchPmh2Input');
      const btnClear = document.getElementById('btnClearSearchPmh2');
      if (searchInput) {
        searchInput.addEventListener('input', (e) => {
          state.pmh2Search = e.target.value;
          renderPmh2List();
        });
      }
      if (btnClear && searchInput) {
        btnClear.addEventListener('click', () => {
          searchInput.value = '';
          state.pmh2Search = '';
          renderPmh2List();
        });
      }
    }

    /**
     * KHỞI TẠO BỘ ĐIỀU KHIỂN DRAWER DÁN DỮ LIỆU BẢNG 1 (SHEET PMH)
     */
    function initPmh1Controls() {
      const btnToggleDrawer = document.getElementById('btnToggleDrawerPmh1');
      const drawerPaste = document.getElementById('drawerPastePmh1');
      const btnCloseDrawer = document.getElementById('btnCloseDrawerPmh1');
      const btnClearText = document.getElementById('btnClearTextPmh1');
      const txtPaste = document.getElementById('txtPastePmh1');
      const btnSaveToSheet = document.getElementById('btnSaveToSheetPmh1');
      const saveBtnText = document.getElementById('saveBtnTextPmh1');
      const drawerStatusMsg = document.getElementById('drawerStatusMsgPmh1');
      const btnRefreshPmh1 = document.getElementById('btnRefreshPmh1');

      let isSavingPmh1 = false;

      function closePmh1Drawer() {
        state.pmh1DrawerOpen = false;
        if (drawerPaste) drawerPaste.style.display = 'none';
        if (btnToggleDrawer) {
          btnToggleDrawer.classList.remove('active');
          btnToggleDrawer.setAttribute('aria-expanded', 'false');
        }
      }

      function openPmh1Drawer() {
        state.pmh1DrawerOpen = true;
        if (drawerPaste) drawerPaste.style.display = 'block';
        if (btnToggleDrawer) {
          btnToggleDrawer.classList.add('active');
          btnToggleDrawer.setAttribute('aria-expanded', 'true');
        }
        if (txtPaste) {
          setTimeout(() => txtPaste.focus(), 60);
        }
      }

      if (btnToggleDrawer && drawerPaste) {
        btnToggleDrawer.addEventListener('click', () => {
          if (state.pmh1DrawerOpen) {
            closePmh1Drawer();
          } else {
            openPmh1Drawer();
          }
        });
      }

      if (btnCloseDrawer) {
        btnCloseDrawer.addEventListener('click', () => {
          closePmh1Drawer();
        });
      }

      if (btnClearText && txtPaste) {
        btnClearText.addEventListener('click', () => {
          txtPaste.value = '';
          if (drawerStatusMsg) drawerStatusMsg.style.display = 'none';
          txtPaste.focus();
        });
      }

      if (btnRefreshPmh1) {
        btnRefreshPmh1.addEventListener('click', () => {
          btnRefreshPmh1.style.transition = 'transform 0.4s cubic-bezier(0.4, 0, 0.2, 1)';
          btnRefreshPmh1.style.transform = 'rotate(360deg)';
          setTimeout(() => {
            window.location.reload();
          }, 150);
        });
      }

      function executeSavePmh1(rawText, isAuto = false) {
        if (isSavingPmh1) return;
        const text = (rawText || '').trim();
        if (!text) {
          if (!isAuto && drawerStatusMsg) {
            drawerStatusMsg.className = 'drawer-status-msg error';
            drawerStatusMsg.textContent = '⚠️ Vui lòng dán nội dung phiếu trước khi lưu!';
            drawerStatusMsg.style.display = 'block';
            if (txtPaste) txtPaste.focus();
          }
          return;
        }

        const modeRadio = document.querySelector('input[name="pmh1SaveMode"]:checked');
        const saveMode = modeRadio ? modeRadio.value : 'append';

        isSavingPmh1 = true;
        if (btnSaveToSheet) btnSaveToSheet.disabled = true;
        if (saveBtnText) saveBtnText.textContent = 'Đang lưu lên Firebase...';

        const linesCount = text.split('\\n').filter(l => l.trim()).length;

        if (isAuto) {
          closePmh1Drawer();
          if (txtPaste) txtPaste.value = '';
          showToast(\`⚡ Đang lưu \${linesCount} dòng lên Firebase...\`, false, true);
        } else {
          if (drawerStatusMsg) {
            drawerStatusMsg.className = 'drawer-status-msg';
            drawerStatusMsg.style.background = '#fff7ed';
            drawerStatusMsg.style.color = '#c2410c';
            drawerStatusMsg.style.border = '1px solid #fed7aa';
            drawerStatusMsg.textContent = \`⏳ Đang lưu \${linesCount} dòng lên Firebase...\`;
            drawerStatusMsg.style.display = 'block';
          }
        }

        savePmhDataToFirebase(text, saveMode)
          .then((result) => {
            isSavingPmh1 = false;
            if (btnSaveToSheet) btnSaveToSheet.disabled = false;
            if (saveBtnText) saveBtnText.textContent = 'Lưu Dữ Liệu Phiếu Mua Hàng';

            // Phát tín hiệu đồng bộ reload Sheet PMH đến mọi trình duyệt khác
            if (typeof broadcastPmh1Reload === 'function') {
              broadcastPmh1Reload();
            }

            const totalNow = result && result.finalItems ? result.finalItems.length : state.items.length;
            const addedCount = result && typeof result.addedCount === 'number' ? result.addedCount : linesCount;
            const dupCount = result && result.duplicateCount ? result.duplicateCount : 0;
            const summaryText = dupCount > 0
              ? \`✅ Đã lưu \${addedCount} phiếu mới (bỏ qua \${dupCount} mã trùng) • Tổng: \${totalNow} phiếu!\`
              : \`✅ Đã lưu thành công \${addedCount} phiếu lên Firebase • Tổng: \${totalNow} phiếu!\`;

            if (isAuto) {
              showToast(summaryText, false, true);
            } else {
              if (drawerStatusMsg) {
                drawerStatusMsg.className = 'drawer-status-msg success';
                drawerStatusMsg.style.display = 'block';
                drawerStatusMsg.textContent = summaryText + ' Tự động đóng khung...';
              }
              if (txtPaste) txtPaste.value = '';
              setTimeout(() => {
                closePmh1Drawer();
              }, 1200);
            }
          })
          .catch((err) => {
            isSavingPmh1 = false;
            if (btnSaveToSheet) btnSaveToSheet.disabled = false;
            if (saveBtnText) saveBtnText.textContent = 'Lưu Dữ Liệu Phiếu Mua Hàng';
            showToast('❌ Lỗi khi lưu: ' + (err.message || err), false, true);
            if (!isAuto && drawerStatusMsg) {
              drawerStatusMsg.className = 'drawer-status-msg error';
              drawerStatusMsg.style.display = 'block';
              drawerStatusMsg.textContent = '❌ Lỗi khi lưu: ' + (err.message || err);
            }
          });
      }

      if (btnSaveToSheet && txtPaste) {
        btnSaveToSheet.addEventListener('click', () => {
          const rawText = txtPaste.value.trim();
          executeSavePmh1(rawText, false);
        });
      }

      // LẮNG NGHE SỰ KIỆN DÁN (PASTE) VÀO Ô DỮ LIỆU
      let pmh1PasteHandled = false;
      if (txtPaste) {
        txtPaste.addEventListener('paste', (e) => {
          pmh1PasteHandled = true;
          let pastedData = '';
          if (e.clipboardData && e.clipboardData.getData) {
            pastedData = e.clipboardData.getData('text/plain') || e.clipboardData.getData('text');
          }
          setTimeout(() => {
            const textToSave = (pastedData && pastedData.trim()) ? pastedData.trim() : (txtPaste.value ? txtPaste.value.trim() : '');
            pmh1PasteHandled = false;
            if (textToSave) {
              executeSavePmh1(textToSave, true);
            }
          }, 60);
        });

        // Bổ sung hỗ trợ dán trên thiết bị di động (chỉ tự động lưu khi là thao tác dán)
        txtPaste.addEventListener('input', (e) => {
          if (isSavingPmh1 || pmh1PasteHandled) return;
          if (e.inputType === 'insertFromPaste') {
            const textToSave = txtPaste.value.trim();
            if (textToSave) {
              executeSavePmh1(textToSave, true);
            }
          }
        });
      }
    }

    /**
     * KHỞI TẠO BỘ ĐIỀU KHIỂN DRAWER & BỘ LỌC TAB PHIẾU MUA HÀNG GIỜ VÀNG GIÁ SỐC (GIỐNG 100% BẢNG 1)
     */
    function initGvgsControls() {
      const btnToggleDrawer = document.getElementById('btnToggleDrawerGvgs');
      const drawerPaste = document.getElementById('drawerPasteGvgs');
      const btnCloseDrawer = document.getElementById('btnCloseDrawerGvgs');
      const btnClearText = document.getElementById('btnClearTextGvgs');
      const txtPaste = document.getElementById('txtPasteGvgs');
      const btnSaveToSheet = document.getElementById('btnSaveToSheetGvgs');
      const saveBtnText = document.getElementById('saveBtnTextGvgs');
      const drawerStatusMsg = document.getElementById('drawerStatusMsgGvgs');
      const btnRefreshGvgs = document.getElementById('btnRefreshGvgs');

      let isSavingGvgs = false;

      function closeGvgsDrawer() {
        state.gvgsDrawerOpen = false;
        if (drawerPaste) drawerPaste.style.display = 'none';
        if (btnToggleDrawer) {
          btnToggleDrawer.classList.remove('active');
          btnToggleDrawer.setAttribute('aria-expanded', 'false');
        }
      }

      function openGvgsDrawer() {
        state.gvgsDrawerOpen = true;
        if (drawerPaste) drawerPaste.style.display = 'block';
        if (btnToggleDrawer) {
          btnToggleDrawer.classList.add('active');
          btnToggleDrawer.setAttribute('aria-expanded', 'true');
        }
        if (txtPaste) {
          setTimeout(() => txtPaste.focus(), 60);
        }
      }

      if (btnToggleDrawer && drawerPaste) {
        btnToggleDrawer.addEventListener('click', () => {
          if (state.gvgsDrawerOpen) {
            closeGvgsDrawer();
          } else {
            openGvgsDrawer();
          }
        });
      }

      if (btnCloseDrawer) {
        btnCloseDrawer.addEventListener('click', () => {
          closeGvgsDrawer();
        });
      }

      if (btnClearText && txtPaste) {
        btnClearText.addEventListener('click', () => {
          txtPaste.value = '';
          if (drawerStatusMsg) drawerStatusMsg.style.display = 'none';
          txtPaste.focus();
        });
      }

      if (btnRefreshGvgs) {
        btnRefreshGvgs.addEventListener('click', () => {
          btnRefreshGvgs.style.transition = 'transform 0.4s cubic-bezier(0.4, 0, 0.2, 1)';
          btnRefreshGvgs.style.transform = 'rotate(360deg)';
          setTimeout(() => {
            window.location.reload();
          }, 150);
        });
      }

      function executeSaveGvgs(rawText, isAuto = false) {
        if (isSavingGvgs) return;
        const text = (rawText || '').trim();
        if (!text) {
          if (!isAuto && drawerStatusMsg) {
            drawerStatusMsg.className = 'drawer-status-msg error';
            drawerStatusMsg.textContent = '⚠️ Vui lòng dán nội dung phiếu trước khi lưu!';
            drawerStatusMsg.style.display = 'block';
            if (txtPaste) txtPaste.focus();
          }
          return;
        }

        const modeRadio = document.querySelector('input[name="gvgsSaveMode"]:checked');
        const saveMode = modeRadio ? modeRadio.value : 'append';

        isSavingGvgs = true;
        if (btnSaveToSheet) btnSaveToSheet.disabled = true;
        if (saveBtnText) saveBtnText.textContent = 'Đang lưu lên Firebase...';

        const linesCount = text.split('\\n').filter(l => l.trim()).length;

        if (isAuto) {
          closeGvgsDrawer();
          if (txtPaste) txtPaste.value = '';
          showToast(\`⚡ Đang lưu \${linesCount} dòng lên Firebase (Giờ Vàng Giá Sốc)...\`, false, true);
        } else {
          if (drawerStatusMsg) {
            drawerStatusMsg.className = 'drawer-status-msg';
            drawerStatusMsg.style.background = '#fff7ed';
            drawerStatusMsg.style.color = '#c2410c';
            drawerStatusMsg.style.border = '1px solid #fed7aa';
            drawerStatusMsg.textContent = \`⏳ Đang lưu \${linesCount} dòng lên Firebase...\`;
            drawerStatusMsg.style.display = 'block';
          }
        }

        saveGvgsDataToFirebase(text, saveMode)
          .then((result) => {
            isSavingGvgs = false;
            if (btnSaveToSheet) btnSaveToSheet.disabled = false;
            if (saveBtnText) saveBtnText.textContent = 'Lưu Dữ Liệu Phiếu Mua Hàng';

            if (typeof broadcastGvgsReload === 'function') {
              broadcastGvgsReload();
            }

            const totalNow = result && result.finalItems ? result.finalItems.length : state.gvgsItems.length;
            const addedCount = result && typeof result.addedCount === 'number' ? result.addedCount : linesCount;
            const dupCount = result && result.duplicateCount ? result.duplicateCount : 0;
            const summaryText = dupCount > 0
              ? \`✅ Đã lưu \${addedCount} phiếu Giờ Vàng mới (bỏ qua \${dupCount} mã trùng) • Tổng: \${totalNow} phiếu!\`
              : \`✅ Đã lưu thành công \${addedCount} phiếu Giờ Vàng lên Firebase • Tổng: \${totalNow} phiếu!\`;

            if (isAuto) {
              showToast(summaryText, false, true);
            } else {
              if (drawerStatusMsg) {
                drawerStatusMsg.className = 'drawer-status-msg success';
                drawerStatusMsg.style.display = 'block';
                drawerStatusMsg.textContent = summaryText + ' Tự động đóng khung...';
              }
              if (txtPaste) txtPaste.value = '';
              setTimeout(() => {
                closeGvgsDrawer();
              }, 1200);
            }
          })
          .catch((err) => {
            isSavingGvgs = false;
            if (btnSaveToSheet) btnSaveToSheet.disabled = false;
            if (saveBtnText) saveBtnText.textContent = 'Lưu Dữ Liệu Phiếu Mua Hàng';
            showToast('❌ Lỗi khi lưu: ' + (err.message || err), false, true);
            if (!isAuto && drawerStatusMsg) {
              drawerStatusMsg.className = 'drawer-status-msg error';
              drawerStatusMsg.style.display = 'block';
              drawerStatusMsg.textContent = '❌ Lỗi khi lưu: ' + (err.message || err);
            }
          });
      }

      if (btnSaveToSheet && txtPaste) {
        btnSaveToSheet.addEventListener('click', () => {
          const rawText = txtPaste.value.trim();
          executeSaveGvgs(rawText, false);
        });
      }

      let gvgsPasteHandled = false;
      if (txtPaste) {
        txtPaste.addEventListener('paste', (e) => {
          gvgsPasteHandled = true;
          let pastedData = '';
          if (e.clipboardData && e.clipboardData.getData) {
            pastedData = e.clipboardData.getData('text/plain') || e.clipboardData.getData('text');
          }
          setTimeout(() => {
            const textToSave = (pastedData && pastedData.trim()) ? pastedData.trim() : (txtPaste.value ? txtPaste.value.trim() : '');
            gvgsPasteHandled = false;
            if (textToSave) {
              executeSaveGvgs(textToSave, true);
            }
          }, 60);
        });

        txtPaste.addEventListener('input', (e) => {
          if (isSavingGvgs || gvgsPasteHandled) return;
          if (e.inputType === 'insertFromPaste') {
            const textToSave = txtPaste.value.trim();
            if (textToSave) {
              executeSaveGvgs(textToSave, true);
            }
          }
        });
      }

      // Bộ lọc ngày, tìm kiếm và trạng thái (giống 100% Tab 1)
      if (els.gvgsDateSelect) {
        els.gvgsDateSelect.addEventListener('change', (e) => {
          state.gvgsSelectedDate = e.target.value;
          renderGvgsVouchers();
        });
      }

      if (els.gvgsBtnPrevDate) {
        els.gvgsBtnPrevDate.addEventListener('click', () => {
          if (!state.gvgsDates || state.gvgsDates.length === 0) return;
          if (state.gvgsSelectedDate === 'ALL') {
            state.gvgsSelectedDate = state.gvgsDates[state.gvgsDates.length - 1];
          } else {
            const curIdx = state.gvgsDates.indexOf(state.gvgsSelectedDate);
            if (curIdx > 0) {
              state.gvgsSelectedDate = state.gvgsDates[curIdx - 1];
            } else {
              state.gvgsSelectedDate = 'ALL';
            }
          }
          if (els.gvgsDateSelect) els.gvgsDateSelect.value = state.gvgsSelectedDate;
          renderGvgsVouchers();
        });
      }

      if (els.gvgsBtnNextDate) {
        els.gvgsBtnNextDate.addEventListener('click', () => {
          if (!state.gvgsDates || state.gvgsDates.length === 0) return;
          if (state.gvgsSelectedDate === 'ALL') {
            state.gvgsSelectedDate = state.gvgsDates[0];
          } else {
            const curIdx = state.gvgsDates.indexOf(state.gvgsSelectedDate);
            if (curIdx !== -1 && curIdx < state.gvgsDates.length - 1) {
              state.gvgsSelectedDate = state.gvgsDates[curIdx + 1];
            } else {
              state.gvgsSelectedDate = 'ALL';
            }
          }
          if (els.gvgsDateSelect) els.gvgsDateSelect.value = state.gvgsSelectedDate;
          renderGvgsVouchers();
        });
      }

      if (els.gvgsBtnToday) {
        els.gvgsBtnToday.addEventListener('click', () => {
          const todayStr = getDefaultSystemDate();
          if (state.gvgsDates.includes(todayStr)) {
            state.gvgsSelectedDate = todayStr;
          } else {
            state.gvgsSelectedDate = 'ALL';
            showToast('ℹ️ Không có phiếu riêng ngày hôm nay (' + todayStr + '), đang hiển thị tất cả các ngày.', false, true);
          }
          if (els.gvgsDateSelect) els.gvgsDateSelect.value = state.gvgsSelectedDate;
          renderGvgsVouchers();
        });
      }

      if (els.gvgsSearchInput) {
        els.gvgsSearchInput.addEventListener('input', (e) => {
          state.gvgsSearchQuery = e.target.value;
          if (els.gvgsBtnClearSearch) els.gvgsBtnClearSearch.style.display = state.gvgsSearchQuery ? 'flex' : 'none';
          renderGvgsVouchers();
        });
      }

      if (els.gvgsBtnClearSearch && els.gvgsSearchInput) {
        els.gvgsBtnClearSearch.addEventListener('click', () => {
          state.gvgsSearchQuery = '';
          els.gvgsSearchInput.value = '';
          els.gvgsBtnClearSearch.style.display = 'none';
          els.gvgsSearchInput.focus();
          renderGvgsVouchers();
        });
      }

      if (els.gvgsFilterTabs) {
        els.gvgsFilterTabs.forEach(tab => {
          tab.addEventListener('click', () => {
            els.gvgsFilterTabs.forEach(t => t.classList.remove('active'));
            tab.classList.add('active');
            state.gvgsStatusFilter = tab.getAttribute('data-status');
            renderGvgsVouchers();
          });
        });
      }
    }

    function loadData(forceSpinner = false) {
      state.isLoading = true;
      els.syncDot.className = 'sync-dot updating';
      els.syncText.textContent = 'Đang đồng bộ...';

      // Chỉ hiển thị khung chờ to ở giữa nếu HOÀN TOÀN CHƯA CÓ DỮ LIỆU
      const hasData = state.items && state.items.length > 0;
      if (!hasData || forceSpinner) {
        els.loadingBox.style.display = 'flex';
        els.voucherList.style.display = 'none';
        els.emptyState.style.display = 'none';
      }

      // 0. Firebase là nguồn dữ liệu chính: luôn tải từ Firebase, KHÔNG tải từ Google Sheet
      if (firebaseDb) {
        refreshFromFirebase();
        return;
      }

      // 1. Chạy trong Google Apps Script (khi nhúng trong Google Sheet)
      if (typeof google !== 'undefined' && google.script && google.script.run) {
        google.script.run
          .withSuccessHandler(onDataLoaded)
          .withFailureHandler(onDataError)
          .getSheetData();
        return;
      }

      // 2. Tải trực tiếp qua Google Sheets GViz CDN (phản hồi siêu nhanh 0.2s - 0.4s)
      loadDirectFromGoogleSheet();
    }

    function loadDirectFromGoogleSheet() {
      loadSheetPmh2GViz();
      const sheetId = CONFIG.sheetId || CONFIG.defaultSheetId;
      const callbackName = 'onGvizResponse_' + Math.floor(Math.random() * 1000000);

      let timedOut = false;
      const timeoutTimer = setTimeout(() => {
        timedOut = true;
        delete window[callbackName];
        const scriptEl = document.getElementById('gviz-script');
        if (scriptEl) scriptEl.remove();
        tryFallbackWebApp();
      }, 5000);

      window[callbackName] = function(res) {
        if (timedOut) return;
        clearTimeout(timeoutTimer);
        delete window[callbackName];
        const scriptEl = document.getElementById('gviz-script');
        if (scriptEl) scriptEl.remove();
        parseGvizData(res);
      };

      const gvizUrl = \`https://docs.google.com/spreadsheets/d/\${sheetId}/gviz/tq?tqx=responseHandler:\${callbackName}&_=\${Date.now()}\`;
      
      const oldScript = document.getElementById('gviz-script');
      if (oldScript) oldScript.remove();

      const script = document.createElement('script');
      script.id = 'gviz-script';
      script.src = gvizUrl;
      script.onerror = function() {
        if (timedOut) return;
        clearTimeout(timeoutTimer);
        delete window[callbackName];
        if (script.parentNode) script.remove();
        tryFallbackWebApp();
      };
      document.head.appendChild(script);
    }

    function tryFallbackWebApp() {
      if (CONFIG.webAppUrl) {
        const controller = new AbortController();
        const tid = setTimeout(() => controller.abort(), 4000);
        fetch(\`\${CONFIG.webAppUrl}?action=getData&_=\${Date.now()}\`, { signal: controller.signal })
          .then(res => res.json())
          .then(data => {
            clearTimeout(tid);
            if (data && data.success && data.items && data.items.length > 0) {
              onDataLoaded(data);
            } else {
              onDataError();
            }
          })
          .catch(() => {
            clearTimeout(tid);
            onDataError();
          });
      } else {
        onDataError();
      }
    }

    function parseGvizData(res) {
      if (!res || !res.table || !res.table.rows) {
        if (!state.items || state.items.length === 0) {
          onDataLoaded(getFallbackData());
        }
        return;
      }

      const rows = res.table.rows;
      const items = [];
      const datesSet = {};
      const productsSet = {};
      const localStatusMap = getLocalStatusMap();
      const defDate = getDefaultSystemDate();

      let currentDateCtx = defDate;
      let currentProdCtx = '';

      for (let r = 0; r < rows.length; r++) {
        const row = rows[r];
        if (!row || !row.c || !row.c[0]) continue;
        const rawText = String(row.c[0].v || "").trim();
        if (!rawText || /^[━\\-=─_~*#•·.]{3,}$/.test(rawText) || isTableHeaderLine(rawText)) continue;

        const parsedRow = parsePmh1RawText((currentDateCtx !== defDate ? ('Ngày ' + currentDateCtx + '\\n') : '') + (currentProdCtx ? (currentProdCtx + ':\\n') : '') + rawText);
        // Cập nhật ngữ cảnh ngày/sản phẩm nếu dòng hiện tại chỉ là tiêu đề
        const dateHdr = rawText.match(/^(?:[-–—*•]+\\s*)?(?:Ngày\\s+)?(\\d{1,2}[\\/\\-\\.]\\d{1,2}(?:[\\/\\-\\.]\\d{4})?)\\s*[:\\-–—*•]*$/i);
        if (dateHdr) {
          const nd = normalizeDateStr(dateHdr[1]);
          if (nd) { currentDateCtx = nd; currentProdCtx = ''; continue; }
        }
        if (/:\\s*$/.test(rawText)) {
          const ext = extractVoucherNumAndRest(rawText);
          currentProdCtx = ext.rest.replace(/:+\\s*$/, '').trim();
          continue;
        }
        if (!parsedRow.items.length) continue;

        const colBVal = row.c[1] ? row.c[1].v : false;
        let baseIsUsed = (colBVal === true || String(colBVal).toUpperCase() === "TRUE" || String(colBVal).toLowerCase() === "đã sử dụng" || String(colBVal).toLowerCase() === "x");

        let baseUsedTime = "";
        if (row.c[2]) {
          if (row.c[2].f) {
            baseUsedTime = String(row.c[2].f);
          } else if (typeof row.c[2].v === 'string' && row.c[2].v.startsWith('Date(')) {
            const m = row.c[2].v.match(/Date\\((\\d+),(\\d+),(\\d+)(?:,(\\d+),(\\d+),(\\d+))?\\)/);
            if (m) {
              const pad = n => (n < 10 ? '0' + n : n);
              baseUsedTime = \`\${pad(m[3])}/\${pad(Number(m[2]) + 1)}/\${m[1]} \${pad(m[4] || 0)}:\${pad(m[5] || 0)}\`;
            }
          } else if (row.c[2].v) {
            baseUsedTime = String(row.c[2].v);
          }
        }

        parsedRow.items.forEach(pItem => {
          let isUsed = baseIsUsed || pItem.isUsed;
          let usedTime = baseUsedTime || pItem.usedTime;

          // QUY TẮC ĐỒNG BỘ CHỐNG GHI ĐÈ NGƯỢC (RECONCILIATION):
          const cleanCode = String(pItem.code || '').trim().toUpperCase();
          const savedStatus = localStatusMap[cleanCode] || localStatusMap[pItem.code];
          if (savedStatus && savedStatus.updatedAt) {
            const ageMs = Date.now() - savedStatus.updatedAt;
            if (ageMs < 15 * 60 * 1000) {
              isUsed = !!savedStatus.used;
              if (isUsed && savedStatus.time) {
                usedTime = savedStatus.time;
              } else if (!isUsed) {
                usedTime = "";
              }
            }
          }

          datesSet[pItem.date] = true;
          productsSet[pItem.product] = true;

          items.push({
            rowIndex: r + 2,
            date: pItem.date,
            voucherNum: pItem.voucherNum,
            product: pItem.product,
            code: pItem.code,
            isUsed: isUsed,
            usedTime: usedTime,
            rawText: rawText
          });
        });
      }

      let dates = sortDateStrings(Object.keys(datesSet));
      if (!dates.length && items.length) {
        dates = [defDate];
      }

      onDataLoaded({
        success: true,
        sheetName: "1841 - PHIẾU MUA HÀNG EVENT",
        dates: dates,
        products: Object.keys(productsSet).sort(),
        items: items
      });
    }

    function onDataLoaded(res, isFromCache = false) {
      state.isLoading = false;
      els.loadingBox.style.display = 'none';
      els.syncDot.className = 'sync-dot';
      els.syncText.textContent = isFirebaseReady ? '🔥 Firebase Realtime' : 'Đã kết nối trực tiếp';

      if (!res || !res.success) {
        if (!state.items || state.items.length === 0) {
          showError('Không thể tải dữ liệu');
        }
        return;
      }

      // Tự động lọc mã trùng cho Bảng 1: CHỈ LỌC KHI TRÙNG MÃ PHIẾU (không gộp nhầm dòng ghi chú khác sản phẩm)
      const defDate = getDefaultSystemDate();
      const seenCodeSheet1 = new Map();
      const uniqueSheet1Items = [];
      (res.items || []).forEach(rawItem => {
        if (!rawItem) return;
        const item = Object.assign({}, rawItem, {
          date: normalizeDateStr(rawItem.date) || defDate
        });
        const dedupKey = getSheet1DedupKey(item);
        if (seenCodeSheet1.has(dedupKey)) {
          const ex = seenCodeSheet1.get(dedupKey);
          if (item.isUsed && !ex.isUsed) {
            ex.isUsed = true;
            ex.usedTime = item.usedTime;
          }
          return; // Bỏ qua vì TRÙNG MÃ PHIẾU
        }
        seenCodeSheet1.set(dedupKey, item);
        const searchStr = boDauTiengViet((item.product || '') + ' ' + (item.code || '') + ' ' + (item.rawText || ''));
        Object.defineProperty(item, '_searchKey', { value: searchStr, enumerable: false, configurable: true, writable: true });
        uniqueSheet1Items.push(item);
      });

      // Luôn hợp nhất tất cả ngày từ res.dates và toàn bộ items để không bao giờ bị sót ngày
      const allDateSet = new Set();
      (res.dates || []).forEach(d => {
        const nd = normalizeDateStr(d);
        if (nd) allDateSet.add(nd);
      });
      uniqueSheet1Items.forEach(item => {
        if (item.date) allDateSet.add(item.date);
      });
      let loadedDates = sortDateStrings(Array.from(allDateSet));
      if (!loadedDates.length) {
        loadedDates = [defDate];
      }

      // Giữ trạng thái hiển thị mã đã mở mắt nếu có
      if (!state.sheet1RevealedCodes) state.sheet1RevealedCodes = {};
      state.items = uniqueSheet1Items;
      state.dates = loadedDates;
      state.products = res.products && res.products.length
        ? res.products
        : Array.from(new Set(uniqueSheet1Items.map(i => i.product))).sort();

      els.sheetInfo.textContent = 'Trang tính: ' + (CONFIG.branchName || res.sheetName || 'PMH');
      els.totalCouponsBadge.textContent = state.items.length + ' phiếu • ' + (CONFIG.branchName || 'Siêu thị 1841');

      if (!isFromCache) {
        updateCachedPayload(res.updatedAt, res.rawItemsJson);
      }

      populateDates();
      renderVouchers();
    }

    function onDataError(err) {
      state.isLoading = false;
      els.loadingBox.style.display = 'none';
      if (!state.items || state.items.length === 0) {
        els.syncDot.className = 'sync-dot updating';
        els.syncText.textContent = 'Lỗi kết nối';
        showError('Lỗi kết nối dữ liệu. Vui lòng bấm 🔄 để thử lại.');
      } else {
        els.syncDot.className = 'sync-dot';
        els.syncText.textContent = 'Dữ liệu offline';
      }
    }

    function showError(msg) {
      els.emptyState.style.display = 'block';
      els.emptyDesc.textContent = msg;
    }

    function populateDates() {
      els.dateSelect.innerHTML = '';
      const defDate = getDefaultSystemDate();

      if (!state.dates || state.dates.length === 0) {
        state.dates = [defDate];
      }

      const allOpt = document.createElement('option');
      allOpt.value = 'ALL';
      allOpt.textContent = 'Tất cả các ngày (' + state.dates.length + ')';
      els.dateSelect.appendChild(allOpt);

      state.dates.forEach(d => {
        const opt = document.createElement('option');
        opt.value = d;
        opt.textContent = 'Ngày ' + d;
        els.dateSelect.appendChild(opt);
      });

      if (!state.selectedDate) {
        // Mặc định hiển thị TẤT CẢ các ngày để luôn hiển thị đầy đủ toàn bộ PMH theo data đã nhập
        state.selectedDate = 'ALL';
      } else if (state.selectedDate !== 'ALL' && !state.dates.includes(state.selectedDate)) {
        state.selectedDate = 'ALL';
      }

      els.dateSelect.value = state.selectedDate;
    }

    // Event Delegation cho danh sách thẻ Sheet 1 (chỉ gắn 1 listener thay vì hàng nghìn listener)
    let _sheet1DelegatedBound = false;
    function bindSheet1ListDelegation() {
      if (!els.voucherList || _sheet1DelegatedBound) return;
      _sheet1DelegatedBound = true;
      els.voucherList.addEventListener('click', (e) => {
        const target = e.target;
        if (!target || typeof target.closest !== 'function') return;

        const btnEye = target.closest('.btn-eye-toggle-sheet1');
        if (btnEye) {
          e.stopPropagation();
          window.toggleRevealSheet1(btnEye.dataset.code);
          return;
        }
        const btnCopy = target.closest('.btn-copy');
        if (btnCopy) {
          e.stopPropagation();
          const row = Number(btnCopy.dataset.row);
          const code = btnCopy.dataset.code;
          const item = (state.items || []).find(i => (code && i.code === code) || i.rowIndex == row);
          requestCopyConfirmation({
            tabLabel: 'TRA CỨU PHIẾU MUA HÀNG',
            product: item ? item.product : 'Phiếu mua hàng',
            voucherNum: item ? item.voucherNum : '',
            date: item ? item.date : '',
            isCopyAgain: false,
            onConfirm: () => window.handleCopyAndMark(row, code)
          });
          return;
        }
        const btnCopyAgain = target.closest('.btn-copy-again');
        if (btnCopyAgain) {
          e.stopPropagation();
          const code = btnCopyAgain.dataset.code;
          const item = (state.items || []).find(i => code && i.code === code);
          requestCopyConfirmation({
            tabLabel: 'TRA CỨU PHIẾU MUA HÀNG',
            product: item ? item.product : 'Phiếu mua hàng',
            voucherNum: item ? item.voucherNum : '',
            date: item ? item.date : '',
            isCopyAgain: true,
            onConfirm: () => window.handleCopyAgain(code)
          });
          return;
        }
        const btnUndo = target.closest('.btn-undo');
        if (btnUndo) {
          e.stopPropagation();
          window.handleUndo(Number(btnUndo.dataset.row), btnUndo.dataset.code);
        }
      });
    }

    function buildVoucherCardHtml(item, opts) {
      const { idPrefix, searchRegex, showDateTag, revealedMap } = opts;
      let titleHtml = escapeHtml(item.product);
      if (searchRegex) {
        titleHtml = titleHtml.replace(searchRegex, '<mark>$1</mark>');
      }

      const tagParts = [];
      if (showDateTag && item.date) {
        tagParts.push('<span class="voucher-tag" style="background:#f1f5f9;color:#64748b;border-color:#e2e8f0;">' + escapeHtml(item.date) + '</span>');
      }
      if (item.voucherNum) {
        tagParts.push('<span class="voucher-tag">' + escapeHtml(item.voucherNum) + '</span>');
      }
      const tagHtml = tagParts.length ? '<div style="display:flex;align-items:center;gap:4px;flex-shrink:0;">' + tagParts.join('') + '</div>' : '';

      const statusHtml = item.isUsed
        ? '<span class="status-badge used"><span>⚫</span> <span>Đã dùng' + (item.usedTime ? ' (' + escapeHtml(formatShortTime(item.usedTime)) + ')' : '') + '</span></span>'
        : '<span class="status-badge available"><span>🟢</span> <span>Chưa dùng</span></span>';

      const escapedCode = escapeHtml(item.code);
      const actionButtonsHtml = !item.isUsed
        ? \`<button type="button" class="btn-copy" data-row="\${item.rowIndex}" data-code="\${escapedCode}"><span>📋</span> <span>Sao chép</span></button>\`
        : \`<button type="button" class="btn-copy-again" data-code="\${escapedCode}" title="Sao chép lại mã"><span>📋</span></button><button type="button" class="btn-undo" data-row="\${item.rowIndex}" data-code="\${escapedCode}" title="Bỏ đánh dấu"><span>↩️</span></button>\`;

      const normCodeKey = String(item.code || '').replace(/[^A-Za-z0-9]/g, '').toUpperCase() || String(item.rowIndex);
      const isRevealed = !!(revealedMap && revealedMap[normCodeKey]);
      const maskedCode = '*'.repeat(Math.max((item.code || '').length, 10));
      const displayCode = isRevealed ? item.code : maskedCode;

      return \`<div class="voucher-card\${item.isUsed ? ' is-used' : ''}" id="\${idPrefix}\${item.rowIndex}">
        <div class="card-header-row">
          <div class="product-title">\${titleHtml}</div>
          \${tagHtml}
        </div>
        <div class="code-action-row">
          <div class="code-box-group">
            <span class="voucher-code \${!isRevealed ? 'masked-stars' : ''}">\${escapeHtml(displayCode)}</span>
            <button type="button" class="btn-eye-toggle-sheet1" data-code="\${escapedCode}" title="\${isRevealed ? 'Ẩn mã (*)' : 'Xem mã thực (tự ẩn sau 4s)'}">\${isRevealed ? '🙈' : '👁️'}</button>
          </div>
          <div class="card-footer-row">
            \${statusHtml}
            <div class="card-actions">\${actionButtonsHtml}</div>
          </div>
        </div>
      </div>\`;
    }

    function renderVouchers() {
      bindSheet1ListDelegation();
      const queryClean = boDauTiengViet(state.searchQuery);
      const selDate = state.selectedDate;
      const statusFilt = state.statusFilter;
      const defDate = getDefaultSystemDate();

      let totalCount = 0;
      let availCount = 0;
      let usedCount = 0;
      const filtered = [];
      const items = state.items || [];

      for (let i = 0; i < items.length; i++) {
        const item = items[i];
        if (selDate && selDate !== 'ALL') {
          const itemDate = item.date || defDate;
          if (itemDate !== selDate) continue;
        }
        totalCount++;
        if (item.isUsed) usedCount++;
        else availCount++;

        if (statusFilt === 'available' && item.isUsed) continue;
        if (statusFilt === 'used' && !item.isUsed) continue;

        if (queryClean) {
          const key = item._searchKey || boDauTiengViet((item.product || '') + ' ' + (item.code || '') + ' ' + (item.rawText || ''));
          if (key.indexOf(queryClean) === -1) continue;
        }
        filtered.push(item);
      }

      els.countAll.textContent = totalCount;
      els.countAvail.textContent = availCount;
      els.countUsed.textContent = usedCount;

      els.statAvail.textContent = availCount;
      els.statUsed.textContent = usedCount;

      const pct = totalCount > 0 ? Math.round((usedCount / totalCount) * 100) : 0;
      els.progressBar.style.width = pct + '%';

      if (filtered.length === 0) {
        _chunkRenderTokens.sheet1++;
        els.voucherList.style.display = 'none';
        els.emptyState.style.display = 'block';
        if (queryClean) {
          els.emptyDesc.textContent = 'Không có sản phẩm nào khớp từ khóa "' + state.searchQuery + '".';
        } else {
          els.emptyDesc.textContent = 'Không có phiếu nào trong mục này.';
        }
        return;
      }

      els.emptyState.style.display = 'none';
      els.voucherList.style.display = 'flex';

      const qTrim = state.searchQuery.trim();
      const opts = {
        idPrefix: 'card-row-',
        searchRegex: qTrim ? new RegExp('(' + escapeRegex(qTrim) + ')', 'gi') : null,
        showDateTag: state.selectedDate === 'ALL' && state.dates && state.dates.length > 1,
        revealedMap: state.sheet1RevealedCodes
      };
      const htmlParts = new Array(filtered.length);
      for (let i = 0; i < filtered.length; i++) {
        htmlParts[i] = buildVoucherCardHtml(filtered[i], opts);
      }
      renderHtmlFast(els.voucherList, htmlParts, 'sheet1');
    }

    const sheet1AutoRevealTimers = {};
    window.toggleRevealSheet1 = function(code) {
      if (!state.sheet1RevealedCodes) state.sheet1RevealedCodes = {};
      const norm = String(code || '').replace(/[^A-Za-z0-9]/g, '').toUpperCase();
      const willReveal = !state.sheet1RevealedCodes[norm];
      state.sheet1RevealedCodes[norm] = willReveal;

      if (sheet1AutoRevealTimers[norm]) {
        clearTimeout(sheet1AutoRevealTimers[norm]);
        delete sheet1AutoRevealTimers[norm];
      }

      // AUTO ẨN: Tự động ẩn lại sau 4 giây
      if (willReveal) {
        sheet1AutoRevealTimers[norm] = setTimeout(() => {
          if (state.sheet1RevealedCodes) {
            state.sheet1RevealedCodes[norm] = false;
          }
          renderVouchers();
        }, 4000);
      }

      renderVouchers();
    };

    window.handleCopyAndMark = function(rowIndex, code) {
      triggerFireworks(code);
      // BẢO MẬT: Sao chép mã thực vào clipboard nhưng giữ mã AUTO ẨN (*****)
      if (!state.sheet1RevealedCodes) state.sheet1RevealedCodes = {};
      const norm = String(code || '').replace(/[^A-Za-z0-9]/g, '').toUpperCase();
      state.sheet1RevealedCodes[norm] = false;
      if (sheet1AutoRevealTimers[norm]) {
        clearTimeout(sheet1AutoRevealTimers[norm]);
        delete sheet1AutoRevealTimers[norm];
      }

      copyToClipboard(code).then(() => {
        showToast(code, false);
      }).catch(() => {
        showToast(code, false);
      });

      let item = state.items.find(i => (code && i.code === code) || i.rowIndex == rowIndex);
      const now = new Date();
      const pad = (n) => (n < 10 ? '0' + n : n);
      const timeStr = pad(now.getDate()) + '/' + pad(now.getMonth() + 1) + ' ' + pad(now.getHours()) + ':' + pad(now.getMinutes());
      const nowTs = Date.now();

      if (item) {
        item.isUsed = true;
        item.usedTime = timeStr;
      }

      syncMeta.sheet1.sig = '';
      saveLocalStatus(code, true, timeStr, nowTs);
      updateCachedPayload(nowTs, '');
      requestAnimationFrame(() => {
        renderVouchers();
      });

      // 1. Đồng bộ thời gian thực siêu tốc đến các trình duyệt khác (50ms - 100ms)
      broadcastRealtimeState(item ? item.rowIndex : rowIndex, true, code, timeStr, nowTs);

      // 2. Ghi vĩnh viễn vào Google Sheet
      syncToGoogleSheet(item ? item.rowIndex : rowIndex, true, code);
    };

    window.handleCopyAgain = function(code) {
      triggerFireworks(code);
      if (!state.sheet1RevealedCodes) state.sheet1RevealedCodes = {};
      const norm = String(code || '').replace(/[^A-Za-z0-9]/g, '').toUpperCase();
      state.sheet1RevealedCodes[norm] = false;
      if (sheet1AutoRevealTimers[norm]) {
        clearTimeout(sheet1AutoRevealTimers[norm]);
        delete sheet1AutoRevealTimers[norm];
      }

      copyToClipboard(code).then(() => {
        showToast(code, false);
      });
      renderVouchers();
    };

    window.handleUndo = function(rowIndex, code) {
      if (!state.sheet1RevealedCodes) state.sheet1RevealedCodes = {};
      const norm = String(code || '').replace(/[^A-Za-z0-9]/g, '').toUpperCase();
      state.sheet1RevealedCodes[norm] = false;
      if (sheet1AutoRevealTimers[norm]) {
        clearTimeout(sheet1AutoRevealTimers[norm]);
        delete sheet1AutoRevealTimers[norm];
      }

      let item = state.items.find(i => (code && i.code === code) || i.rowIndex == rowIndex);
      const nowTs = Date.now();

      if (item) {
        item.isUsed = false;
        item.usedTime = '';
      }

      // Lưu trạng thái Hoàn lại (isUsed = false) có timestamp vào Local Storage
      // Nhờ đó khi GViz đồng bộ ngầm, nó KHÔNG BAO GIỜ bị ghi đè ngược lại là 'Đã dùng'
      syncMeta.sheet1.sig = '';
      saveLocalStatus(code, false, '', nowTs);
      updateCachedPayload(nowTs, '');
      renderVouchers();

      // Hiển thị thông báo Toast hoàn tác tức thì
      showToast(code, true);

      // 1. Đồng bộ thời gian thực siêu tốc đến tất cả các trình duyệt khác
      broadcastRealtimeState(item ? item.rowIndex : rowIndex, false, code, '', nowTs);

      // 2. Gỡ đánh dấu trong Google Sheet
      syncToGoogleSheet(item ? item.rowIndex : rowIndex, false, code);
    };

    /**
     * =========================================================================
     * LOGIC HIỂN THỊ & THAO TÁC TAB PHIẾU MUA HÀNG GIỜ VÀNG GIÁ SỐC (100% GIỐNG BẢNG 1)
     * =========================================================================
     */
    function onGvgsDataLoaded(res, isFromCache = false) {
      if (els.gvgsLoadingBox) els.gvgsLoadingBox.style.display = 'none';
      if (els.gvgsSyncDot) els.gvgsSyncDot.className = 'live-dot';
      if (els.gvgsSyncText) els.gvgsSyncText.textContent = isFirebaseReady ? '🔥 Firebase Realtime' : 'Đã kết nối trực tiếp';

      if (!res || !res.success) {
        if (!state.gvgsItems || state.gvgsItems.length === 0) {
          if (els.gvgsEmptyState) els.gvgsEmptyState.style.display = 'block';
          if (els.gvgsEmptyDesc) els.gvgsEmptyDesc.textContent = 'Không thể tải dữ liệu';
        }
        return;
      }

      const defDate = getDefaultSystemDate();
      const seenCodeGvgs = new Map();
      const uniqueGvgsItems = [];
      (res.items || []).forEach(rawItem => {
        if (!rawItem) return;
        const item = Object.assign({}, rawItem, {
          date: normalizeDateStr(rawItem.date) || defDate
        });
        const dedupKey = getSheet1DedupKey(item);
        if (seenCodeGvgs.has(dedupKey)) {
          const ex = seenCodeGvgs.get(dedupKey);
          if (item.isUsed && !ex.isUsed) {
            ex.isUsed = true;
            ex.usedTime = item.usedTime;
          }
          return;
        }
        seenCodeGvgs.set(dedupKey, item);
        const searchStr = boDauTiengViet((item.product || '') + ' ' + (item.code || '') + ' ' + (item.rawText || ''));
        Object.defineProperty(item, '_searchKey', { value: searchStr, enumerable: false, configurable: true, writable: true });
        uniqueGvgsItems.push(item);
      });

      const allDateSet = new Set();
      (res.dates || []).forEach(d => {
        const nd = normalizeDateStr(d);
        if (nd) allDateSet.add(nd);
      });
      uniqueGvgsItems.forEach(item => {
        if (item.date) allDateSet.add(item.date);
      });
      let loadedDates = sortDateStrings(Array.from(allDateSet));
      if (!loadedDates.length) {
        loadedDates = [defDate];
      }

      if (!state.gvgsRevealedCodes) state.gvgsRevealedCodes = {};
      state.gvgsItems = uniqueGvgsItems;
      state.gvgsDates = loadedDates;
      state.gvgsProducts = res.products && res.products.length
        ? res.products
        : Array.from(new Set(uniqueGvgsItems.map(i => i.product))).sort();

      if (els.gvgsSheetInfo) {
        els.gvgsSheetInfo.textContent = CONFIG.branchName
          ? ('Trang tính: ' + CONFIG.branchName + ' • Giờ Vàng Giá Sốc')
          : 'PHIẾU MUA HÀNG GIỜ VÀNG GIÁ SỐC';
      }
      if (els.gvgsTotalCouponsBadge) {
        els.gvgsTotalCouponsBadge.textContent = state.gvgsItems.length + ' phiếu • ' + (CONFIG.branchName || 'Siêu thị 1841');
      }

      if (!isFromCache) {
        updateGvgsCachedPayload(res.updatedAt, res.rawItemsJson);
      }

      populateGvgsDates();
      renderGvgsVouchers();
    }

    function populateGvgsDates() {
      if (!els.gvgsDateSelect) return;
      els.gvgsDateSelect.innerHTML = '';
      const defDate = getDefaultSystemDate();

      if (!state.gvgsDates || state.gvgsDates.length === 0) {
        state.gvgsDates = [defDate];
      }

      const allOpt = document.createElement('option');
      allOpt.value = 'ALL';
      allOpt.textContent = 'Tất cả các ngày (' + state.gvgsDates.length + ')';
      els.gvgsDateSelect.appendChild(allOpt);

      state.gvgsDates.forEach(d => {
        const opt = document.createElement('option');
        opt.value = d;
        opt.textContent = 'Ngày ' + d;
        els.gvgsDateSelect.appendChild(opt);
      });

      if (!state.gvgsSelectedDate) {
        state.gvgsSelectedDate = 'ALL';
      } else if (state.gvgsSelectedDate !== 'ALL' && !state.gvgsDates.includes(state.gvgsSelectedDate)) {
        state.gvgsSelectedDate = 'ALL';
      }

      els.gvgsDateSelect.value = state.gvgsSelectedDate;
    }

    // Event Delegation cho danh sách thẻ Giờ Vàng Giá Sốc
    let _gvgsDelegatedBound = false;
    function bindGvgsListDelegation() {
      if (!els.gvgsVoucherList || _gvgsDelegatedBound) return;
      _gvgsDelegatedBound = true;
      els.gvgsVoucherList.addEventListener('click', (e) => {
        const target = e.target;
        if (!target || typeof target.closest !== 'function') return;

        const btnEye = target.closest('.btn-eye-toggle-sheet1');
        if (btnEye) {
          e.stopPropagation();
          window.toggleRevealGvgs(btnEye.dataset.code);
          return;
        }
        const btnCopy = target.closest('.btn-copy');
        if (btnCopy) {
          e.stopPropagation();
          const row = Number(btnCopy.dataset.row);
          const code = btnCopy.dataset.code;
          const item = (state.gvgsItems || []).find(i => (code && i.code === code) || i.rowIndex == row);
          requestCopyConfirmation({
            tabLabel: 'PHIẾU MUA HÀNG GIỜ VÀNG GIÁ SỐC',
            product: item ? item.product : 'Phiếu mua hàng',
            voucherNum: item ? item.voucherNum : '',
            date: item ? item.date : '',
            isCopyAgain: false,
            onConfirm: () => window.handleGvgsCopyAndMark(row, code)
          });
          return;
        }
        const btnCopyAgain = target.closest('.btn-copy-again');
        if (btnCopyAgain) {
          e.stopPropagation();
          const code = btnCopyAgain.dataset.code;
          const item = (state.gvgsItems || []).find(i => code && i.code === code);
          requestCopyConfirmation({
            tabLabel: 'PHIẾU MUA HÀNG GIỜ VÀNG GIÁ SỐC',
            product: item ? item.product : 'Phiếu mua hàng',
            voucherNum: item ? item.voucherNum : '',
            date: item ? item.date : '',
            isCopyAgain: true,
            onConfirm: () => window.handleGvgsCopyAgain(code)
          });
          return;
        }
        const btnUndo = target.closest('.btn-undo');
        if (btnUndo) {
          e.stopPropagation();
          window.handleGvgsUndo(Number(btnUndo.dataset.row), btnUndo.dataset.code);
        }
      });
    }

    function renderGvgsVouchers() {
      if (!els.gvgsVoucherList) return;
      bindGvgsListDelegation();
      const queryClean = boDauTiengViet(state.gvgsSearchQuery);
      const selDate = state.gvgsSelectedDate;
      const statusFilt = state.gvgsStatusFilter;
      const defDate = getDefaultSystemDate();

      let totalCount = 0;
      let availCount = 0;
      let usedCount = 0;
      const filtered = [];
      const items = state.gvgsItems || [];

      for (let i = 0; i < items.length; i++) {
        const item = items[i];
        if (selDate && selDate !== 'ALL') {
          const itemDate = item.date || defDate;
          if (itemDate !== selDate) continue;
        }
        totalCount++;
        if (item.isUsed) usedCount++;
        else availCount++;

        if (statusFilt === 'available' && item.isUsed) continue;
        if (statusFilt === 'used' && !item.isUsed) continue;

        if (queryClean) {
          const key = item._searchKey || boDauTiengViet((item.product || '') + ' ' + (item.code || '') + ' ' + (item.rawText || ''));
          if (key.indexOf(queryClean) === -1) continue;
        }
        filtered.push(item);
      }

      if (els.gvgsCountAll) els.gvgsCountAll.textContent = totalCount;
      if (els.gvgsCountAvail) els.gvgsCountAvail.textContent = availCount;
      if (els.gvgsCountUsed) els.gvgsCountUsed.textContent = usedCount;

      if (els.gvgsStatAvail) els.gvgsStatAvail.textContent = availCount;
      if (els.gvgsStatUsed) els.gvgsStatUsed.textContent = usedCount;

      const pct = totalCount > 0 ? Math.round((usedCount / totalCount) * 100) : 0;
      if (els.gvgsProgressBar) els.gvgsProgressBar.style.width = pct + '%';

      if (filtered.length === 0) {
        _chunkRenderTokens.gvgs++;
        els.gvgsVoucherList.style.display = 'none';
        if (els.gvgsEmptyState) els.gvgsEmptyState.style.display = 'block';
        if (els.gvgsEmptyDesc) {
          if (queryClean) {
            els.gvgsEmptyDesc.textContent = 'Không có sản phẩm nào khớp từ khóa "' + state.gvgsSearchQuery + '".';
          } else {
            els.gvgsEmptyDesc.textContent = 'Không có phiếu nào trong mục này.';
          }
        }
        return;
      }

      if (els.gvgsEmptyState) els.gvgsEmptyState.style.display = 'none';
      els.gvgsVoucherList.style.display = 'flex';

      const qTrim = state.gvgsSearchQuery.trim();
      const opts = {
        idPrefix: 'card-gvgs-row-',
        searchRegex: qTrim ? new RegExp('(' + escapeRegex(qTrim) + ')', 'gi') : null,
        showDateTag: state.gvgsSelectedDate === 'ALL' && state.gvgsDates && state.gvgsDates.length > 1,
        revealedMap: state.gvgsRevealedCodes
      };
      const htmlParts = new Array(filtered.length);
      for (let i = 0; i < filtered.length; i++) {
        htmlParts[i] = buildVoucherCardHtml(filtered[i], opts);
      }
      renderHtmlFast(els.gvgsVoucherList, htmlParts, 'gvgs');
    }

    const gvgsAutoRevealTimers = {};
    window.toggleRevealGvgs = function(code) {
      if (!state.gvgsRevealedCodes) state.gvgsRevealedCodes = {};
      const norm = String(code || '').replace(/[^A-Za-z0-9]/g, '').toUpperCase();
      const willReveal = !state.gvgsRevealedCodes[norm];
      state.gvgsRevealedCodes[norm] = willReveal;

      if (gvgsAutoRevealTimers[norm]) {
        clearTimeout(gvgsAutoRevealTimers[norm]);
        delete gvgsAutoRevealTimers[norm];
      }

      // AUTO ẨN: Tự động ẩn lại sau 4 giây
      if (willReveal) {
        gvgsAutoRevealTimers[norm] = setTimeout(() => {
          if (state.gvgsRevealedCodes) {
            state.gvgsRevealedCodes[norm] = false;
          }
          renderGvgsVouchers();
        }, 4000);
      }

      renderGvgsVouchers();
    };

    window.handleGvgsCopyAndMark = function(rowIndex, code) {
      triggerFireworks(code);
      if (!state.gvgsRevealedCodes) state.gvgsRevealedCodes = {};
      const norm = String(code || '').replace(/[^A-Za-z0-9]/g, '').toUpperCase();
      state.gvgsRevealedCodes[norm] = false;
      if (gvgsAutoRevealTimers[norm]) {
        clearTimeout(gvgsAutoRevealTimers[norm]);
        delete gvgsAutoRevealTimers[norm];
      }

      copyToClipboard(code).then(() => {
        showToast(code, false);
      }).catch(() => {
        showToast(code, false);
      });

      let item = state.gvgsItems.find(i => (code && i.code === code) || i.rowIndex == rowIndex);
      const now = new Date();
      const pad = (n) => (n < 10 ? '0' + n : n);
      const timeStr = pad(now.getDate()) + '/' + pad(now.getMonth() + 1) + ' ' + pad(now.getHours()) + ':' + pad(now.getMinutes());
      const nowTs = Date.now();

      if (item) {
        item.isUsed = true;
        item.usedTime = timeStr;
      }

      syncMeta.gvgs.sig = '';
      saveGvgsLocalStatus(code, true, timeStr, nowTs);
      updateGvgsCachedPayload(nowTs, '');
      requestAnimationFrame(() => {
        renderGvgsVouchers();
      });

      broadcastRealtimeState(item ? item.rowIndex : rowIndex, true, code, timeStr, nowTs, 'GVGS');
      syncGvgsToFirebase(item ? item.rowIndex : rowIndex, true, code);
    };

    window.handleGvgsCopyAgain = function(code) {
      triggerFireworks(code);
      if (!state.gvgsRevealedCodes) state.gvgsRevealedCodes = {};
      const norm = String(code || '').replace(/[^A-Za-z0-9]/g, '').toUpperCase();
      state.gvgsRevealedCodes[norm] = false;
      if (gvgsAutoRevealTimers[norm]) {
        clearTimeout(gvgsAutoRevealTimers[norm]);
        delete gvgsAutoRevealTimers[norm];
      }

      copyToClipboard(code).then(() => {
        showToast(code, false);
      });
      renderGvgsVouchers();
    };

    window.handleGvgsUndo = function(rowIndex, code) {
      if (!state.gvgsRevealedCodes) state.gvgsRevealedCodes = {};
      const norm = String(code || '').replace(/[^A-Za-z0-9]/g, '').toUpperCase();
      state.gvgsRevealedCodes[norm] = false;
      if (gvgsAutoRevealTimers[norm]) {
        clearTimeout(gvgsAutoRevealTimers[norm]);
        delete gvgsAutoRevealTimers[norm];
      }

      let item = state.gvgsItems.find(i => (code && i.code === code) || i.rowIndex == rowIndex);
      const nowTs = Date.now();

      if (item) {
        item.isUsed = false;
        item.usedTime = '';
      }

      syncMeta.gvgs.sig = '';
      saveGvgsLocalStatus(code, false, '', nowTs);
      updateGvgsCachedPayload(nowTs, '');
      renderGvgsVouchers();

      showToast(code, true);

      broadcastRealtimeState(item ? item.rowIndex : rowIndex, false, code, '', nowTs, 'GVGS');
      syncGvgsToFirebase(item ? item.rowIndex : rowIndex, false, code);
    };

    let _gvgsCacheTimer = null;
    function updateGvgsCachedPayload(updatedAt, rawItemsJson) {
      if (_gvgsCacheTimer) clearTimeout(_gvgsCacheTimer);
      _gvgsCacheTimer = setTimeout(() => {
        _gvgsCacheTimer = null;
        try {
          const cacheKey = 'pmh_gvgs_cached_payload_' + (CONFIG.sheetId ? CONFIG.sheetId.slice(-8) : 'default');
          const payload = {
            success: true,
            sheetName: 'PHIẾU MUA HÀNG GIỜ VÀNG GIÁ SỐC',
            dates: state.gvgsDates,
            products: state.gvgsProducts,
            items: state.gvgsItems,
            updatedAt: updatedAt != null ? updatedAt : (syncMeta.gvgs.updatedAt || 0),
            rawItemsJson: rawItemsJson != null ? rawItemsJson : ''
          };
          localStorage.setItem(cacheKey, JSON.stringify(payload));
        } catch (e) {}
      }, 60);
    }

    function loadGvgsCachedData() {
      try {
        const cacheKey = 'pmh_gvgs_cached_payload_' + (CONFIG.sheetId ? CONFIG.sheetId.slice(-8) : 'default');
        const cached = localStorage.getItem(cacheKey) || localStorage.getItem('pmh_gvgs_cached_payload');
        if (cached) {
          const res = JSON.parse(cached);
          if (res && res.items && res.items.length > 0) {
            if (res.updatedAt && res.rawItemsJson) {
              syncMeta.gvgs.updatedAt = Number(res.updatedAt) || 0;
              syncMeta.gvgs.sig = syncMeta.gvgs.updatedAt + '|' + res.rawItemsJson;
            }
            onGvgsDataLoaded(Object.assign({ success: true }, res), true);
          }
        }
      } catch (e) {
        console.warn('Lỗi nạp cache Giờ Vàng Giá Sốc:', e);
      }
    }

    function syncGvgsToFirebase(rowIndex, isUsed, code) {
      if (els.gvgsSyncDot) els.gvgsSyncDot.className = 'live-dot updating';
      if (els.gvgsSyncText) els.gvgsSyncText.textContent = 'Đang đồng bộ...';

      const gvgsItem = (state.gvgsItems || []).find(i => normCode(i.code) === normCode(code));
      updateVoucherInFirebase('gvgs', code, isUsed, gvgsItem ? gvgsItem.usedTime : '');

      setTimeout(() => {
        if (els.gvgsSyncDot) els.gvgsSyncDot.className = 'live-dot';
        if (els.gvgsSyncText) els.gvgsSyncText.textContent = '🔥 Firebase Realtime';
      }, 200);
    }

    /**
     * PHÁT TÍN HIỆU ĐỒNG BỘ THỜI GIAN THỰC (BROADCAST REALTIME ĐẾN CÁC TRÌNH DUYỆT KHÁC)
     * Độ trễ siêu tốc: 20ms - 50ms qua MQTT WebSocket Broker + 0ms qua BroadcastChannel & LocalStorage
     */
    function broadcastRealtimeState(rowIndex, isUsed, code, timeStr, timestamp, sheet = 'Sheet1', user = '') {
      const nowTs = timestamp || Date.now();
      const payload = {
        action: 'markUsed',
        sheet: sheet || 'Sheet1',
        user: user || '',
        rowIndex: rowIndex,
        isUsed: !!isUsed,
        code: code,
        time: timeStr || '',
        senderId: state.clientId,
        timestamp: nowTs
      };

      const payloadStr = JSON.stringify(payload);

      // Kênh 1. MQTT qua Secure WebSocket (Đồng bộ tức thì mọi máy tính, điện thoại, trình duyệt khác nhau)
      try {
        if (window.mqttClient && window.mqttClient.connected) {
          window.mqttClient.publish(REALTIME_TOPIC, payloadStr);
        }
      } catch (e) {}

      // Kênh 2. Cùng trình duyệt qua BroadcastChannel (0ms giữa các tab)
      try {
        if (window.broadcastChannel) {
          window.broadcastChannel.postMessage(payload);
        }
      } catch (e) {}

      // Kênh 3. Cùng trình duyệt qua localStorage storage event (0ms đa cửa sổ)
      try {
        localStorage.setItem('pmh_sync_cross_tab', JSON.stringify({ ...payload, _t: nowTs }));
      } catch (e) {}
    }

    /**
     * PHÁT TÍN HIỆU TẢI LẠI SHEET PMH KHI CÓ DỮ LIỆU MỚI ĐƯỢC DÁN VÀO
     */
    function broadcastPmh1Reload() {
      const payload = {
        action: 'reloadPmh1',
        senderId: state.clientId,
        timestamp: Date.now()
      };
      const payloadStr = JSON.stringify(payload);
      try {
        if (window.mqttClient && window.mqttClient.connected) {
          window.mqttClient.publish(REALTIME_TOPIC, payloadStr);
        }
      } catch (e) {}
      try {
        if (window.broadcastChannel) {
          window.broadcastChannel.postMessage(payload);
        }
      } catch (e) {}
      try {
        localStorage.setItem('pmh_sync_cross_tab', JSON.stringify({ ...payload, _t: Date.now() }));
      } catch (e) {}
    }

    /**
     * PHÁT TÍN HIỆU TẢI LẠI TAB GIỜ VÀNG GIÁ SỐC KHI CÓ DỮ LIỆU MỚI ĐƯỢC DÁN VÀO
     */
    function broadcastGvgsReload() {
      const payload = {
        action: 'reloadGvgs',
        senderId: state.clientId,
        timestamp: Date.now()
      };
      const payloadStr = JSON.stringify(payload);
      try {
        if (window.mqttClient && window.mqttClient.connected) {
          window.mqttClient.publish(REALTIME_TOPIC, payloadStr);
        }
      } catch (e) {}
      try {
        if (window.broadcastChannel) {
          window.broadcastChannel.postMessage(payload);
        }
      } catch (e) {}
      try {
        localStorage.setItem('pmh_sync_cross_tab', JSON.stringify({ ...payload, _t: Date.now() }));
      } catch (e) {}
    }

    /**
     * PHÁT TÍN HIỆU TẢI LẠI SHEET PMH2 KHI CÓ DỮ LIỆU MỚI ĐƯỢC DÁN VÀO
     */
    function broadcastPmh2Reload() {
      const payload = {
        action: 'reloadPmh2',
        senderId: state.clientId,
        timestamp: Date.now()
      };
      const payloadStr = JSON.stringify(payload);
      try {
        if (window.mqttClient && window.mqttClient.connected) {
          window.mqttClient.publish(REALTIME_TOPIC, payloadStr);
        }
      } catch (e) {}
      try {
        if (window.broadcastChannel) {
          window.broadcastChannel.postMessage(payload);
        }
      } catch (e) {}
      try {
        localStorage.setItem('pmh_sync_cross_tab', JSON.stringify({ ...payload, _t: Date.now() }));
      } catch (e) {}
    }

    /**
     * ÁP DỤNG TRẠNG THÁI KHI TRÌNH DUYỆT KHÁC THAO TÁC (RECEIVE REMOTE EVENT)
     * Cập nhật đồng thời CẢ BẢNG 1, BẢNG GIỜ VÀNG GIÁ SỐC VÀ BẢNG PMH2 ngay tức khắc
     */
    function applyVoucherStateFromRemote(code, isUsed, timeStr, rowIndex, sheet, user, timestamp) {
      if (!code) return;
      const nowTs = timestamp || Date.now();
      const cleanCode = String(code).replace(/[^A-Za-z0-9]/g, '').toUpperCase();
      let hasChanged = false;

      // 0. Nếu là sự kiện từ Tab PHIẾU MUA HÀNG GIỜ VÀNG GIÁ SỐC -> chỉ cập nhật độc lập tab này
      if (sheet === 'GVGS') {
        saveGvgsLocalStatus(code, isUsed, timeStr, nowTs);
        if (state.gvgsItems && state.gvgsItems.length > 0) {
          let itemG = state.gvgsItems.find(i => cleanCode ? String(i.code).replace(/[^A-Za-z0-9]/g, '').toUpperCase() === cleanCode : i.rowIndex == rowIndex);
          if (itemG && itemG.isUsed !== isUsed) {
            itemG.isUsed = !!isUsed;
            itemG.usedTime = isUsed ? (timeStr || formatShortTime(new Date().toLocaleTimeString('vi-VN'))) : '';
            syncMeta.gvgs.sig = '';
            updateGvgsCachedPayload(nowTs, '');
            renderGvgsVouchers();
            hasChanged = true;

            const card = document.getElementById('card-gvgs-row-' + itemG.rowIndex);
            if (card) {
              card.classList.add('flash-updated');
              setTimeout(() => card.classList.remove('flash-updated'), 1500);
            }
          }
        }
        if (hasChanged && els.gvgsSyncDot && els.gvgsSyncText) {
          els.gvgsSyncDot.className = 'live-dot updating';
          els.gvgsSyncText.textContent = isUsed
            ? \`⚡ Trình duyệt khác vừa dùng: \${code}\`
            : \`🔄 Trình duyệt khác vừa hoàn lại: \${code}\`;
          setTimeout(() => {
            els.gvgsSyncDot.className = 'live-dot';
            els.gvgsSyncText.textContent = 'Đã kết nối trực tiếp (Realtime)';
          }, 3000);
        }
        return;
      }

      // 1. Cập nhật Bảng 1 (Sheet 1 - 1841 PHIẾU MUA HÀNG EVENT)
      saveLocalStatus(code, isUsed, timeStr, nowTs);
      if (state.items && state.items.length > 0) {
        let item1 = state.items.find(i => (cleanCode && String(i.code).replace(/[^A-Za-z0-9]/g, '').toUpperCase() === cleanCode) || i.rowIndex == rowIndex);
        if (item1 && item1.isUsed !== isUsed) {
          item1.isUsed = !!isUsed;
          item1.usedTime = isUsed ? (timeStr || formatShortTime(new Date().toLocaleTimeString('vi-VN'))) : '';
          syncMeta.sheet1.sig = '';
          updateCachedPayload(nowTs, '');
          renderVouchers();
          hasChanged = true;

          const card = document.getElementById('card-row-' + item1.rowIndex);
          if (card) {
            card.classList.add('flash-updated');
            setTimeout(() => card.classList.remove('flash-updated'), 1500);
          }
        }
      }

      // 2. Cập nhật Bảng 2 (Sheet PMH2 - Phiếu theo User 43751 & 7721)
      savePmh2LocalStatus(code, isUsed, timeStr);
      if (state.pmh2Items && state.pmh2Items.length > 0) {
        let item2 = state.pmh2Items.find(i => String(i.pmhCode).replace(/[^A-Za-z0-9]/g, '').toUpperCase() === cleanCode);
        if (item2 && item2.isUsed !== isUsed) {
          item2.isUsed = !!isUsed;
          item2.usedTime = isUsed ? (timeStr || '') : '';
          syncMeta.pmh2.sig = '';
          updatePmh2CachedPayload(nowTs, '');
          renderPmh2List();
          hasChanged = true;

          const pmh2Cards = document.querySelectorAll('.pmh2-card');
          pmh2Cards.forEach(c => {
            const btn = c.querySelector(\`.btn-copy-pmh2[data-code="\${item2.pmhCode}"]\`);
            if (btn) {
              c.classList.add('flash-updated');
              setTimeout(() => c.classList.remove('flash-updated'), 1500);
            }
          });
        }
      }

      // 3. Hiển thị thông báo nhấp nháy báo hiệu trên thanh trạng thái
      if (hasChanged && els.syncDot && els.syncText) {
        els.syncDot.className = 'sync-dot updating';
        els.syncText.textContent = isUsed 
          ? \`⚡ Trình duyệt khác vừa dùng: \${code}\` 
          : \`🔄 Trình duyệt khác vừa hoàn lại: \${code}\`;
        setTimeout(() => {
          els.syncDot.className = 'sync-dot';
          els.syncText.textContent = 'Đã kết nối trực tiếp (Realtime)';
        }, 3000);
      }
    }

    /**
     * XỬ LÝ GÓI TIN ĐỒNG BỘ ĐẾN TỪ CÁC KÊNH REALTIME
     */
    const processedMsgIds = new Set();
    function handleRealtimeIncomingMessage(rawMessageStr, msgId) {
      if (!rawMessageStr) return;
      if (msgId) {
        if (processedMsgIds.has(msgId)) return;
        processedMsgIds.add(msgId);
        if (processedMsgIds.size > 200) {
          const first = processedMsgIds.values().next().value;
          processedMsgIds.delete(first);
        }
      }
      try {
        let data = typeof rawMessageStr === 'string' ? JSON.parse(rawMessageStr) : rawMessageStr;
        if (!data || data.senderId === state.clientId) return;

        if (data.action === 'markUsed') {
          applyVoucherStateFromRemote(data.code, data.isUsed, data.time, data.rowIndex, data.sheet, data.user, data.timestamp);
        } else if (data.action === 'reloadPmh1' || data.action === 'reloadPmh') {
          // Khi dùng Firebase, onSnapshot đã tự cập nhật -> không tải lại từ Google Sheet
          if (!firebaseDb) loadData(true);
          if (els.syncText) {
            els.syncText.textContent = '⚡ Trình duyệt khác vừa lưu dữ liệu PMH!';
            setTimeout(() => {
              if (els.syncText) els.syncText.textContent = 'Đã kết nối trực tiếp (Realtime)';
            }, 3000);
          }
        } else if (data.action === 'reloadGvgs') {
          if (els.gvgsSyncText) {
            els.gvgsSyncText.textContent = '⚡ Trình duyệt khác vừa lưu dữ liệu Giờ Vàng!';
            setTimeout(() => {
              if (els.gvgsSyncText) els.gvgsSyncText.textContent = 'Đã kết nối trực tiếp (Realtime)';
            }, 3000);
          }
        } else if (data.action === 'reloadPmh2') {
          if (!firebaseDb) loadSheetPmh2GViz();
          if (els.syncText) {
            els.syncText.textContent = '⚡ Trình duyệt khác vừa lưu dữ liệu PMH2!';
            setTimeout(() => {
              if (els.syncText) els.syncText.textContent = 'Đã kết nối trực tiếp (Realtime)';
            }, 3000);
          }
        } else if (data.action === 'setTabVisibility') {
          const prevS1 = state.tabVisibility.sheet1 !== false;
          const prevP2 = !HIDE_PMH2_TAB && state.tabVisibility.pmh2 !== false;
          const prevG1 = state.tabVisibility.gvgs !== false;
          const s1 = data.sheet1 !== false;
          const p2 = HIDE_PMH2_TAB ? false : (data.pmh2 !== false);
          const g1 = data.gvgs !== false;
          if (prevS1 !== s1 || prevP2 !== p2 || prevG1 !== g1) {
            if (typeof window.setTabVisibility === 'function') {
              window.setTabVisibility(s1, p2, g1, true);
            } else {
              state.tabVisibility.sheet1 = s1;
              state.tabVisibility.pmh2 = p2;
              state.tabVisibility.gvgs = g1;
            }
            let msg = '';
            if (!s1 && !p2 && !g1) {
              msg = HIDE_PMH2_TAB
                ? '🔒 Một trình duyệt vừa ẨN CẢ 2 BẢNG phiếu!'
                : '🔒 Một trình duyệt vừa ẨN CẢ 3 BẢNG phiếu!';
            } else if (prevS1 && !s1) {
              msg = '⚡ Một trình duyệt vừa ẨN Bảng "PMH Siêu Thị (Sheet 1)"!';
            } else if (prevG1 && !g1) {
              msg = '⚡ Một trình duyệt vừa ẨN Bảng "PMH Giờ Vàng Giá Sốc"!';
            } else if (prevP2 && !p2) {
              msg = '⚡ Một trình duyệt vừa ẨN Bảng "Phiếu Mua Hàng Admin (PMH2)"!';
            } else {
              msg = '👁️ Một trình duyệt vừa HIỂN THỊ LẠI bảng phiếu!';
            }
            showToast(msg, false, true);
          }
        }
      } catch (err) {}
    }

    /**
     * KHỞI TẠO LẮNG NGHE ĐỒNG BỘ THỜI GIAN THỰC ĐA KÊNH
     */
    function initRealtimeSync() {
      // 1. Lắng nghe cùng trình duyệt qua BroadcastChannel (0ms)
      try {
        if (window.BroadcastChannel && !window.broadcastChannel) {
          window.broadcastChannel = new BroadcastChannel('pmh_sync_channel');
          window.broadcastChannel.onmessage = (e) => {
            const data = e.data;
            if (data && data.senderId !== state.clientId) {
              handleRealtimeIncomingMessage(data);
            }
          };
        }
      } catch (e) {}

      // 2. Lắng nghe đa tab qua storage event (0ms, tối ưu cho Safari/iPhone)
      if (!window._hasStorageListener) {
        window._hasStorageListener = true;
        window.addEventListener('storage', (e) => {
          if (e.key === 'pmh_sync_cross_tab' && e.newValue) {
            try {
              const data = JSON.parse(e.newValue);
              if (data && data.senderId !== state.clientId) {
                handleRealtimeIncomingMessage(data);
              }
            } catch (err) {}
          }
        });
      }

      // 3. Engine A: MQTT Realtime over Secure WebSocket (Tải lười bất đồng bộ sau khi dữ liệu đã hiện để không làm chậm tốc độ tải trang)
      let _mqttScriptRequested = false;
      function loadMqttAndConnect() {
        if (typeof mqtt !== 'undefined') {
          connectMqttBroker();
          return;
        }
        if (_mqttScriptRequested) return;
        _mqttScriptRequested = true;
        try {
          const s = document.createElement('script');
          s.src = 'https://cdnjs.cloudflare.com/ajax/libs/mqtt/5.5.0/mqtt.min.js';
          s.async = true;
          s.onload = () => connectMqttBroker();
          s.onerror = () => { _mqttScriptRequested = false; };
          document.head.appendChild(s);
        } catch (e) {}
      }

      function connectMqttBroker() {
        if (typeof mqtt === 'undefined') return;

        try {
          if (window.mqttClient) {
            try { window.mqttClient.end(); } catch (e) {}
          }

          const brokerList = [
            'wss://broker.emqx.io:8084/mqtt',
            'wss://broker.hivemq.com:8884/mqtt'
          ];
          let currentBrokerIdx = 0;

          function tryConnect() {
            const brokerUrl = brokerList[currentBrokerIdx];
            const clientId = 'pmh_cli_' + Math.random().toString(36).substring(2, 10);
            
            const client = mqtt.connect(brokerUrl, {
              clientId: clientId,
              clean: true,
              connectTimeout: 5000,
              reconnectPeriod: 3000,
              keepalive: 45
            });

            client.on('connect', () => {
              window.mqttClient = client;
              client.subscribe(REALTIME_TOPIC, { qos: 0 });
              client.subscribe(VISIBILITY_TOPIC, { qos: 0 });
              if (els.syncText) {
                els.syncText.textContent = 'Đã kết nối trực tiếp (Realtime)';
              }
            });

            client.on('message', (topic, message) => {
              try {
                handleRealtimeIncomingMessage(message.toString());
              } catch (err) {}
            });

            client.on('error', () => {
              currentBrokerIdx = (currentBrokerIdx + 1) % brokerList.length;
            });
          }

          tryConnect();
        } catch (err) {
          console.warn('Lỗi kết nối MQTT Realtime:', err);
        }
      }

      // Trì hoãn tải 400KB thư viện MQTT tới lúc rảnh (sau khi dữ liệu chính đã hiển thị xong)
      if (!window._mqttLazyScheduled) {
        window._mqttLazyScheduled = true;
        setTimeout(() => scheduleIdleTask(loadMqttAndConnect, 500), 1500);
      }

      // 4. Engine B: Polling dự phòng từ Google Sheets GViz mỗi 2.5 giây cho CẢ 2 BẢNG (Chống rớt mạng)
      // Chỉ bật khi KHÔNG có Firebase. Khi có Firebase, polling Google Sheet sẽ ghi đè dữ liệu mới bằng dữ liệu cũ.
      if (!firebaseDb && !window.gvizPollInterval) {
        window.gvizPollInterval = setInterval(() => {
          if (document.visibilityState === 'visible') {
            if (!state.isLoading) {
              loadData(false);
            }
            loadSheetPmh2GViz();
          }
        }, 2500);
      }
    }

    let _sheet1CacheTimer = null;
    function updateCachedPayload(updatedAt, rawItemsJson) {
      if (_sheet1CacheTimer) clearTimeout(_sheet1CacheTimer);
      _sheet1CacheTimer = setTimeout(() => {
        _sheet1CacheTimer = null;
        try {
          const cacheKey = 'pmh_cached_payload_' + (CONFIG.sheetId ? CONFIG.sheetId.slice(-8) : 'default');
          const payload = {
            success: true,
            sheetName: "1841 - PHIẾU MUA HÀNG EVENT",
            dates: state.dates,
            products: state.products,
            items: state.items,
            updatedAt: updatedAt != null ? updatedAt : (syncMeta.sheet1.updatedAt || 0),
            rawItemsJson: rawItemsJson != null ? rawItemsJson : ''
          };
          localStorage.setItem(cacheKey, JSON.stringify(payload));
        } catch (e) {}
      }, 60);
    }

    function syncToGoogleSheet(rowIndex, isUsed, code) {
      els.syncDot.className = 'sync-dot updating';
      els.syncText.textContent = 'Đang đồng bộ...';

      // 1. Cập nhật trực tiếp lên Firebase Cloud Firestore (0ms - 50ms, dừng lưu về Google Sheet)
      const s1Item = (state.items || []).find(i => normCode(i.code) === normCode(code));
      updateVoucherInFirebase('sheet1', code, isUsed, s1Item ? s1Item.usedTime : '');
      if ((state.pmh2Items || []).some(i => normCode(i.pmhCode) === normCode(code))) {
        updateVoucherInFirebase('pmh2', code, isUsed, s1Item ? s1Item.usedTime : '');
      }

      setTimeout(() => {
        els.syncDot.className = 'sync-dot';
        els.syncText.textContent = '🔥 Firebase Realtime';
      }, 200);
    }

    // Tự động đồng bộ ngầm khi quay lại tab (giãn cách tối thiểu 15 giây, không che màn hình)
    let lastAutoSyncTime = Date.now();
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'visible') {
        const now = Date.now();
        if (now - lastAutoSyncTime > 15000 && !state.isLoading) {
          lastAutoSyncTime = now;
          loadData(false);
        }
      }
    });

    function escapeHtml(text) {
      if (!text) return '';
      return String(text).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
    }

    function escapeRegex(string) {
      return string.replace(/[.*+?^\${}()|[\\]\\\\]/g, '\\\\$&');
    }

    function formatShortTime(timeStr) {
      if (!timeStr) return '';
      const parts = timeStr.split(' ');
      if (parts.length >= 2) {
        const tParts = parts[1].split(':');
        if (tParts.length >= 2) return tParts[0] + ':' + tParts[1];
      }
      return timeStr;
    }

    /**
     * EVENT LISTENERS
     */
    els.dateSelect.addEventListener('change', (e) => {
      state.selectedDate = e.target.value;
      renderVouchers();
    });

    els.btnPrevDate.addEventListener('click', () => {
      if (!state.dates || state.dates.length === 0) return;
      if (state.selectedDate === 'ALL') {
        state.selectedDate = state.dates[state.dates.length - 1];
      } else {
        const curIdx = state.dates.indexOf(state.selectedDate);
        if (curIdx > 0) {
          state.selectedDate = state.dates[curIdx - 1];
        } else {
          state.selectedDate = 'ALL';
        }
      }
      els.dateSelect.value = state.selectedDate;
      renderVouchers();
    });

    els.btnNextDate.addEventListener('click', () => {
      if (!state.dates || state.dates.length === 0) return;
      if (state.selectedDate === 'ALL') {
        state.selectedDate = state.dates[0];
      } else {
        const curIdx = state.dates.indexOf(state.selectedDate);
        if (curIdx !== -1 && curIdx < state.dates.length - 1) {
          state.selectedDate = state.dates[curIdx + 1];
        } else {
          state.selectedDate = 'ALL';
        }
      }
      els.dateSelect.value = state.selectedDate;
      renderVouchers();
    });

    els.btnToday.addEventListener('click', () => {
      const todayStr = getDefaultSystemDate();
      if (state.dates.includes(todayStr)) {
        state.selectedDate = todayStr;
      } else {
        state.selectedDate = 'ALL';
        showToast('ℹ️ Không có phiếu riêng ngày hôm nay (' + todayStr + '), đang hiển thị tất cả các ngày.', false, true);
      }
      els.dateSelect.value = state.selectedDate;
      renderVouchers();
    });

    els.searchInput.addEventListener('input', (e) => {
      state.searchQuery = e.target.value;
      els.btnClearSearch.style.display = state.searchQuery ? 'flex' : 'none';
      renderVouchers();
    });

    els.btnClearSearch.addEventListener('click', () => {
      state.searchQuery = '';
      els.searchInput.value = '';
      els.btnClearSearch.style.display = 'none';
      els.searchInput.focus();
      renderVouchers();
    });

    els.filterTabs.forEach(tab => {
      tab.addEventListener('click', () => {
        els.filterTabs.forEach(t => t.classList.remove('active'));
        tab.classList.add('active');
        state.statusFilter = tab.getAttribute('data-status');
        renderVouchers();
      });
    });

    els.btnRefresh.addEventListener('click', () => {
      // Hiệu ứng xoay icon mượt mà và làm mới trang hiện tại
      els.btnRefresh.style.transform = 'rotate(360deg)';
      els.btnRefresh.style.transition = 'transform 0.4s cubic-bezier(0.4, 0, 0.2, 1)';
      setTimeout(() => {
        window.location.reload();
      }, 150);
    });

    els.btnSettings.addEventListener('click', () => {
      els.cfgSheetId.value = CONFIG.sheetId;
      els.cfgWebAppUrl.value = CONFIG.webAppUrl;
      els.settingsModal.classList.add('active');
    });

    els.btnCloseSettings.addEventListener('click', () => {
      els.settingsModal.classList.remove('active');
    });

    els.btnSaveSettings.addEventListener('click', () => {
      const newSheetId = els.cfgSheetId.value.trim() || CONFIG.defaultSheetId;
      const newWebApp = els.cfgWebAppUrl.value.trim();

      CONFIG.sheetId = newSheetId;
      CONFIG.webAppUrl = newWebApp;

      localStorage.setItem('pmh_sheet_id', newSheetId);
      localStorage.setItem('pmh_webapp_url', newWebApp);

      els.linkOpenSheet.href = \`https://docs.google.com/spreadsheets/d/\${newSheetId}/edit?usp=sharing\`;
      if (els.linkOpenSheetGvgs) els.linkOpenSheetGvgs.href = \`https://docs.google.com/spreadsheets/d/\${newSheetId}/edit?usp=sharing\`;
      if (els.footerSheetLink) els.footerSheetLink.href = \`https://docs.google.com/spreadsheets/d/\${newSheetId}/edit?usp=sharing\`;
      els.settingsModal.classList.remove('active');

      loadData(false);
    });

    const btnSyncFromGSheetToFirebase = document.getElementById('btnSyncFromGSheetToFirebase');
    if (btnSyncFromGSheetToFirebase) {
      btnSyncFromGSheetToFirebase.addEventListener('click', () => {
        btnSyncFromGSheetToFirebase.disabled = true;
        const originalText = btnSyncFromGSheetToFirebase.innerHTML;
        btnSyncFromGSheetToFirebase.textContent = '⏳ Đang nạp từ Google Sheet sang Firebase...';
        showToast('⏳ Đang lấy dữ liệu từ Google Sheet để nạp vào Firebase...', false, true);

        const p1 = new Promise((resolve) => {
          const sheetId = CONFIG.sheetId || CONFIG.defaultSheetId;
          const cb = 'onSyncGSheet1_' + Math.floor(Math.random() * 1000000);
          window[cb] = (res) => {
            delete window[cb];
            const sc = document.getElementById('gviz-sync-s1');
            if (sc) sc.remove();
            parseGvizData(res);
            saveSheet1ToFirebase().then(resolve).catch(resolve);
          };
          const sc = document.createElement('script');
          sc.id = 'gviz-sync-s1';
          sc.src = \`https://docs.google.com/spreadsheets/d/\${sheetId}/gviz/tq?tqx=responseHandler:\${cb}&_=\${Date.now()}\`;
          sc.onerror = () => { delete window[cb]; if (sc.parentNode) sc.remove(); resolve(); };
          document.head.appendChild(sc);
        });

        const p2 = new Promise((resolve) => {
          const sheetId = CONFIG.sheetId || CONFIG.defaultSheetId;
          const cb = 'onSyncGSheet2_' + Math.floor(Math.random() * 1000000);
          window[cb] = (res) => {
            delete window[cb];
            const sc = document.getElementById('gviz-sync-pmh2');
            if (sc) sc.remove();
            parsePmh2GvizData(res);
            savePmh2ToFirebase().then(resolve).catch(resolve);
          };
          const sc = document.createElement('script');
          sc.id = 'gviz-sync-pmh2';
          sc.src = \`https://docs.google.com/spreadsheets/d/\${sheetId}/gviz/tq?sheet=PMH2&tqx=responseHandler:\${cb}&_=\${Date.now()}\`;
          sc.onerror = () => { delete window[cb]; if (sc.parentNode) sc.remove(); resolve(); };
          document.head.appendChild(sc);
        });

        Promise.all([p1, p2]).then(() => {
          btnSyncFromGSheetToFirebase.disabled = false;
          btnSyncFromGSheetToFirebase.innerHTML = originalText;
          showToast('✅ Đã nạp thành công toàn bộ dữ liệu từ Google Sheet sang Firebase Firestore!', false, true);
        }).catch((err) => {
          btnSyncFromGSheetToFirebase.disabled = false;
          btnSyncFromGSheetToFirebase.innerHTML = originalText;
          showToast('❌ Lỗi nạp dữ liệu: ' + (err.message || err), false, true);
        });
      });
    }

    /**
     * =========================================================================
     * CLONE SYSTEM CONTROLLER (QUẢN TRỊ BẢN SAO & TẠO LINK RÚT GỌN)
     * =========================================================================
     */
    function getBaseAppUrl() {
      const loc = window.location;
      return (loc.origin + loc.pathname).replace(/\\/+$/, '');
    }

    function getCloneShareUrl(slug) {
      const base = getBaseAppUrl();
      return \`\${base}/?s=\${encodeURIComponent(slug)}\`;
    }

    let adminBannerVisible = false; // Mặc định = false (Ẩn thanh Admin)

    function setAdminBannerVisibility(visible) {
      adminBannerVisible = !!visible;
      if (CONFIG.isClone) {
        if (els.adminToggleBar) els.adminToggleBar.style.display = 'none';
        if (els.adminTopBanner) els.adminTopBanner.style.display = 'none';
        return;
      }

      if (els.adminToggleBar) els.adminToggleBar.style.display = 'flex';

      if (els.adminTopBanner) {
        els.adminTopBanner.style.display = adminBannerVisible ? 'flex' : 'none';
      }

      if (els.btnToggleAdminBanner) {
        if (adminBannerVisible) {
          els.btnToggleAdminBanner.classList.add('active');
          if (els.adminToggleEye) els.adminToggleEye.textContent = '👁️';
          if (els.adminToggleStatus) els.adminToggleStatus.textContent = 'Đang Hiện';
        } else {
          els.btnToggleAdminBanner.classList.remove('active');
          if (els.adminToggleEye) els.adminToggleEye.textContent = '👁️‍🗨️';
          if (els.adminToggleStatus) els.adminToggleStatus.textContent = 'Đang Ẩn';
        }
      }
    }

    function updateCloneHeaderUI() {
      if (CONFIG.isClone) {
        setAdminBannerVisibility(false);
        if (els.cloneTopBanner) els.cloneTopBanner.style.display = 'flex';
        if (els.cloneBannerTitle) els.cloneBannerTitle.textContent = 'BẢN SAO: ' + (CONFIG.branchName || CONFIG.cloneSlug).toUpperCase();
        if (els.cloneBannerSlug) els.cloneBannerSlug.textContent = CONFIG.cloneSlug;
        const sheetUrl = \`https://docs.google.com/spreadsheets/d/\${CONFIG.sheetId}/edit?usp=sharing\`;
        if (els.btnOpenCloneSheet) els.btnOpenCloneSheet.href = sheetUrl;
        if (els.linkOpenSheet) els.linkOpenSheet.href = sheetUrl;
        if (els.linkOpenSheetGvgs) els.linkOpenSheetGvgs.href = sheetUrl;
        if (els.footerSheetLink) els.footerSheetLink.href = sheetUrl;
        if (els.sheetInfo) els.sheetInfo.textContent = (CONFIG.branchName || CONFIG.cloneSlug) + ' ⚡';
        document.title = \`Tra Cứu Phiếu Mua Hàng - \${CONFIG.branchName || CONFIG.cloneSlug}\`;
      } else {
        if (els.cloneTopBanner) els.cloneTopBanner.style.display = 'none';
        const clones = getStoredClones();
        if (els.adminCloneCountBadge) els.adminCloneCountBadge.textContent = clones.length;
        if (els.adminToggleCountBadge) els.adminToggleCountBadge.textContent = clones.length;
        setAdminBannerVisibility(adminBannerVisible); // Mặc định = false
        document.title = 'Tra Cứu Phiếu Mua Hàng Siêu Tốc (Link Gốc Admin Quản Trị)';
      }
    }

    function renderClonesTable() {
      if (!els.cloneTableBody) return;
      const clones = getStoredClones();
      if (els.adminCloneCountBadge) els.adminCloneCountBadge.textContent = clones.length;
      if (els.adminToggleCountBadge) els.adminToggleCountBadge.textContent = clones.length;

      if (!clones || clones.length === 0) {
        els.cloneTableBody.innerHTML = \`
          <tr>
            <td colspan="4" style="text-align: center; color: #94a3b8; padding: 24px;">
              Chưa có bản sao nào được tạo. Hãy dùng form bên trên để thêm bản sao chi nhánh đầu tiên!
            </td>
          </tr>
        \`;
        return;
      }

      let html = '';
      clones.forEach((c) => {
        const shareUrl = getCloneShareUrl(c.slug);
        const sheetUrl = \`https://docs.google.com/spreadsheets/d/\${c.sheetId}/edit?usp=sharing\`;
        const displayName = escapeHtml(c.name || c.slug);
        const displaySlug = escapeHtml(c.slug);
        const displaySheetId = escapeHtml(c.sheetId);

        html += \`
          <tr>
            <td>
              <span class="clone-slug-tag">\${displaySlug}</span>
            </td>
            <td>
              <div style="font-weight:700; color:#0f172a;">\${displayName}</div>
              <div style="font-size:11px; color:#64748b;">\${c.createdAt ? escapeHtml(c.createdAt) : ''}</div>
            </td>
            <td>
              <a href="\${sheetUrl}" target="_blank" style="color:#0284c7; font-family:monospace; font-size:11px; text-decoration:none;" title="Mở Google Sheet">\${displaySheetId.slice(0, 16)}... ↗</a>
            </td>
            <td>
              <div class="clone-actions-cell">
                <button type="button" class="btn-clone-act btn-clone-copy" onclick="handleCopyCloneLink('\${displaySlug}')" title="Sao chép link nhân bản để gửi cho người dùng">
                  📋 <span>Copy Link</span>
                </button>
                <a href="\${shareUrl}" target="_blank" class="btn-clone-act btn-clone-open" title="Mở thử bản sao này trong tab mới">
                  ↗️ <span>Mở</span>
                </a>
                <button type="button" class="btn-clone-act btn-clone-del" onclick="handleDeleteClone('\${displaySlug}')" title="Xóa bản sao">
                  🗑️
                </button>
              </div>
            </td>
          </tr>
        \`;
      });
      els.cloneTableBody.innerHTML = html;
    }

    window.handleCopyCloneLink = function(slug) {
      const shareUrl = getCloneShareUrl(slug);
      copyToClipboard(shareUrl).then(() => {
        showToast(\`<span>📋</span> <span>Đã sao chép link bản sao: <b>\${slug}</b></span>\`, false, true);
      });
    };

    window.handleDeleteClone = function(slug) {
      if (!confirm(\`Bạn có chắc chắn muốn xóa bản sao "\${slug}" khỏi danh sách?\`)) return;
      const clones = getStoredClones().filter(c => c.slug !== slug);
      saveStoredClones(clones);
      renderClonesTable();

      // Đồng bộ xóa trên Google Sheet
      if (CONFIG.webAppUrl) {
        fetch(\`\${CONFIG.webAppUrl}?action=deleteClone&slug=\${encodeURIComponent(slug)}&_=\${Date.now()}\`, { mode: 'no-cors' }).catch(() => {});
      }
      showToast(\`<span>🗑️</span> <span>Đã xóa bản sao: <b>\${slug}</b></span>\`, false, true);
    };

    function fetchClonesFromMasterGviz() {
      return new Promise((resolve) => {
        const callbackName = 'onClonesGvizLoaded_' + Math.floor(Math.random() * 1000000);
        let finished = false;

        const timer = setTimeout(() => {
          if (!finished) {
            finished = true;
            delete window[callbackName];
            resolve(getStoredClones());
          }
        }, 4000);

        window[callbackName] = function(res) {
          if (finished) return;
          finished = true;
          clearTimeout(timer);
          delete window[callbackName];
          const scriptEl = document.getElementById('gviz-clones-script');
          if (scriptEl) scriptEl.remove();

          try {
            if (res && res.table && res.table.rows) {
              const rows = res.table.rows;
              const clones = [];
              for (let i = 0; i < rows.length; i++) {
                const r = rows[i];
                if (!r || !r.c) continue;
                const getVal = (idx) => (r.c[idx] ? (r.c[idx].v != null ? r.c[idx].v : r.c[idx].f) : '');
                const slug = String(getVal(0) || '').trim().toLowerCase();
                const name = String(getVal(1) || '').trim();
                const sId = String(getVal(2) || '').trim();
                const webApp = String(getVal(3) || '').trim();
                const status = String(getVal(4) || 'active').trim().toLowerCase();
                const createdAt = String(getVal(5) || '').trim();

                if (slug && sId && slug !== 'tên rút gọn (slug)') {
                  clones.push({
                    slug,
                    name: name || slug,
                    sheetId: extractSheetId(sId),
                    webAppUrl: webApp,
                    status,
                    createdAt
                  });
                }
              }

              if (clones.length > 0) {
                const currentLocal = getStoredClones();
                const map = {};
                currentLocal.forEach(c => { if (c.slug) map[c.slug] = c; });
                clones.forEach(c => { map[c.slug] = c; });
                const merged = Object.values(map);
                saveStoredClones(merged);
                renderClonesTable();

                if (CONFIG.isClone && CONFIG.cloneSlug && map[CONFIG.cloneSlug]) {
                  const matched = map[CONFIG.cloneSlug];
                  if (CONFIG.sheetId !== matched.sheetId) {
                    CONFIG.sheetId = matched.sheetId;
                    CONFIG.branchName = matched.name;
                    updateCloneHeaderUI();
                    loadData(true);
                  }
                }
                resolve(merged);
                return;
              }
            }
          } catch (err) {
            console.warn('Lỗi phân tích bảng Clones từ GViz:', err);
          }
          resolve(getStoredClones());
        };

        const gvizUrl = \`https://docs.google.com/spreadsheets/d/\${CONFIG.defaultSheetId}/gviz/tq?sheet=CLONES&tqx=responseHandler:\${callbackName}&_=\${Date.now()}\`;
        const oldScript = document.getElementById('gviz-clones-script');
        if (oldScript) oldScript.remove();

        const script = document.createElement('script');
        script.id = 'gviz-clones-script';
        script.src = gvizUrl;
        script.onerror = function() {
          if (!finished) {
            finished = true;
            clearTimeout(timer);
            delete window[callbackName];
            if (script.parentNode) script.remove();
            resolve(getStoredClones());
          }
        };
        document.head.appendChild(script);
      });
    }

    function initCloneSystem() {
      updateCloneHeaderUI();
      renderClonesTable();

      // Nút Icon Ẩn/Hiện Thanh Quản Trị Admin (Mặc định = Ẩn / False)
      if (els.btnToggleAdminBanner) {
        els.btnToggleAdminBanner.addEventListener('click', () => {
          setAdminBannerVisibility(!adminBannerVisible);
        });
      }

      // Nút Icon Ẩn Thanh trên chính thanh Admin Top Banner
      if (els.btnHideAdminBanner) {
        els.btnHideAdminBanner.addEventListener('click', () => {
          setAdminBannerVisibility(false);
        });
      }

      // Cập nhật preview URL khi người dùng gõ tên rút gọn (slug)
      if (els.inputCloneSlug && els.clonePreviewUrl) {
        els.inputCloneSlug.addEventListener('input', (e) => {
          const raw = e.target.value;
          const clean = raw.toLowerCase().replace(/[^a-z0-9_-]/g, '');
          if (clean !== raw) e.target.value = clean;
          els.clonePreviewUrl.textContent = clean ? getCloneShareUrl(clean) : \`\${getBaseAppUrl()}/?s=...\`;
        });
      }

      // Mở modal quản lý bản sao
      if (els.btnOpenCloneManager) {
        els.btnOpenCloneManager.addEventListener('click', () => {
          renderClonesTable();
          els.cloneManagerModal.classList.add('active');
          fetchClonesFromMasterGviz();
        });
      }

      // Đóng modal quản lý bản sao
      const closeModal = () => {
        if (els.cloneManagerModal) els.cloneManagerModal.classList.remove('active');
      };
      if (els.btnCloseCloneManager) els.btnCloseCloneManager.addEventListener('click', closeModal);
      if (els.btnCloseCloneManagerBottom) els.btnCloseCloneManagerBottom.addEventListener('click', closeModal);
      if (els.cloneManagerModal) {
        els.cloneManagerModal.addEventListener('click', (e) => {
          if (e.target === els.cloneManagerModal) closeModal();
        });
      }

      // Nút tải lại danh sách bản sao
      if (els.btnRefreshClonesList) {
        els.btnRefreshClonesList.addEventListener('click', () => {
          els.cloneTableBody.innerHTML = \`
            <tr>
              <td colspan="4" style="text-align: center; color: #0284c7; padding: 20px;">
                Đang tải lại danh sách bản sao từ Google Sheet...
              </td>
            </tr>
          \`;
          fetchClonesFromMasterGviz().then(() => {
            renderClonesTable();
            showToast('<span>🔄</span> <span>Đã làm mới danh sách bản sao!</span>', false, true);
          });
        });
      }

      // Lưu bản sao mới
      if (els.btnSaveCloneRecord) {
        els.btnSaveCloneRecord.addEventListener('click', () => {
          const rawSlug = (els.inputCloneSlug.value || '').trim().toLowerCase();
          const cleanSlug = rawSlug.replace(/[^a-z0-9_-]/g, '');
          const name = (els.inputCloneName.value || '').trim() || cleanSlug.toUpperCase();
          const rawSheet = (els.inputCloneSheetId.value || '').trim();
          const cleanSheetId = extractSheetId(rawSheet);

          if (!cleanSlug) {
            alert('Vui lòng nhập tên rút gọn (slug)! Chỉ gồm chữ thường a-z, số 0-9 và dấu gạch -');
            els.inputCloneSlug.focus();
            return;
          }

          if (!cleanSheetId) {
            alert('Vui lòng nhập link hoặc ID Google Sheet bản sao!');
            els.inputCloneSheetId.focus();
            return;
          }

          const clones = getStoredClones();
          const existingIdx = clones.findIndex(c => c.slug === cleanSlug);
          const newClone = {
            slug: cleanSlug,
            name: name,
            sheetId: cleanSheetId,
            webAppUrl: '',
            status: 'active',
            createdAt: new Date().toLocaleString('vi-VN')
          };

          if (existingIdx !== -1) {
            clones[existingIdx] = newClone;
          } else {
            clones.unshift(newClone);
          }

          saveStoredClones(clones);
          renderClonesTable();

          // Reset form
          els.inputCloneSlug.value = '';
          els.inputCloneName.value = '';
          els.inputCloneSheetId.value = '';
          if (els.clonePreviewUrl) els.clonePreviewUrl.textContent = \`\${getBaseAppUrl()}/?s=...\`;

          // Gửi lưu ngầm vào tab CLONES của Master Sheet qua Web App
          if (CONFIG.webAppUrl) {
            const saveUrl = \`\${CONFIG.webAppUrl}?action=saveClone&slug=\${encodeURIComponent(cleanSlug)}&name=\${encodeURIComponent(name)}&sheetId=\${encodeURIComponent(cleanSheetId)}&_=\${Date.now()}\`;
            fetch(saveUrl, { mode: 'no-cors' }).catch(() => {});
          }

          const shareUrl = getCloneShareUrl(cleanSlug);
          showToast(\`<span>🎉</span> <span>Đã tạo bản sao <b>\${cleanSlug}</b> thành công!</span>\`, false, true);
        });
      }

      // Chỉ tải danh sách CLONES từ Google Sheet ngay lúc mở trang nếu đây là link bản sao chưa có trong bộ nhớ cục bộ
      if (CONFIG.isClone && CONFIG.cloneSlug && CONFIG.sheetId === MASTER_SHEET_ID) {
        fetchClonesFromMasterGviz();
      }
    }

    /**
     * ĐỌC TỨC THÌ TỪ BỘ NHỚ ĐỆM (CACHE)
     * Giúp hiển thị giao diện ngay lập tức trong 0.01 giây khi vừa mở trang
     */
    function loadCachedData() {
      try {
        const cacheKey = 'pmh_cached_payload_' + (CONFIG.sheetId ? CONFIG.sheetId.slice(-8) : 'default');
        const cached = localStorage.getItem(cacheKey) || localStorage.getItem('pmh_cached_payload');
        if (cached) {
          const res = JSON.parse(cached);
          if (res && res.items && res.items.length > 0) {
            if (res.updatedAt && res.rawItemsJson) {
              syncMeta.sheet1.updatedAt = Number(res.updatedAt) || 0;
              syncMeta.sheet1.sig = syncMeta.sheet1.updatedAt + '|' + res.rawItemsJson;
            }
            onDataLoaded(Object.assign({ success: true }, res), true);
          }
        }
      } catch (e) {
        console.warn('Lỗi nạp cache:', e);
      }
    }

    let _instantUiBooted = false;
    function bootInstantUI() {
      if (_instantUiBooted) return;
      _instantUiBooted = true;

      els.cfgSheetId.value = CONFIG.sheetId;
      els.cfgWebAppUrl.value = CONFIG.webAppUrl;
      const sheetUrl = \`https://docs.google.com/spreadsheets/d/\${CONFIG.sheetId}/edit?usp=sharing\`;
      els.linkOpenSheet.href = sheetUrl;
      if (els.linkOpenSheetGvgs) els.linkOpenSheetGvgs.href = sheetUrl;
      if (els.footerSheetLink) els.footerSheetLink.href = sheetUrl;

      // Đã tắt đồng hồ nhảy thời gian thực theo yêu cầu để giảm tải CPU/repaint

      // Bước 0.5: Khởi tạo hệ thống bản sao & bộ điều khiển 3 bảng
      initCloneSystem();
      initPmh1Controls();
      initGvgsControls();
      initPmh2Controls();

      // Bước 1: Nạp cache tức thì (0.01s người dùng thấy danh sách ngay lập tức)
      loadCachedData();
      loadGvgsCachedData();
      if (!HIDE_PMH2_TAB) loadPmh2CachedData();

      // Bước 1.5: Tải song song 4 document Firestore qua REST API (1 RTT HTTP/2, không cần chờ tải xong SDK 350KB)
      prefetchFromFirestoreRest();

      // Bước 2: Kênh đồng bộ 0ms cùng trình duyệt (BroadcastChannel + storage) & hẹn tải lười MQTT
      initRealtimeSync();
    }

    // Chạy khởi động giao diện + cache + REST prefetch NGAY LẬP TỨC (không chờ defer Firebase SDK)
    bootInstantUI();

    // Khi defer Firebase SDK tải xong (DOMContentLoaded): gắn kết nối Realtime onSnapshot & IndexedDB Persistence
    document.addEventListener('DOMContentLoaded', () => {
      bootInstantUI();
      initFirebaseSync();
    });

    function getFallbackData() {
      const sampleDates = ["18/09/2026", "19/09/2026", "20/09/2026", "21/09/2026", "22/09/2026", "23/09/2026", "24/09/2026", "25/09/2026", "26/09/2026", "27/09/2026"];
      return {
        success: true,
        sheetName: "1841 - PHIẾU MUA HÀNG EVENT",
        dates: sampleDates,
        products: [],
        items: []
      };
    }
  </script>
</body>
</html>
`;
