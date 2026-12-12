
/************************************************************
 * HỆ THỐNG QUẢN LÝ THĂM THÂN - TRUNG ĐOÀN 568
 * BẢN BỔ SUNG QUẢN TRỊ VÀ PHÂN QUYỀN
 *
 * Dữ liệu đăng ký: tieudoanhy2 (A-N)
 * Tài khoản: TAI_KHOAN
 * Nhật ký: NHAT_KY
 * Cấu hình: Script Properties
 ************************************************************/

const SHEET_NAME = "tieudoanhy2";
const USER_SHEET = "TAI_KHOAN";
const LOG_SHEET = "NHAT_KY";
const MEMBER_SHEET = "CHI_TIET_THAN_NHAN";
const ROSTER_CONFIG_SHEET = "CAU_HINH_THAM_THAN";

const ROLES = ["admin", "manager", "gate"];
const SESSION_SECONDS = 21600; // 6 giờ

// ==========================================================
// HÀM DÙNG CHUNG
// ==========================================================

function getSheet() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!s) throw new Error("Không tìm thấy trang tính: " + SHEET_NAME);
  return s;
}
// ==========================================================
// BẢNG LƯU CHI TIẾT TỪNG THÂN NHÂN
// ==========================================================

function getMemberSheet() {
  return getOrCreateSheet(MEMBER_SHEET, [
    "Mã QR nhóm",
    "STT",
    "Họ tên thân nhân",
    "Số CCCD",
    "Mối quan hệ",
    "Trạng thái",
    "Thời gian vào",
    "Thời gian ra"
  ]);
}
// LẤY DANH SÁCH THÂN NHÂN THEO MÃ QR NHÓM
function getMembersByQR(maQR) {
  const s = getMemberSheet();
  const values = s.getDataRange().getDisplayValues();
  const result = [];

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === String(maQR).trim()) {
      result.push({
        maQR: values[i][0],
        stt: values[i][1],
        hoten: values[i][2],
        cccd: values[i][3],
        quanhe: values[i][4],
        trangthai: values[i][5],
        thoigianvao: values[i][6],
        thoigianra: values[i][7]
      });
    }
  }

  return result;
}
function getOrCreateSheet(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(name);

  if (!s) {
    s = ss.insertSheet(name);
    s.appendRow(headers);
    s.setFrozenRows(1);
  } else if (s.getLastRow() === 0) {
    s.appendRow(headers);
    s.setFrozenRows(1);
  }

  return s;
}

function getUserSheet() {
  const s = getOrCreateSheet(USER_SHEET, [
    "Tên đăng nhập",
    "Mật khẩu mã hóa",
    "Muối",
    "Họ tên",
    "Vai trò",
    "Trạng thái",
    "Ngày tạo",
    "Ngày cập nhật",
    "Đổi mật khẩu lần đầu",
    "Đơn vị phụ trách"
  ]);

  // Bổ sung tiêu đề cột J nếu bảng tài khoản cũ mới có 9 cột.
  if (!String(s.getRange(1, 10).getDisplayValue()).trim()) {
    s.getRange(1, 10).setValue("Đơn vị phụ trách");
  }
  return s;
}

function getLogSheet() {
  return getOrCreateSheet(LOG_SHEET, [
    "Thời gian",
    "Tên đăng nhập",
    "Họ tên",
    "Hoạt động",
    "Nội dung",
    "Vai trò"
  ]);
}

function jsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function getCurrentTime() {
  return Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    "dd/MM/yyyy HH:mm:ss"
  );
}

function findRowByQR(sheet, maQR) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;

  const list = sheet.getRange(2, 14, lastRow - 1, 1).getDisplayValues();

  for (let i = 0; i < list.length; i++) {
    if (String(list[i][0]).trim() === String(maQR).trim()) {
      return i + 2;
    }
  }

  return -1;
}

// ==========================================================
// MÃ HÓA MẬT KHẨU
// ==========================================================

function hashPassword(password, salt) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(salt) + ":" + String(password),
    Utilities.Charset.UTF_8
  );

  return Utilities.base64EncodeWebSafe(bytes);
}

function createSalt() {
  return Utilities.getUuid() + Utilities.getUuid();
}

function validPassword(password) {
  return typeof password === "string" && password.length >= 8;
}

// ==========================================================
// NHẬT KÝ HOẠT ĐỘNG
// ==========================================================

function writeLog(user, action, detail) {
  try {
    getLogSheet().appendRow([
      getCurrentTime(),
      user ? user.username : "SYSTEM",
      user ? user.fullname : "Hệ thống",
      action,
      detail || "",
      user ? user.role : "system"
    ]);
  } catch (e) {
    console.error("Không ghi được nhật ký:", e);
  }
}

// ==========================================================
// KHỞI TẠO HỆ THỐNG QUẢN TRỊ - CHẠY MỘT LẦN
// ==========================================================

function setupAdminSystem() {
  const users = getUserSheet();
  getLogSheet();

  if (users.getLastRow() > 1) {
    Logger.log("Đã có tài khoản. Không tạo tài khoản mặc định mới.");
    return;
  }

  const username = "admin";
  const password = Utilities.getUuid().replace(/-/g, "").substring(0, 12) + "A!";
  const salt = createSalt();

  users.appendRow([
    username,
    hashPassword(password, salt),
    salt,
    "Quản trị viên",
    "admin",
    true,
    getCurrentTime(),
    getCurrentTime(),
    true
  ]);

  Logger.log("TÀI KHOẢN QUẢN TRỊ BAN ĐẦU");
  Logger.log("Tên đăng nhập: " + username);
  Logger.log("Mật khẩu: " + password);
  Logger.log("Hãy lưu mật khẩu này và đăng nhập để đổi mật khẩu.");
}

// ==========================================================
// ĐỌC TÀI KHOẢN
// ==========================================================

function getUsers() {
  const s = getUserSheet();
  const values = s.getDataRange().getValues();
  const result = [];

  for (let i = 1; i < values.length; i++) {
    result.push({
      row: i + 1,
      username: values[i][0],
      fullname: values[i][3],
      role: values[i][4],
      active: values[i][5] === true,
      created: values[i][6],
      updated: values[i][7],
      mustChange: values[i][8] === true,
      donvi: String(values[i][9] || "").trim()
    });
  }

  return result;
}

function findUser(username) {
  const s = getUserSheet();
  const values = s.getDataRange().getValues();
  const target = String(username || "").trim().toLowerCase();

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).toLowerCase() === target) {
      return {
        row: i + 1,
        username: String(values[i][0]),
        passwordHash: String(values[i][1]),
        salt: String(values[i][2]),
        fullname: String(values[i][3]),
        role: String(values[i][4]),
        active: values[i][5] === true,
        mustChange: values[i][8] === true,
        donvi: String(values[i][9] || "").trim()
      };
    }
  }

  return null;
}
// ==========================================================
// PHIÊN ĐĂNG NHẬP
// ==========================================================

function createSession(user) {
  const token = Utilities.getUuid() + Utilities.getUuid();

  CacheService.getScriptCache().put(
    "SESSION_" + token,
    JSON.stringify({
      username: user.username,
      fullname: user.fullname,
      role: user.role,
      mustChange: user.mustChange
    }),
    SESSION_SECONDS
  );

  return token;
}

function getSession(token) {
  if (!token) return null;

  const value = CacheService.getScriptCache()
    .get("SESSION_" + token);

  if (!value) return null;

  try {
    const session = JSON.parse(value);
    const user = findUser(session.username);

    if (!user || !user.active) return null;

    return {
      username: user.username,
      fullname: user.fullname,
      role: user.role,
      mustChange: user.mustChange,
      donvi: user.donvi
    };

  } catch (e) {
    return null;
  }
}

function requireRole(token, allowedRoles) {
  const user = getSession(token);

  if (!user) {
    throw new Error("Phiên đăng nhập không hợp lệ hoặc đã hết hạn.");
  }

  if (allowedRoles.indexOf(user.role) === -1) {
    throw new Error("Bạn không có quyền thực hiện chức năng này.");
  }

  return user;
}

// ==========================================================
// QUẢN LÝ TÀI KHOẢN
// ==========================================================

function saveUser(payload, currentUser) {
  const username = String(payload.username || "").trim().toLowerCase();
  const fullname = String(payload.fullname || "").trim();
  const role = String(payload.role || "").trim();
  const password = String(payload.password || "");

  if (!currentUser || currentUser.role !== "admin") {
    throw new Error("Bạn không có quyền quản lý tài khoản.");
  }

  if (!/^[a-z0-9._-]{3,30}$/.test(username)) {
    throw new Error("Tên đăng nhập không hợp lệ.");
  }

  if (!fullname) {
    throw new Error("Vui lòng nhập họ tên.");
  }

  if (ROLES.indexOf(role) === -1) {
    throw new Error("Vai trò không hợp lệ.");
  }

  const existing = findUser(username);
  const s = getUserSheet();

  const donvi = role === "manager"
    ? String(
        payload.donvi !== undefined
          ? payload.donvi
          : (existing ? existing.donvi : "")
      ).trim()
    : "";

  if (role === "manager" && !["đại đội 1", "đại đội 2", "đại đội 3"].includes(donvi.toLowerCase())) {
    throw new Error("Tài khoản Chính trị viên Đại đội phải được gán đúng Đại đội 1, Đại đội 2 hoặc Đại đội 3.");
  }

  if (password && !validPassword(password)) {
    throw new Error("Mật khẩu phải có ít nhất 8 ký tự.");
  }

  if (existing) {

    s.getRange(existing.row, 4).setValue(fullname);
    s.getRange(existing.row, 5).setValue(role);
    s.getRange(existing.row, 8).setValue(getCurrentTime());
    s.getRange(existing.row, 10).setValue(donvi);

    if (payload.active !== undefined) {
      s.getRange(existing.row, 6)
        .setValue(payload.active === true);
    }

    if (password) {
      const salt = createSalt();

      s.getRange(existing.row, 2)
        .setValue(hashPassword(password, salt));

      s.getRange(existing.row, 3).setValue(salt);
      s.getRange(existing.row, 9).setValue(true);
    }

    writeLog(
      currentUser,
      "CẬP NHẬT TÀI KHOẢN",
      username
    );

    return "Đã cập nhật tài khoản.";
  }

  if (!validPassword(password)) {
    throw new Error("Mật khẩu tạo mới phải có ít nhất 8 ký tự.");
  }

  const salt = createSalt();

  s.appendRow([
    username,
    hashPassword(password, salt),
    salt,
    fullname,
    role,
    true,
    getCurrentTime(),
    getCurrentTime(),
    true,
    donvi
  ]);

  writeLog(
    currentUser,
    "TẠO TÀI KHOẢN",
    username
  );

  return "Đã tạo tài khoản mới.";
}

function disableUser(username, currentUser) {
  username = String(username || "").trim().toLowerCase();

  if (username === currentUser.username) {
    throw new Error("Không thể tự khóa tài khoản đang đăng nhập.");
  }

  const target = findUser(username);
  if (!target) throw new Error("Không tìm thấy tài khoản.");

  if (target.role === "admin" && target.active) {
    const admins = getUsers().filter(u => u.role === "admin" && u.active);
    if (admins.length <= 1) {
      throw new Error("Không thể khóa quản trị viên cuối cùng.");
    }
  }

  getUserSheet().getRange(target.row, 6).setValue(false);
  writeLog(currentUser, "KHÓA TÀI KHOẢN", username);

  return "Đã khóa tài khoản.";
}

function resetUserPassword(username, newPassword, currentUser) {
  username = String(username || "").trim().toLowerCase();

  if (!validPassword(newPassword)) {
    throw new Error("Mật khẩu mới phải có ít nhất 8 ký tự.");
  }

  const target = findUser(username);
  if (!target) throw new Error("Không tìm thấy tài khoản.");

  const salt = createSalt();
  const s = getUserSheet();

  s.getRange(target.row, 2).setValue(hashPassword(newPassword, salt));
  s.getRange(target.row, 3).setValue(salt);
  s.getRange(target.row, 8).setValue(getCurrentTime());
  s.getRange(target.row, 9).setValue(true);

  writeLog(currentUser, "CẤP LẠI MẬT KHẨU", username);

  return "Đã cấp lại mật khẩu. Người dùng phải đổi mật khẩu khi đăng nhập.";
}

// ==========================================================
// CẤU HÌNH HỆ THỐNG
// ==========================================================

function readConfig() {
  const props = PropertiesService.getScriptProperties();
  return {
    tenHeThong: props.getProperty("CFG_TEN_HE_THONG") || "Hệ thống quản lý thăm thân",
    tenDonVi: props.getProperty("CFG_TEN_DON_VI") || "Trung đoàn 568",
    tuDongLamMoi: props.getProperty("CFG_TU_DONG_LAM_MOI") || "5000",
    ghiChu: props.getProperty("CFG_GHI_CHU") || ""
  };
}

function saveConfig(config, user) {
  const props = PropertiesService.getScriptProperties();

  props.setProperties({
    CFG_TEN_HE_THONG: String(config.tenHeThong || "").trim(),
    CFG_TEN_DON_VI: String(config.tenDonVi || "").trim(),
    CFG_TU_DONG_LAM_MOI: String(config.tuDongLamMoi || "5000"),
    CFG_GHI_CHU: String(config.ghiChu || "").trim()
  });

  writeLog(user, "CẬP NHẬT CẤU HÌNH", "Cập nhật cấu hình hệ thống");
  return "Đã lưu cấu hình.";
}

// ==========================================================
// TỔNG QUÂN SỐ VÀ THỐNG KÊ QUÂN NHÂN ĐƯỢC THĂM
// Lưu riêng để không thay đổi cấu trúc các sheet hiện có.
// ==========================================================

function getRosterConfigSheet() {
  return getOrCreateSheet(ROSTER_CONFIG_SHEET, [
    "Khóa",
    "Giá trị",
    "Cập nhật lúc",
    "Người cập nhật"
  ]);
}

function getRosterTotalValue() {
  const s = getRosterConfigSheet();
  const values = s.getDataRange().getDisplayValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === "TONG_QUAN_SO") {
      const n = Number(values[i][1]);
      return Number.isInteger(n) && n >= 0 ? n : 0;
    }
  }
  return 0;
}

function countVisitedSoldiers(user) {
  const values = getSheet().getDataRange().getDisplayValues();
  const people = new Set();
  const unitFilter = user && user.role === "manager"
    ? String(user.donvi || "").trim().toLowerCase()
    : "";

  for (let i = 1; i < values.length; i++) {
    const name = String(values[i][5] || "").trim().toLowerCase();
    if (!name) continue;
    const unit = String(values[i][8] || "").trim().toLowerCase();
    const status = String(values[i][10] || "").trim();
    if (unitFilter && unit !== unitFilter) continue;
    // Chỉ tính quân nhân đã thực sự có thân nhân vào đơn vị.
    if (status !== "Đã vào" && status !== "Đã ra") continue;
    people.add(name + "|" + unit);
  }
  return people.size;
}

function getRosterStats(user) {
  user = user || null;
  const rosterSheet = getQuanNhanSheet();
  const rosterRows = rosterSheet.getDataRange().getDisplayValues();
  const unitFilter = user && user.role === "manager"
    ? String(user.donvi || "").trim().toLowerCase()
    : "";
  let tongQuanSo = 0;

  for (let i = 1; i < rosterRows.length; i++) {
    const name = String(rosterRows[i][1] || "").trim();
    const unit = String(rosterRows[i][3] || "").trim().toLowerCase();
    if (!name) continue;
    if (unitFilter && unit !== unitFilter) continue;
    tongQuanSo++;
  }

  const daDuocTham = countVisitedSoldiers(user);
  return {
    success: true,
    tongQuanSo: tongQuanSo,
    daDuocTham: daDuocTham,
    chuaDuocTham: Math.max(0, tongQuanSo - daDuocTham)
  };
}

function saveRosterTotalValue(value, user) {
  const total = Number(value);
  if (!Number.isSafeInteger(total) || total < 0) {
    throw new Error("Tổng quân số phải là số nguyên không âm.");
  }

  const s = getRosterConfigSheet();
  const values = s.getDataRange().getDisplayValues();
  let row = -1;
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === "TONG_QUAN_SO") {
      row = i + 1;
      break;
    }
  }
  const record = ["TONG_QUAN_SO", total, getCurrentTime(), user ? user.username : ""];
  if (row === -1) s.appendRow(record);
  else s.getRange(row, 1, 1, record.length).setValues([record]);

  writeLog(user, "CẬP NHẬT TỔNG QUÂN SỐ", String(total));
  return getRosterStats();
}

// ==========================================================
// ĐĂNG NHẬP VÀ ĐỔI MẬT KHẨU
// ==========================================================

function handleAdminAction(data) {
  const action = data.action;
  if (action === "adminRosterStatsGet") {
    const user = requireRole(data.token, ["admin", "manager"]);
    if (user.mustChange) throw new Error("Vui lòng đổi mật khẩu trước khi sử dụng.");
    if (user.role === "manager" && !String(user.donvi || "").trim()) {
      throw new Error("Tài khoản chưa được phân công Đại đội.");
    }
    return getRosterStats(user);
  }

  // Nhân viên trực cổng cần danh sách để tra mã QR và ghi nhận vào/ra.
  // Tài khoản quản lý Đại đội không được gọi API này.
  if (action === "adminGateOrderList") {
    const user = requireRole(data.token, ["gate"]);
    if (user.mustChange) throw new Error("Vui lòng đổi mật khẩu trước khi sử dụng.");
    const rows = getSheet().getDataRange().getDisplayValues();
    const orders = [];
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      if (String(r[13] || "").trim() === "") continue;
      orders.push({
        rowIndex: i - 1,
        hoten: r[0], cccd: r[1], quanhe: r[2], soluong: r[3],
        phuongtien: r[4], quannhan: r[5], sdt: r[6],
        tinhthanhpho: r[7], donvi: r[8], dukienthoigiantham: r[9],
        trangthai: r[10] || "Chờ duyệt", thoigianvao: r[11] || "",
        thoigianra: r[12] || "", maQR: r[13]
      });
    }
    return { success: true, orders: orders };
  }

  // Danh sách chi tiết chỉ cấp cho tài khoản quản lý Đại đội.
  if (action === "adminOrderList") {
    const user = requireRole(data.token, ["admin", "manager"]);
    if (user.mustChange) throw new Error("Vui lòng đổi mật khẩu trước khi sử dụng.");
    if (user.role === "manager" && !user.donvi) throw new Error("Tài khoản chưa được phân công Đại đội.");

    const rows = getSheet().getDataRange().getDisplayValues();
    const orders = [];
    const donViDuocGiao = user.role === "manager" ? String(user.donvi).trim().toLowerCase() : "";

    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      if (String(r[13] || "").trim() === "") continue;
      if (donViDuocGiao && String(r[8] || "").trim().toLowerCase() !== donViDuocGiao) continue;

      orders.push({
        rowIndex: i - 1,
        hoten: r[0], cccd: r[1], quanhe: r[2], soluong: r[3],
        phuongtien: r[4], quannhan: r[5], sdt: r[6],
        tinhthanhpho: r[7], donvi: r[8], dukienthoigiantham: r[9],
        trangthai: r[10] || "Chờ duyệt", thoigianvao: r[11] || "",
        thoigianra: r[12] || "", maQR: r[13]
      });
    }

    return { success: true, donvi: user.donvi || "Toàn Tiểu đoàn", orders: orders };
  }
  if (action === "adminRosterTotalSave") {
    const user = requireRole(data.token, ["admin"]);
    if (user.mustChange) throw new Error("Vui lòng đổi mật khẩu trước khi sử dụng.");
    return saveRosterTotalValue(data.tongQuanSo, user);
  }
  // QUẢN LÝ DANH SÁCH QUÂN NHÂN - chỉ quản trị viên được thao tác.
  if (action === "adminRosterList") {
    requireRole(data.token, ["admin"]);
    const s = getQuanNhanSheet();
    const rows = s.getDataRange().getDisplayValues();
    const quanNhan = rows.slice(1).filter(r => String(r[0] || "").trim()).map(r => ({
      id: String(r[0] || ""),
      hoTen: String(r[1] || ""),
      capBac: String(r[2] || ""),
      donVi: String(r[3] || ""),
      chucVu: String(r[5] || "")
    }));
    return { success: true, quanNhan: quanNhan };
  }

  if (action === "adminRosterSave") {
    const user = requireRole(data.token, ["admin"]);
    const s = getQuanNhanSheet();
    const id = String(data.id || "").trim();
    const hoTen = String(data.hoTen || "").trim();
    const donVi = String(data.donVi || "").trim();
    const capBac = String(data.capBac || "").trim();
    const chucVu = String(data.chucVu || "").trim();
    if (!hoTen || !donVi || !capBac || !chucVu) {
      throw new Error("Vui lòng nhập đầy đủ họ tên, đơn vị, cấp bậc và chức vụ.");
    }
    const values = s.getDataRange().getDisplayValues();
    let row = -1;
    if (id) {
      for (let i = 1; i < values.length; i++) {
        if (String(values[i][0]).trim() === id) { row = i + 1; break; }
      }
      if (row === -1) throw new Error("Không tìm thấy quân nhân cần cập nhật.");
    } else {
      const duplicate = values.slice(1).some(r =>
        String(r[1] || "").trim().toLowerCase() === hoTen.toLowerCase() &&
        String(r[3] || "").trim().toLowerCase() === donVi.toLowerCase()
      );
      if (duplicate) throw new Error("Quân nhân này đã có trong danh sách của đơn vị.");
    }
    const recordId = id || Utilities.getUuid();
    const record = [recordId, hoTen, capBac, donVi, getCurrentTime(), chucVu];
    if (row === -1) s.appendRow(record);
    else s.getRange(row, 1, 1, 6).setValues([record]);
    writeLog(user, id ? "CẬP NHẬT QUÂN NHÂN" : "THÊM QUÂN NHÂN", hoTen + " - " + donVi);
    return { success: true, message: id ? "Đã cập nhật thông tin quân nhân." : "Đã thêm quân nhân vào danh sách.", ...getRosterStats() };
  }

  if (action === "adminRosterDelete") {
    const user = requireRole(data.token, ["admin"]);
    const id = String(data.id || "").trim();
    if (!id) throw new Error("Thiếu mã hồ sơ quân nhân.");
    const s = getQuanNhanSheet();
    const values = s.getDataRange().getDisplayValues();
    let row = -1;
    let detail = "";
    for (let i = 1; i < values.length; i++) {
      if (String(values[i][0]).trim() === id) {
        row = i + 1;
        detail = String(values[i][1] || "") + " - " + String(values[i][3] || "");
        break;
      }
    }
    if (row === -1) throw new Error("Không tìm thấy quân nhân cần xóa.");
    s.deleteRow(row);
    writeLog(user, "XÓA QUÂN NHÂN", detail);
    return { success: true, message: "Đã xóa quân nhân khỏi danh sách.", ...getRosterStats() };
  }

  if (action === "adminVisitSummarySecure") {
  const user = requireRole(
    data.token,
    ["admin", "manager"]
  );

  if (user.mustChange) {
    throw new Error("Vui lòng đổi mật khẩu.");
  }

  return thongKeThamThan(data.token);
}
  if (action === "adminDashboardSummary") {
    const user = requireRole(data.token, ["admin", "manager"]);
    if (user.mustChange) throw new Error("Vui lòng đổi mật khẩu trước khi sử dụng.");

    const result = thongKeThamThan(data.token);
    const perUnit = user.role === "admin"
      ? thongKeBaDaiDoi()
      : [{ donvi: user.donvi, thongke: result.thongke }];

    return {
      success: true,
      role: user.role,
      donvi: user.donvi || "",
      thongke: result.thongke,
      perUnit: perUnit
    };
  }
  if (action === "adminVisitSummary") {
  return thongKeThamThan(data.token);
}
if (action === "adminReportAccess") {
  const user = requireRole(data.token, ["admin", "manager"]);

  if (user.role === "manager" && !String(user.donvi || "").trim()) {
    throw new Error("Tài khoản chưa được phân công đơn vị.");
  }

  return {
    success: true,
    role: user.role,
    donvi: user.donvi || "",
    canViewSummary: user.role === "admin",
    canApprove: user.role === "manager"
  };
}
  if (action === "adminLogin") {
    const username = String(data.username || "").trim().toLowerCase();
    const password = String(data.password || "");
    const user = findUser(username);

    if (!user || !user.active || hashPassword(password, user.salt) !== user.passwordHash) {
      writeLog(null, "ĐĂNG NHẬP THẤT BẠI", username);
      throw new Error("Tên đăng nhập hoặc mật khẩu không chính xác.");
    }

    const token = createSession(user);
    writeLog(user, "ĐĂNG NHẬP", "Đăng nhập hệ thống");

    return {
      success: true,
      token: token,
      user: {
  username: user.username,
  fullname: user.fullname,
  role: user.role,
  mustChange: user.mustChange,
  donvi: user.donvi
}
    };
  }

  if (action === "adminLogout") {
    const user = getSession(data.token);
    if (data.token) {
      CacheService.getScriptCache().remove("SESSION_" + data.token);
    }
    if (user) writeLog(user, "ĐĂNG XUẤT", "Đăng xuất hệ thống");
    return { success: true, message: "Đã đăng xuất." };
  }

  if (action === "adminChangePassword") {
    const user = requireRole(data.token, ROLES);
    const oldPassword = String(data.oldPassword || "");
    const newPassword = String(data.newPassword || "");
    const record = findUser(user.username);

    if (hashPassword(oldPassword, record.salt) !== record.passwordHash) {
      throw new Error("Mật khẩu hiện tại không chính xác.");
    }

    if (!validPassword(newPassword)) {
      throw new Error("Mật khẩu mới phải có ít nhất 8 ký tự.");
    }

    const salt = createSalt();
    const s = getUserSheet();

    s.getRange(record.row, 2).setValue(hashPassword(newPassword, salt));
    s.getRange(record.row, 3).setValue(salt);
    s.getRange(record.row, 8).setValue(getCurrentTime());
    s.getRange(record.row, 9).setValue(false);

    writeLog(user, "ĐỔI MẬT KHẨU", "Người dùng tự đổi mật khẩu");

    return { success: true, message: "Đổi mật khẩu thành công." };
  }

  // Danh sách tài khoản: chỉ quản trị viên
  if (action === "adminUserList") {
    const user = requireRole(data.token, ["admin"]);
    return { success: true, users: getUsers() };
  }

  if (action === "adminUserSave") {
    const user = requireRole(data.token, ["admin"]);
    return { success: true, message: saveUser(data, user) };
  }

  if (action === "adminUserDisable") {
    const user = requireRole(data.token, ["admin"]);
    return { success: true, message: disableUser(data.username, user) };
  }

  if (action === "adminUserResetPassword") {
    const user = requireRole(data.token, ["admin"]);
    return {
      success: true,
      message: resetUserPassword(data.username, data.newPassword, user)
    };
  }

  if (action === "adminConfigGet") {
    requireRole(data.token, ["admin"]);
    return { success: true, config: readConfig() };
  }

  if (action === "adminConfigSave") {
    const user = requireRole(data.token, ["admin"]);
    return { success: true, message: saveConfig(data.config || {}, user) };
  }

  if (action === "adminLogList") {
    requireRole(data.token, ["admin"]);

    const s = getLogSheet();
    const values = s.getDataRange().getDisplayValues();
    const logs = [];

    for (let i = values.length - 1; i >= 1 && logs.length < 200; i--) {
      logs.push({
        time: values[i][0],
        username: values[i][1],
        fullname: values[i][2],
        action: values[i][3],
        detail: values[i][4],
        role: values[i][5]
      });
    }

    return { success: true, logs: logs };
  }

  if (action === "adminSessionCheck") {
    const user = requireRole(data.token, ROLES);
    return {
      success: true,
      user: user
    };
  }

  return null;
}

// ==========================================================
// ĐỌC DỮ LIỆU - GIỮ TƯƠNG THÍCH HTML CŨ
// ==========================================================


function doGet(e) {
  try {
    const params = (e && e.parameter) || {};

 

    const sheet = getSheet();
    const duLieu = sheet.getDataRange().getValues();

    const cccdInput = e && e.parameter && e.parameter.cccd
      ? String(e.parameter.cccd).trim() : "";

    const sdtInput = e && e.parameter && e.parameter.sdt
      ? String(e.parameter.sdt).trim() : "";

    const timKiemInput = e && e.parameter && e.parameter.timkiem
      ? String(e.parameter.timkiem).trim() : "";

    const maQRInput = e && e.parameter && e.parameter.maQR
      ? String(e.parameter.maQR).trim() : "";

    if (!cccdInput && !sdtInput && !timKiemInput && !maQRInput) {
      throw new Error("Không hỗ trợ tải toàn bộ danh sách công khai. Vui lòng đăng nhập hệ thống quản trị.");
    }

    const ketQua = [];

    for (let i = 1; i < duLieu.length; i++) {
      const cccd = String(duLieu[i][1] || "").trim();
      const sdt = String(duLieu[i][6] || "").trim();
      const maQR = String(duLieu[i][13] || "").trim();

      if (cccdInput && cccd !== cccdInput) continue;
      if (sdtInput && sdt !== sdtInput) continue;

      if (
        timKiemInput &&
        cccd !== timKiemInput &&
        sdt !== timKiemInput
      ) continue;

      if (maQRInput && maQR !== maQRInput) continue;

      // Giữ dữ liệu tra cứu cho đúng hồ sơ khi người dùng cung cấp CCCD/SĐT/mã QR.
      // Không cho phép tải toàn bộ danh sách nếu không có điều kiện tra cứu.
      ketQua.push({
        hoten: duLieu[i][0],
        cccd: duLieu[i][1],
        quanhe: duLieu[i][2],
        soluong: duLieu[i][3],
        phuongtien: duLieu[i][4],
        quannhan: duLieu[i][5],
        sdt: duLieu[i][6],
        tinhthanhpho: duLieu[i][7],
        donvi: duLieu[i][8],
        dukienthoigiantham: duLieu[i][9],
        trangthai: duLieu[i][10] || "Chờ duyệt",
        thoigianvao: duLieu[i][11] || "",
        thoigianra: duLieu[i][12] || "",
        maQR: maQR
      });
    }

    return jsonResponse(ketQua);

  } catch (err) {
    return jsonResponse({
      success: false,
      message: err.message
    });
  }
}


// ==========================================================
// GHI DỮ LIỆU
// ==========================================================

function doPost(e) {
  const lock = LockService.getScriptLock();

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({
        success: false,
        message: "Không có dữ liệu gửi lên."
      });
    }

    let data;

    try {
      data = JSON.parse(e.postData.contents);
    } catch (err) {
      return jsonResponse({
        success: false,
        message: "Dữ liệu JSON không hợp lệ."
      });
    }

    lock.waitLock(20000);

    // Các API quản trị
    const adminResult = handleAdminAction(data);
    if (adminResult !== null) {
      return jsonResponse(adminResult);
    }

    const sheet = getSheet();
    const action = data.action || "";

    // XÁC NHẬN TỪNG THÂN NHÂN VÀO ĐƠN VỊ
    if (action === "memberCheckin") {
      const user = requireRole(data.token, ["admin", "gate", "manager"]);
      const maQR = String(data.maQR || "").trim();
      const stt = Number(data.stt);

      if (!maQR || !Number.isInteger(stt) || stt < 1) {
        throw new Error("Thông tin mã QR hoặc số thứ tự thân nhân không hợp lệ.");
      }

      const row = findRowByQR(sheet, maQR);
      if (row === -1) throw new Error("Mã QR không tồn tại.");
      if (user.role === "manager") {
        kiemTraQuyenDonVi(user, sheet.getRange(row, 9).getDisplayValue());
      }

      const trangThaiDon = String(
        sheet.getRange(row, 11).getValue() || "Chờ duyệt"
      ).trim();

      if (trangThaiDon !== "Đã duyệt" && trangThaiDon !== "Đã vào") {
        throw new Error("Đơn chưa được duyệt hoặc lượt thăm đã kết thúc.");
      }

      const memberSheet = getMemberSheet();
      const values = memberSheet.getDataRange().getDisplayValues();
      let memberRow = -1;

      for (let i = 1; i < values.length; i++) {
        if (
          String(values[i][0]).trim() === maQR &&
          Number(values[i][1]) === stt
        ) {
          memberRow = i + 1;
          break;
        }
      }

      if (memberRow === -1) {
        throw new Error("Không tìm thấy thân nhân trong danh sách.");
      }

      const memberStatus = String(
        memberSheet.getRange(memberRow, 6).getValue()
      ).trim();

      if (memberStatus === "Đã vào") {
        throw new Error("Thân nhân này đã được xác nhận vào.");
      }

      if (memberStatus === "Đã ra") {
        throw new Error("Thân nhân này đã kết thúc lượt thăm.");
      }

      if (memberStatus !== "Chưa vào") {
        throw new Error("Trạng thái thân nhân không hợp lệ.");
      }

      const time = getCurrentTime();

      memberSheet.getRange(memberRow, 6).setValue("Đã vào");
      memberSheet.getRange(memberRow, 7).setValue(time);

      // Cập nhật trạng thái phiếu nhóm
      if (trangThaiDon === "Đã duyệt") {
        sheet.getRange(row, 11).setValue("Đã vào");
        sheet.getRange(row, 12).setValue(time);
      }

      SpreadsheetApp.flush();

      const hoTen = memberSheet.getRange(memberRow, 3).getDisplayValue();
      writeLog(user, "XÁC NHẬN THÂN NHÂN VÀO", maQR + " - " + hoTen);

      return jsonResponse({
        success: true,
        action: "memberCheckin",
        message: "Đã xác nhận thân nhân vào đơn vị.",
        maQR: maQR,
        stt: stt,
        hoten: hoTen,
        thoigianvao: time
      });
    }

    // XÁC NHẬN VÀO

    
    
// XÁC NHẬN CẢ NHÓM THÂN NHÂN VÀO ĐƠN VỊ
if (action === "checkin") {
  const user = requireRole(data.token, ["admin", "gate", "manager"]);
  const maQR = String(data.maQR || "").trim();

  if (!maQR) throw new Error("Thiếu mã QR.");

  const row = findRowByQR(sheet, maQR);
  if (row === -1) throw new Error("Mã QR không tồn tại.");
  if (user.role === "manager") {
    kiemTraQuyenDonVi(user, sheet.getRange(row, 9).getDisplayValue());
  }

  const status = String(
    sheet.getRange(row, 11).getValue() || "Chờ duyệt"
  ).trim();

  if (status === "Đã vào") {
    throw new Error("Cả đoàn đã được xác nhận vào trước đó.");
  }

  if (status === "Đã ra") {
    throw new Error("Lượt thăm đã kết thúc. Không thể sử dụng lại mã QR.");
  }

  if (status !== "Đã duyệt") {
    throw new Error("Đơn chưa được duyệt. Không thể xác nhận vào.");
  }

  const memberSheet = getMemberSheet();
  const members = memberSheet.getDataRange().getDisplayValues();
  const memberRows = [];

  for (let i = 1; i < members.length; i++) {
    if (String(members[i][0]).trim() === maQR) {
      if (String(members[i][5]).trim() !== "Chưa vào") {
        throw new Error("Danh sách thân nhân có trạng thái không hợp lệ. Không thể xác nhận vào.");
      }
      memberRows.push(i + 1);
    }
  }

  if (memberRows.length === 0) {
    throw new Error("Không tìm thấy danh sách thân nhân của mã QR này.");
  }

  const time = getCurrentTime();

  // Cập nhật tất cả thân nhân cùng vào
  memberRows.forEach(r => {
    memberSheet.getRange(r, 6, 1, 2).setValues([
      ["Đã vào", time]
    ]);
  });

  // Cập nhật phiếu đăng ký nhóm
  sheet.getRange(row, 11).setValue("Đã vào");
  sheet.getRange(row, 12).setValue(time);

  SpreadsheetApp.flush();

  writeLog(
    user,
    "XÁC NHẬN CẢ ĐOÀN VÀO",
    maQR + " - " + memberRows.length + " thân nhân"
  );

  return jsonResponse({
    success: true,
    action: "checkin",
    message: "Đã xác nhận toàn bộ " + memberRows.length + " thân nhân vào đơn vị.",
    maQR: maQR,
    soluong: memberRows.length,
    thoigianvao: time
  });
}

    // XÁC NHẬN TỪNG THÂN NHÂN RA KHỎI ĐƠN VỊ
    if (action === "memberCheckout") {
      const user = requireRole(data.token, ["admin", "gate", "manager"]);
      const maQR = String(data.maQR || "").trim();
      const stt = Number(data.stt);

      if (!maQR || !Number.isInteger(stt) || stt < 1) {
        throw new Error("Thông tin mã QR hoặc số thứ tự thân nhân không hợp lệ.");
      }

      const row = findRowByQR(sheet, maQR);
      if (row === -1) throw new Error("Mã QR không tồn tại.");
      if (user.role === "manager") {
        kiemTraQuyenDonVi(user, sheet.getRange(row, 9).getDisplayValue());
      }

      const trangThaiDon = String(
        sheet.getRange(row, 11).getValue() || ""
      ).trim();

      if (trangThaiDon !== "Đã vào") {
        throw new Error("Lượt thăm chưa bắt đầu hoặc đã kết thúc.");
      }

      const memberSheet = getMemberSheet();
      const values = memberSheet.getDataRange().getDisplayValues();
      let memberRow = -1;

      for (let i = 1; i < values.length; i++) {
        if (
          String(values[i][0]).trim() === maQR &&
          Number(values[i][1]) === stt
        ) {
          memberRow = i + 1;
          break;
        }
      }

      if (memberRow === -1) {
        throw new Error("Không tìm thấy thân nhân trong danh sách.");
      }

      const memberStatus = String(
        memberSheet.getRange(memberRow, 6).getValue()
      ).trim();

      if (memberStatus === "Đã ra") {
        throw new Error("Thân nhân này đã được xác nhận ra trước đó.");
      }

      if (memberStatus !== "Đã vào") {
        throw new Error("Thân nhân này chưa được xác nhận vào.");
      }

      const time = getCurrentTime();

      memberSheet.getRange(memberRow, 6).setValue("Đã ra");
      memberSheet.getRange(memberRow, 8).setValue(time);

      // Chỉ kết thúc phiếu nhóm khi tất cả thân nhân đã ra
      const updatedMembers = getMembersByQR(maQR);
      const tatCaDaRa = updatedMembers.length > 0 &&
        updatedMembers.every(member => member.trangthai === "Đã ra");

      if (tatCaDaRa) {
        sheet.getRange(row, 11).setValue("Đã ra");
        sheet.getRange(row, 13).setValue(time);
      }

      SpreadsheetApp.flush();

      const hoTen = memberSheet.getRange(memberRow, 3).getDisplayValue();
      writeLog(user, "XÁC NHẬN THÂN NHÂN RA", maQR + " - " + hoTen);

      return jsonResponse({
        success: true,
        action: "memberCheckout",
        message: "Đã xác nhận thân nhân ra khỏi đơn vị.",
        maQR: maQR,
        stt: stt,
        hoten: hoTen,
        thoigianra: time,
        tatCaDaRa: tatCaDaRa
      });
    }

    // XÁC NHẬN RA
    
// XÁC NHẬN CẢ NHÓM THÂN NHÂN RA KHỎI ĐƠN VỊ
if (action === "checkout") {
  const user = requireRole(data.token, ["admin", "gate", "manager"]);
  const maQR = String(data.maQR || "").trim();

  if (!maQR) throw new Error("Thiếu mã QR.");

  const row = findRowByQR(sheet, maQR);
  if (row === -1) throw new Error("Mã QR không tồn tại.");
  if (user.role === "manager") {
    kiemTraQuyenDonVi(user, sheet.getRange(row, 9).getDisplayValue());
  }

  const status = String(
    sheet.getRange(row, 11).getValue() || ""
  ).trim();

  if (status === "Đã ra") {
    throw new Error("Cả đoàn đã được xác nhận ra trước đó.");
  }

  if (status !== "Đã vào") {
    throw new Error("Đoàn chưa được xác nhận vào đơn vị.");
  }

  const memberSheet = getMemberSheet();
  const members = memberSheet.getDataRange().getDisplayValues();
  const memberRows = [];

  for (let i = 1; i < members.length; i++) {
    if (String(members[i][0]).trim() === maQR) {
      if (String(members[i][5]).trim() !== "Đã vào") {
        throw new Error("Có thân nhân chưa được xác nhận vào. Không thể xác nhận cả đoàn ra.");
      }
      memberRows.push(i + 1);
    }
  }

  if (memberRows.length === 0) {
    throw new Error("Không tìm thấy danh sách thân nhân của mã QR này.");
  }

  const time = getCurrentTime();

  // Cập nhật tất cả thân nhân cùng ra
  memberRows.forEach(r => {
    memberSheet.getRange(r, 6).setValue("Đã ra");
    memberSheet.getRange(r, 8).setValue(time);
  });

  // Cập nhật phiếu đăng ký nhóm
  sheet.getRange(row, 11).setValue("Đã ra");
  sheet.getRange(row, 13).setValue(time);

  SpreadsheetApp.flush();

  writeLog(
    user,
    "XÁC NHẬN CẢ ĐOÀN RA",
    maQR + " - " + memberRows.length + " thân nhân"
  );

  return jsonResponse({
    success: true,
    action: "checkout",
    message: "Đã xác nhận toàn bộ " + memberRows.length + " thân nhân ra khỏi đơn vị.",
    maQR: maQR,
    soluong: memberRows.length,
    thoigianra: time
  });
}


    // DUYỆT ĐƠN
    if (action === "update") {
  const user = requireRole(data.token, ["manager"]);
      const rowIndex = Number(data.row);

      if (!Number.isInteger(rowIndex) || rowIndex < 0) {
        throw new Error("Số thứ tự đơn không hợp lệ.");
      }

      const sheetRow = rowIndex + 2;
      if (sheetRow > sheet.getLastRow()) throw new Error("Không tìm thấy đơn đăng ký.");
const donViDangKy = sheet.getRange(sheetRow, 9)
  .getDisplayValue();

kiemTraQuyenDonVi(user, donViDangKy);
      const newStatus = String(data.trangthai || "").trim();

      if (!["Chờ duyệt", "Đã duyệt", "Từ chối"].includes(newStatus)) {
        throw new Error("Trạng thái không hợp lệ.");
      }

      const oldStatus = String(sheet.getRange(sheetRow, 11).getValue() || "").trim();

      if (oldStatus === "Đã vào" || oldStatus === "Đã ra") {
        throw new Error("Không thể thay đổi trạng thái của lượt thăm đã bắt đầu.");
      }

      sheet.getRange(sheetRow, 11).setValue(newStatus);
      writeLog(user, "CẬP NHẬT ĐĂNG KÝ", "Dòng " + sheetRow + ": " + newStatus);

      return jsonResponse({ success: true, message: "Cập nhật trạng thái thành công." });
    }

    // XÓA ĐƠN
    if (action === "delete") {
      const user = requireRole(data.token, ["manager"]);
      const rowIndex = Number(data.row);

      if (!Number.isInteger(rowIndex) || rowIndex < 0) {
        throw new Error("Số thứ tự đơn không hợp lệ.");
      }

      const sheetRow = rowIndex + 2;
      if (sheetRow > sheet.getLastRow()) throw new Error("Không tìm thấy đơn cần xóa.");
const donViDangKy = sheet.getRange(sheetRow, 9)
  .getDisplayValue();

kiemTraQuyenDonVi(user, donViDangKy);

const trangThaiHienTai = String(
  sheet.getRange(sheetRow, 11).getDisplayValue()
).trim();

if (
  trangThaiHienTai === "Đã vào" ||
  trangThaiHienTai === "Đã ra"
) {
  throw new Error(
    "Không thể xóa lượt thăm đã diễn ra."
  );
}

sheet.deleteRow(sheetRow);
      writeLog(user, "XÓA ĐĂNG KÝ", "Dòng " + sheetRow);

      return jsonResponse({ success: true, message: "Đã xóa đơn đăng ký." });
    }

    // TƯƠNG THÍCH CHỨC NĂNG KHÁCH RA CŨ BẰNG CCCD
    if (action === "ra") {
      const user = requireRole(data.token, ["gate"]);
      const cccd = String(data.cccd || "").trim();
      const values = sheet.getDataRange().getValues();
      let found = false;

      for (let i = 1; i < values.length; i++) {
        if (
          String(values[i][1] || "").trim() === cccd &&
          values[i][10] !== "Đã ra" &&
          values[i][10] === "Đã vào"
        ) {
          sheet.getRange(i + 1, 11).setValue("Đã ra");
          sheet.getRange(i + 1, 13).setValue(data.thoigianra || getCurrentTime());
          found = true;
          break;
        }
      }

      if (!found) throw new Error("Không tìm thấy lượt thăm đang ở trong đơn vị.");

      writeLog(user, "XÁC NHẬN RA BẰNG CCCD", cccd);
      return jsonResponse({ success: true, message: "Đã cập nhật khách ra." });
    }

    
// ĐĂNG KÝ MỚI - LƯU NHÓM VÀ CHI TIẾT TỪNG THÂN NHÂN

const danhSachThanNhan = Array.isArray(data.danhSachThanNhan)
  ? data.danhSachThanNhan
  : [];

if (danhSachThanNhan.length < 1 || danhSachThanNhan.length > 10) {
  throw new Error("Danh sách thân nhân không hợp lệ.");
}

// Kiểm tra thông tin từng thân nhân
danhSachThanNhan.forEach((tv, index) => {
  if (!String(tv.hoten || "").trim()) {
    throw new Error("Vui lòng nhập họ tên thân nhân thứ " + (index + 1));
  }

  if (!String(tv.quanhe || "").trim()) {
    throw new Error("Vui lòng nhập mối quan hệ thân nhân thứ " + (index + 1));
  }
});

const maQR = "THAM-" + Utilities.getUuid().replace(/-/g, "").toUpperCase();
const time = getCurrentTime();
const thanNhanDau = danhSachThanNhan[0];

// 1. LƯU THÔNG TIN PHIẾU ĐĂNG KÝ VÀO SHEET CHÍNH
sheet.appendRow([
  thanNhanDau.hoten || "",
  thanNhanDau.cccd ? "'" + thanNhanDau.cccd : "",
  thanNhanDau.quanhe || "",
  danhSachThanNhan.length,
  data.phuongtien || "",
  data.quannhan || "",
  "'" + (data.sdt || ""),
  data.tinhthanhpho || "",
  data.donvi || "",
  data.dukienthoigiantham || "",
  "Chờ duyệt",
  "",
  "",
  maQR
]);

// 2. LƯU TỪNG THÂN NHÂN VÀO SHEET CHI TIẾT
const memberSheet = getMemberSheet();

const memberRows = danhSachThanNhan.map((tv, index) => [
  maQR,
  index + 1,
  tv.hoten || "",
  tv.cccd ? "'" + tv.cccd : "",
  tv.quanhe || "",
  "Chưa vào",
  "",
  ""
]);

memberSheet.getRange(
  memberSheet.getLastRow() + 1,
  1,
  memberRows.length,
  8
).setValues(memberRows);

SpreadsheetApp.flush();

return jsonResponse({
  success: true,
  message: "Đăng ký thành công.",
  maQR: maQR,
  thoigiandangky: time
});


  } catch (err) {
    return jsonResponse({
      success: false,
      message: err.message || "Có lỗi xảy ra."
    });

  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}
// KHỞI TẠO BẢNG CHI TIẾT THÂN NHÂN
function khoiTaoBangThanNhan() {
  const s = getMemberSheet();
  s.setFrozenRows(1);
  Logger.log("Đã tạo hoặc kiểm tra bảng CHI_TIET_THAN_NHAN.");
}

// ==========================================================
// KHỞI TẠO BẢNG DANH SÁCH QUÂN NHÂN
// ==========================================================

function khoiTaoBangQuanNhan() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("QUAN_NHAN");

  if (!sheet) {
    sheet = ss.insertSheet("QUAN_NHAN");
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange("A1:F1").setValues([[
      "Mã hồ sơ",
      "Họ và tên",
      "Cấp bậc",
      "Đơn vị",
      "Ngày cập nhật",
      "Chức vụ"
    ]]);
  } else if (!String(sheet.getRange("F1").getDisplayValue()).trim()) {
    // Giữ nguyên các cột A-E hiện có, chỉ bổ sung cột F để lưu chức vụ.
    sheet.getRange("F1").setValue("Chức vụ");
  }

  sheet.setFrozenRows(1);

  sheet.getRange("A1:F1")
    .setBackground("#073d2b")
    .setFontColor("#ffffff")
    .setFontWeight("bold")
    .setHorizontalAlignment("center");

  sheet.setRowHeight(1, 35);
  sheet.setColumnWidth(1, 150);
  sheet.setColumnWidth(2, 250);
  sheet.setColumnWidth(3, 130);
  sheet.setColumnWidth(4, 180);
  sheet.setColumnWidth(5, 180);
  sheet.setColumnWidth(6, 200);

  SpreadsheetApp.flush();

  Logger.log("Đã khởi tạo bảng QUAN_NHAN thành công.");
}
function kiemTraQuyenDonVi(user, donvi) {
  if (!user) {
    throw new Error("Bạn chưa đăng nhập.");
  }

  if (user.role === "admin") {
    return true;
  }

  if (user.role !== "manager") {
    throw new Error("Bạn không có quyền thực hiện.");
  }

  const donViPhuTrach = String(user.donvi || "")
    .trim().toLowerCase();

  const donViYeuCau = String(donvi || "")
    .trim().toLowerCase();

  if (!donViPhuTrach) {
    throw new Error("Tài khoản chưa được phân công đơn vị.");
  }

  if (donViPhuTrach !== donViYeuCau) {
    throw new Error("Bạn không có quyền quản lý đơn vị này.");
  }

  return true;
}
function kiemTraCauHinhPhanQuyen() {
  const users = getUsers();

  const managers = users.filter(
    u => u.role === "manager" && u.active
  );

  const missing = managers.filter(
    u => !String(u.donvi || "").trim()
  );

  Logger.log("Số tài khoản quản lý: " + managers.length);
  Logger.log("Số tài khoản chưa được gán đơn vị: " + missing.length);

  if (missing.length === 0) {
    Logger.log("Cấu hình phân quyền hợp lệ.");
  } else {
    Logger.log("Cần bổ sung đơn vị phụ trách trong cột J.");
  }
}
function thongKeThamThan(token) {
  const user = requireRole(token, ["admin", "manager"]);

  if (user.role === "manager" && !user.donvi) {
    throw new Error("Chưa được phân công đơn vị.");
  }

  const rows = getSheet().getDataRange().getDisplayValues();

  const result = {
    tongDon: 0,
    choDuyet: 0,
    daDuyet: 0,
    tuChoi: 0,
    daVao: 0,
    daRa: 0,
    tongLuotTham: 0,
    tongKhachDangKy: 0
  };

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];

    if (!String(r[13] || "").trim()) continue;

    if (user.role === "manager") {
      if (
        String(r[8]).trim().toLowerCase() !==
        String(user.donvi).trim().toLowerCase()
      ) continue;
    }

    const status = String(r[10] || "Chờ duyệt").trim();

    result.tongDon++;
    result.tongKhachDangKy += Number(r[3]) || 0;

    if (status === "Chờ duyệt") result.choDuyet++;
    if (status === "Đã duyệt") result.daDuyet++;
    if (status === "Từ chối") result.tuChoi++;
    if (status === "Đã vào") result.daVao++;
    if (status === "Đã ra") result.daRa++;
  }

  result.tongLuotTham = result.daVao + result.daRa;

  return {
    success: true,
    thongke: result
  };
}
function thongKeBaDaiDoi() {
  const donViList = ["đại đội 1", "đại đội 2", "đại đội 3"];
  const rows = getSheet().getDataRange().getDisplayValues();

  return donViList.map(donvi => {
    const k = {
      tongDon: 0, choDuyet: 0, daDuyet: 0, tuChoi: 0,
      daVao: 0, daRa: 0, tongLuotTham: 0, tongKhachDangKy: 0
    };

    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      if (String(r[13] || "").trim() === "") continue;
      if (String(r[8] || "").trim().toLowerCase() !== donvi) continue;

      const status = String(r[10] || "Chờ duyệt").trim();
      k.tongDon++;
      k.tongKhachDangKy += Number(r[3]) || 0;
      if (status === "Chờ duyệt") k.choDuyet++;
      if (status === "Đã duyệt") k.daDuyet++;
      if (status === "Từ chối") k.tuChoi++;
      if (status === "Đã vào") k.daVao++;
      if (status === "Đã ra") k.daRa++;
    }

    k.tongLuotTham = k.daVao + k.daRa;
    return { donvi: donvi, thongke: k };
  });
}

function getQuanNhanSheet() {
  let sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName("QUAN_NHAN");

  // Tự tạo bảng nếu dự án chưa có, không cần sửa các sheet đăng ký hiện tại.
  if (!sheet) {
    khoiTaoBangQuanNhan();
    sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("QUAN_NHAN");
  }

  const headers = [
    "Mã hồ sơ",
    "Họ và tên",
    "Cấp bậc",
    "Đơn vị",
    "Ngày cập nhật"
  ];

  const current = sheet.getRange(1, 1, 1, 5).getDisplayValues()[0];
  if (headers.some((h, i) => h !== current[i])) {
    throw new Error("Cấu trúc bảng QUAN_NHAN không hợp lệ.");
  }

  // Bổ sung cột chức vụ ở cuối để không xáo trộn dữ liệu A-E đang có.
  if (!String(sheet.getRange("F1").getDisplayValue()).trim()) {
    sheet.getRange("F1").setValue("Chức vụ");
  } else if (String(sheet.getRange("F1").getDisplayValue()).trim() !== "Chức vụ") {
    throw new Error("Cột F của bảng QUAN_NHAN phải có tiêu đề Chức vụ.");
  }

  return sheet;
}
function kiemTraBangQuanNhan() {
  const sheet = getQuanNhanSheet();

  Logger.log("Tên bảng: " + sheet.getName());
  Logger.log("Kết nối thành công.");
  Logger.log("Cấu trúc bảng hợp lệ.");
}
function kiemTraDuLieuThamThan() {
  const sheet = getSheet();
  const rows = sheet.getDataRange().getDisplayValues();

  const result = {
    tongDangKy: 0,
    choDuyet: 0,
    daDuyet: 0,
    daVao: 0,
    daRa: 0,
    tuChoi: 0
  };

  rows.slice(1).forEach(r => {
    if (!String(r[13] || "").trim()) return;

    result.tongDangKy++;

    const status = String(r[10] || "Chờ duyệt").trim();

    if (status === "Chờ duyệt") result.choDuyet++;
    if (status === "Đã duyệt") result.daDuyet++;
    if (status === "Đã vào") result.daVao++;
    if (status === "Đã ra") result.daRa++;
    if (status === "Từ chối") result.tuChoi++;
  });

  Logger.log(JSON.stringify(result, null, 2));
}
function kiemTraDanhSachQuanNhan() {
  const sheet = getQuanNhanSheet();
  const rows = sheet.getDataRange().getDisplayValues();
  const ids = new Set();

  let soDongThieuThongTin = 0;
  let soDongTrungMa = 0;

  rows.slice(1).forEach(r => {
    if (r.every(v => !String(v).trim())) return;

    const id = String(r[0]).trim();

    if (!id || !r[1].trim() || !r[3].trim()) {
      soDongThieuThongTin++;
    }

    if (id) {
      if (ids.has(id)) soDongTrungMa++;
      ids.add(id);
    }
  });

  Logger.log("Số dòng thiếu thông tin: " + soDongThieuThongTin);
  Logger.log("Số dòng trùng mã: " + soDongTrungMa);
}