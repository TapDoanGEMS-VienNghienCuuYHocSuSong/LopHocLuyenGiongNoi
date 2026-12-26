/**
 * BACKEND GOOGLE APPS SCRIPT v1.0 - LOP HOC LUYEN GIONG NOI (LIMES - GEMS)
 * Tinh nang moi v5.7:
 * - Ho so hoc tap cong dong (HoSo_HocVien) + Tai len anh Avatar (tu dong luu Drive thu muc Avatar_HocVien)
 * - Tuong tac mang xa hoi: Tha tim, Like (TuongTac_HocVien) va Binh luan (BinhLuan_HocVien)
 * - Bang thi dua hoc tap (Leaderboard) tu dong tinh diem tu On tap + Bai thi + Tuong tac + Nhan duyen moi
 * - Thu nhac nho hoc tap am ap cho hoc vien ban ron (NhatKy_NhacNho + MailApp + Trigger tu dong)
 */

var MASTER_AMB_SHEET_ID = '1rfIixzXblB0ymQTxMtnUUJtQZg2dA5DES_rSsods8pM';
var MASTER_AMB_SHEET_NAME = 'Master_Dai_Su';
var PROJECT_FOLDER_ID = '1DkufMYMYpxr_1wts6CBvtbPoZhhmFK_S';
var REG_SHEET_NAME = 'DangKy_LuyenGiongNoi';
var CRM_BACKUP_SHEET_NAME = 'Kho_LuuTru_CRM_AnToan';
var CONFIG_SHEET_NAME = 'CauHinh_HeThong';
var LESSONS_SHEET_NAME = 'TaiLieu_KhoaHoc';
var RESOURCES_SHEET_NAME = 'Kho_TaiLieu_MoRong';
var QUIZ_SHEET_NAME = 'CauHoi_OnTap';
var EXAM_SHEET_NAME = 'DeThi_CuoiKhoa';
var EXAM_RESULTS_SHEET_NAME = 'KetQua_Thi';
var FAQ_SHEET_NAME = 'CauHinh_Bot_FAQ';
var PROFILE_SHEET_NAME = 'HoSo_HocVien';
var PROFILE_HISTORY_SHEET_NAME = 'LichSu_HoSo';
var REACTION_SHEET_NAME = 'TuongTac_HocVien';
var COMMENT_SHEET_NAME = 'BinhLuan_HocVien';
var REMINDER_LOG_SHEET_NAME = 'NhatKy_NhacNho';
var PROGRAM_CODE = 'LGN2027';
var DEFAULT_YOUTUBE_PLAYLIST = 'https://www.youtube.com/playlist?list=PLY4_mb1r5_sg';
var DEFAULT_ZALO_GROUP = 'https://zalo.me/yhocsusong0972972817';
var AMBASSADOR_UPDATE_URL = 'https://tapdoangems-viennghiencuuyhocsusong.github.io/YEP/DaiSu/';

var CACHE_TTL_MASTER = 600; // 10 phut cho danh sach Master Dai Su
var CACHE_TTL_PUBLIC = 300; // 5 phut cho du lieu cong khai, chi so dang ky, bang thi dua

function getCacheJson_(key) {
  try {
    var raw = CacheService.getScriptCache().get(key);
    return raw ? JSON.parse(raw) : null;
  } catch (e) { return null; }
}

function setCacheJson_(key, obj, ttlSec) {
  try {
    var str = JSON.stringify(obj);
    if (str.length < 95000) { // Gioi han 100KB cua CacheService
      CacheService.getScriptCache().put(key, str, ttlSec || CACHE_TTL_PUBLIC);
    }
  } catch (e) {}
}

function clearAppCache_() {
  try {
    CacheService.getScriptCache().removeAll([
      'GEMS_LGN_MASTER_AMB_V10',
      'GEMS_LGN_PUBLIC_DATA_V10',
      'GEMS_LGN_REG_INDEX_V10',
      'GEMS_LGN_COMMUNITY_BASE_V10'
    ]);
  } catch (e) {}
}

function xoaBoNhoDem() {
  clearAppCache_();
  try {
    SpreadsheetApp.getUi().alert('ĐÃ LÀM MỚI BỘ NHỚ ĐỆM', 'Toàn bộ dữ liệu tạm (CacheService) đã được xóa. Hệ thống sẽ tải lại dữ liệu mới nhất từ Google Sheet ở lượt truy cập tiếp theo.', SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {}
}


function doGet(e) {
  var params = (e && e.parameter) ? e.parameter : {};
  var action = String(params.action || 'publicData').trim();
  try {
    if (action === 'registeredIndex') return jsonOutput_(buildRegisteredIndex_());
    if (action === 'lookupMember') return jsonOutput_(lookupMemberAllRoles_(String(params.q || '')));
    if (action === 'studentPortalData') return jsonOutput_(buildStudentPortalData_(String(params.code || '')));
    if (action === 'communityData') return jsonOutput_(buildCommunityAndLeaderboard_(String(params.viewerCode || '')));
    if (action === 'profileHistory') return jsonOutput_(getProfileHistory_(String(params.code || '')));
    if (action === 'checkGemini') return jsonOutput_(checkGeminiApiStatus_());
    if (action === 'syncPlaylist') return jsonOutput_(syncYoutubePlaylist_(String(params.playlistUrl || ''), false));
    return jsonOutput_(buildPublicData_());
  } catch (err) {
    return jsonOutput_({ status: 'error', message: err.message });
  }
}

function doPost(e) {
  var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
  var payload = {};
  try { payload = JSON.parse(raw); } catch (err) { return jsonOutput_({ status: 'error', message: 'Invalid JSON' }); }

  // Telegram Bot Webhook
  if (payload.message || payload.callback_query) {
    try { handleTelegramWebhook_(payload); } catch (tgErr) {}
    return jsonOutput_({ ok: true });
  }

  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var action = String(payload.action || 'register').trim();
    if (action === 'loginMember') return jsonOutput_(verifyMemberLogin_(payload));
    if (action === 'submitExam') { var r1 = handleSubmitExam_(payload); clearAppCache_(); return jsonOutput_(r1); }
    if (action === 'completeQuiz') { var r2 = handleCompleteQuiz_(payload); clearAppCache_(); return jsonOutput_(r2); }
    if (action === 'updateProfile') { var r3 = handleUpdateProfile_(payload); clearAppCache_(); return jsonOutput_(r3); }
    if (action === 'restoreProfile') { var r3b = handleRestoreProfile_(payload); clearAppCache_(); return jsonOutput_(r3b); }
    if (action === 'toggleReaction') { var r4 = handleToggleReaction_(payload); clearAppCache_(); return jsonOutput_(r4); }
    if (action === 'addComment') { var r5 = handleAddComment_(payload); clearAppCache_(); return jsonOutput_(r5); }
    if (action === 'sendReminder') return jsonOutput_(handleSendReminder_(payload));
    if (action === 'lecturerLogin') return jsonOutput_(verifyLecturerLogin_(payload));
    if (action === 'lecturerUpload') { var r6 = handleLecturerUpload_(payload); clearAppCache_(); return jsonOutput_(r6); }
    if (action === 'syncYoutubePlaylist') { var rYt = handleLecturerSyncPlaylist_(payload); clearAppCache_(); return jsonOutput_(rYt); }
    if (action === 'askBot') return jsonOutput_(handleAskBot_(payload));
    if (action === 'verifyAmbassador') return jsonOutput_(handleVerifyAmbassador_(payload));
    var rReg = handleRegistration_(payload);
    if (rReg && rReg.status === 'success') clearAppCache_();
    return jsonOutput_(rReg);
  } catch (err) {
    // Neu he thong dang qua tai (lock timeout), luu tam ban ghi dang ky vao ScriptProperties de khong bao gio mat du lieu
    if (String(payload.action || 'register') === 'register' && payload.fullName && payload.phone) {
      try { savePendingBackupRecord_(payload); } catch (bkErr) {}
      return jsonOutput_({ status: 'queued_retry', message: 'Hệ thống đang có nhiều lượt truy cập cùng lúc. Thông tin của bạn đã được lưu vào hàng đợi an toàn và sẽ tự động đồng bộ lại sau vài giây.' });
    }
    return jsonOutput_({ status: 'error', message: err.message });
  } finally {
    try { lock.releaseLock(); } catch (le) {}
  }
}

/* ==================== 1. DANG KY & KIEM TRA @GMAIL.COM ==================== */
function handleRegistration_(payload) {
  var sheet = getOrCreateRegSheet_();
  var rows = sheet.getDataRange().getValues();

  var fullName = String(payload.fullName || '').trim().replace(/\s+/g, ' ').toUpperCase();
  var phoneNorm = normalizePhone_(payload.phone || '');
  var emailNorm = String(payload.email || '').trim().toLowerCase();
  var province = String(payload.province || '').trim();
  var role = String(payload.role || 'Nhân duyên muốn tìm hiểu khoa học').trim();
  var maGoc = String(payload.maGoc || '').trim().toUpperCase();
  var maNhomTong = String(payload.maNhomTong || '').trim().toUpperCase();
  var maNguoiMoi = String(payload.maNguoiMoi || '').trim().toUpperCase();
  var tenNguoiMoi = String(payload.tenNguoiMoi || '').trim();
  var chuoiRef = String(payload.chuoiRef || '').trim();

  if (!fullName || !phoneNorm || !province) {
    return { status: 'error', message: 'Vui lòng điền đầy đủ Họ và tên, Số điện thoại và Tỉnh/Thành phố.' };
  }
  if (emailNorm && !/^[a-z0-9._%+-]+@gmail\.com$/i.test(emailNorm)) {
    return { status: 'error', message: 'Nếu nhập Email, vui lòng nhập đúng định dạng có đuôi @gmail.com.' };
  }

  var phoneDup = false, emailDup = false, existingCode = '';
  for (var i = 1; i < rows.length; i++) {
    var rPhone = normalizePhone_(rows[i][3]);
    var rEmail = String(rows[i][4] || '').trim().toLowerCase();
    if (rPhone && rPhone === phoneNorm) { phoneDup = true; existingCode = existingCode || String(rows[i][1] || ''); }
    if (emailNorm && rEmail && rEmail === emailNorm) { emailDup = true; existingCode = existingCode || String(rows[i][1] || ''); }
  }
  if (phoneDup || emailDup) {
    return {
      status: 'duplicate',
      field: (phoneDup && emailDup) ? 'both' : (phoneDup ? 'phone' : 'email'),
      existingCode: existingCode,
      message: 'Tài khoản đã tồn tại!'
    };
  }

  var masterList = getMasterAmbassadors_();
  if (!maGoc) {
    for (var m = 0; m < masterList.length; m++) {
      if ((masterList[m].phoneNorm && masterList[m].phoneNorm === phoneNorm) ||
          (masterList[m].emailNorm && masterList[m].emailNorm === emailNorm)) {
        maGoc = masterList[m].maGoc;
        maNhomTong = maNhomTong || masterList[m].maNhomTong;
        break;
      }
    }
  }
  if (maNguoiMoi && !tenNguoiMoi) {
    for (var k = 0; k < masterList.length; k++) {
      if (masterList[k].maGoc === maNguoiMoi) {
        tenNguoiMoi = masterList[k].fullName;
        if (!maNhomTong) maNhomTong = masterList[k].maNhomTong;
        break;
      }
    }
  }
  if (maNguoiMoi && !tenNguoiMoi) {
    for (var r = 1; r < rows.length; r++) {
      var regTicket = String(rows[r][1] || '').trim().toUpperCase();
      var regMaGoc = String(rows[r][7] || '').trim().toUpperCase();
      if (regTicket === maNguoiMoi || (regMaGoc && regMaGoc === maNguoiMoi)) {
        tenNguoiMoi = String(rows[r][2] || '').trim();
        if (!maNhomTong && rows[r][8]) maNhomTong = String(rows[r][8]).trim().toUpperCase();
        break;
      }
    }
  }

  // Xac thuc thong tin Dai su truoc khi cho phep dang ky (bat buoc khi dang ky truc tiep khong co link moi hoac chon vai tro Dai su)
  var maDaiSuInput = String(payload.maDaiSu || maGoc || '').trim().toUpperCase();
  if (!maNguoiMoi && role !== 'Đại sứ') {
    return {
      status: 'error',
      message: 'Đăng ký trực tiếp tại trang chủ dành cho Đại sứ xác thực thông tin. Học viên, Sứ giả và Cộng sự vui lòng đăng ký qua link mời của Đại sứ!'
    };
  }
  if (role === 'Đại sứ') {
    var matchedAmb = null;
    for (var aIdx = 0; aIdx < masterList.length; aIdx++) {
      if (maDaiSuInput && masterList[aIdx].maGoc === maDaiSuInput) {
        matchedAmb = masterList[aIdx];
        break;
      }
    }
    if (!matchedAmb) {
      return {
        status: 'need_update',
        updateUrl: AMBASSADOR_UPDATE_URL,
        message: 'Không tìm thấy Mã Đại sứ <strong>' + (maDaiSuInput || '(trống)') + '</strong> trong danh sách Đại sứ gốc. Vui lòng kiểm tra lại hoặc cập nhật hồ sơ Đại sứ!'
      };
    }
    if (!matchedAmb.isUpdated || !matchedAmb.phoneNorm) {
      return {
        status: 'need_update',
        updateUrl: AMBASSADOR_UPDATE_URL,
        message: 'Hồ sơ Đại sứ <strong>' + matchedAmb.maGoc + '</strong> (' + matchedAmb.fullName + ') đang ở trạng thái <strong>Chưa cập nhật</strong>. Đại sứ vui lòng cập nhật thông tin chuẩn mới nhất trước khi đăng ký!'
      };
    }
    if (matchedAmb.phoneNorm !== phoneNorm || normalizeName_(matchedAmb.fullName) !== normalizeName_(fullName)) {
      return {
        status: 'need_update',
        updateUrl: AMBASSADOR_UPDATE_URL,
        message: 'Thông tin Họ và tên hoặc Số điện thoại chưa khớp với hồ sơ Đại sứ <strong>' + matchedAmb.maGoc + '</strong> trên hệ thống gốc. Đại sứ vui lòng kiểm tra và cập nhật lại thông tin!'
      };
    }
    maGoc = matchedAmb.maGoc;
    maNhomTong = matchedAmb.maNhomTong || normalizeGroupCode_('', matchedAmb.maGoc);
  }

  var maSuGia = String(payload.maSuGia || '').trim().toUpperCase();
  if (role === 'Sứ giả') {
    var inviterIsAmb = false;
    if (maNguoiMoi) {
      if (/(DS|TSGEMS|TS)$/i.test(maNguoiMoi)) inviterIsAmb = true;
      for (var am = 0; am < masterList.length; am++) {
        if (masterList[am].maGoc === maNguoiMoi) { inviterIsAmb = true; break; }
      }
    }
    if (!inviterIsAmb) {
      return { status: 'error', message: 'Sứ giả bắt buộc phải đăng ký thông qua link mời của Đại sứ!' };
    }
    if (!maSuGia) {
      return { status: 'error', message: 'Khi chọn vai trò Sứ giả, vui lòng cung cấp Mã Sứ giả của bạn.' };
    }
  }

  // Ke thua Ma_Goc (Dai su goc) va Ma_Nhom_Tong (01GEMS/02GEMS/03GEMS) tu nguoi moi
  var rootAmbCode = maGoc || '';
  if (maNguoiMoi) {
    for (var k2 = 0; k2 < masterList.length; k2++) {
      if (masterList[k2].maGoc === maNguoiMoi) {
        if (!rootAmbCode) rootAmbCode = masterList[k2].maGoc;
        if (!maNhomTong) maNhomTong = masterList[k2].maNhomTong;
        break;
      }
    }
    for (var r2 = 1; r2 < rows.length; r2++) {
      var rt = String(rows[r2][1] || '').trim().toUpperCase();
      var rg = String(rows[r2][7] || '').trim().toUpperCase();
      if (rt === maNguoiMoi || (rg && rg === maNguoiMoi)) {
        if (!rootAmbCode && rg) rootAmbCode = rg;
        if (!maNhomTong && rows[r2][8]) maNhomTong = normalizeGroupCode_(rows[r2][8], rg || rt);
        break;
      }
    }
  }

  // Chuan hoa Ma_Nhom_Tong (01GEMS, 02GEMS, 03GEMS) tu maSuGia / rootAmbCode / maNguoiMoi
  maNhomTong = normalizeGroupCode_(maNhomTong, maSuGia || rootAmbCode || maNguoiMoi);
  if (!rootAmbCode && maNhomTong) {
    // Quy tac: 0301SG thuoc nhom 03GEMS -> Ma_Goc mac dinh la 03DS neu chua co ma DS cu the
    rootAmbCode = maNhomTong.slice(0, 2) + 'DS';
  }
  maGoc = rootAmbCode;

  // Xac dinh tien to 4 chu so (vi du 0301) de sinh ma Cong su / Hoc vien dong bo
  var prefix4 = '0100';
  var mPref = String(maSuGia || maNguoiMoi || maGoc || '').match(/^(\d{4})/);
  if (mPref) {
    prefix4 = mPref[1];
  } else {
    var gPref = String(maNhomTong || '').match(/^(\d{2})/);
    if (gPref) prefix4 = gPref[1] + '00';
  }

  // Sinh ma dinh danh theo vai tro: Dai su (Master), Su gia (nguoi dung nhap), Cong su (CS), Hoc vien (HV)
  var memberCode = '';
  if (role === 'Đại sứ' && maGoc) {
    memberCode = maGoc;
  } else if (role === 'Sứ giả') {
    memberCode = maSuGia;
  } else if (role === 'Cộng sự') {
    var csCount = 0;
    for (var cIdx = 1; cIdx < rows.length; cIdx++) {
      if (String(rows[cIdx][1] || '').indexOf(prefix4 + 'CS') === 0) csCount++;
    }
    memberCode = prefix4 + 'CS' + Utilities.formatString('%03d', csCount + 1);
  } else {
    var hvCount = 0;
    for (var hIdx = 1; hIdx < rows.length; hIdx++) {
      if (String(rows[hIdx][1] || '').indexOf(prefix4 + 'HV') === 0) hvCount++;
    }
    memberCode = prefix4 + 'HV' + Utilities.formatString('%03d', hvCount + 1);
  }
  var ticketCode = memberCode;

  // Xay dung Duong dan truy xuat nguon goc nhan duyen: DDKH - 0101DS - 0102SG - 0102CS - 0102HV001
  var parentLineage = '';
  if (maNguoiMoi) {
    for (var pIdx = 1; pIdx < rows.length; pIdx++) {
      var pCode1 = String(rows[pIdx][1] || '').trim().toUpperCase();
      var pCode2 = String(rows[pIdx][7] || '').trim().toUpperCase();
      if (pCode1 === maNguoiMoi || (pCode2 && pCode2 === maNguoiMoi)) {
        parentLineage = String(rows[pIdx][14] || '').trim();
        break;
      }
    }
    if (!parentLineage) parentLineage = 'DDKH - ' + maNguoiMoi;
  }
  var lineagePath = parentLineage ? (parentLineage + ' - ' + memberCode) : ('DDKH - ' + memberCode);

  var nowStr = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm:ss');

  // Dam bao cot 15 (Duong_Dan_Nguon_Goc) co tieu de
  if (sheet.getLastColumn() < 15) {
    sheet.getRange(1, 15).setValue('Duong_Dan_Nguon_Goc');
  }

  sheet.appendRow([
    nowStr, ticketCode, fullName, "'" + phoneNorm, emailNorm, province, role,
    maGoc, maNhomTong, maNguoiMoi, tenNguoiMoi, chuoiRef,
    sha256Hex_(phoneNorm), (emailNorm ? sha256Hex_(emailNorm) : ''), lineagePath
  ]);

  var cfg = getSystemConfig_();
  return {
    status: 'success',
    ticketCode: ticketCode,
    maGoc: maGoc,
    maNhomTong: maNhomTong,
    zaloGroupUrl: cfg.ZALO_GROUP_URL || DEFAULT_ZALO_GROUP,
    message: 'Đăng ký thành công!'
  };
}

/* ==================== 2. DANG NHAP HOC VIEN & DAI SU ==================== */
function verifyMemberLogin_(payload) {
  var inputCode = String(payload.code || '').trim().toUpperCase();
  var inputPhone = normalizePhone_(payload.phone || '');
  var inputNameNorm = normalizeName_(payload.fullName || '');
  if (!inputCode || !inputPhone || !inputNameNorm) {
    return { status: 'error', message: 'Vui lòng nhập đầy đủ Mã số, Số điện thoại và Họ và tên.' };
  }

  var sheet = getOrCreateRegSheet_();
  var rows = sheet.getDataRange().getValues();

  // 1. Uu tien kiem tra nguoi da dang ky trong DangKy_LuyenGiongNoi -> Dang nhap thang khong can xac minh Dai su
  for (var r = 1; r < rows.length; r++) {
    var ticketCode = String(rows[r][1] || '').trim().toUpperCase();
    var rName = String(rows[r][2] || '').trim();
    var rPhone = normalizePhone_(rows[r][3]);
    var rRole = String(rows[r][6] || 'Học viên').trim();
    var rMaGoc = String(rows[r][7] || '').trim().toUpperCase();
    var rGroup = String(rows[r][8] || '').trim().toUpperCase();
    var rInviter = String(rows[r][9] || '').trim().toUpperCase();

    var codeMatched = (ticketCode === inputCode) || (rRole === 'Đại sứ' && rMaGoc && rMaGoc === inputCode);
    if (codeMatched && rPhone === inputPhone && normalizeName_(rName) === inputNameNorm) {
      var shareCode = ticketCode || rMaGoc;
      var groupCode = rGroup || (/^\d{2}/.test(shareCode) ? shareCode.slice(0, 2) + 'GEMS' : '00GEMS');
      return {
        status: 'success',
        memberType: (rRole === 'Đại sứ') ? 'ambassador' : 'participant',
        code: shareCode,
        groupCode: groupCode,
        fullName: rName,
        role: rRole,
        province: String(rows[r][5] || ''),
        rootRef: rInviter || 'lan-toa',
        invitedCount: countInvitedBy_(rows, shareCode)
      };
    }
  }

  // 2. Neu chua co trong bang dang ky -> Kiem tra bang Master Dai Su
  var masterList = getMasterAmbassadors_();
  for (var i = 0; i < masterList.length; i++) {
    var amb = masterList[i];
    if (amb.maGoc === inputCode) {
      if (!amb.isUpdated || !amb.phoneNorm) {
        return {
          status: 'need_update',
          updateUrl: AMBASSADOR_UPDATE_URL,
          message: 'Hồ sơ Đại sứ <strong>' + amb.maGoc + '</strong> (' + amb.fullName + ') đang ở trạng thái <strong>Chưa cập nhật</strong>. Đại sứ vui lòng cập nhật thông tin chuẩn mới nhất trước khi xác thực đăng nhập!'
        };
      }
      if (amb.phoneNorm === inputPhone && normalizeName_(amb.fullName) === inputNameNorm) {
        var grpAuto = amb.maNhomTong || normalizeGroupCode_('', amb.maGoc) || '01GEMS';
        // Tu dong luu dong Dai su vao DangKy_LuyenGiongNoi neu chua co (tranh thieu tren Google Sheet & Ho so cong dong)
        var alreadyInReg = false;
        for (var chk = 1; chk < rows.length; chk++) {
          var cTick = String(rows[chk][1] || '').trim().toUpperCase();
          var cPh = normalizePhone_(rows[chk][3]);
          if (cTick === amb.maGoc || (cPh && cPh === amb.phoneNorm)) { alreadyInReg = true; break; }
        }
        if (!alreadyInReg) {
          var nowAutoStr = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm:ss');
          if (sheet.getLastColumn() < 15) sheet.getRange(1, 15).setValue('Duong_Dan_Nguon_Goc');
          sheet.appendRow([
            nowAutoStr, amb.maGoc, amb.fullName, "'" + amb.phoneNorm, amb.emailNorm || '',
            amb.province || '', 'Đại sứ', amb.maGoc, grpAuto, '', '', '',
            sha256Hex_(amb.phoneNorm), (amb.emailNorm ? sha256Hex_(amb.emailNorm) : ''),
            'DDKH - ' + amb.maGoc
          ]);
          clearAppCache_();
        }
        return {
          status: 'success',
          memberType: 'ambassador',
          code: amb.maGoc,
          groupCode: grpAuto,
          fullName: amb.fullName,
          role: 'Đại sứ',
          province: amb.province || '',
          rootRef: '',
          invitedCount: countInvitedBy_(rows, amb.maGoc)
        };
      }
      return {
        status: 'need_update',
        updateUrl: AMBASSADOR_UPDATE_URL,
        message: 'Thông tin Số điện thoại hoặc Họ và tên chưa khớp với hồ sơ Đại sứ <strong>' + amb.maGoc + '</strong> trên hệ thống gốc. Đại sứ vui lòng kiểm tra và cập nhật lại thông tin chuẩn mới nhất!'
      };
    }
  }

  return { status: 'invalid', message: 'Thông tin đăng nhập chưa chính xác. Vui lòng kiểm tra lại Mã số, Số điện thoại và Họ và tên.' };
}

/* ==================== 3. HO SO HOC VIEN, AVATAR, TUONG TAC & BANG THI DUA ==================== */
function getAvatarFolder_() {
  var parent = DriveApp.getFolderById(PROJECT_FOLDER_ID);
  var it = parent.getFoldersByName('Avatar_HocVien');
  var folder = it.hasNext() ? it.next() : parent.createFolder('Avatar_HocVien');
  try { folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  return folder;
}

function handleUpdateProfile_(payload) {
  var code = String(payload.code || '').trim().toUpperCase();
  var fullName = String(payload.fullName || '').trim();
  var motto = String(payload.motto || '').trim().slice(0, 200);
  var avatarBase64 = String(payload.avatarBase64 || '').trim();
  if (!code) return { status: 'error', message: 'Thiếu mã học viên.' };

  var avatarUrl = '';
  if (avatarBase64) {
    try {
      var m = avatarBase64.match(/^data:(image\/[a-zA-Z0-9+.-]+);base64,(.+)$/);
      var mime = m ? m[1] : 'image/jpeg';
      var b64 = m ? m[2] : avatarBase64;
      var bytes = Utilities.base64Decode(b64);
      var ext = mime.indexOf('png') >= 0 ? 'png' : 'jpg';
      var blob = Utilities.newBlob(bytes, mime, 'avatar_' + code + '_' + Date.now() + '.' + ext);
      var file = getAvatarFolder_().createFile(blob);
      try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
      avatarUrl = 'https://lh3.googleusercontent.com/d/' + file.getId() + '=w400';
    } catch (err) {
      return { status: 'error', message: 'Không thể lưu ảnh đại diện: ' + err.message };
    }
  }

  var sh = getOrCreateProfileSheet_();
  var rows = sh.getDataRange().getValues();
  var nowStr = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm:ss');
  var foundRow = -1;
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim().toUpperCase() === code) { foundRow = i + 1; break; }
  }
  // Luu ban sao du phong vao LichSu_HoSo TRUOC khi ghi de de hoc vien luon quay lai duoc thong tin & anh cu
  if (foundRow > 0) {
    var prevName = String(sh.getRange(foundRow, 2).getValue() || '');
    var prevAvatar = String(sh.getRange(foundRow, 3).getValue() || '');
    var prevMotto = String(sh.getRange(foundRow, 4).getValue() || '');
    var prevProv = '', prevRole = '';
    var regShPrev = getOrCreateRegSheet_();
    var regRowsPrev = regShPrev.getDataRange().getValues();
    for (var rp = 1; rp < regRowsPrev.length; rp++) {
      var rc1 = String(regRowsPrev[rp][1] || '').trim().toUpperCase();
      var rc2 = String(regRowsPrev[rp][7] || '').trim().toUpperCase();
      if (rc1 === code || (rc2 && rc2 === code)) {
        prevProv = String(regRowsPrev[rp][5] || '');
        prevRole = String(regRowsPrev[rp][6] || '');
        break;
      }
    }
    if (prevName || prevAvatar || prevMotto) {
      getOrCreateProfileHistorySheet_().appendRow([nowStr, code, prevName, prevAvatar, prevMotto, prevProv, prevRole]);
    }
    if (fullName) sh.getRange(foundRow, 2).setValue(fullName);
    if (avatarUrl) sh.getRange(foundRow, 3).setValue(avatarUrl);
    if (payload.motto !== undefined) sh.getRange(foundRow, 4).setValue(motto);
    sh.getRange(foundRow, 6).setValue(nowStr);
    avatarUrl = avatarUrl || prevAvatar;
  } else {
    sh.appendRow([code, fullName, avatarUrl, motto, '', nowStr]);
  }

  // Dong bo cap nhat Ho ten, Tinh/Thanh, Vai tro tren bang DangKy_LuyenGiongNoi neu co thay doi
  if (fullName || payload.province !== undefined || payload.role !== undefined) {
    var regSh = getOrCreateRegSheet_();
    var regRows = regSh.getDataRange().getValues();
    for (var r = 1; r < regRows.length; r++) {
      var c1 = String(regRows[r][1] || '').trim().toUpperCase();
      var c2 = String(regRows[r][7] || '').trim().toUpperCase();
      if (c1 === code || (c2 && c2 === code)) {
        if (fullName) regSh.getRange(r + 1, 3).setValue(fullName);
        if (payload.province !== undefined) regSh.getRange(r + 1, 6).setValue(String(payload.province || '').trim());
        if (payload.role !== undefined && String(payload.role || '').trim()) regSh.getRange(r + 1, 7).setValue(String(payload.role || '').trim());
        break;
      }
    }
  }
  try { ensureMemberInRegSheet_(code, fullName); } catch (e) {}
  return { status: 'success', avatarUrl: avatarUrl, motto: motto, message: 'Cập nhật hồ sơ học tập thành công!' };
}

function handleCompleteQuiz_(payload) {
  var code = String(payload.code || '').trim().toUpperCase();
  var fullName = String(payload.fullName || '').trim();
  var buoi = String(payload.buoi || '1').trim();
  if (!code) return { status: 'error', message: 'Thiếu mã học viên.' };

  var sh = getOrCreateProfileSheet_();
  var rows = sh.getDataRange().getValues();
  var nowStr = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm:ss');
  var foundRow = -1;
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim().toUpperCase() === code) { foundRow = i + 1; break; }
  }
  if (foundRow > 0) {
    var existing = String(sh.getRange(foundRow, 5).getValue() || '');
    var arr = existing ? existing.split(',').map(function(x){ return x.trim(); }).filter(Boolean) : [];
    if (arr.indexOf(buoi) < 0) arr.push(buoi);
    sh.getRange(foundRow, 5).setValue(arr.join(','));
    sh.getRange(foundRow, 6).setValue(nowStr);
  } else {
    sh.appendRow([code, fullName, '', '', buoi, nowStr]);
  }
  return { status: 'success', message: 'Đã ghi nhận hoàn thành ôn tập Buổi ' + buoi + '!' };
}

function handleToggleReaction_(payload) {
  var fromCode = String(payload.fromCode || '').trim().toUpperCase();
  var targetCode = String(payload.targetCode || '').trim().toUpperCase();
  var type = String(payload.type || 'heart').trim().toLowerCase(); // heart | like
  if (!fromCode || !targetCode) return { status: 'error', message: 'Thiếu thông tin tương tác.' };

  var sh = getOrCreateReactionSheet_();
  var rows = sh.getDataRange().getValues();
  for (var i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][1]).toUpperCase() === fromCode &&
        String(rows[i][2]).toUpperCase() === targetCode &&
        String(rows[i][3]).toLowerCase() === type) {
      sh.deleteRow(i + 1);
      return { status: 'success', active: false, type: type, message: 'Đã bỏ tương tác.' };
    }
  }
  var nowStr = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm:ss');
  sh.appendRow([nowStr, fromCode, targetCode, type]);
  return {
    status: 'success',
    active: true,
    type: type,
    message: type === 'heart' ? 'Bạn đã thả tim động viên bạn học thành công!' : 'Bạn đã bấm Like khích lệ bạn học thành công!'
  };
}

function handleAddComment_(payload) {
  var fromCode = String(payload.fromCode || '').trim().toUpperCase();
  var fromName = String(payload.fromName || '').trim();
  var targetCode = String(payload.targetCode || '').trim().toUpperCase();
  var text = String(payload.text || '').trim().slice(0, 350);
  if (!fromCode || !targetCode || !text) return { status: 'error', message: 'Vui lòng nhập nội dung bình luận.' };

  var sh = getOrCreateCommentSheet_();
  var nowStr = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm:ss');
  sh.appendRow([nowStr, fromCode, fromName, targetCode, text]);
  return { status: 'success', time: nowStr, message: 'Đã gửi bình luận khích lệ đến bạn học!' };
}

function buildCommunityAndLeaderboard_(viewerCode) {
  var viewer = String(viewerCode || '').trim().toUpperCase();
  var regRows = getOrCreateRegSheet_().getDataRange().getValues();
  var profRows = getOrCreateProfileSheet_().getDataRange().getValues();
  var examRows = getOrCreateExamResultsSheet_().getDataRange().getValues();
  var reactRows = getOrCreateReactionSheet_().getDataRange().getValues();
  var cmtRows = getOrCreateCommentSheet_().getDataRange().getValues();

  var profMap = {};
  for (var p = 1; p < profRows.length; p++) {
    var pc = String(profRows[p][0] || '').trim().toUpperCase();
    if (!pc) continue;
    var qStr = String(profRows[p][4] || '');
    var qArr = qStr ? qStr.split(',').map(function(x){ return x.trim(); }).filter(Boolean) : [];
    profMap[pc] = {
      fullName: String(profRows[p][1] || ''),
      avatarUrl: String(profRows[p][2] || ''),
      motto: String(profRows[p][3] || ''),
      quizzesDone: qArr
    };
  }

  var examBest = {};
  for (var e = 1; e < examRows.length; e++) {
    var ec = String(examRows[e][1] || '').trim().toUpperCase();
    var pct = parseInt(String(examRows[e][5] || '0').replace(/\D/g, ''), 10) || 0;
    if (!examBest[ec] || pct > examBest[ec].percent) {
      examBest[ec] = { score: Number(examRows[e][3]) || 0, total: Number(examRows[e][4]) || 0, percent: pct, passed: String(examRows[e][6] || '') };
    }
  }

  var inviteCounts = {};
  for (var r = 1; r < regRows.length; r++) {
    var inv = String(regRows[r][9] || '').trim().toUpperCase();
    if (inv) inviteCounts[inv] = (inviteCounts[inv] || 0) + 1;
  }

  var heartCount = {}, likeCount = {}, viewerHearts = {}, viewerLikes = {};
  for (var t = 1; t < reactRows.length; t++) {
    var fc = String(reactRows[t][1] || '').trim().toUpperCase();
    var tc = String(reactRows[t][2] || '').trim().toUpperCase();
    var tp = String(reactRows[t][3] || '').trim().toLowerCase();
    if (tp === 'heart') {
      heartCount[tc] = (heartCount[tc] || 0) + 1;
      if (viewer && fc === viewer) viewerHearts[tc] = true;
    } else if (tp === 'like') {
      likeCount[tc] = (likeCount[tc] || 0) + 1;
      if (viewer && fc === viewer) viewerLikes[tc] = true;
    }
  }

  var commentMap = {};
  for (var c = 1; c < cmtRows.length; c++) {
    var targetC = String(cmtRows[c][3] || '').trim().toUpperCase();
    if (!commentMap[targetC]) commentMap[targetC] = [];
    commentMap[targetC].push({
      time: String(cmtRows[c][0] || ''),
      fromCode: String(cmtRows[c][1] || ''),
      fromName: String(cmtRows[c][2] || ''),
      text: String(cmtRows[c][4] || '')
    });
  }

  var seen = {};
  var members = [];
  for (var i = 1; i < regRows.length; i++) {
    var ticket = String(regRows[i][1] || '').trim().toUpperCase();
    var maGoc = String(regRows[i][7] || '').trim().toUpperCase();
    var code = ticket || maGoc;
    if (!code || seen[code]) continue;
    seen[code] = true;

    var pf = profMap[code] || { avatarUrl: '', motto: '', quizzesDone: [] };
    var ex = examBest[code] || null;
    var invCnt = inviteCounts[code] || 0;
    var hCnt = heartCount[code] || 0;
    var lCnt = likeCount[code] || 0;
    var cmts = commentMap[code] || [];

    // Tinh diem thi dua: Moi buoi on tap +20d, Diem thi cuoi khoa (0-100d), Moi nhan duyen moi +15d, Tuong tac +2d
    var points = (pf.quizzesDone.length * 20) + (ex ? ex.percent : 0) + (invCnt * 15) + ((hCnt + lCnt) * 2) + (pf.avatarUrl ? 10 : 0);
    var isBusy = (!ex && pf.quizzesDone.length < 2);

    members.push({
      code: code,
      fullName: String(regRows[i][2] || ''),
      role: String(regRows[i][6] || 'Học viên'),
      province: String(regRows[i][5] || ''),
      avatarUrl: pf.avatarUrl,
      motto: pf.motto,
      quizzesDoneCount: pf.quizzesDone.length,
      examPercent: ex ? ex.percent : 0,
      examPassed: ex ? ex.passed : '',
      invitedCount: invCnt,
      hearts: hCnt,
      likes: lCnt,
      myHeart: !!viewerHearts[code],
      myLike: !!viewerLikes[code],
      comments: cmts.slice(-5),
      points: points,
      isBusy: isBusy
    });
  }

  // Bo sung tat ca hoc vien / Dai su da co trong HoSo_HocVien (hoac viewer dang dang nhap) nhung chua co dong trong DangKy
  var extraCodes = Object.keys(profMap);
  if (viewer && extraCodes.indexOf(viewer) < 0) extraCodes.push(viewer);
  var masterMap = null;
  for (var x = 0; x < extraCodes.length; x++) {
    var xCode = extraCodes[x];
    if (!xCode || seen[xCode]) continue;
    if (!masterMap) {
      masterMap = {};
      var mListAll = getMasterAmbassadors_();
      for (var mm = 0; mm < mListAll.length; mm++) masterMap[mListAll[mm].maGoc] = mListAll[mm];
    }
    var mInfo = masterMap[xCode] || null;
    var xpf = profMap[xCode] || { fullName: '', avatarUrl: '', motto: '', quizzesDone: [] };
    var xName = (mInfo && mInfo.fullName) || xpf.fullName;
    if (!xName) continue;
    var xex = examBest[xCode] || null;
    var xinv = inviteCounts[xCode] || 0;
    var xh = heartCount[xCode] || 0;
    var xl = likeCount[xCode] || 0;
    var xcmts = commentMap[xCode] || [];
    var xpts = (xpf.quizzesDone.length * 20) + (xex ? xex.percent : 0) + (xinv * 15) + ((xh + xl) * 2) + (xpf.avatarUrl ? 10 : 0);
    members.push({
      code: xCode,
      fullName: xName,
      role: mInfo ? 'Đại sứ' : 'Học viên',
      province: (mInfo && mInfo.province) || '',
      avatarUrl: xpf.avatarUrl,
      motto: xpf.motto,
      quizzesDoneCount: xpf.quizzesDone.length,
      examPercent: xex ? xex.percent : 0,
      examPassed: xex ? xex.passed : '',
      invitedCount: xinv,
      hearts: xh,
      likes: xl,
      myHeart: !!viewerHearts[xCode],
      myLike: !!viewerLikes[xCode],
      comments: xcmts.slice(-5),
      points: xpts,
      isBusy: (!xex && xpf.quizzesDone.length < 2)
    });
    seen[xCode] = true;
  }

  members.sort(function(a, b) { return b.points - a.points; });
  for (var idx = 0; idx < members.length; idx++) members[idx].rank = idx + 1;

  return { status: 'ok', members: members };
}

/* ==================== 4. THU NHAC NHO HOC VIEN BAN RON ==================== */
function handleSendReminder_(payload) {
  var targetCode = String(payload.targetCode || '').trim().toUpperCase();
  var senderName = String(payload.senderName || 'Ban Tổ Chức Viện LIMES').trim();
  var regRows = getOrCreateRegSheet_().getDataRange().getValues();
  var cfg = getSystemConfig_();
  var zaloUrl = cfg.ZALO_GROUP_URL || DEFAULT_ZALO_GROUP;
  var portalUrl = cfg.PORTAL_URL || 'https://tapdoangems-viennghiencuuyhocsusong.github.io/LuyenGiongNoi/';

  var targets = [];
  if (targetCode === 'ALL_BUSY') {
    var auth = verifyLecturerLogin_(payload);
    if (auth.status !== 'success') return auth;
    var examSet = {};
    var exRows = getOrCreateExamResultsSheet_().getDataRange().getValues();
    for (var e = 1; e < exRows.length; e++) examSet[String(exRows[e][1] || '').toUpperCase()] = true;
    for (var i = 1; i < regRows.length; i++) {
      var code = String(regRows[i][7] || regRows[i][1] || '').trim().toUpperCase();
      var em = String(regRows[i][4] || '').trim().toLowerCase();
      if (code && em && !examSet[code]) {
        targets.push({ code: code, fullName: String(regRows[i][2] || ''), email: em });
      }
    }
  } else {
    for (var r = 1; r < regRows.length; r++) {
      var c1 = String(regRows[r][1] || '').trim().toUpperCase();
      var c2 = String(regRows[r][7] || '').trim().toUpperCase();
      if (c1 === targetCode || (c2 && c2 === targetCode)) {
        targets.push({ code: c2 || c1, fullName: String(regRows[r][2] || ''), email: String(regRows[r][4] || '').trim().toLowerCase() });
        break;
      }
    }
  }

  if (!targets.length) return { status: 'error', message: 'Không tìm thấy học viên cần gửi thư nhắc nhở.' };

  var logSh = getOrCreateReminderLogSheet_();
  var nowStr = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm:ss');
  var sentCount = 0;

  for (var t = 0; t < targets.length; t++) {
    var u = targets[t];
    if (!u.email) continue;
    var subject = '[LIMES] Thư nhắc nhở ấm áp – Đừng để lỡ hành trình Lớp Học Luyện Giọng Nói!';
    var body = 'Thân gửi ' + u.fullName + ' (Mã học viên: ' + u.code + '),\n\n' +
      'Chúng tôi hiểu rằng cuộc sống và công việc đôi khi thật bận rộn, nhưng Viện Nghiên Cứu Y Học Sự Sống và các bạn học luôn đồng hành để không một học viên nào bị bỏ lại phía sau!\n\n' +
      'Bạn có thể dành 15 phút bất cứ lúc nào để:\n' +
      '1. Xem lại Video bài giảng YouTube & tải Tài liệu chính thức\n' +
      '2. Làm nhanh bài Ôn tập sau buổi học & Bài thi cuối khóa\n' +
      '3. Giao lưu và nhận lời cổ vũ từ cộng đồng trên Bảng Thi Đua\n\n' +
      '• Cổng học tập: ' + portalUrl + '\n' +
      '• Nhóm Zalo lớp học: ' + zaloUrl + '\n\n' +
      'Chúc bạn và gia đình thật nhiều sức khỏe và bình an!\n' +
      'Trân trọng,\n' + senderName;
    try {
      MailApp.sendEmail(u.email, subject, body);
      logSh.appendRow([nowStr, u.code, u.fullName, u.email, senderName, 'Đã gửi']);
      sentCount++;
    } catch (mailErr) {
      logSh.appendRow([nowStr, u.code, u.fullName, u.email, senderName, 'Lỗi: ' + mailErr.message]);
    }
  }
  return { status: 'success', sentCount: sentCount, message: 'Đã gửi thành công ' + sentCount + ' thư nhắc nhở ấm áp đến học viên!' };
}

function autoSendWeeklyReminders() {
  var cfg = getSystemConfig_();
  handleSendReminder_({
    targetCode: 'ALL_BUSY',
    username: cfg.LECTURER_USER || 'giangvien',
    password: cfg.LECTURER_PASS || 'LIMES2027',
    senderName: 'Hệ thống Nhắc nhở Tự động – Viện LIMES'
  });
}

/* ==================== 5. DU LIEU HOC TAP, BAI THI & GIANG VIEN ==================== */
function buildStudentPortalData_(memberCode) {
  var cfg = getSystemConfig_();
  var playlistUrl = String(cfg.YOUTUBE_PLAYLIST_URL || DEFAULT_YOUTUBE_PLAYLIST).trim();
  var playlistId = extractYoutubePlaylistId_(playlistUrl);
  var autoSync = String(cfg.YOUTUBE_AUTO_SYNC_ENABLED || 'TRUE').trim().toUpperCase() !== 'FALSE';

  // Tu dong dong bo ngam moi 30 phut neu co danh sach phat YouTube
  if (autoSync && playlistId) {
    try {
      var syncThrottle = CacheService.getScriptCache().get('GEMS_LGN_YT_SYNC_THROTTLE');
      if (!syncThrottle) {
        CacheService.getScriptCache().put('GEMS_LGN_YT_SYNC_THROTTLE', '1', 1800);
        syncYoutubePlaylist_(playlistUrl, true);
      }
    } catch (syncErr) {}
  }

  var codeUpper = String(memberCode || '').trim().toUpperCase();
  var lessons = getLessons_(), quizzes = getQuizzes_(), exam = getExamQuestions_();
  var myResults = [];
  if (codeUpper) {
    var rRows = getOrCreateExamResultsSheet_().getDataRange().getValues();
    for (var i = 1; i < rRows.length; i++) {
      if (String(rRows[i][1] || '').trim().toUpperCase() === codeUpper) {
        myResults.push({ time: rRows[i][0], score: rRows[i][3], total: rRows[i][4], percent: rRows[i][5], passed: rRows[i][6] });
      }
    }
  }
  cfg = getSystemConfig_();
  return {
    status: 'ok',
    lessons: lessons,
    resources: getResources_(),
    quizzes: quizzes,
    exam: exam,
    myResults: myResults,
    playlist: {
      url: playlistUrl,
      id: playlistId,
      embedUrl: playlistId ? ('https://www.youtube.com/embed/videoseries?list=' + encodeURIComponent(playlistId)) : '',
      lastSynced: String(cfg.YOUTUBE_LAST_SYNCED || '')
    }
  };
}

function handleSubmitExam_(payload) {
  var code = String(payload.code || '').trim().toUpperCase();
  var fullName = String(payload.fullName || '').trim();
  var answers = payload.answers || {};
  var examList = getExamQuestions_();
  if (!examList.length) return { status: 'error', message: 'Chưa có đề thi cuối khóa.' };

  var correct = 0;
  for (var i = 0; i < examList.length; i++) {
    var q = examList[i];
    if (String(answers[q.id] || '').trim().toUpperCase() === String(q.dapAn || '').trim().toUpperCase()) correct++;
  }
  var total = examList.length;
  var percent = Math.round((correct / total) * 100);
  var passed = percent >= 70 ? 'ĐẠT' : 'CHƯA ĐẠT';
  var nowStr = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm:ss');
  getOrCreateExamResultsSheet_().appendRow([nowStr, code, fullName, correct, total, percent + '%', passed]);
  return { status: 'success', correct: correct, total: total, percent: percent, passed: passed };
}

function verifyLecturerLogin_(payload) {
  var cfg = getSystemConfig_();
  var user = String(payload.username || '').trim().toLowerCase();
  var pass = String(payload.password || '').trim();
  if (user === String(cfg.LECTURER_USER || 'giangvien').trim().toLowerCase() &&
      pass === String(cfg.LECTURER_PASS || 'LIMES2027').trim()) {
    var comm = buildCommunityAndLeaderboard_('');
    var busyList = comm.members.filter(function(m){ return m.isBusy; });
    return {
      status: 'success',
      lecturerName: cfg.LECTURER_NAME || 'Cô Phương Chi',
      lessons: getLessons_(),
      resources: getResources_(),
      quizzes: getQuizzes_(),
      exam: getExamQuestions_(),
      busyCount: busyList.length,
      busyLearners: busyList.slice(0, 30)
    };
  }
  return { status: 'invalid', message: 'Tài khoản hoặc mật khẩu Giảng viên chưa đúng.' };
}

function handleLecturerUpload_(payload) {
  var auth = verifyLecturerLogin_(payload);
  if (auth.status !== 'success') return auth;
  var targetType = String(payload.targetType || '').trim();
  var rows = Array.isArray(payload.rows) ? payload.rows : [];
  if (!rows.length) return { status: 'error', message: 'Dữ liệu tải lên đang trống.' };

  if (targetType === 'lessons') {
    var shL = getOrCreateLessonsSheet_();
    shL.clearContents();
    shL.appendRow(['Buoi', 'Ngay', 'Tieu_De', 'Tom_Tat', 'Link_YouTube', 'Link_TaiLieu']);
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      shL.appendRow([r.buoi || (i + 1), r.ngay || '', r.tieuDe || '', r.tomTat || '', r.youtubeUrl || '', r.taiLieuUrl || '']);
    }
    return { status: 'success', count: rows.length, message: 'Đã cập nhật ' + rows.length + ' buổi học (Tài liệu & Video YouTube).' };
  }
  if (targetType === 'quizzes') {
    var shQ = getOrCreateQuizSheet_();
    shQ.clearContents();
    shQ.appendRow(['Buoi', 'Cau_Hoi', 'Dap_An_A', 'Dap_An_B', 'Dap_An_C', 'Dap_An_D', 'Dap_An_Dung', 'Giai_Thich']);
    for (var j = 0; j < rows.length; j++) {
      var q = rows[j];
      shQ.appendRow([q.buoi || 1, q.cauHoi || '', q.a || '', q.b || '', q.c || '', q.d || '', String(q.dapAn || 'A').toUpperCase(), q.giaiThich || '']);
    }
    return { status: 'success', count: rows.length, message: 'Đã cập nhật ' + rows.length + ' câu hỏi ôn tập sau buổi học.' };
  }
  if (targetType === 'exam') {
    var shE = getOrCreateExamSheet_();
    shE.clearContents();
    shE.appendRow(['Ma_Cau', 'Cau_Hoi', 'Dap_An_A', 'Dap_An_B', 'Dap_An_C', 'Dap_An_D', 'Dap_An_Dung']);
    for (var k = 0; k < rows.length; k++) {
      var e = rows[k];
      shE.appendRow([e.id || ('Q' + (k + 1)), e.cauHoi || '', e.a || '', e.b || '', e.c || '', e.d || '', String(e.dapAn || 'A').toUpperCase()]);
    }
    return { status: 'success', count: rows.length, message: 'Đã cập nhật ' + rows.length + ' câu hỏi đề thi cuối khóa.' };
  }
  if (targetType === 'resources') {
    var shR = getOrCreateResourcesSheet_();
    shR.clearContents();
    shR.appendRow(['Ma_Tai_Lieu', 'Buoi_Hoc', 'The_Loai', 'Tieu_De', 'Mo_Ta', 'Link_Truy_Cap', 'Tac_Gia_Nguon']);
    for (var m = 0; m < rows.length; m++) {
      var item = rows[m];
      shR.appendRow([
        item.id || ('TL' + (m + 1)),
        item.buoi || 'Chung',
        item.theLoai || 'Tài liệu khác',
        item.tieuDe || '',
        item.moTa || '',
        item.link || '',
        item.nguon || ''
      ]);
    }
    return { status: 'success', count: rows.length, message: 'Đã cập nhật ' + rows.length + ' tài liệu nghiên cứu mở rộng (Slide, Video, Sách, PDF...).' };
  }
  return { status: 'error', message: 'Loại dữ liệu cập nhật không hợp lệ.' };
}

/* ==================== 6. TELEGRAM BOT WEBHOOK ==================== */
function handleTelegramWebhook_(update) {
  var cfg = getSystemConfig_();
  var token = String(cfg.TELEGRAM_BOT_TOKEN || '').trim();
  if (!token) return;
  var msg = update.message || (update.callback_query && update.callback_query.message);
  if (!msg || !msg.chat || !msg.chat.id) return;
  var text = normalizeName_(msg.text || '');
  var reply = '';
  if (text === '/start' || text.indexOf('xin chao') >= 0 || text.indexOf('menu') >= 0) {
    reply = 'Chào mừng bạn đến với Trợ Lý Luyện Giọng Nói!\n\nNhắn từ khóa để nhận thông tin chính thức:\n• "lịch học" – Thời gian 6 buổi học\n• "tài liệu" – Link tài liệu & video YouTube\n• "zalo" – Link nhóm Zalo lớp học\n• "giảng viên" – Thông tin Cô Phương Chi';
  } else if (text.indexOf('tai lieu') >= 0 || text.indexOf('video') >= 0) {
    var lessons = getLessons_();
    var lines = ['TÀI LIỆU & VIDEO KHÓA HỌC LỚP HỌC LUYỆN GIỌNG NÓI:'];
    for (var i = 0; i < lessons.length; i++) {
      lines.push('\nBuổi ' + lessons[i].buoi + ': ' + lessons[i].tieuDe);
      if (lessons[i].taiLieuUrl) lines.push('  Tài liệu: ' + lessons[i].taiLieuUrl);
      if (lessons[i].youtubeUrl) lines.push('  Video: ' + lessons[i].youtubeUrl);
    }
    reply = lines.join('\n');
  } else {
    var faqs = getFaqList_();
    for (var f = 0; f < faqs.length; f++) {
      var kws = String(faqs[f].tuKhoa || '').split(',');
      for (var w = 0; w < kws.length; w++) {
        var kw = normalizeName_(kws[w]);
        if (kw && text.indexOf(kw) >= 0) { reply = faqs[f].traLoi; break; }
      }
      if (reply) break;
    }
    if (!reply) reply = 'Hãy thử nhắn "lịch học", "tài liệu", "zalo" hoặc "giảng viên" để nhận thông tin chính thức.';
  }
  UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendMessage', {
    method: 'post', contentType: 'application/json',
    payload: JSON.stringify({ chat_id: msg.chat.id, text: reply }),
    muteHttpExceptions: true
  });
}

/* ==================== 7. SHEET INITIALIZERS & HELPERS ==================== */
function getSystemConfig_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(CONFIG_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(CONFIG_SHEET_NAME);
    sh.appendRow(['Khoa', 'Gia_Tri', 'Ghi_Chu']);
    sh.appendRow(['ZALO_GROUP_URL', DEFAULT_ZALO_GROUP, 'Link nhom Zalo danh cho nguoi lan dau dang ky']);
    sh.appendRow(['PORTAL_URL', 'https://tapdoangems-viennghiencuuyhocsusong.github.io/LuyenGiongNoi/', 'Link trang web khoa hoc']);
    sh.appendRow(['YOUTUBE_PLAYLIST_URL', DEFAULT_YOUTUBE_PLAYLIST, 'Link Danh sach phat YouTube tu dong dong bo video bai giang']);
    sh.appendRow(['YOUTUBE_API_KEY', '', 'YouTube Data API v3 Key (tuy chon - dung cho Playlist Khong cong khai hoac >15 video)']);
    sh.appendRow(['YOUTUBE_AUTO_SYNC_ENABLED', 'TRUE', 'Tu dong dong bo video moi tu YouTube Playlist (TRUE/FALSE)']);
    sh.appendRow(['YOUTUBE_LAST_SYNCED', '', 'Thoi gian dong bo YouTube Playlist gan nhat']);
    sh.appendRow(['GEMINI_API_KEY', '', 'Dan Gemini API Key chinh (hoac nhieu key ngan cach dau phay)']);
    sh.appendRow(['GEMINI_API_KEY_2', '', 'API Key Gemini du phong 2 (tu dong chuyen khi key chinh het han muc ngay)']);
    sh.appendRow(['GEMINI_API_KEY_3', '', 'API Key Gemini du phong 3 (tu dong chuyen khi het han muc)']);
    sh.appendRow(['GEMINI_MODEL', 'gemini-3.5-flash-lite', 'Model Gemini mac dinh']);
    sh.appendRow(['TELEGRAM_BOT_TOKEN', '', 'Token Bot Telegram tu @BotFather']);
    sh.appendRow(['TELEGRAM_BOT_USERNAME', '', 'Username Bot Telegram (khong co @)']);
    sh.appendRow(['LECTURER_USER', 'giangvien', 'Tai khoan dang nhap trang Giang vien']);
    sh.appendRow(['LECTURER_PASS', 'LIMES2027', 'Mat khau dang nhap trang Giang vien']);
    sh.appendRow(['LECTURER_NAME', 'Cô Phương Chi', 'Ten hien thi Giang vien']);
    sh.setFrozenRows(1);
  }
  var rows = sh.getDataRange().getValues();
  var cfg = {};
  for (var i = 1; i < rows.length; i++) {
    var k = String(rows[i][0] || '').trim();
    if (k) cfg[k] = String(rows[i][1] || '').trim();
  }
  return cfg;
}


function getOrCreateProfileHistorySheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(PROFILE_HISTORY_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(PROFILE_HISTORY_SHEET_NAME);
    sh.appendRow(['Thoi_Gian_Luu', 'Ma_Hoc_Vien', 'Ho_Va_Ten', 'Avatar_URL', 'Cham_Ngon_Hoc_Tap', 'Tinh_Thanh', 'Vai_Tro']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function getProfileHistory_(codeRaw) {
  var code = String(codeRaw || '').trim().toUpperCase();
  if (!code) return { status: 'ok', history: [] };
  var rows = getOrCreateProfileHistorySheet_().getDataRange().getValues();
  var list = [];
  for (var i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][1] || '').trim().toUpperCase() === code) {
      list.push({
        rowIndex: i + 1,
        savedAt: String(rows[i][0] || ''),
        fullName: String(rows[i][2] || ''),
        avatarUrl: String(rows[i][3] || ''),
        motto: String(rows[i][4] || ''),
        province: String(rows[i][5] || ''),
        role: String(rows[i][6] || '')
      });
      if (list.length >= 10) break;
    }
  }
  return { status: 'ok', history: list };
}

function handleRestoreProfile_(payload) {
  var code = String(payload.code || '').trim().toUpperCase();
  if (!code) return { status: 'error', message: 'Thiếu mã học viên.' };

  var hist = getProfileHistory_(code).history;
  var target = null;
  if (payload.savedAt) {
    for (var i = 0; i < hist.length; i++) {
      if (hist[i].savedAt === payload.savedAt) { target = hist[i]; break; }
    }
  }
  if (!target && hist.length) target = hist[0];

  // Neu chua co lich su trong Sheet, thu tim lai anh Avatar gan nhat tren Drive (Avatar_HocVien)
  if (!target) {
    var driveAv = findLatestDriveAvatar_(code);
    if (driveAv) {
      target = { fullName: String(payload.fullName || ''), avatarUrl: driveAv, motto: '', province: '', role: '' };
    }
  }
  if (!target) {
    return { status: 'error', message: 'Chưa có bản lưu cũ nào trên hệ thống cho mã ' + code + '.' };
  }

  var sh = getOrCreateProfileSheet_();
  var rows = sh.getDataRange().getValues();
  var nowStr = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm:ss');
  var foundRow = -1;
  for (var r = 1; r < rows.length; r++) {
    if (String(rows[r][0] || '').trim().toUpperCase() === code) { foundRow = r + 1; break; }
  }
  if (foundRow > 0) {
    if (target.fullName) sh.getRange(foundRow, 2).setValue(target.fullName);
    if (target.avatarUrl) sh.getRange(foundRow, 3).setValue(target.avatarUrl);
    if (target.motto !== undefined) sh.getRange(foundRow, 4).setValue(target.motto);
    sh.getRange(foundRow, 6).setValue(nowStr);
  } else {
    sh.appendRow([code, target.fullName, target.avatarUrl, target.motto, '', nowStr]);
  }

  if (target.fullName || target.province || target.role) {
    var regSh = getOrCreateRegSheet_();
    var regRows = regSh.getDataRange().getValues();
    for (var j = 1; j < regRows.length; j++) {
      var c1 = String(regRows[j][1] || '').trim().toUpperCase();
      var c2 = String(regRows[j][7] || '').trim().toUpperCase();
      if (c1 === code || (c2 && c2 === code)) {
        if (target.fullName) regSh.getRange(j + 1, 3).setValue(target.fullName);
        if (target.province) regSh.getRange(j + 1, 6).setValue(target.province);
        if (target.role) regSh.getRange(j + 1, 7).setValue(target.role);
        break;
      }
    }
  }
  return {
    status: 'success',
    restored: target,
    message: 'Đã khôi phục lại thông tin và ảnh đại diện cũ thành công!'
  };
}

function findLatestDriveAvatar_(codeUpper) {
  try {
    var folder = getAvatarFolder_();
    var files = folder.getFiles();
    var prefix = 'avatar_' + codeUpper.toLowerCase() + '_';
    var bestFile = null, bestTime = 0;
    while (files.hasNext()) {
      var f = files.next();
      if (f.getName().toLowerCase().indexOf(prefix) === 0) {
        var t = f.getDateCreated().getTime();
        if (t > bestTime) { bestTime = t; bestFile = f; }
      }
    }
    if (bestFile) {
      try { bestFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
      return 'https://lh3.googleusercontent.com/d/' + bestFile.getId() + '=w400';
    }
  } catch (e) {}
  return '';
}

function khoiPhucAvatarTuDrive(silent) {
  var folder = getAvatarFolder_();
  var files = folder.getFiles();
  var latestByCode = {};
  while (files.hasNext()) {
    var f = files.next();
    var m = f.getName().match(/^avatar_([A-Za-z0-9-]+)_/i);
    if (!m) continue;
    var code = m[1].toUpperCase();
    var t = f.getDateCreated().getTime();
    if (!latestByCode[code] || t > latestByCode[code].time) {
      latestByCode[code] = { file: f, time: t };
    }
  }
  var sh = getOrCreateProfileSheet_();
  var rows = sh.getDataRange().getValues();
  var rowMap = {};
  for (var i = 1; i < rows.length; i++) {
    var c = String(rows[i][0] || '').trim().toUpperCase();
    if (c) rowMap[c] = i + 1;
  }
  var masterMap = {};
  var masterList = getMasterAmbassadors_();
  for (var mIdx = 0; mIdx < masterList.length; mIdx++) masterMap[masterList[mIdx].maGoc] = masterList[mIdx];

  var nowStr = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm:ss');
  var restoredCount = 0;
  var codes = Object.keys(latestByCode);
  for (var k = 0; k < codes.length; k++) {
    var cd = codes[k];
    var fObj = latestByCode[cd].file;
    try { fObj.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
    var avUrl = 'https://lh3.googleusercontent.com/d/' + fObj.getId() + '=w400';
    if (rowMap[cd]) {
      var curAv = String(sh.getRange(rowMap[cd], 3).getValue() || '').trim();
      if (!curAv) {
        sh.getRange(rowMap[cd], 3).setValue(avUrl);
        sh.getRange(rowMap[cd], 6).setValue(nowStr);
        restoredCount++;
      }
    } else {
      var nameGuess = (masterMap[cd] && masterMap[cd].fullName) || cd;
      sh.appendRow([cd, nameGuess, avUrl, '', '', nowStr]);
      restoredCount++;
    }
  }
  clearAppCache_();
  var msg = 'Đã quét thư mục Avatar_HocVien trên Drive và khôi phục ' + restoredCount + ' ảnh đại diện bị thiếu vào Google Sheet!';
  if (!silent) { try { SpreadsheetApp.getUi().alert('KHÔI PHỤC AVATAR TỪ DRIVE', msg, SpreadsheetApp.getUi().ButtonSet.OK); } catch (e) {} }
  return msg;
}


function ensureMemberInRegSheet_(codeRaw, fallbackName) {
  var code = String(codeRaw || '').trim().toUpperCase();
  if (!code) return false;
  var regSh = getOrCreateRegSheet_();
  var regRows = regSh.getDataRange().getValues();
  for (var i = 1; i < regRows.length; i++) {
    var c1 = String(regRows[i][1] || '').trim().toUpperCase();
    var c2 = String(regRows[i][7] || '').trim().toUpperCase();
    var rRole = String(regRows[i][6] || '').trim();
    if (c1 === code || (rRole === 'Đại sứ' && c2 === code)) return false;
  }
  var masterList = getMasterAmbassadors_();
  var amb = null;
  for (var m = 0; m < masterList.length; m++) {
    if (masterList[m].maGoc === code) { amb = masterList[m]; break; }
  }
  var nowStr = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm:ss');
  if (regSh.getLastColumn() < 15) regSh.getRange(1, 15).setValue('Duong_Dan_Nguon_Goc');
  if (amb) {
    var grp = amb.maNhomTong || normalizeGroupCode_('', amb.maGoc) || '01GEMS';
    regSh.appendRow([
      nowStr, amb.maGoc, amb.fullName, amb.phoneNorm ? ("'" + amb.phoneNorm) : '',
      amb.emailNorm || '', amb.province || '', 'Đại sứ', amb.maGoc, grp,
      '', '', '', amb.phoneNorm ? sha256Hex_(amb.phoneNorm) : '',
      amb.emailNorm ? sha256Hex_(amb.emailNorm) : '', 'DDKH - ' + amb.maGoc
    ]);
    return true;
  }
  var name = String(fallbackName || '').trim();
  if (!name) return false;
  var grpFallback = normalizeGroupCode_('', code) || '01GEMS';
  var roleGuess = /SG\d*$/i.test(code) ? 'Sứ giả' : (/CS\d*$/i.test(code) ? 'Cộng sự' : 'Học viên');
  regSh.appendRow([
    nowStr, code, name, '', '', '', roleGuess, '', grpFallback,
    '', '', '', '', '', 'DDKH - ' + code
  ]);
  return true;
}

function dongBoHocVienBiThieu() {
  var regSh = getOrCreateRegSheet_();
  var regRows = regSh.getDataRange().getValues();
  var existingCodes = {};
  var candidateNames = {};

  for (var i = 1; i < regRows.length; i++) {
    var c1 = String(regRows[i][1] || '').trim().toUpperCase();
    var c2 = String(regRows[i][7] || '').trim().toUpperCase();
    var rRole = String(regRows[i][6] || '').trim();
    if (c1) existingCodes[c1] = true;
    if (rRole === 'Đại sứ' && c2) existingCodes[c2] = true;
    // Quet cot Ma_Nguoi_Moi (vi du 0311DS da moi 0311HV001)
    var invCode = String(regRows[i][9] || '').trim().toUpperCase();
    var invName = String(regRows[i][10] || '').trim();
    if (invCode && !candidateNames[invCode]) candidateNames[invCode] = invName;
  }

  // Quet HoSo_HocVien
  var profRows = getOrCreateProfileSheet_().getDataRange().getValues();
  for (var p = 1; p < profRows.length; p++) {
    var pc = String(profRows[p][0] || '').trim().toUpperCase();
    var pn = String(profRows[p][1] || '').trim();
    if (pc && !candidateNames[pc]) candidateNames[pc] = pn;
  }

  // Quet LichSu_HoSo
  var histRows = getOrCreateProfileHistorySheet_().getDataRange().getValues();
  for (var h = 1; h < histRows.length; h++) {
    var hc = String(histRows[h][1] || '').trim().toUpperCase();
    var hn = String(histRows[h][2] || '').trim();
    if (hc && !candidateNames[hc]) candidateNames[hc] = hn;
  }

  // Quet KetQua_Thi
  var exRows = getOrCreateExamResultsSheet_().getDataRange().getValues();
  for (var e = 1; e < exRows.length; e++) {
    var ec = String(exRows[e][1] || '').trim().toUpperCase();
    var en = String(exRows[e][2] || '').trim();
    if (ec && !candidateNames[ec]) candidateNames[ec] = en;
  }

  // Quet BinhLuan_HocVien & TuongTac_HocVien
  var cmtRows = getOrCreateCommentSheet_().getDataRange().getValues();
  for (var c = 1; c < cmtRows.length; c++) {
    var cc = String(cmtRows[c][1] || '').trim().toUpperCase();
    var cn = String(cmtRows[c][2] || '').trim();
    if (cc && !candidateNames[cc]) candidateNames[cc] = cn;
  }
  var reactRows = getOrCreateReactionSheet_().getDataRange().getValues();
  for (var t = 1; t < reactRows.length; t++) {
    var tc1 = String(reactRows[t][1] || '').trim().toUpperCase();
    var tc2 = String(reactRows[t][2] || '').trim().toUpperCase();
    if (tc1 && !candidateNames[tc1]) candidateNames[tc1] = '';
    if (tc2 && !candidateNames[tc2]) candidateNames[tc2] = '';
  }

  // Quet thu muc Avatar_HocVien tren Drive
  try {
    var avFiles = getAvatarFolder_().getFiles();
    while (avFiles.hasNext()) {
      var af = avFiles.next();
      var am = af.getName().match(/^avatar_([A-Za-z0-9-]+)_/i);
      if (am) {
        var ac = am[1].toUpperCase();
        if (!candidateNames[ac]) candidateNames[ac] = '';
      }
    }
  } catch (e) {}

  var masterMap = {};
  var masterList = getMasterAmbassadors_();
  for (var m = 0; m < masterList.length; m++) masterMap[masterList[m].maGoc] = masterList[m];

  var nowStr = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm:ss');
  if (regSh.getLastColumn() < 15) regSh.getRange(1, 15).setValue('Duong_Dan_Nguon_Goc');

  var addedList = [];
  var codes = Object.keys(candidateNames);
  for (var k = 0; k < codes.length; k++) {
    var code = codes[k];
    if (!code || existingCodes[code]) continue;
    var amb = masterMap[code] || null;
    if (amb) {
      var grp = amb.maNhomTong || normalizeGroupCode_('', amb.maGoc) || '01GEMS';
      regSh.appendRow([
        nowStr, amb.maGoc, amb.fullName, amb.phoneNorm ? ("'" + amb.phoneNorm) : '',
        amb.emailNorm || '', amb.province || '', 'Đại sứ', amb.maGoc, grp,
        '', '', '', amb.phoneNorm ? sha256Hex_(amb.phoneNorm) : '',
        amb.emailNorm ? sha256Hex_(amb.emailNorm) : '', 'DDKH - ' + amb.maGoc
      ]);
      existingCodes[code] = true;
      addedList.push(amb.maGoc + ' - ' + amb.fullName);
    } else if (candidateNames[code]) {
      var grpF = normalizeGroupCode_('', code) || '01GEMS';
      var roleG = /SG\d*$/i.test(code) ? 'Sứ giả' : (/CS\d*$/i.test(code) ? 'Cộng sự' : 'Học viên');
      regSh.appendRow([
        nowStr, code, candidateNames[code], '', '', '', roleG, '', grpF,
        '', '', '', '', '', 'DDKH - ' + code
      ]);
      existingCodes[code] = true;
      addedList.push(code + ' - ' + candidateNames[code]);
    }
  }

  // Dong thoi khoi phuc Avatar bi thieu tu Drive
  var avMsg = '';
  try { avMsg = khoiPhucAvatarTuDrive(true); } catch (e) {}
  clearAppCache_();

  var summary = addedList.length
    ? ('Đã tự động bổ sung ' + addedList.length + ' học viên/Đại sứ bị thiếu vào tab DangKy_LuyenGiongNoi:\n• ' + addedList.join('\n• ') + (avMsg ? ('\n\n' + avMsg) : ''))
    : ('Tất cả học viên và Đại sứ đều đã có đủ trong tab DangKy_LuyenGiongNoi!' + (avMsg ? ('\n\n' + avMsg) : ''));
  try { SpreadsheetApp.getUi().alert('ĐỒNG BỘ HỌC VIÊN BỊ THIẾU', summary, SpreadsheetApp.getUi().ButtonSet.OK); } catch (e) {}
  return summary;
}

function getOrCreateProfileSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(PROFILE_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(PROFILE_SHEET_NAME);
    sh.appendRow(['Ma_Hoc_Vien', 'Ho_Va_Ten', 'Avatar_URL', 'Cham_Ngon_Hoc_Tap', 'Cac_Buoi_Da_On', 'Cap_Nhat_Luc']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function getOrCreateReactionSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(REACTION_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(REACTION_SHEET_NAME);
    sh.appendRow(['Thoi_Gian', 'Nguoi_Tuong_Tac', 'Hoc_Vien_Nhan', 'Loai']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function getOrCreateCommentSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(COMMENT_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(COMMENT_SHEET_NAME);
    sh.appendRow(['Thoi_Gian', 'Ma_Nguoi_Gui', 'Ten_Nguoi_Gui', 'Ma_Hoc_Vien_Nhan', 'Noi_Dung']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function getOrCreateReminderLogSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(REMINDER_LOG_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(REMINDER_LOG_SHEET_NAME);
    sh.appendRow(['Thoi_Gian', 'Ma_Hoc_Vien', 'Ho_Va_Ten', 'Email', 'Nguoi_Gui', 'Trang_Thai']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function getOrCreateLessonsSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(LESSONS_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(LESSONS_SHEET_NAME);
    sh.appendRow(['Buoi', 'Ngay', 'Tieu_De', 'Tom_Tat', 'Link_YouTube', 'Link_TaiLieu']);
    sh.appendRow([
      1,
      '26/12/2026',
      'Tác động gián tiếp của MC, Trợ giảng & Kỹ thuật mở khẩu hình – Giọng nói hoa cương',
      'Phân tích cơ sở khoa học về tần số giọng trầm (80–150 Hz tăng 27% Oxytocin), giọng trung (tần số vàng tăng 35% ghi nhớ), cơ chế nơ-ron gương, chăm sóc thanh quản, thức uống an toàn cho giọng nói và thực hành đọc bài thơ Tiếng Việt (Lưu Quang Vũ).',
      'https://www.youtube.com/watch?v=yi9oJmovi88',
      'https://docs.google.com/document/d/14IbaFSvnWA8vdy7kbBNN8f5ttlzPGGMhRZVGDzllzLo/edit'
    ]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function getLessons_() {
  var rows = getOrCreateLessonsSheet_().getDataRange().getValues();
  var list = [];
  for (var i = 1; i < rows.length; i++) {
    if (!rows[i][2]) continue;
    list.push({ buoi: Number(rows[i][0]) || i, ngay: String(rows[i][1] || ''), tieuDe: String(rows[i][2] || ''), tomTat: String(rows[i][3] || ''), youtubeUrl: String(rows[i][4] || ''), taiLieuUrl: String(rows[i][5] || '') });
  }
  return list;
}


function getOrCreateResourcesSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(RESOURCES_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(RESOURCES_SHEET_NAME);
    sh.appendRow(['Ma_Tai_Lieu', 'Buoi_Hoc', 'The_Loai', 'Tieu_De', 'Mo_Ta', 'Link_Truy_Cap', 'Tac_Gia_Nguon']);
    sh.appendRow([
      'TL01',
      'Buổi 1',
      'Biên bản & Giáo trình',
      'Tài liệu Buổi 1: Tác động gián tiếp của MC, Trợ giảng & Thực hành bài thơ Tiếng Việt',
      'Toàn văn nội dung hướng dẫn mở khẩu hình, điều tiết hơi thở, chăm sóc thanh quản và chỉnh từng câu bài thơ Tiếng Việt (Lưu Quang Vũ).',
      'https://docs.google.com/document/d/14IbaFSvnWA8vdy7kbBNN8f5ttlzPGGMhRZVGDzllzLo/edit',
      'Cô Phương Chi – Viện LIMES'
    ]);
    sh.appendRow([
      'TL02',
      'Chung',
      'Danh sách phát Video',
      'Kho Video Xem Lại Chính Thức – Lớp Học Luyện Giọng Nói',
      'Danh sách phát YouTube tổng hợp toàn bộ các buổi học Luyện Giọng Nói được tự động cập nhật liên tục.',
      DEFAULT_YOUTUBE_PLAYLIST,
      'Tập đoàn GEMS – Viện LIMES'
    ]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function getResources_() {
  var rows = getOrCreateResourcesSheet_().getDataRange().getValues();
  var list = [];
  for (var i = 1; i < rows.length; i++) {
    if (!rows[i][3]) continue;
    list.push({
      id: String(rows[i][0] || ('TL' + i)),
      buoi: String(rows[i][1] || 'Chung'),
      theLoai: String(rows[i][2] || 'Tài liệu khác'),
      tieuDe: String(rows[i][3] || ''),
      moTa: String(rows[i][4] || ''),
      link: String(rows[i][5] || ''),
      nguon: String(rows[i][6] || '')
    });
  }
  return list;
}

function getOrCreateQuizSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(QUIZ_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(QUIZ_SHEET_NAME);
    sh.appendRow(['Buoi', 'Cau_Hoi', 'Dap_An_A', 'Dap_An_B', 'Dap_An_C', 'Dap_An_D', 'Dap_An_Dung', 'Giai_Thich']);
    sh.appendRow([1, 'Theo nội dung buổi học, giọng nói ở tần số trầm (80–150 Hz) giúp gia tăng hormone hạnh phúc nào giúp kết nối cảm xúc tích cực?', 'Adrenaline', 'Oxytocin (tăng tới 27%)', 'Cortisol', 'Melatonin', 'B', 'Giọng trầm 80–150 Hz kích thích tiết Oxytocin giúp kết nối cảm xúc tích cực tăng tới 27%.']);
    sh.appendRow([1, 'Đâu là thức uống an toàn và tốt nhất cho dây thanh quản trước khi nói hoặc dẫn chương trình?', 'Cà phê đặc', 'Nước đá lạnh', 'Sữa và đồ ngọt béo', 'Nước lọc ấm', 'D', 'Nước lọc ấm giữ ẩm thanh quản tốt nhất; cà phê dễ gây mất nước, nước đá làm co thắt mạch máu cổ họng, còn sữa và đồ ngọt béo dễ tạo đờm.']);
    sh.appendRow([1, 'Khi gặp tình huống bất như ý dễ khiến giọng cao chói và nói vội, bước đầu tiên quan trọng nhất để chế tác ái ngữ là gì?', 'Nói thật to để át đi', 'Ngưng lại, hít thở sâu và nở nụ cười', 'Dùng mic trợ giảng âm lượng tối đa', 'Nói thật nhanh cho xong', 'B', 'Ngưng lại, hít một hơi thật sâu và nở nụ cười giúp khóa phản ứng bản năng và giữ giọng nói ấm áp, điềm tĩnh.']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function getQuizzes_() {
  var rows = getOrCreateQuizSheet_().getDataRange().getValues();
  var list = [];
  for (var i = 1; i < rows.length; i++) {
    if (!rows[i][1]) continue;
    list.push({ buoi: Number(rows[i][0]) || 1, cauHoi: String(rows[i][1] || ''), a: String(rows[i][2] || ''), b: String(rows[i][3] || ''), c: String(rows[i][4] || ''), d: String(rows[i][5] || ''), dapAn: String(rows[i][6] || 'A').trim().toUpperCase(), giaiThich: String(rows[i][7] || '') });
  }
  return list;
}

function getOrCreateExamSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(EXAM_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(EXAM_SHEET_NAME);
    sh.appendRow(['Ma_Cau', 'Cau_Hoi', 'Dap_An_A', 'Dap_An_B', 'Dap_An_C', 'Dap_An_D', 'Dap_An_Dung']);
    sh.appendRow(['Q1', 'Giọng trung được ví như "tần số vàng" giúp tăng khả năng ghi nhớ thông tin lên bao nhiêu phần trăm theo nghiên cứu được chia sẻ?', '10%', '20%', '35%', '80%', 'C']);
    sh.appendRow(['Q2', 'Vì sao khi nói chuyện ta nên mở khẩu hình rộng kết hợp đẩy cột hơi từ cơ hoành thay vì gào bằng cổ họng?', 'Giúp giọng vang, tròn, ấm và bảo vệ dây thanh quản không bị nề, xơ', 'Để nói nhanh hơn', 'Để giữ âm thanh ở trong cổ', 'Để không cần lấy hơi', 'A']);
    sh.appendRow(['Q3', 'Khi giao tiếp hoặc đọc bài trước nhóm đông, nguyên tắc di chuyển ánh mắt theo 3 vùng (trái – giữa – phải) nên dừng lại ở mỗi vùng khoảng bao lâu?', '0,5 giây', '3 đến 5 giây', '30 giây', 'Không cần di chuyển mắt', 'B']);
    sh.appendRow(['Q4', 'Tác phẩm thơ nào được cô Phương Chi hướng dẫn học viên thực hành nhấn nhá, ngắt nhịp và mở khẩu hình cười trong Buổi 1?', 'Truyện Kiều', 'Tiếng Việt (Lưu Quang Vũ)', 'Đất Nước', 'Tây Tiến', 'B']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function getExamQuestions_() {
  var rows = getOrCreateExamSheet_().getDataRange().getValues();
  var list = [];
  for (var i = 1; i < rows.length; i++) {
    if (!rows[i][1]) continue;
    list.push({ id: String(rows[i][0] || ('Q' + i)), cauHoi: String(rows[i][1] || ''), a: String(rows[i][2] || ''), b: String(rows[i][3] || ''), c: String(rows[i][4] || ''), d: String(rows[i][5] || ''), dapAn: String(rows[i][6] || 'A').trim().toUpperCase() });
  }
  return list;
}

function getOrCreateExamResultsSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(EXAM_RESULTS_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(EXAM_RESULTS_SHEET_NAME);
    sh.appendRow(['Thoi_Gian_Nop', 'Ma_Hoc_Vien', 'Ho_Va_Ten', 'So_Cau_Dung', 'Tong_So_Cau', 'Ty_Le', 'Ket_Qua']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function getFaqList_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(FAQ_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(FAQ_SHEET_NAME);
    sh.appendRow(['Tu_Khoa', 'Cau_Tra_Loi']);
    sh.appendRow(['lịch học,thời gian,mấy giờ,khi nào', 'Chương trình học trực tuyến qua Zoom từ 20h00 – 21h30 các ngày 5, 7, 12, 14, 19, 21/01/2027 (6 buổi).']);
    sh.appendRow(['giảng viên,cô nguyệt,ai dạy', 'Giảng viên chính là Cô Phương Chi – Phó Trưởng khoa Khoa học Sức khỏe, Bộ môn Dinh dưỡng và Khoa học Thực phẩm, Trường Đại học Công nghiệp.']);
    sh.appendRow(['zalo,nhóm,group', 'Nhóm Zalo chính thức của lớp học: ' + DEFAULT_ZALO_GROUP]);
    sh.appendRow(['tài liệu,video,ôn tập,thi', 'Học viên vui lòng Đăng nhập để xem Video YouTube, tải tài liệu, ôn tập, thi cuối khóa và tham gia Bảng Thi Đua Học Tập.']);
    sh.setFrozenRows(1);
  }
  var rows = sh.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0] && rows[i][1]) list.push({ tuKhoa: String(rows[i][0]), traLoi: String(rows[i][1]) });
  }
  return list;
}

function getOrCreateRegSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(REG_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(REG_SHEET_NAME);
    sheet.appendRow(['Thoi_Gian_Dang_Ky', 'Ma_Ve', 'Ho_Va_Ten', 'So_Dien_Thoai', 'Email', 'Tinh_Thanh', 'Vai_Tro_Chuong_Trinh', 'Ma_Goc', 'Ma_Nhom_Tong', 'Ma_Nguoi_Moi', 'Ten_Nguoi_Moi', 'Chuoi_Ref', 'Phone_Hash', 'Email_Hash', 'Duong_Dan_Nguon_Goc']);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function normalizeGroupCode_(rawGroup, fallbackCode) {
  var g = String(rawGroup || '').trim().toUpperCase();
  var m = g.match(/(\d{2})/);
  if (m) return m[1] + 'GEMS';
  var c = String(fallbackCode || '').trim().toUpperCase();
  var mc = c.match(/^(\d{2})/);
  if (mc) return mc[1] + 'GEMS';
  return '';
}

function getMasterAmbassadors_() {
  var cached = getCacheJson_('GEMS_LGN_MASTER_AMB_V10');
  if (cached && Array.isArray(cached) && cached.length) return cached;
  var ss = SpreadsheetApp.openById(MASTER_AMB_SHEET_ID);
  var sheet = (MASTER_AMB_SHEET_NAME ? ss.getSheetByName(MASTER_AMB_SHEET_NAME) : null) || ss.getSheets()[0];
  if (!sheet) return [];
  var values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  var headers = values[0].map(function(h) { return String(h || '').trim().toLowerCase(); });
  var idxCode = findCol_(headers, ['mã rút gọn', 'ma_rut_gon', 'ma_goc', 'mã gốc', 'ma_dai_su', 'mã đại sứ', 'id']);
  var idxGroup = findCol_(headers, ['cụm / nhóm', 'cum / nhom', 'ma_nhom_tong', 'mã nhóm tổng', 'nhom_tong', 'nhóm tổng', 'group']);
  var idxName = findCol_(headers, ['họ và tên', 'ho_va_ten', 'ho_ten', 'họ tên', 'ten', 'tên']);
  var idxPhone = findCol_(headers, ['số điện thoại / zalo', 'so dien thoai / zalo', 'so_dien_thoai', 'số điện thoại', 'sdt', 'phone', 'điện thoại']);
  var idxEmail = findCol_(headers, ['email', 'thư điện tử']);
  var idxProv = findCol_(headers, ['thành phố (64 tỉnh thành)', 'tinh_thanh', 'tỉnh thành', 'tỉnh/thành', 'dia_phuong', 'province']);
  if (idxProv < 0) {
    for (var p = 0; p < headers.length; p++) { if (headers[p].indexOf('thành phố') >= 0 || headers[p].indexOf('tỉnh') >= 0) { idxProv = p; break; } }
  }
  var idxStatus = findCol_(headers, ['trạng thái hồ sơ', 'trang_thai_ho_so', 'trạng thái', 'status']);
  var list = [];
  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    var name = idxName >= 0 ? String(row[idxName] || '').trim() : '';
    var code = idxCode >= 0 ? String(row[idxCode] || '').trim().toUpperCase() : '';
    if (!name && !code) continue;
    var rawGroup = idxGroup >= 0 ? String(row[idxGroup] || '').trim() : '';
    var group = normalizeGroupCode_(rawGroup, code);
    var statusText = idxStatus >= 0 ? String(row[idxStatus] || '').trim() : '';
    var isUpdated = normalizeName_(statusText).indexOf('da cap nhat') >= 0;
    list.push({
      maGoc: code,
      maNhomTong: group,
      fullName: name,
      province: idxProv >= 0 ? String(row[idxProv] || '').trim() : '',
      phoneNorm: idxPhone >= 0 ? normalizePhone_(row[idxPhone]) : '',
      emailNorm: idxEmail >= 0 ? String(row[idxEmail] || '').trim().toLowerCase() : '',
      profileStatus: statusText,
      isUpdated: isUpdated
    });
  }
  setCacheJson_('GEMS_LGN_MASTER_AMB_V10', list, CACHE_TTL_MASTER);
  return list;
}

function buildRegisteredIndex_() {
  var cachedIdx = getCacheJson_('GEMS_LGN_REG_INDEX_V10');
  if (cachedIdx) return cachedIdx;
  var rows = getOrCreateRegSheet_().getDataRange().getValues();
  var phoneHashes = [], emailHashes = [];
  for (var i = 1; i < rows.length; i++) {
    var p = normalizePhone_(rows[i][3]), e = String(rows[i][4] || '').trim().toLowerCase();
    if (p) phoneHashes.push(sha256Hex_(p));
    if (e) emailHashes.push(sha256Hex_(e));
  }
  var resIdx = { status: 'ok', totalRegistered: Math.max(0, rows.length - 1), registeredPhoneHashes: phoneHashes, registeredEmailHashes: emailHashes };
  setCacheJson_('GEMS_LGN_REG_INDEX_V10', resIdx, CACHE_TTL_PUBLIC);
  return resIdx;
}

function buildPublicData_() {
  var cachedPub = getCacheJson_('GEMS_LGN_PUBLIC_DATA_V10');
  if (cachedPub) return cachedPub;
  var rows = getOrCreateRegSheet_().getDataRange().getValues();
  var idx = buildRegisteredIndex_(), cfg = getSystemConfig_();
  var master = getMasterAmbassadors_().map(function(m) { return { maGoc: m.maGoc, maNhomTong: m.maNhomTong, fullName: m.fullName, province: m.province }; });
  var registeredInviters = [];
  for (var i = 1; i < rows.length; i++) {
    var ticket = String(rows[i][1] || '').trim().toUpperCase(), name = String(rows[i][2] || '').trim(), roleR = String(rows[i][6] || '').trim(), group = String(rows[i][8] || '').trim().toUpperCase();
    if (ticket && name) registeredInviters.push({ code: ticket, fullName: name, role: roleR, maNhomTong: group });
  }
  var tgUser = String(cfg.TELEGRAM_BOT_USERNAME || '').replace(/^@/, '').trim();
  var pubObj = { status: 'ok', updatedAt: new Date().toISOString(), totalRegistered: idx.totalRegistered, zaloGroupUrl: cfg.ZALO_GROUP_URL || DEFAULT_ZALO_GROUP, telegramBotUrl: tgUser ? ('https://t.me/' + tgUser) : '', lessons: getLessons_(), faq: getFaqList_(), ambassadors: master, registeredInviters: registeredInviters, registeredPhoneHashes: idx.registeredPhoneHashes, registeredEmailHashes: idx.registeredEmailHashes };
  setCacheJson_('GEMS_LGN_PUBLIC_DATA_V10', pubObj, CACHE_TTL_PUBLIC);
  return pubObj;
}

function lookupMemberAllRoles_(q) {
  var query = String(q || '').trim();
  if (!query) return { status: 'ok', matches: [] };
  var qUpper = query.toUpperCase(), qPhone = normalizePhone_(query), qEmail = query.toLowerCase();
  var rows = getOrCreateRegSheet_().getDataRange().getValues();
  var matches = [];
  for (var i = 1; i < rows.length; i++) {
    var rTicket = String(rows[i][1] || '').trim().toUpperCase(), rMaGoc = String(rows[i][7] || '').trim().toUpperCase(), rPhone = normalizePhone_(rows[i][3]), rEmail = String(rows[i][4] || '').trim().toLowerCase();
    if (rTicket === qUpper || (rMaGoc && rMaGoc === qUpper) || (qPhone && rPhone === qPhone) || (rEmail && rEmail === qEmail)) {
      matches.push({ program: PROGRAM_CODE, ticketCode: rTicket, fullName: rows[i][2], role: rows[i][6], maGoc: rMaGoc, maNhomTong: rows[i][8], maNguoiMoi: rows[i][9], tenNguoiMoi: rows[i][10] });
    }
  }
  return { status: 'ok', matches: matches };
}

function countInvitedBy_(rows, codeUpper) {
  var c = 0;
  for (var i = 1; i < rows.length; i++) { if (String(rows[i][9] || '').trim().toUpperCase() === codeUpper) c++; }
  return c;
}
function findCol_(headers, candidates) { for (var i = 0; i < candidates.length; i++) { var idx = headers.indexOf(candidates[i]); if (idx >= 0) return idx; } return -1; }
function normalizePhone_(raw) { var d = String(raw || '').replace(/\D/g, ''); if (d.indexOf('84') === 0 && d.length >= 10) d = '0' + d.slice(2); return d; }
function normalizeName_(raw) { return String(raw || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D').replace(/\s+/g, ' ').toLowerCase().trim(); }
function sha256Hex_(text) { var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8); return bytes.map(function(b) { var v = (b < 0 ? b + 256 : b).toString(16); return v.length === 1 ? '0' + v : v; }).join(''); }
function jsonOutput_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }


/* ==================== 8. CHUYEN DOI MA HOC VIEN CU SANG QUY TAC MOI ==================== */
function migrateOldStudentCodes() {
  var sheet = getOrCreateRegSheet_();
  var rows = sheet.getDataRange().getValues();
  if (rows.length < 2) return 'Chua co du lieu.';
  if (sheet.getLastColumn() < 15) sheet.getRange(1, 15).setValue('Duong_Dan_Nguon_Goc');

  var csCounters = {}, hvCounters = {}, updated = 0;
  for (var i = 1; i < rows.length; i++) {
    var curCode = String(rows[i][1] || '').trim().toUpperCase();
    var role = String(rows[i][6] || '').trim();
    var maGoc = String(rows[i][7] || '').trim().toUpperCase();
    var maNhom = String(rows[i][8] || '').trim().toUpperCase();
    var maMoi = String(rows[i][9] || '').trim().toUpperCase();
    var lineage = String(rows[i][14] || '').trim();

    var isOldFormat = /^LGN-\d+$/i.test(curCode) || !curCode;
    var newCode = curCode;
    if (isOldFormat) {
      var prefix4 = '0100';
      var mPref = String(maMoi || maGoc || '').match(/^(\d{4})/);
      if (mPref) prefix4 = mPref[1];
      else {
        var gPref = String(maNhom || '').match(/^(\d{2})/);
        if (gPref) prefix4 = gPref[1] + '00';
      }
      if (role.indexOf('Đại sứ') >= 0 && maGoc) {
        newCode = maGoc;
      } else if (role.indexOf('Sứ giả') >= 0 && maGoc) {
        newCode = maGoc;
      } else if (role.indexOf('Cộng sự') >= 0) {
        csCounters[prefix4] = (csCounters[prefix4] || 0) + 1;
        newCode = prefix4 + 'CS' + Utilities.formatString('%03d', csCounters[prefix4]);
      } else {
        hvCounters[prefix4] = (hvCounters[prefix4] || 0) + 1;
        newCode = prefix4 + 'HV' + Utilities.formatString('%03d', hvCounters[prefix4]);
      }
      sheet.getRange(i + 1, 2).setValue(newCode);
      updated++;
    }
    if (!lineage) {
      var newLineage = maMoi ? ('DDKH - ' + maMoi + ' - ' + newCode) : ('DDKH - ' + newCode);
      sheet.getRange(i + 1, 15).setValue(newLineage);
    }
  }
  // Dong bo lai Ma_Goc (Dai su goc) va Ma_Nhom_Tong (01GEMS/02GEMS/03GEMS) cho toan bo cac dong
  var master = getMasterAmbassadors_();
  var updatedRows = sheet.getDataRange().getValues();
  for (var j = 1; j < updatedRows.length; j++) {
    var uCode = String(updatedRows[j][1] || '').trim().toUpperCase();
    var uName = normalizeName_(updatedRows[j][2] || '');
    var uRole = String(updatedRows[j][6] || '').trim();
    var uMaGoc = String(updatedRows[j][7] || '').trim().toUpperCase();
    var uGroup = String(updatedRows[j][8] || '').trim().toUpperCase();
    var uInv = String(updatedRows[j][9] || '').trim().toUpperCase();

    // Tim trong Master theo Ten neu la Dai Su
    if (!uMaGoc || uGroup === '00GEMS' || !uGroup) {
      for (var m = 0; m < master.length; m++) {
        if (normalizeName_(master[m].fullName) === uName && uRole.indexOf('Đại sứ') >= 0) {
          uMaGoc = master[m].maGoc;
          uGroup = master[m].maNhomTong;
          if (/^0100|^DDKH/i.test(uCode)) { uCode = master[m].maGoc; sheet.getRange(j + 1, 2).setValue(uCode); }
          break;
        }
      }
    }
    // Neu la 0301SG -> nhom 03GEMS, ma goc 03DS (neu chua co ma DS cu the)
    var normG = normalizeGroupCode_(uGroup === '00GEMS' ? '' : uGroup, uCode || uMaGoc || uInv);
    if (normG) {
      uGroup = normG;
      if (!uMaGoc || uMaGoc === uCode && /SG$/i.test(uCode)) {
        uMaGoc = normG.slice(0, 2) + 'DS';
      }
    }
    if (uMaGoc) sheet.getRange(j + 1, 8).setValue(uMaGoc);
    if (uGroup) sheet.getRange(j + 1, 9).setValue(uGroup);
  }
  return 'Da chuan hoa ' + updated + ' ma hoc vien va dong bo Ma_Goc + Ma_Nhom_Tong.';
}

function capQuyenDrive() {
  return getAvatarFolder_().getUrl();
}

function capQuyenGeminiAPI() {
  var res = checkGeminiApiStatus_();
  Logger.log(JSON.stringify(res));
  return res.message;
}


/* ==================== 9. TRO LY DINH DUONG AI (GEMINI API + DRIVE DOCS + SHEET) ==================== */
function getDriveKnowledgeSnippets_() {
  var snippets = [];
  try {
    var root = DriveApp.getFolderById(PROJECT_FOLDER_ID);
    var folders = [root];
    var subIt = root.getFoldersByName('TaiLieu_BaiHoc');
    if (subIt.hasNext()) folders.push(subIt.next());

    for (var fIdx = 0; fIdx < folders.length; fIdx++) {
      var files = folders[fIdx].getFiles();
      while (files.hasNext() && snippets.length < 6) {
        var file = files.next();
        var mime = file.getMimeType();
        var name = file.getName();
        if (mime === MimeType.GOOGLE_DOCS) {
          try {
            var docText = DocumentApp.openById(file.getId()).getBody().getText().slice(0, 1500);
            if (docText) snippets.push('[' + name + ']: ' + docText);
          } catch (e) {}
        } else if (mime === MimeType.PLAIN_TEXT && name.toLowerCase().indexOf('.gs') < 0) {
          try {
            var txt = file.getBlob().getDataAsString('UTF-8').slice(0, 1500);
            if (txt) snippets.push('[' + name + ']: ' + txt);
          } catch (e) {}
        }
      }
    }
  } catch (e) {}
  return snippets.join('\n\n');
}


function getGeminiApiKeys_(cfg) {
  var rawKeys = [];
  var fields = ['GEMINI_API_KEY', 'GEMINI_API_KEY_2', 'GEMINI_API_KEY_3', 'GEMINI_API_KEY_4', 'GEMINI_API_KEY_5'];
  for (var i = 0; i < fields.length; i++) {
    var val = String(cfg[fields[i]] || '').trim();
    if (!val) continue;
    var parts = val.split(/[\n,;]+/);
    for (var j = 0; j < parts.length; j++) {
      var k = parts[j].trim();
      if (k && rawKeys.indexOf(k) < 0) rawKeys.push(k);
    }
  }
  return rawKeys;
}

function isSensitiveVerificationQuery_(question) {
  var q = normalizeName_(question);
  var patterns = [
    'so dien thoai', 'sdt', 'zalo cua', 'cccd', 'can cuoc', 'cmnd',
    'email cua', 'gmail cua', 'dia chi nha', 'mat khau', 'password',
    'xac minh dai su', 'thong tin dai su', 'ho so goc', 'master dai su',
    'so dien thoai dai su', 'thong tin xac minh', 'ma dai su cua'
  ];
  for (var i = 0; i < patterns.length; i++) {
    if (q.indexOf(patterns[i]) >= 0) return true;
  }
  return false;
}

function handleAskBot_(payload) {
  var question = String(payload.question || '').trim();
  var memberName = String(payload.memberName || '').trim();
  if (!question) return { status: 'error', message: 'Chưa có câu hỏi.' };

  if (isSensitiveVerificationQuery_(question)) {
    return {
      status: 'success',
      answer: 'Vì lý do bảo mật thông tin cá nhân, Trợ Lý Luyện Giọng Nói không được phép cung cấp các thông tin dùng để xác minh Đại sứ (như số điện thoại, email, CCCD hoặc hồ sơ gốc). Bạn vui lòng liên hệ trực tiếp Ban Tổ Chức nếu cần hỗ trợ xác minh nhé!'
    };
  }

  var cfg = getSystemConfig_();
  var apiKeys = getGeminiApiKeys_(cfg);
  var model = String(cfg.GEMINI_MODEL || 'gemini-3.5-flash-lite').trim();
  var lessons = getLessons_();
  var faqs = getFaqList_();

  if (!apiKeys.length) {
    return { status: 'fallback', answer: '' };
  }

  var lessonText = lessons.map(function(ls) {
    return '- Buổi ' + ls.buoi + ': ' + ls.tieuDe + ' | Tóm tắt: ' + ls.tomTat +
      (ls.taiLieuUrl ? ' | Tài liệu: ' + ls.taiLieuUrl : '') +
      (ls.youtubeUrl ? ' | Video: ' + ls.youtubeUrl : '');
  }).join('\n');

  var faqText = faqs.map(function(f) { return '- ' + f.tuKhoa + ': ' + f.traLoi; }).join('\n');
  var driveDocs = getDriveKnowledgeSnippets_();

  var systemPrompt = 'Bạn là Trợ Lý Luyện Giọng Nói thân thiện, chuyên nghiệp của chương trình Lớp Học Luyện Giọng Nói (Viện Nghiên Cứu Y Học Sự Sống - Cô Phương Chi).\n' +
    'Hãy trả lời tự nhiên, ngắn gọn, rõ ràng bằng tiếng Việt chuẩn, dựa trên kho dữ liệu chính thức dưới đây. Không bịa đặt thông tin lịch học hay đường dẫn ngoài dữ liệu. TUYỆT ĐỐI KHÔNG tiết lộ số điện thoại, email, CCCD, mật khẩu hoặc bất kỳ thông tin nào dùng để xác minh Đại sứ.\n\n' +
    'THÔNG TIN CHƯƠNG TRÌNH:\n' +
    '- Thời gian học Zoom: 20h00 - 21h30 các ngày 5, 7, 12, 14, 19, 21/01/2027 (6 buổi)\n' +
    '- Giảng viên: Cô Phương Chi (Phó Trưởng khoa Khoa học Sức khỏe, Trường Đại học Công nghiệp)\n' +
    '- Nhóm Zalo lớp học: ' + (cfg.ZALO_GROUP_URL || DEFAULT_ZALO_GROUP) + '\n\n' +
    'LỘ TRÌNH 6 BUỔI HỌC & TÀI LIỆU:\n' + lessonText + '\n\n' +
    'CÂU HỎI THƯỜNG GẶP:\n' + faqText +
    (driveDocs ? ('\n\nTÀI LIỆU BÀI HỌC TỪ HỆ THỐNG:\n' + driveDocs) : '');

  var userPrompt = (memberName ? ('Học viên ' + memberName + ' hỏi: ') : 'Câu hỏi: ') + question;

  for (var ki = 0; ki < apiKeys.length; ki++) {
    try {
      var url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent?key=' + encodeURIComponent(apiKeys[ki]);
      var res = UrlFetchApp.fetch(url, {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify({
          systemInstruction: { parts: [{ text: systemPrompt }] },
          contents: [{ role: 'user', parts: [{ text: userPrompt }] }],
          generationConfig: { temperature: 0.4, maxOutputTokens: 600 }
        }),
        muteHttpExceptions: true
      });
      var code = res.getResponseCode();
      if (code === 200) {
        var json = JSON.parse(res.getContentText() || '{}');
        var ans = json && json.candidates && json.candidates[0] && json.candidates[0].content && json.candidates[0].content.parts && json.candidates[0].content.parts[0] && json.candidates[0].content.parts[0].text;
        if (ans) return { status: 'success', answer: String(ans).trim(), keyIndex: ki + 1 };
      }
      // Neu 429 (het han muc) hoac loi tam thoi -> tu dong chuyen sang API key du phong tiep theo
    } catch (err) {}
  }

  return { status: 'fallback', answer: '' };
}


function handleVerifyAmbassador_(payload) {
  var code = String(payload.maDaiSu || '').trim().toUpperCase();
  var fullName = String(payload.fullName || '').trim();
  var phoneNorm = normalizePhone_(payload.phone || '');
  if (!code || !fullName || !phoneNorm) {
    return { status: 'error', message: 'Vui lòng nhập đầy đủ Mã Đại sứ, Họ và tên và Số điện thoại.' };
  }
  var masterList = getMasterAmbassadors_();
  var matched = null;
  for (var i = 0; i < masterList.length; i++) {
    if (masterList[i].maGoc === code) { matched = masterList[i]; break; }
  }
  if (!matched) {
    return {
      status: 'need_update',
      updateUrl: AMBASSADOR_UPDATE_URL,
      message: 'Không tìm thấy Mã Đại sứ <strong>' + code + '</strong> trong danh sách Đại sứ gốc. Vui lòng kiểm tra lại hoặc cập nhật hồ sơ Đại sứ!'
    };
  }
  if (!matched.isUpdated || !matched.phoneNorm) {
    return {
      status: 'need_update',
      updateUrl: AMBASSADOR_UPDATE_URL,
      message: 'Hồ sơ Đại sứ <strong>' + matched.maGoc + '</strong> (' + matched.fullName + ') đang ở trạng thái <strong>Chưa cập nhật</strong>. Đại sứ vui lòng cập nhật thông tin chuẩn mới nhất trước khi đăng ký!'
    };
  }
  if (matched.phoneNorm !== phoneNorm || normalizeName_(matched.fullName) !== normalizeName_(fullName)) {
    return {
      status: 'need_update',
      updateUrl: AMBASSADOR_UPDATE_URL,
      message: 'Thông tin Họ và tên hoặc Số điện thoại chưa khớp với hồ sơ Đại sứ <strong>' + matched.maGoc + '</strong> trên hệ thống gốc. Đại sứ vui lòng kiểm tra và cập nhật lại thông tin!'
    };
  }
  return {
    status: 'success',
    maGoc: matched.maGoc,
    maNhomTong: matched.maNhomTong || normalizeGroupCode_('', matched.maGoc),
    fullName: matched.fullName,
    email: matched.emailNorm || '',
    province: matched.province || ''
  };
}


/* ==================== 10. SAO LUU DU LIEU TU DONG & MENU QUAN TRI ==================== */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('GEMS - Luyện Giọng Nói')
      .addItem('Khởi tạo toàn bộ bảng dữ liệu lớp học', 'khoiTaoHeThongLuyenGiongNoi')
      .addItem('Đồng bộ Video từ YouTube Playlist ngay', 'dongBoYoutubePlaylistNgay')
      .addItem('Bật tự động đồng bộ YouTube mỗi 1 giờ', 'caiDatDongBoTuDongMoiGio')
      .addSeparator()
      .addItem('Đồng bộ & khôi phục học viên bị thiếu (Sheet + Avatar)', 'dongBoHocVienBiThieu')
      .addItem('Sao lưu dữ liệu học viên ngay (Drive)', 'saoLuuDuLieuNgay')
      .addItem('Khôi phục hàng đợi dự phòng (nếu có)', 'khoiPhucHangDoiDuPhong')
      .addItem('Khôi phục Avatar bị mất từ Drive', 'khoiPhucAvatarTuDrive')
      .addSeparator()
      .addItem('Kiểm tra kết nối Gemini API Key', 'testGeminiApiConnection')
      .addItem('Xóa bộ nhớ đệm (Làm mới dữ liệu ngay)', 'xoaBoNhoDem')
      .addSeparator()
      .addItem('Cấp quyền Google Drive (Lưu Avatar)', 'capQuyenDrive')
      .addToUi();
  } catch (e) {}
}

function savePendingBackupRecord_(payload) {
  var props = PropertiesService.getScriptProperties();
  var key = 'PENDING_REG_' + Date.now() + '_' + Math.floor(Math.random() * 1000);
  props.setProperty(key, JSON.stringify({ savedAt: new Date().toISOString(), payload: payload }));
}

function khoiPhucHangDoiDuPhong() {
  var props = PropertiesService.getScriptProperties();
  var all = props.getProperties();
  var keys = Object.keys(all).filter(function(k) { return k.indexOf('PENDING_REG_') === 0; });
  var restored = 0, skipped = 0;
  for (var i = 0; i < keys.length; i++) {
    try {
      var item = JSON.parse(all[keys[i]]);
      var res = handleRegistration_(item.payload || {});
      if (res.status === 'success') restored++;
      else skipped++;
      props.deleteProperty(keys[i]);
    } catch (e) {}
  }
  clearAppCache_();
  var msg = keys.length ? ('Đã đồng bộ ' + restored + ' bản ghi dự phòng vào Sheet (' + skipped + ' bản ghi đã tồn tại trước đó).') : 'Hiện không có bản ghi nào bị tồn trong hàng đợi dự phòng — dữ liệu đã đồng bộ 100%!';
  try { SpreadsheetApp.getUi().alert('KHÔI PHỤC HÀNG ĐỢI DỰ PHÒNG', msg, SpreadsheetApp.getUi().ButtonSet.OK); } catch (e) {}
  return msg;
}

function autoBackupDaily() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var parent = DriveApp.getFolderById(PROJECT_FOLDER_ID);
  var it = parent.getFoldersByName('SaoLuu_DuLieu_TuDong');
  var bkFolder = it.hasNext() ? it.next() : parent.createFolder('SaoLuu_DuLieu_TuDong');
  var ts = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyyMMdd_HHmm');
  var copyName = 'BACKUP_DDKH_' + ts;
  var file = DriveApp.getFileById(ss.getId()).makeCopy(copyName, bkFolder);

  // Giu lai 14 ban sao luu gan nhat de toi uu dung luong Drive
  var files = [];
  var fit = bkFolder.getFiles();
  while (fit.hasNext()) files.push(fit.next());
  files.sort(function(a, b) { return b.getDateCreated().getTime() - a.getDateCreated().getTime(); });
  for (var i = 14; i < files.length; i++) {
    try { files[i].setTrashed(true); } catch (e) {}
  }
  return { name: copyName, url: file.getUrl() };
}

function saoLuuDuLieuNgay() {
  var res = autoBackupDaily();
  try {
    SpreadsheetApp.getUi().alert('SAO LƯU DỮ LIỆU THÀNH CÔNG', 'Đã tạo bản sao lưu an toàn toàn bộ dữ liệu học viên trên Google Drive:\n\nTên file: ' + res.name + '\nThư mục: SaoLuu_DuLieu_TuDong', SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {}
  return res.url;
}

function checkGeminiApiStatus_() {
  var cfg = getSystemConfig_();
  var apiKeys = getGeminiApiKeys_(cfg);
  var model = String(cfg.GEMINI_MODEL || 'gemini-3.5-flash-lite').trim();
  if (!apiKeys.length) {
    return {
      status: 'missing_key',
      model: model,
      message: 'Chưa tìm thấy GEMINI_API_KEY trong tab CauHinh_HeThong. Vui lòng dán API Key từ Google AI Studio vào cột B cạnh dòng GEMINI_API_KEY.'
    };
  }
  var lastErr = '';
  for (var ki = 0; ki < apiKeys.length; ki++) {
    try {
      var url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent?key=' + encodeURIComponent(apiKeys[ki]);
      var res = UrlFetchApp.fetch(url, {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify({
          contents: [{ role: 'user', parts: [{ text: 'Chào bạn, hãy trả lời ngắn gọn 1 câu xác nhận kết nối thành công.' }] }],
          generationConfig: { maxOutputTokens: 60 }
        }),
        muteHttpExceptions: true
      });
      var code = res.getResponseCode();
      var bodyText = res.getContentText() || '{}';
      var json = {};
      try { json = JSON.parse(bodyText); } catch (e) {}
      if (code === 200) {
        var reply = json && json.candidates && json.candidates[0] && json.candidates[0].content && json.candidates[0].content.parts && json.candidates[0].content.parts[0] && json.candidates[0].content.parts[0].text;
        return {
          status: 'connected',
          model: model,
          activeKeyIndex: ki + 1,
          totalKeys: apiKeys.length,
          sampleReply: String(reply || 'Kết nối thành công!').trim(),
          message: 'Đã kết nối thành công với Gemini API (' + model + ' — Key #' + (ki + 1) + '/' + apiKeys.length + ')!'
        };
      }
      lastErr = (json && json.error && json.error.message) ? json.error.message : ('HTTP ' + code);
    } catch (err) {
      lastErr = err.message;
    }
  }
  return {
    status: 'error',
    model: model,
    message: 'Tất cả ' + apiKeys.length + ' Gemini API Key đều chưa kết nối được: ' + lastErr
  };
}

function testGeminiApiConnection() {
  var ui = SpreadsheetApp.getUi();
  var res = checkGeminiApiStatus_();
  if (res.status === 'connected') {
    ui.alert('KẾT NỐI GEMINI API THÀNH CÔNG', 'Model: ' + res.model + ' (Đang dùng Key #' + res.activeKeyIndex + '/' + res.totalKeys + ')\n\nPhản hồi thử nghiệm:\n' + res.sampleReply, ui.ButtonSet.OK);
  } else {
    ui.alert('CHƯA KẾT NỐI ĐƯỢC GEMINI API', res.message, ui.ButtonSet.OK);
  }
}


/* ==================== AUTO-SYNC YOUTUBE PLAYLIST ENGINE (LGN v1.0) ==================== */

function extractYoutubePlaylistId_(input) {
  var s = String(input || '').trim();
  if (!s) return '';
  var m = s.match(/[?&]list=([a-zA-Z0-9_-]+)/i);
  if (m && m[1]) return m[1];
  if (/^(PL|UU|LL|RD|OLAK5uy_)[a-zA-Z0-9_-]{6,}$/i.test(s)) return s;
  return '';
}

function extractYoutubeVideoId_(url) {
  var s = String(url || '').trim();
  if (!s) return '';
  var m1 = s.match(/[?&]v=([a-zA-Z0-9_-]{11})/);
  if (m1) return m1[1];
  var m2 = s.match(/youtu\.be\/([a-zA-Z0-9_-]{11})/);
  if (m2) return m2[1];
  var m3 = s.match(/youtube\.com\/(?:embed|shorts)\/([a-zA-Z0-9_-]{11})/);
  if (m3) return m3[1];
  if (/^[a-zA-Z0-9_-]{11}$/.test(s)) return s;
  return '';
}

function setSystemConfigValue_(key, value, note) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(CONFIG_SHEET_NAME);
  if (!sh) { getSystemConfig_(); sh = ss.getSheetByName(CONFIG_SHEET_NAME); }
  var rows = sh.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === key) {
      sh.getRange(i + 1, 2).setValue(value);
      return;
    }
  }
  sh.appendRow([key, value, note || '']);
}

function fetchYoutubePlaylistViaApi_(playlistId, apiKey) {
  var videos = [];
  var pageToken = '';
  for (var page = 0; page < 4; page++) {
    var url = 'https://www.googleapis.com/youtube/v3/playlistItems?part=snippet,contentDetails&maxResults=50&playlistId='
      + encodeURIComponent(playlistId) + '&key=' + encodeURIComponent(apiKey)
      + (pageToken ? ('&pageToken=' + encodeURIComponent(pageToken)) : '');
    var res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) break;
    var data = JSON.parse(res.getContentText());
    var items = data.items || [];
    for (var i = 0; i < items.length; i++) {
      var sn = items[i].snippet || {};
      var vid = (sn.resourceId && sn.resourceId.videoId) || (items[i].contentDetails && items[i].contentDetails.videoId) || '';
      var title = String(sn.title || '').trim();
      if (!vid || title === 'Deleted video' || title === 'Private video') continue;
      var pub = String(sn.publishedAt || (items[i].contentDetails && items[i].contentDetails.videoPublishedAt) || '');
      var desc = String(sn.description || '').replace(/\s+/g, ' ').trim().slice(0, 220);
      videos.push({
        videoId: vid,
        title: title,
        publishedDate: formatIsoToVnDate_(pub),
        summary: desc || 'Video bài giảng lớp Luyện Giọng Nói – đồng bộ tự động từ Danh sách phát YouTube.',
        youtubeUrl: 'https://www.youtube.com/watch?v=' + vid
      });
    }
    pageToken = data.nextPageToken || '';
    if (!pageToken) break;
  }
  return videos;
}

function fetchYoutubePlaylistViaRss_(playlistId) {
  var url = 'https://www.youtube.com/feeds/videos.xml?playlist_id=' + encodeURIComponent(playlistId);
  var res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) return [];
  var xml = res.getContentText();
  var doc = XmlService.parse(xml);
  var root = doc.getRootElement();
  var atomNs = XmlService.getNamespace('http://www.w3.org/2005/Atom');
  var ytNs = XmlService.getNamespace('yt', 'http://www.youtube.com/xml/schemas/2015');
  var mediaNs = XmlService.getNamespace('media', 'http://search.yahoo.com/mrss/');
  var entries = root.getChildren('entry', atomNs);
  var videos = [];
  for (var i = 0; i < entries.length; i++) {
    var entry = entries[i];
    var vidEl = entry.getChild('videoId', ytNs);
    var titleEl = entry.getChild('title', atomNs);
    var pubEl = entry.getChild('published', atomNs);
    var groupEl = entry.getChild('group', mediaNs);
    var descEl = groupEl ? groupEl.getChild('description', mediaNs) : null;
    var vid = vidEl ? String(vidEl.getText() || '').trim() : '';
    var title = titleEl ? String(titleEl.getText() || '').trim() : '';
    if (!vid || !title) continue;
    var desc = descEl ? String(descEl.getText() || '').replace(/\s+/g, ' ').trim().slice(0, 220) : '';
    videos.push({
      videoId: vid,
      title: title,
      publishedDate: formatIsoToVnDate_(pubEl ? pubEl.getText() : ''),
      summary: desc || 'Video bài giảng lớp Luyện Giọng Nói – đồng bộ tự động từ Danh sách phát YouTube.',
      youtubeUrl: 'https://www.youtube.com/watch?v=' + vid
    });
  }
  return videos;
}

function fetchYoutubePlaylistViaHtml_(playlistId) {
  var url = 'https://www.youtube.com/playlist?list=' + encodeURIComponent(playlistId);
  var res = UrlFetchApp.fetch(url, {
    muteHttpExceptions: true,
    headers: { 'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36', 'Accept-Language': 'vi-VN,vi;q=0.9,en;q=0.8' }
  });
  if (res.getResponseCode() !== 200) return [];
  var html = res.getContentText();
  var videos = [];
  var seen = {};
  var re = /"playlistVideoRenderer":\{"videoId":"([a-zA-Z0-9_-]{11})".*?"title":\{"runs":\[\{"text":"([^"]+)"\}\]/g;
  var m;
  while ((m = re.exec(html)) !== null) {
    var vid = m[1];
    if (seen[vid]) continue;
    seen[vid] = true;
    var title = m[2].replace(/\\u0026/g, '&').replace(/\\"/g, '"');
    videos.push({
      videoId: vid,
      title: title,
      publishedDate: Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy'),
      summary: 'Video bài giảng lớp Luyện Giọng Nói – đồng bộ tự động từ Danh sách phát YouTube.',
      youtubeUrl: 'https://www.youtube.com/watch?v=' + vid
    });
  }
  return videos;
}

function formatIsoToVnDate_(isoStr) {
  try {
    if (!isoStr) return Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy');
    var d = new Date(isoStr);
    if (isNaN(d.getTime())) return Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy');
    return Utilities.formatDate(d, 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy');
  } catch (e) {
    return Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy');
  }
}

function syncYoutubePlaylist_(playlistUrlOverride, silent) {
  var cfg = getSystemConfig_();
  var playlistUrl = String(playlistUrlOverride || cfg.YOUTUBE_PLAYLIST_URL || DEFAULT_YOUTUBE_PLAYLIST).trim();
  if (playlistUrlOverride) {
    setSystemConfigValue_('YOUTUBE_PLAYLIST_URL', playlistUrl, 'Link Danh sach phat YouTube tu dong dong bo video bai giang');
  }
  var playlistId = extractYoutubePlaylistId_(playlistUrl);
  if (!playlistId) {
    return { status: 'error', message: 'Đường dẫn Danh sách phát YouTube chưa hợp lệ (thiếu tham số list=PL...).' };
  }

  var apiKey = String(cfg.YOUTUBE_API_KEY || '').trim();
  var fetched = [];
  var methodUsed = 'none';

  if (apiKey) {
    try { fetched = fetchYoutubePlaylistViaApi_(playlistId, apiKey); if (fetched.length) methodUsed = 'youtube_api_v3'; } catch (e1) {}
  }
  if (!fetched.length) {
    try { fetched = fetchYoutubePlaylistViaRss_(playlistId); if (fetched.length) methodUsed = 'youtube_rss'; } catch (e2) {}
  }
  if (!fetched.length) {
    try { fetched = fetchYoutubePlaylistViaHtml_(playlistId); if (fetched.length) methodUsed = 'youtube_html'; } catch (e3) {}
  }

  var sh = getOrCreateLessonsSheet_();
  var rows = sh.getDataRange().getValues();
  var existingVideoIds = {};
  var maxBuoi = 0;
  for (var i = 1; i < rows.length; i++) {
    var b = Number(rows[i][0]) || 0;
    if (b > maxBuoi) maxBuoi = b;
    var existingVid = extractYoutubeVideoId_(rows[i][4]);
    if (existingVid) existingVideoIds[existingVid] = true;
  }

  var added = 0;
  for (var j = 0; j < fetched.length; j++) {
    var v = fetched[j];
    if (existingVideoIds[v.videoId]) continue;
    maxBuoi++;
    sh.appendRow([maxBuoi, v.publishedDate, v.title, v.summary, v.youtubeUrl, '']);
    existingVideoIds[v.videoId] = true;
    added++;
  }

  var nowStr = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm');
  setSystemConfigValue_('YOUTUBE_LAST_SYNCED', nowStr, 'Thoi gian dong bo YouTube Playlist gan nhat');
  clearAppCache_();

  return {
    status: fetched.length ? 'success' : 'warning',
    playlistId: playlistId,
    playlistUrl: playlistUrl,
    method: methodUsed,
    fetchedCount: fetched.length,
    addedCount: added,
    totalLessons: Math.max(0, sh.getLastRow() - 1),
    lastSynced: nowStr,
    message: fetched.length
      ? ('Đã đồng bộ thành công ' + fetched.length + ' video từ Danh sách phát (thêm mới ' + added + ' buổi học).')
      : 'Chưa đọc được danh sách video tự động từ Playlist ID "' + playlistId + '". Vui lòng kiểm tra lại link Playlist đầy đủ (dạng list=PL... dài 34 ký tự) hoặc cấu hình YOUTUBE_API_KEY trong CauHinh_HeThong nếu Playlist ở chế độ Không công khai.'
  };
}

function handleLecturerSyncPlaylist_(payload) {
  var auth = verifyLecturerLogin_(payload);
  if (auth.status !== 'success') return auth;
  return syncYoutubePlaylist_(String(payload.playlistUrl || '').trim(), false);
}

function autoSyncYoutubePlaylist() {
  return syncYoutubePlaylist_('', true);
}

function dongBoYoutubePlaylistNgay() {
  var res = syncYoutubePlaylist_('', false);
  try {
    SpreadsheetApp.getUi().alert('ĐỒNG BỘ YOUTUBE PLAYLIST', res.message, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {}
  return res;
}

function caiDatDongBoTuDongMoiGio() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'autoSyncYoutubePlaylist') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger('autoSyncYoutubePlaylist').timeBased().everyHours(1).create();
  try {
    SpreadsheetApp.getUi().alert('ĐÃ BẬT TỰ ĐỘNG ĐỒNG BỘ', 'Hệ thống sẽ tự động kiểm tra và lấy video mới từ Danh sách phát YouTube mỗi 1 giờ.', SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {}
}

function khoiTaoHeThongLuyenGiongNoi() {
  getSystemConfig_();
  getOrCreateRegSheet_();
  getOrCreateLessonsSheet_();
  getOrCreateResourcesSheet_();
  getOrCreateQuizSheet_();
  getOrCreateExamSheet_();
  getOrCreateExamResultsSheet_();
  getOrCreateProfileSheet_();
  getOrCreateProfileHistorySheet_();
  getOrCreateReactionSheet_();
  getOrCreateCommentSheet_();
  getOrCreateReminderLogSheet_();
  getFaqList_();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(CRM_BACKUP_SHEET_NAME)) {
    var crm = ss.insertSheet(CRM_BACKUP_SHEET_NAME);
    crm.appendRow(['Thoi_Gian_Sao_Luu', 'Ma_Hoc_Vien', 'Ho_Va_Ten', 'So_Dien_Thoai', 'Email', 'Tinh_Thanh', 'Vai_Tro', 'Ma_Nhom_Tong', 'Ma_Nguoi_Moi']);
    crm.setFrozenRows(1);
  }
  var syncRes = syncYoutubePlaylist_('', true);
  try {
    SpreadsheetApp.getUi().alert(
      'KHỞI TẠO HỆ THỐNG THÀNH CÔNG',
      'Toàn bộ 14 bảng dữ liệu Lớp Học Luyện Giọng Nói đã sẵn sàng!\n\nTrạng thái đồng bộ YouTube: ' + syncRes.message,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  } catch (e) {}
}
