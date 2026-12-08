/**
 * APP 06 (BOOKING CARDIY) - API CONG NO PHAI TRA NHA CUNG CAP (TK 331)
 * Nguon DUY NHAT: file Google Sheet "USER11" cua app 06 (so goc)
 *   - tab XNK     : phieu NHAP tu NCC  -> phat sinh no (ben Co)
 *   - tab THU_CHI : phieu CHI tra NCC  -> giam no (ben No)
 *   - tab NCC     : danh muc + cong_no_ban_dau + con_phai_tra (so cua APP de doi chieu)
 *   - tab XNK_CT  : dong hang hoa cua phieu nhap (nhanh ?pxn=)
 *
 * Tra ve dung dinh dang trang philongauto.congnoncc.html dang cho:
 *   data = cac dong noi bang "_b_", moi dong 10 truong noi bang "_a_":
 *     NCC _a_ SoPhieu _a_ ThanhTien _a_ ThucChi _a_ HinhThuc _a_ ConNo _a_ NoCu _a_ NoLuyKe _a_ ChiNhanh _a_ GhiChu
 *
 * Goi:
 *   .../exec?chinhanh=CN1&ngay=08/12/2026        (ngay = den ngay; tu ngay = dau thang)
 *   .../exec?tungay=01/12/2026&denngay=08/12/2026
 *   .../exec?pxn=100626115232_CN3,...            -> dong hang hoa theo phieu
 *   .../exec?debug=1
 */

var SS_ID      = '1Z7016c-g6cyCBrA0L4UrOYHsjVTM1-yeeLaGN0GQM3s';   // USER11 - so goc app 06
var TAB_XNK    = 'XNK';
var TAB_XNKCT  = 'XNK_CT';
var TAB_TC     = 'THU_CHI';
var TAB_NCC    = 'NCC';
var CACHE_GIAY = 60;

/* gia tri cot ncc KHONG phai nha cung cap that */
var KHONG_PHAI_NCC = ['XUAT BAN HANG', 'KHAC', 'NHAP HANG TRA', 'CN1', 'CN2', 'CN3', 'CN5', ''];

/* ───────────────────────── tien ich ───────────────────────── */

function khongDau_(s) {
  return String(s == null ? '' : s)
    .normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/đ/g, 'd').replace(/Đ/g, 'D')
    .toUpperCase().replace(/\s+/g, ' ').trim();
}

function soVN_(v) {
  if (v == null || v === '') return 0;
  if (typeof v === 'number') return v;
  var t = String(v).trim();
  if (!t || t === '-' || t === '—') return 0;
  var am = /^\(.*\)$/.test(t) || /^-/.test(t);
  t = t.replace(/[()\-\s]/g, '').replace(/[^0-9.,]/g, '');
  if (!t) return 0;
  var coC = t.indexOf(',') > -1, coD = t.indexOf('.') > -1, v2;
  if (coC && coD) {
    if (t.lastIndexOf(',') > t.lastIndexOf('.')) v2 = parseFloat(t.replace(/\./g, '').replace(',', '.'));
    else v2 = parseFloat(t.replace(/,/g, ''));
  } else if (coC || coD) {
    var d = coC ? ',' : '.';
    var k = t.split(d);
    if (k.length > 2 || k[k.length - 1].length === 3) v2 = parseFloat(k.join(''));
    else v2 = parseFloat(k.join('.'));
  } else v2 = parseFloat(t);
  if (!isFinite(v2)) return 0;
  return am ? -v2 : v2;
}

/**
 * ngayTruoc = true  -> chuoi kieu dd/MM/yyyy (tab THU_CHI)
 * ngayTruoc = false -> chuoi kieu M/d/yyyy  (tab XNK, DON_HANG)
 * O la Date that thi doc thang, khong phu thuoc tham so nay.
 */
function docNgay_(v, ngayTruoc) {
  if (!v && v !== 0) return null;
  if (Object.prototype.toString.call(v) === '[object Date]') {
    if (isNaN(v.getTime())) return null;
    return new Date(v.getFullYear(), v.getMonth(), v.getDate());
  }
  var s = String(v).trim();
  if (!s) return null;
  var m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})$/);
  if (m) {
    var a = +m[1], b = +m[2], n = +m[3];
    if (n < 100) n += 2000;
    if (a > 12) return new Date(n, b - 1, a);     /* chac chan a la ngay */
    if (b > 12) return new Date(n, a - 1, b);     /* chac chan a la thang */
    return ngayTruoc ? new Date(n, b - 1, a) : new Date(n, a - 1, b);
  }
  m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  var dd = new Date(s);
  return isNaN(dd.getTime()) ? null : new Date(dd.getFullYear(), dd.getMonth(), dd.getDate());
}

function inNgay_(d) {
  if (!d) return '';
  function p(n) { return (n < 10 ? '0' : '') + n; }
  return p(d.getDate()) + '/' + p(d.getMonth() + 1) + '/' + d.getFullYear();
}

function layTab_(ss, ten) {
  var sh = ss.getSheetByName(ten);
  if (sh) return sh;
  var dich = khongDau_(ten), ds = ss.getSheets(), i;
  for (i = 0; i < ds.length; i++) if (khongDau_(ds[i].getName()) === dich) return ds[i];
  return null;
}

function cot_(hang, ten) {
  var dich = khongDau_(ten);
  for (var i = 0; i < hang.length; i++) if (khongDau_(hang[i]) === dich) return i;
  return -1;
}

function sach_(s) {
  /* bo cac dau ngan de khong lam vo chuoi data */
  return String(s == null ? '' : s).replace(/_a_/g, ' ').replace(/_b_/g, ' ').trim();
}

function traJSON_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ───────────────────────── diem vao ───────────────────────── */

function doGet(e) {
  var p = (e && e.parameter) ? e.parameter : {};
  try {
    if (p.debug) return traJSON_(chanDoan_());
    if (p.pxn)   return traJSON_(hangHoaTheoPhieu_(String(p.pxn)));

    var den = docNgay_(p.denngay, true) || docNgay_(p.ngay, true) || new Date();
    var tu  = docNgay_(p.tungay, true) || new Date(den.getFullYear(), den.getMonth(), 1);
    if (tu.getTime() > den.getTime()) { var tmp = tu; tu = den; den = tmp; }

    var cn = khongDau_(p.chinhanh || '');
    if (cn === 'ALL' || cn === 'TAT CA' || cn === 'TATCA') cn = '';

    var khoa = 'cnncc06|' + inNgay_(tu) + '|' + inNgay_(den) + '|' + cn;
    var cache = CacheService.getScriptCache();
    var san = cache.get(khoa);
    if (san) return ContentService.createTextOutput(san).setMimeType(ContentService.MimeType.JSON);

    var kq = tinhCongNoNCC_(tu, den, cn);
    var chuoi = JSON.stringify(kq);
    if (chuoi.length < 95000) { try { cache.put(khoa, chuoi, CACHE_GIAY); } catch (x) {} }
    return ContentService.createTextOutput(chuoi).setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return traJSON_({ ok: false, loi: String(err && err.message ? err.message : err) });
  }
}

/* ───────────────────────── danh muc NCC ───────────────────────── */

function docDanhMucNCC_(ss) {
  var sh = layTab_(ss, TAB_NCC), dm = {};
  if (!sh || sh.getLastRow() < 2) return dm;
  var soCot = sh.getLastColumn();
  var hang  = sh.getRange(1, 1, 1, soCot).getDisplayValues()[0];
  var bang  = sh.getRange(2, 1, sh.getLastRow() - 1, soCot).getDisplayValues();
  var cTen = cot_(hang, 'ncc'), cDau = cot_(hang, 'cong_no_ban_dau'), cConTra = cot_(hang, 'con_phai_tra');
  if (cTen < 0) return dm;
  for (var i = 0; i < bang.length; i++) {
    var ten = String(bang[i][cTen] || '').trim();
    if (!ten) continue;
    dm[khongDau_(ten)] = {
      ten: ten,
      banDau: cDau >= 0 ? soVN_(bang[i][cDau]) : 0,
      app: cConTra >= 0 ? soVN_(bang[i][cConTra]) : 0
    };
  }
  return dm;
}

function laNCCThat_(ten) {
  var k = khongDau_(ten);
  if (!k) return false;
  return KHONG_PHAI_NCC.indexOf(k) < 0;
}

/* ───────────────────────── tinh cong no NCC ───────────────────────── */

function tinhCongNoNCC_(tu, den, cn) {
  var ss = SpreadsheetApp.openById(SS_ID);
  var dm = docDanhMucNCC_(ss);

  var map = {}, thuTu = [];
  var tuMs = tu.getTime(), denMs = den.getTime();

  function nhom_(ten) {
    var k = khongDau_(ten);
    if (!map[k]) {
      var info = dm[k] || {};
      map[k] = { ten: info.ten || ten, dauKy: info.banDau || 0, app: (info.app || 0), dong: [] };
      thuTu.push(k);
    }
    return map[k];
  }

  /* ── 1. XNK: phieu NHAP tu NCC -> tang no ──────────────────── */
  var shX = layTab_(ss, TAB_XNK);
  if (!shX) return { ok: false, loi: 'Khong tim thay tab ' + TAB_XNK + ' trong file USER11.' };
  if (shX.getLastRow() > 1) {
    var cX = shX.getLastColumn();
    var hX = shX.getRange(1, 1, 1, cX).getDisplayValues()[0];
    var dX = shX.getRange(2, 1, shX.getLastRow() - 1, cX).getDisplayValues();
    var iNgayX = cot_(hX, 'ngay_tao');
    var vNgayX = shX.getRange(2, iNgayX + 1, shX.getLastRow() - 1, 1).getValues();

    var iLoai = cot_(hX, 'loai_phieu'), iNCC = cot_(hX, 'ncc'), iMa = cot_(hX, 'id_pxn');
    var iTien = cot_(hX, 'thanh_tien_sau_ck'), iTien2 = cot_(hX, 'thanh_tien');
    var iHT = cot_(hX, 'hinh_thuc_tt'), iCNnhan = cot_(hX, 'chi_nhanh_nhan');
    var iGC = cot_(hX, 'ghi_chu');

    for (var i = 0; i < dX.length; i++) {
      var r = dX[i];
      if (khongDau_(r[iLoai]) !== 'NHAP') continue;
      var tenNCC = String(r[iNCC] || '').trim();
      if (!laNCCThat_(tenNCC)) continue;

      var tien = soVN_(iTien >= 0 ? r[iTien] : 0) || soVN_(iTien2 >= 0 ? r[iTien2] : 0);
      if (!tien) continue;

      var d = docNgay_(vNgayX[i][0], false) || docNgay_(r[iNgayX], false);
      if (!d) continue;
      var ms = d.getTime();
      if (ms > denMs) continue;

      var g = nhom_(tenNCC);
      if (ms < tuMs) { g.dauKy += tien; continue; }
      g.dong.push({
        ma: sach_(iMa >= 0 ? r[iMa] : ''),
        mua: tien, tra: 0,
        ht: sach_(iHT >= 0 ? r[iHT] : ''),
        cn: sach_(iCNnhan >= 0 ? r[iCNnhan] : ''),
        gc: sach_(iGC >= 0 ? r[iGC] : '')
      });
    }
  }

  /* ── 2. THU_CHI: phieu CHI tra NCC -> giam no ──────────────── */
  var shT = layTab_(ss, TAB_TC);
  if (shT && shT.getLastRow() > 1) {
    var cT = shT.getLastColumn();
    var hT = shT.getRange(1, 1, 1, cT).getDisplayValues()[0];
    var dT = shT.getRange(2, 1, shT.getLastRow() - 1, cT).getDisplayValues();
    var iNgayT = cot_(hT, 'ngay_tao');
    var vNgayT = shT.getRange(2, iNgayT + 1, shT.getLastRow() - 1, 1).getValues();

    var jLoai = cot_(hT, 'loai_phieu'), jNCC = cot_(hT, 'ncc'), jDT = cot_(hT, 'doi_tac');
    var jTien = cot_(hT, 'thanh_tien'), jMa = cot_(hT, 'id_tc'), jHT = cot_(hT, 'hinh_thuc_tt');
    var jCN = cot_(hT, 'chi_nhanh'), jLyDo = cot_(hT, 'ly_do'), jNhom = cot_(hT, 'phan_nhom');

    for (var k2 = 0; k2 < dT.length; k2++) {
      var t = dT[k2];
      if (khongDau_(t[jLoai]).indexOf('CHI') !== 0) continue;

      var tenN = String((jNCC >= 0 ? t[jNCC] : '') || '').trim();
      if (!tenN && jDT >= 0) tenN = String(t[jDT] || '').trim();
      if (!laNCCThat_(tenN)) continue;
      if (!dm[khongDau_(tenN)]) continue;   /* chi lay ten co trong danh muc NCC */

      var so = soVN_(jTien >= 0 ? t[jTien] : 0);
      if (!so) continue;

      var d2 = docNgay_(vNgayT[k2][0], true) || docNgay_(t[iNgayT], true);
      if (!d2) continue;
      var ms2 = d2.getTime();
      if (ms2 > denMs) continue;

      var g2 = nhom_(tenN);
      if (ms2 < tuMs) { g2.dauKy -= so; continue; }
      g2.dong.push({
        ma: sach_(jMa >= 0 ? t[jMa] : ''),
        mua: 0, tra: so,
        ht: sach_(jHT >= 0 ? t[jHT] : ''),
        cn: sach_(jCN >= 0 ? t[jCN] : ''),
        gc: sach_((jLyDo >= 0 ? t[jLyDo] : '') || (jNhom >= 0 ? t[jNhom] : ''))
      });
    }
  }

  /* ── 3. dung chuoi data ────────────────────────────────────── */
  var dongs = [], soDong = 0;
  for (var j2 = 0; j2 < thuTu.length; j2++) {
    var g3 = map[thuTu[j2]];
    var coPS = g3.dong.length > 0;
    if (!coPS && !g3.dauKy && !g3.app) continue;

    /* loc chi nhanh: chi giu dong cua chi nhanh do; NCC khong con dong nao thi bo */
    var ds = g3.dong;
    if (cn) ds = ds.filter(function (x) { return khongDau_(x.cn) === cn; });
    if (cn && !ds.length) continue;

    if (!ds.length) {
      /* NCC con du no nhung khong phat sinh trong ky -> van phai hien 1 dong */
      dongs.push([sach_(g3.ten), '', 0, 0, '', 0, g3.dauKy, g3.app, '', 'Khong phat sinh trong ky'].join('_a_'));
      soDong++;
      continue;
    }
    for (var m2 = 0; m2 < ds.length; m2++) {
      var x = ds[m2];
      dongs.push([
        sach_(g3.ten), x.ma, x.mua, x.tra, x.ht,
        (x.mua - x.tra), g3.dauKy, g3.app, x.cn, x.gc
      ].join('_a_'));
      soDong++;
    }
  }

  if (!soDong) {
    return {
      ok: true, data: '', sodong: 0,
      tu: inNgay_(tu), den: inNgay_(den),
      tinhluc: Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm:ss')
    };
  }

  return {
    ok: true,
    data: dongs.join('_b_'),
    sodong: soDong,
    tu: inNgay_(tu),
    den: inNgay_(den),
    nguon: 'APP 06 (BOOKING CARDIY) - so goc USER11: XNK + THU_CHI + NCC',
    tinhluc: Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm:ss')
  };
}

/* ───────────────────────── hang hoa theo phieu ───────────────────────── */

function hangHoaTheoPhieu_(dsMa) {
  var can = {}, co = false;
  dsMa.split(',').forEach(function (x) {
    var t = String(x || '').trim();
    if (t) { can[t] = 1; co = true; }
  });
  if (!co) return { ok: true, ct: [] };

  var ss = SpreadsheetApp.openById(SS_ID);
  var sh = layTab_(ss, TAB_XNKCT);
  if (!sh || sh.getLastRow() < 2) return { ok: true, ct: [] };

  var soCot = sh.getLastColumn();
  var hang  = sh.getRange(1, 1, 1, soCot).getDisplayValues()[0];
  var bang  = sh.getRange(2, 1, sh.getLastRow() - 1, soCot).getDisplayValues();

  var cPX = cot_(hang, 'id_pxn'), cMa = cot_(hang, 'ma_sp'), cTen = cot_(hang, 'ten_sp');
  var cDVT = cot_(hang, 'dvt'), cSL = cot_(hang, 'so_luong'), cDG = cot_(hang, 'don_gia');
  var cTT = cot_(hang, 'thanh_tien'), cXoa = cot_(hang, 'xoa');

  var ra = [];
  for (var i = 0; i < bang.length; i++) {
    var r = bang[i];
    var ma = String(r[cPX] || '').trim();
    if (!ma || !can[ma]) continue;
    if (cXoa >= 0 && khongDau_(r[cXoa]) === 'Y') continue;
    ra.push({
      pxn: ma,
      ma:  cMa >= 0 ? String(r[cMa] || '').trim() : '',
      ten: cTen >= 0 ? String(r[cTen] || '').trim() : '',
      dvt: cDVT >= 0 ? String(r[cDVT] || '').trim() : '',
      sl:  soVN_(cSL >= 0 ? r[cSL] : 0),
      dg:  soVN_(cDG >= 0 ? r[cDG] : 0),
      tt:  soVN_(cTT >= 0 ? r[cTT] : 0)
    });
  }
  return { ok: true, ct: ra };
}

/* ───────────────────────── tra soat ───────────────────────── */

function chanDoan_() {
  var ss = SpreadsheetApp.openById(SS_ID);
  var ra = { ok: true, file: ss.getName(), tab: {} };
  [TAB_XNK, TAB_XNKCT, TAB_TC, TAB_NCC].forEach(function (t) {
    var sh = layTab_(ss, t);
    ra.tab[t] = sh
      ? { soDong: sh.getLastRow(), tieuDe: sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0] }
      : 'KHONG TIM THAY';
  });
  return ra;
}
