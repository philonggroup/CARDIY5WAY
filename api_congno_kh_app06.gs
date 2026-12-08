/**
 * APP 06 (BOOKING CARDIY) - API CONG NO PHAI THU KHACH HANG (TK 131)
 * Nguon DUY NHAT: file Google Sheet "USER11" cua app 06 (so goc, khong dung file bao cao trung gian)
 *   - tab DON_HANG     : don ban  -> phat sinh no
 *   - tab THU_CHI      : phieu thu / chi lien quan khach -> da thu
 *   - tab KHACH_HANG   : danh muc + cong_no_ban_dau + phai_thu_kh (so cua APP de doi chieu)
 *   - tab DON_HANG_CT  : dong hang hoa cua don (cho nhanh ?dh=)
 *
 * Cong thuc TK 131 (khop dung cong thuc cua app: phai_thu = tong_tien - da_thu + cong_no_ban_dau):
 *   Dau ky  = cong_no_ban_dau + tong (phat sinh - da thu) cua chung tu TRUOC "tu ngay"
 *   Phat sinh = tong thanh_tien_sau_ck cac don trong ky
 *   Da thu    = tong phieu thu khach trong ky (tru di phieu chi tra lai khach)
 *   Cuoi ky   = Dau ky + Phat sinh - Da thu
 *
 * Goi:
 *   .../exec?chinhanh=CN1&tungay=01/12/2026&denngay=08/12/2026
 *   .../exec?...&ct=1        -> kem bang chi tiet chung tu
 *   .../exec?dh=DHB123,DHB456 -> dong hang hoa theo don
 *   .../exec?debug=1         -> tra soat ten tab + tieu de cot
 */

var SS_ID      = '1Z7016c-g6cyCBrA0L4UrOYHsjVTM1-yeeLaGN0GQM3s';   // USER11 - so goc app 06
var TAB_DH     = 'DON_HANG';
var TAB_DHCT   = 'DON_HANG_CT';
var TAB_TC     = 'THU_CHI';
var TAB_KH     = 'KHACH_HANG';
var CACHE_GIAY = 60;

/* nhom phieu THU duoc tinh la tien khach tra */
var NHOM_THU_KH = ['THU TIEN BAN HANG', 'THU CONG NO KH', 'THU COC'];
/* nhom phieu CHI tra lai cho khach -> giam "da thu" */
var NHOM_CHI_KH = ['TRA NO KH', 'HOAN TIEN TRA HANG BAN'];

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
 * ngayTruoc = false -> chuoi kieu M/d/yyyy  (tab DON_HANG)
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

function traJSON_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ───────────────────────── diem vao ───────────────────────── */

function doGet(e) {
  var p = (e && e.parameter) ? e.parameter : {};
  try {
    if (p.debug) return traJSON_(chanDoan_());
    if (p.dh)    return traJSON_(hangHoaTheoDon_(String(p.dh)));

    var den = docNgay_(p.denngay, true) || new Date();
    var tu  = docNgay_(p.tungay, true) || new Date(den.getFullYear(), den.getMonth(), 1);
    if (tu.getTime() > den.getTime()) { var tmp = tu; tu = den; den = tmp; }

    var cn = khongDau_(p.chinhanh || '');
    if (cn === 'ALL' || cn === 'TAT CA' || cn === 'TATCA') cn = '';

    var kemCT = !!p.ct;
    var khoa = 'cnkh06|' + inNgay_(tu) + '|' + inNgay_(den) + '|' + cn + '|' + (kemCT ? 1 : 0);
    var cache = CacheService.getScriptCache();
    var san = cache.get(khoa);
    if (san) return ContentService.createTextOutput(san).setMimeType(ContentService.MimeType.JSON);

    var kq = tinhCongNo_(tu, den, cn, kemCT);
    var chuoi = JSON.stringify(kq);
    if (chuoi.length < 95000) { try { cache.put(khoa, chuoi, CACHE_GIAY); } catch (x) {} }
    return ContentService.createTextOutput(chuoi).setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return traJSON_({ ok: false, loi: String(err && err.message ? err.message : err) });
  }
}

/* ───────────────────────── danh muc khach ───────────────────────── */

function docDanhMucKH_() {
  var ss = SpreadsheetApp.openById(SS_ID);
  var sh = layTab_(ss, TAB_KH);
  var dm = {};
  if (!sh || sh.getLastRow() < 2) return dm;

  var soCot = sh.getLastColumn();
  var hang  = sh.getRange(1, 1, 1, soCot).getDisplayValues()[0];
  var cTT   = cot_(hang, 'thong_tin_kh');
  var cTen  = cot_(hang, 'ten_kh');
  var cCN   = cot_(hang, 'chi_nhanh');
  var cBanDau = cot_(hang, 'cong_no_ban_dau');
  var cPhaiThu = cot_(hang, 'phai_thu_kh');
  if (cTT < 0) return dm;

  var bang = sh.getRange(2, 1, sh.getLastRow() - 1, soCot).getDisplayValues();
  for (var i = 0; i < bang.length; i++) {
    var r = bang[i];
    var tt = String(r[cTT] || '').trim();
    if (!tt) continue;
    dm[khongDau_(tt)] = {
      ten: tt,
      tenGoc: cTen >= 0 ? String(r[cTen] || '').trim() : tt,
      cn:  cCN >= 0 ? String(r[cCN] || '').trim() : '',
      banDau: cBanDau >= 0 ? soVN_(r[cBanDau]) : 0,
      app: cPhaiThu >= 0 ? soVN_(r[cPhaiThu]) : null
    };
  }
  return dm;
}

/* ───────────────────────── tinh cong no ───────────────────────── */

function tinhCongNo_(tu, den, cn, kemCT) {
  var ss = SpreadsheetApp.openById(SS_ID);
  var dm = docDanhMucKH_();

  var map = {}, thuTu = [], ct = [], boQuaKhongNgay = 0;
  var tuMs = tu.getTime(), denMs = den.getTime();

  function nhom_(ten) {
    var k = khongDau_(ten);
    if (!map[k]) {
      var info = dm[k] || {};
      map[k] = {
        ten: info.ten || ten,
        cn: info.cn || '',
        app: (info.app === undefined || info.app === null) ? null : info.app,
        gc: '', dc: 0,
        dauKy: info.banDau || 0,
        ps: 0, thu: 0, soCT: 0
      };
      thuTu.push(k);
    }
    return map[k];
  }

  /* ── 1. DON_HANG -> phat sinh no ───────────────────────────── */
  var shDH = layTab_(ss, TAB_DH);
  if (!shDH) return { ok: false, loi: 'Khong tim thay tab ' + TAB_DH + ' trong file USER11.' };
  if (shDH.getLastRow() > 1) {
    var cotDH  = shDH.getLastColumn();
    var hDH    = shDH.getRange(1, 1, 1, cotDH).getDisplayValues()[0];
    var dDH    = shDH.getRange(2, 1, shDH.getLastRow() - 1, cotDH).getDisplayValues();
    var ngayDH = shDH.getRange(2, cot_(hDH, 'ngay_tao') + 1, shDH.getLastRow() - 1, 1).getValues();

    var iMa = cot_(hDH, 'id_dh'), iKH = cot_(hDH, 'ten_kh'), iTT = cot_(hDH, 'thanh_tien_sau_ck');
    var iCN = cot_(hDH, 'chi_nhanh'), iLoai = cot_(hDH, 'loai_don'), iBS = cot_(hDH, 'bien_so');

    for (var i = 0; i < dDH.length; i++) {
      var r = dDH[i];
      var ten = String(r[iKH] || '').trim();
      if (!ten) continue;
      /* chi don BAN (DHB) moi lam tang no; don DAT chua chay vao tong_tien cua khach */
      var ma = String(r[iMa] || '').trim();
      var loai = khongDau_(iLoai >= 0 ? r[iLoai] : '');
      if (loai && loai !== 'DHB') continue;
      if (!loai && ma.indexOf('DHB') !== 0) continue;

      var tien = soVN_(r[iTT]);
      if (!tien) continue;

      var d = docNgay_(ngayDH[i][0], false) || docNgay_(r[cot_(hDH, 'ngay_tao')], false);
      if (!d) { boQuaKhongNgay++; continue; }
      var ms = d.getTime();
      if (ms > denMs) continue;

      var g = nhom_(ten);
      if (ms < tuMs) { g.dauKy += tien; }
      else {
        g.ps += tien; g.soCT++;
        if (kemCT) ct.push({
          ngay: inNgay_(d), kh: g.ten,
          cn: iCN >= 0 ? String(r[iCN] || '').trim() : '',
          ct: ma, dg: 'Don ban' + (iBS >= 0 && r[iBS] ? ' - ' + String(r[iBS]).trim() : ''),
          ps: tien, thu: 0
        });
      }
    }
  }

  /* ── 2. THU_CHI -> da thu ──────────────────────────────────── */
  var shTC = layTab_(ss, TAB_TC);
  if (shTC && shTC.getLastRow() > 1) {
    var cotTC  = shTC.getLastColumn();
    var hTC    = shTC.getRange(1, 1, 1, cotTC).getDisplayValues()[0];
    var dTC    = shTC.getRange(2, 1, shTC.getLastRow() - 1, cotTC).getDisplayValues();
    var ngayTC = shTC.getRange(2, cot_(hTC, 'ngay_tao') + 1, shTC.getLastRow() - 1, 1).getValues();

    var jLoai = cot_(hTC, 'loai_phieu'), jNhom = cot_(hTC, 'phan_nhom');
    var jKH = cot_(hTC, 'ten_kh'), jDT = cot_(hTC, 'doi_tac'), jTien = cot_(hTC, 'thanh_tien');
    var jCN = cot_(hTC, 'chi_nhanh'), jMa = cot_(hTC, 'id_tc'), jLyDo = cot_(hTC, 'ly_do');

    for (var k2 = 0; k2 < dTC.length; k2++) {
      var t = dTC[k2];
      var nhom = khongDau_(jNhom >= 0 ? t[jNhom] : '');
      var loaiP = khongDau_(jLoai >= 0 ? t[jLoai] : '');
      var laThu = (loaiP.indexOf('THU') === 0) && NHOM_THU_KH.indexOf(nhom) > -1;
      var laChi = (loaiP.indexOf('CHI') === 0) && NHOM_CHI_KH.indexOf(nhom) > -1;
      if (!laThu && !laChi) continue;

      var tenKH = String((jKH >= 0 ? t[jKH] : '') || '').trim();
      if (!tenKH && jDT >= 0) tenKH = String(t[jDT] || '').trim();
      if (!tenKH) continue;

      var sot = soVN_(jTien >= 0 ? t[jTien] : 0);
      if (!sot) continue;
      if (laChi) sot = -sot;   /* tra lai khach -> giam da thu */

      var d2 = docNgay_(ngayTC[k2][0], true) || docNgay_(t[cot_(hTC, 'ngay_tao')], true);
      if (!d2) { boQuaKhongNgay++; continue; }
      var ms2 = d2.getTime();
      if (ms2 > denMs) continue;

      var g2 = nhom_(tenKH);
      if (ms2 < tuMs) { g2.dauKy -= sot; }
      else {
        g2.thu += sot; g2.soCT++;
        if (kemCT) ct.push({
          ngay: inNgay_(d2), kh: g2.ten,
          cn: jCN >= 0 ? String(t[jCN] || '').trim() : '',
          ct: jMa >= 0 ? String(t[jMa] || '').trim() : '',
          dg: (jLyDo >= 0 ? String(t[jLyDo] || '').trim() : '') || nhom,
          ps: 0, thu: sot
        });
      }
    }
  }

  /* ── 3. tong hop ───────────────────────────────────────────── */
  var ds = [];
  for (var j2 = 0; j2 < thuTu.length; j2++) {
    var g3 = map[thuTu[j2]];
    if (cn && khongDau_(g3.cn) !== cn) continue;
    g3.cuoiKy = g3.dauKy + g3.ps - g3.thu;
    if (!g3.dauKy && !g3.ps && !g3.thu && !g3.cuoiKy) continue;
    ds.push(g3);
  }

  ds.sort(function (a, b) {
    var pa = (a.ps + a.thu) > 0 ? 0 : 1, pb = (b.ps + b.thu) > 0 ? 0 : 1;
    if (pa !== pb) return pa - pb;
    return a.ten.localeCompare(b.ten, 'vi');
  });

  if (kemCT && cn) {
    var choPhep = {};
    ds.forEach(function (x) { choPhep[khongDau_(x.ten)] = 1; });
    ct = ct.filter(function (x) { return choPhep[khongDau_(x.kh)]; });
  }
  ct.sort(function (a, b) {
    var da = docNgay_(a.ngay), db = docNgay_(b.ngay);
    return (da ? da.getTime() : 0) - (db ? db.getTime() : 0);
  });

  return {
    ok: true,
    nguon: 'APP 06 (BOOKING CARDIY) - so goc USER11: DON_HANG + THU_CHI + KHACH_HANG',
    ghiChu: 'So tinh thang tu so goc cua app 06 theo dung cong thuc phai_thu = tong_tien - da_thu + cong_no_ban_dau.',
    cheDo: 'BC',
    ky: { tu: inNgay_(tu), den: inNgay_(den) },
    kyFile: { tu: inNgay_(tu), den: inNgay_(den) },
    chinhanh: cn || 'TẤT CẢ',
    tinhLuc: Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm:ss'),
    boQuaKhongNgay: boQuaKhongNgay,
    kh: ds,
    ct: kemCT ? ct : []
  };
}

/* ───────────────────────── hang hoa theo don ───────────────────────── */

function hangHoaTheoDon_(dsMa) {
  var can = {}, co = false;
  dsMa.split(',').forEach(function (x) {
    var t = String(x || '').trim();
    if (t) { can[t] = 1; co = true; }
  });
  if (!co) return { ok: true, dh: {} };

  var ss = SpreadsheetApp.openById(SS_ID);
  var sh = layTab_(ss, TAB_DHCT);
  if (!sh || sh.getLastRow() < 2) return { ok: true, dh: {} };

  var soCot = sh.getLastColumn();
  var hang  = sh.getRange(1, 1, 1, soCot).getDisplayValues()[0];
  var bang  = sh.getRange(2, 1, sh.getLastRow() - 1, soCot).getDisplayValues();

  var cDH = cot_(hang, 'id_dh'), cTen = cot_(hang, 'ten_sp'), cDVT = cot_(hang, 'dvt');
  var cSL = cot_(hang, 'so_luong'), cGia = cot_(hang, 'gia_ban'), cTT = cot_(hang, 'thanh_tien');
  var cMa = cot_(hang, 'ma_sp'), cXoa = cot_(hang, 'xoa');

  var ra = {};
  for (var i = 0; i < bang.length; i++) {
    var r = bang[i];
    var ma = String(r[cDH] || '').trim();
    if (!ma || !can[ma]) continue;
    if (cXoa >= 0 && khongDau_(r[cXoa]) === 'Y') continue;
    if (!ra[ma]) ra[ma] = [];
    ra[ma].push({
      ma: cMa >= 0 ? String(r[cMa] || '').trim() : '',
      ten: cTen >= 0 ? String(r[cTen] || '').trim() : '',
      dvt: cDVT >= 0 ? String(r[cDVT] || '').trim() : '',
      sl: soVN_(cSL >= 0 ? r[cSL] : 0),
      dg: soVN_(cGia >= 0 ? r[cGia] : 0),
      tt: soVN_(cTT >= 0 ? r[cTT] : 0)
    });
  }
  Object.keys(can).forEach(function (k) { if (!ra[k]) ra[k] = []; });
  return { ok: true, dh: ra };
}

/* ───────────────────────── tra soat ───────────────────────── */

function chanDoan_() {
  var ss = SpreadsheetApp.openById(SS_ID);
  var ra = { ok: true, file: ss.getName(), tab: {} };
  [TAB_DH, TAB_DHCT, TAB_TC, TAB_KH].forEach(function (t) {
    var sh = layTab_(ss, t);
    ra.tab[t] = sh
      ? { soDong: sh.getLastRow(), tieuDe: sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0] }
      : 'KHONG TIM THAY';
  });
  return ra;
}
