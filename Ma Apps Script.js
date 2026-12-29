// ===== DÁN VÀO script.google.com (Dự án mới), ĐỔI MAT_KHAU, rồi Triển khai > Ứng dụng web =====
const MAT_KHAU = 'DOI_MAT_KHAU_O_DAY';
// Tên file Google Sheet theo tháng. {MM} = tháng 2 chữ số, {YYYY} = năm.
const TEN_FILE = { SG: 'CÁC ĐIỂM KINH DOANH SG T{MM}.{YYYY}', CT: 'CÁC ĐIỂM KINH DOANH CT T{MM}.{YYYY}' };
const DONG_DAU = 5, DONG_CUOI = 40, COT_NGAY = 2, COT_CK = 4; // dòng 5 là ngày 01, cột B = ngày, cột D = Chuyển khoản

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet() { return out_({ ok: true, msg: 'Apps Script đang chạy' }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const p = JSON.parse(e.postData.contents);
    if (p.key !== MAT_KHAU) return out_({ ok: false, error: 'Sai mật khẩu' });
    if (p.action === 'taoThang') return out_(taoThang_(+p.mm, +p.yy, !!p.xem));
    if (p.action === 'canhBao') return out_(canhBaoThang_(+p.mm, +p.yy));
    lock.waitLock(30000);
    const books = {}, maps = {}, res = { ok: true, written: 0, same: 0, skipped: [], missing: [] };
    for (const it of p.items) {
      const parts = it.date.split('/'), mm = parts[1], yy = parts[2];
      let found = null;
      for (const region of ['SG', 'CT']) {
        const bk = openBook_(books, region, mm, yy);
        if (!bk) continue;
        const names = it.names && it.names.length ? it.names : [it.sheet];
        for (const name of names) { const sh = bk.getSheetByName(name); if (sh) { found = { sh: sh, bk: bk }; break; } }
        if (found) break;
      }
      if (!found) { res.missing.push(it.sheet + ' ' + it.date); continue; }
      const m = sheetMap_(maps, found.sh, found.bk), row = m.rows[it.date];
      if (!row) { res.missing.push(it.sheet + ' ' + it.date); continue; }
      const old = m.d[row - DONG_DAU];
      if (typeof old === 'number' && old !== 0 && !p.overwrite) {
        if (old === it.ck) res.same++; else res.skipped.push({ sheet: it.sheet, date: it.date, old: old, nw: it.ck });
        continue;
      }
      found.sh.getRange(row, COT_CK).setValue(it.ck); res.written++;
    }
    SpreadsheetApp.flush();
    return out_(res);
  } catch (err) { return out_({ ok: false, error: String(err) }); }
  finally { try { lock.releaseLock(); } catch (x) {} }
}
function openBook_(books, region, mm, yy) {
  const k = region + mm + yy; if (k in books) return books[k];
  const ten = TEN_FILE[region].replace('{MM}', mm).replace('{YYYY}', yy), it = DriveApp.getFilesByName(ten);
  books[k] = it.hasNext() ? SpreadsheetApp.open(it.next()) : null; return books[k];
}
function sheetMap_(cache, sh, bk) {
  const k = bk.getId() + '|' + sh.getName(); if (cache[k]) return cache[k];
  const n = DONG_CUOI - DONG_DAU + 1, tz = bk.getSpreadsheetTimeZone();
  const b = sh.getRange(DONG_DAU, COT_NGAY, n, 1).getValues(), d = sh.getRange(DONG_DAU, COT_CK, n, 1).getValues(), rows = {};
  b.forEach(function (r, i) { const v = r[0]; const s = v instanceof Date ? Utilities.formatDate(v, tz, 'dd/MM/yyyy') : String(v).trim(); if (s) rows[s] = DONG_DAU + i; });
  cache[k] = { rows: rows, d: d.map(function (x) { return x[0]; }) }; return cache[k];
}

// ===== TẠO FILE THÁNG SAU: chép file tháng này → đổi tên, đổi ngày, xóa số liệu nhập tay (giữ công thức, định dạng) =====
// Gọi từ tool (nút "🗓 Tạo Google Sheet tháng sau") hoặc chạy tay hàm taoThangSau() trong Apps Script.
// Có thể đặt trình kích hoạt theo thời gian (ví dụ ngày 25 hằng tháng) cho hàm taoThangSau để tự tạo.
const THU_VN = ['CN', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7'];
function taoThangSau() { const d = new Date(); d.setDate(1); d.setMonth(d.getMonth() + 1); return taoThang_(d.getMonth() + 1, d.getFullYear(), false); }
function taoThang_(mm, yy, chiXem) {
  const pad = function (n) { return (n < 10 ? '0' : '') + n; };
  const pm = mm === 1 ? 12 : mm - 1, py = mm === 1 ? yy - 1 : yy, res = { ok: true, mm: pad(mm), yy: String(yy), files: [] };
  const soNgay = new Date(yy, mm, 0).getDate();
  for (const region of ['SG', 'CT']) {
    const tenMoi = TEN_FILE[region].replace('{MM}', pad(mm)).replace('{YYYY}', yy), tenCu = TEN_FILE[region].replace('{MM}', pad(pm)).replace('{YYYY}', py);
    const r = { region: region, ten: tenMoi, tu: tenCu };
    if (DriveApp.getFilesByName(tenMoi).hasNext()) { r.trangThai = 'da_co'; res.files.push(r); continue; }
    const it = DriveApp.getFilesByName(tenCu);
    if (!it.hasNext()) { r.trangThai = 'khong_thay_file_thang_truoc'; res.files.push(r); continue; }
    if (chiXem) { r.trangThai = 'se_tao'; res.files.push(r); continue; }
    const src = it.next(), parents = src.getParents(), folder = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
    const copy = src.makeCopy(tenMoi, folder), bk = SpreadsheetApp.open(copy), tz = bk.getSpreadsheetTimeZone();
    r.url = bk.getUrl(); r.sheets = 0;
    bk.getSheets().forEach(function (sh) { if (lamSheet_(sh, mm, yy, pm, py, soNgay, tz)) r.sheets++; });
    bk.getSheets().forEach(function (sh) { try { canhBaoSheet_(sh); } catch (e) { } });
    SpreadsheetApp.flush(); r.trangThai = 'da_tao'; res.files.push(r);
  }
  return res;
}
function lamSheet_(sh, mm, yy, pm, py, soNgay, tz) {
  const pad = function (n) { return (n < 10 ? '0' : '') + n; };
  const last = Math.max(sh.getLastRow(), DONG_CUOI), n = last - DONG_DAU + 1; if (n < 1) return false;
  const b = sh.getRange(DONG_DAU, COT_NGAY, n, 1).getValues(); let first = -1, lastD = -1;
  b.forEach(function (r, i) { const v = r[0], s = v instanceof Date ? v : String(v).trim(); if ((v instanceof Date) || /^\d{1,2}\/\d{1,2}\/\d{4}$/.test(s)) { if (first < 0) first = i; lastD = i; } });
  if (first < 0) return false; // sheet không có cột ngày → bỏ qua (sheet tổng hợp…)
  let rows = lastD - first + 1; const r0 = DONG_DAU + first;
  if (rows < soNgay) { sh.insertRowsBefore(r0 + rows - 1, soNgay - rows); sh.getRange(r0 + soNgay - 1, 1, 1, sh.getLastColumn()).copyTo(sh.getRange(r0 + rows - 1, 1, soNgay - rows, sh.getLastColumn())); rows = soNgay; }
  else if (rows > soNgay) { sh.deleteRows(r0 + soNgay, rows - soNgay); rows = soNgay; }
  const nc = sh.getLastColumn(), rg = sh.getRange(r0, 1, rows, nc), f = rg.getFormulas(), v = rg.getValues(), laNgay = typeof b[first][0] !== 'string';
  for (let i = 0; i < rows; i++) {
    const d = new Date(yy, mm - 1, i + 1);
    for (let c = 0; c < nc; c++) {
      if (f[i][c]) continue; // giữ công thức
      if (c === COT_NGAY - 1) { v[i][c] = laNgay ? d : pad(i + 1) + '/' + pad(mm) + '/' + yy; continue; }
      const x = v[i][c];
      if (c < COT_NGAY - 1) { if (typeof x === 'number' && x >= 1 && x <= 31) v[i][c] = i + 1; else if (/^(CN|T[2-7]|Thứ|Chủ nhật)/i.test(String(x))) v[i][c] = THU_VN[d.getDay()]; continue; }
      v[i][c] = ''; // xóa số liệu nhập tay của tháng trước
    }
  }
  const out = v.map(function (row, i) { return row.map(function (x, c) { return f[i][c] ? f[i][c] : x; }); });
  rg.setValues(out);
  // đổi chữ tháng ở phần tiêu đề (các dòng trên dòng ngày đầu tiên)
  if (r0 > 1) {
    const hr = sh.getRange(1, 1, r0 - 1, nc), hv = hr.getValues(), hf = hr.getFormulas(); let doi = false;
    const re = [[new RegExp('\\b' + pad(pm) + '([./-])' + py, 'g'), pad(mm) + '$1' + yy], [new RegExp('\\b' + pm + '([./-])' + py, 'g'), mm + '$1' + yy], [new RegExp('(THÁNG|Tháng|tháng|T)\\s?0?' + pm + '\\b', 'g'), '$1 ' + pad(mm)]];
    for (let i = 0; i < hv.length; i++) for (let c = 0; c < nc; c++) {
      if (hf[i][c] || typeof hv[i][c] !== 'string') continue; let s = hv[i][c];
      re.forEach(function (p) { s = s.replace(p[0], p[1]); }); if (s !== hv[i][c]) { sh.getRange(i + 1, c + 1).setValue(s.replace(/(THÁNG|Tháng|tháng|T) (\d\d)/g, function (m, a, b2) { return (a === 'T' ? 'T' : a + ' ') + b2; })); doi = true; }
    }
  }
  return true;
}

// ===== CẢNH BÁO ĐỎ: tô đỏ chỗ bất thường + cột I ghi lý do =====
// Chạy tay hàm themCanhBao() để gắn cho file tháng này và tháng sau; file tạo bằng taoThang_ được gắn sẵn.
function themCanhBao() { const d = new Date(), r = []; for (let k = 0; k <= 1; k++) { const x = new Date(d.getFullYear(), d.getMonth() + k, 1); r.push(canhBaoThang_(x.getMonth() + 1, x.getFullYear())); } return r; }
function canhBaoThang_(mm, yy) {
  const pad = function (n) { return (n < 10 ? '0' : '') + n; }, res = { ok: true, mm: pad(mm), yy: String(yy), files: [] };
  for (const region of ['SG', 'CT']) {
    const ten = TEN_FILE[region].replace('{MM}', pad(mm)).replace('{YYYY}', yy), it = DriveApp.getFilesByName(ten);
    if (!it.hasNext()) { res.files.push({ ten: ten, trangThai: 'khong_thay' }); continue; }
    const bk = SpreadsheetApp.open(it.next()); let n = 0; bk.getSheets().forEach(function (sh) { if (canhBaoSheet_(sh)) n++; });
    res.files.push({ ten: ten, trangThai: 'da_gan', sheets: n, url: bk.getUrl() });
  }
  return res;
}
function canhBaoSheet_(sh) {
  const RED = '#f8d7da', DRED = '#b42318', mk = function (f, rg, bg, bold) { const b = SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(f).setRanges(rg).setFontColor(DRED); if (bg) b.setBackground(bg); if (bold) b.setBold(true); return b.build(); };
  // bỏ quy tắc cảnh báo cũ do VALA gắn (nhận biết qua màu) rồi gắn lại
  const keep = sh.getConditionalFormatRules().filter(function (r) { const bc = r.getBooleanCondition(); return !(bc && bc.getFontColorObject && bc.getFontColorObject() && String(bc.getFontColorObject().asRgbColor().asHexString()).toLowerCase() === DRED); });
  const title = String(sh.getRange('A2').getValue());
  if (/^DOANH THU .* NGÀY/i.test(title)) { // sheet TỔNG HỢP
    const last = sh.getLastRow(); let tot = 0; for (let r = 5; r <= last; r++) if (/TỔNG/i.test(String(sh.getRange(r, 1).getValue()))) { tot = r; break; }
    if (!tot) return false;
    const rg = sh.getRange(5, 3, tot - 5, 3);
    sh.setConditionalFormatRules(keep.concat([
      mk('=AND($C$2<>"",$C$2<=TODAY(),C5="")', [rg], RED),
      mk('=AND($C5<>"",$D5<>"",$D5>$C5)', [sh.getRange(5, 1, tot - 5, 5)], RED, true),
      mk('=OR(C5<0)', [rg], RED, true)
    ]));
    return true;
  }
  if (!/THEO DÕI DOANH THU/i.test(title)) return false;
  // tìm vùng ngày (cột B) và dòng TỔNG
  const vals = sh.getRange(1, 1, Math.min(sh.getLastRow(), 60), 2).getValues(); let r0 = 0, r1 = 0, tot = 0;
  vals.forEach(function (v, i) { if (v[1] instanceof Date) { if (!r0) r0 = i + 1; r1 = i + 1; } if (/^TỔNG/i.test(String(v[0])) && i + 1 > r1) tot = tot || i + 1; });
  if (!r0) return false;
  const n = r1 - r0 + 1, R = function (c1, nc) { return sh.getRange(r0, c1, n, nc || 1); }, a = '$C$' + r0 + ':$C$' + r1, B = '$B' + r0, C = '$C' + r0, D = '$D' + r0;
  const rules = [
    mk('=AND(' + C + '<>"",' + D + '<>"",' + D + '>' + C + ')', [R(1, 5)], RED, true),                       // CK lớn hơn doanh thu → tiền mặt âm
    mk('=AND(' + B + '<>"",' + B + '<TODAY(),' + C + '="")', [R(3)], RED),                                     // ngày đã qua chưa điền doanh thu
    mk('=AND(' + B + '<>"",' + B + '<TODAY(),N(' + C + ')>0,' + D + '="")', [R(4)], RED),                     // có doanh thu, chưa có chuyển khoản
    mk('=AND(' + C + '<>"",COUNT(' + a + ')>=5,OR(' + C + '>2*AVERAGE(' + a + '),' + C + '<0.5*AVERAGE(' + a + ')))', [R(3)], RED, true), // doanh thu bất thường
    mk('=OR(N(' + C + ')<0,N(' + D + ')<0)', [R(3, 2)], RED, true),                                           // số âm
    mk('=AND(' + B + '<>"",OR(COUNTIF($B$' + r0 + ':$B$' + r1 + ',' + B + ')>1,MONTH(' + B + ')<>MONTH($B$' + r0 + ')))', [R(2)], RED, true) // ngày trùng / sai tháng
  ];
  if (tot) { // dòng TỔNG và dòng 3 phải bằng tổng thật của cả tháng
    const tr = [sh.getRange(tot, 3, 1, 3)]; if (r0 > 3) tr.push(sh.getRange(3, 3, 1, 3));
    rules.push(mk('=ROUND(N(C' + tot + '),0)<>ROUND(SUM(C$' + r0 + ':C$' + r1 + '),0)', [sh.getRange(tot, 3, 1, 3)], RED, true));
    if (r0 > 3) rules.push(mk('=ROUND(N(C3),0)<>ROUND(SUM(C$' + r0 + ':C$' + r1 + '),0)', [sh.getRange(3, 3, 1, 3)], RED, true));
  }
  sh.setConditionalFormatRules(keep.concat(rules));
  // cột I: ghi lý do cảnh báo
  const I = 9; sh.getRange(r0 - 1, I).setValue('⚠ CẢNH BÁO').setFontWeight('bold').setFontColor(DRED);
  const fs = []; for (let r = r0; r <= r1; r++) fs.push(['=IF($B' + r + '="","",TEXTJOIN(" · ",TRUE,IF(AND($C' + r + '<>"",$D' + r + '<>"",$D' + r + '>$C' + r + '),"CK lớn hơn doanh thu",""),IF(AND($B' + r + '<TODAY(),$C' + r + '=""),"Chưa điền doanh thu",""),IF(AND($B' + r + '<TODAY(),N($C' + r + ')>0,$D' + r + '=""),"Chưa có chuyển khoản",""),IF(AND($C' + r + '<>"",COUNT(' + a + ')>=5,OR($C' + r + '>2*AVERAGE(' + a + '),$C' + r + '<0.5*AVERAGE(' + a + '))),"Doanh thu bất thường",""),IF(OR(N($C' + r + ')<0,N($D' + r + ')<0),"Số âm","")))']);
  sh.getRange(r0, I, n, 1).setFormulas(fs).setFontColor(DRED).setFontWeight('bold');
  if (tot) sh.getRange(tot, I).setFormula('=IF(OR(ROUND(N(C' + tot + '),0)<>ROUND(SUM(C' + r0 + ':C' + r1 + '),0),ROUND(N(D' + tot + '),0)<>ROUND(SUM(D' + r0 + ':D' + r1 + '),0)),"Dòng TỔNG không cộng đủ cả tháng – kiểm tra công thức","")').setFontColor(DRED).setFontWeight('bold');
  sh.setColumnWidth(I, 260);
  return true;
}
