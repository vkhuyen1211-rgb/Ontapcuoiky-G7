/**
 * Sunny English 7 – nhận tiến độ học sinh và ghi vào Google Sheet.
 * Cách dùng: xem HUONG-DAN.txt (Bước 1).
 */
const CLASSES = ['7A1', '7A3-1', '7A5-2'];   // phải khớp với config.js
const KEY = 'Daiq01GM3C_a0jWBAJ_A';                           // phải khớp với config.js
const SHEET = 'Tiến độ';
const HEAD = ['Mã phiên', 'Lớp', 'Họ và tên', 'Mã học sinh', 'Hoạt động', 'Loại', 'Đã làm', 'Đúng',
              'Tổng số câu', 'Chưa có đáp án', 'Điểm (/10)', 'Thời gian (giây)', 'Chi tiết câu sai', 'Bắt đầu', 'Cập nhật lần cuối'];

/** Chạy hàm này MỘT LẦN để tạo sẵn các trang tính. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone('Asia/Ho_Chi_Minh');
  getSheet_();
  const t = ss.getSheetByName('Tổng hợp') || ss.insertSheet('Tổng hợp');
  t.clear();
  t.getRange('A1').setFormula(
    "=QUERY('Tiến độ'!A2:O,\"select B, C, count(A), sum(G), sum(H), sum(L), max(O) " +
    "where F = 'Bài tập' or F = 'Luyện đề' group by B, C order by B, C " +
    "label B 'Lớp', C 'Họ và tên', count(A) 'Số bài đã làm', sum(G) 'Số câu đã làm', sum(H) 'Số câu đúng', " +
    "sum(L) 'Tổng thời gian (giây)', max(O) 'Lần làm bài gần nhất' format max(O) 'dd/MM/yyyy HH:mm'\",0)");
  t.getRange('H1').setValue('% đúng');
  t.getRange('H2').setFormula('=ARRAYFORMULA(IF(D2:D="","",IF(D2:D=0,"",ROUND(E2:E/D2:D*100,0)&"%")))');
  t.getRange('J1').setFormula(
    "=QUERY('Tiến độ'!A2:O,\"select B, C, max(O) where F = 'Truy cập' group by B, C order by B, C " +
    "label B 'Lớp', C 'Họ và tên', max(O) 'Vào trang gần nhất' format max(O) 'dd/MM/yyyy HH:mm'\",0)");
  t.getRange('A1:H1').setFontWeight('bold').setBackground('#0fb5a6').setFontColor('#ffffff');
  t.getRange('J1:L1').setFontWeight('bold').setBackground('#ffc72c');
  t.setFrozenRows(1);
  t.setColumnWidth(2, 200); t.setColumnWidth(11, 200);
}

function doGet() {
  return ContentService.createTextOutput('Sunny English 7: máy chủ nhận tiến độ đang hoạt động.');
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    const d = JSON.parse(e.postData.contents);
    if (d.key !== KEY) return out_({ ok: false, error: 'sai key' });
    const sh = getSheet_();
    const last = sh.getLastRow();
    const known = last > 1 ? sh.getRange(2, 1, last - 1, 4).getValues() : [];
    const rowOf = {}, nameOf = {};
    known.forEach((r, i) => { rowOf[r[0]] = i + 2; if (!(r[3] in nameOf)) nameOf[r[3]] = r[2]; });
    const add = [];
    (d.items || []).slice(0, 200).forEach(it => {
      if (CLASSES.indexOf(it.cls) < 0 || !it.id || !it.sid) return;
      const name = nameOf[it.sid] || txt_(it.name, 60);   // giữ cách viết tên của lần đăng nhập đầu tiên
      nameOf[it.sid] = name;
      const row = [txt_(it.id, 60), it.cls, name, txt_(it.sid, 100), txt_(it.act, 200), txt_(it.kind, 30),
                   num_(it.done), num_(it.right), num_(it.total), num_(it.pend), num_(it.score), num_(it.sec),
                   txt_(it.note, 900), date_(it.start), date_(it.upd)];
      if (rowOf[it.id]) sh.getRange(rowOf[it.id], 1, 1, row.length).setValues([row]);
      else add.push(row);
    });
    if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, HEAD.length).setValues(add);
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#0fb5a6').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange('N:O').setNumberFormat('dd/MM/yyyy HH:mm:ss');
    sh.setColumnWidth(3, 180); sh.setColumnWidth(5, 380); sh.setColumnWidth(13, 480);
  }
  return sh;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function num_(x) { return (x === null || x === undefined || x === '' || !isFinite(+x)) ? '' : +x; }
function date_(x) { const d = new Date(x); return isNaN(d) ? '' : d; }
/** Cắt độ dài và chặn công thức (=, +, -, @) để học sinh không chèn công thức vào bảng tính. */
function txt_(s, n) {
  s = String(s == null ? '' : s).replace(/[\u0000-\u001f]/g, ' ').slice(0, n);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
