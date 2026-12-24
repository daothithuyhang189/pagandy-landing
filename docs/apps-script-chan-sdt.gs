// Chặn SĐT: dán hàm này vào Apps Script (cuối file), rồi thêm 3 dòng vào đầu doPost (ngay sau khi đọc dữ liệu đơn, biến chứa đơn là d).
//   if (laSoBiChan_(d.phone)) {
//     return ContentService.createTextOutput(JSON.stringify({chan: true})).setMimeType(ContentService.MimeType.JSON);
//   }
// Tab "SĐT chặn": cột A là các số bị chặn (mỗi ô một số, dạng 09xx hoặc +84 đều được). Không để tab này đứng đầu.
function chuanSdt_(v) {
  var d = String(v || '').replace(/[\s.\-()']/g, '');
  if (d.indexOf('+84') === 0) d = '0' + d.slice(3);
  else if (/^84\d{9}$/.test(d)) d = '0' + d.slice(2);
  else if (/^[1-9]\d{8}$/.test(d)) d = '0' + d; // sheet làm mất số 0 đầu
  return d;
}
function laSoBiChan_(phone) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('SĐT chặn');
  if (!sh || sh.getLastRow() < 1) return false;
  var p = chuanSdt_(phone);
  if (!p) return false;
  var v = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (var i = 0; i < v.length; i++) if (chuanSdt_(v[i][0]) === p) return true;
  return false;
}
