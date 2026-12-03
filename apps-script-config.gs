/**
 * Training Monitor – Config store (ทางเลือก: ให้การแก้ไขของ Admin เห็นตรงกันทุกเครื่อง)
 * 1) สร้าง Google Sheet เปล่า 1 ไฟล์ (เช่น "TrainingMonitorConfig") แชร์แบบ Anyone with the link = Viewer
 * 2) Extensions > Apps Script วางโค้ดนี้ แล้วแก้ CONFIG_SHEET_ID เป็นรหัสไฟล์ข้างต้น
 * 3) Deploy > New deployment > Web app > Execute as: Me / Who has access: Anyone > คัดลอก URL
 * 4) ในไฟล์ HTML ทั้ง 3 หน้า แก้ data-gas-url="<URL ที่ได้>" และ data-config-sheet-id="<CONFIG_SHEET_ID>"
 */
var CONFIG_SHEET_ID = 'วางรหัส Google Sheet ตรงนี้';
var TAB = 'DashboardConfig';

function doPost(e) {
  var course = String(e.parameter.course || '');
  var json = String(e.parameter.json || '');
  if (!course || !json) return ContentService.createTextOutput('bad request');
  JSON.parse(json); // ตรวจรูปแบบ
  var ss = SpreadsheetApp.openById(CONFIG_SHEET_ID);
  var sh = ss.getSheetByName(TAB) || ss.insertSheet(TAB);
  var last = sh.getLastRow();
  var row = 0;
  if (last > 0) {
    var keys = sh.getRange(1, 1, last, 1).getValues();
    for (var i = 0; i < keys.length; i++) if (keys[i][0] === course) { row = i + 1; break; }
  }
  if (!row) row = last + 1;
  sh.getRange(row, 1, 1, 3).setValues([[course, json, new Date()]]);
  return ContentService.createTextOutput('ok');
}
function doGet() { return ContentService.createTextOutput('Training Monitor config service'); }
