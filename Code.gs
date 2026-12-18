/**
 * Google Apps Script — ระบบ P4P (รพ.ศรีสังวรสุโขทัย)
 * ไฟล์นี้เก็บไว้ใน GitHub เพื่ออ้างอิง/เวอร์ชัน — ตัวจริงต้องวางในโปรเจกต์ Apps Script
 * ที่ผูกกับชีต แล้ว Deploy เป็น Web app (/exec) ให้ได้ URL เดิมที่แอปใช้อยู่:
 *   https://script.google.com/macros/s/AKfycbymOlSYbZnGgVOcCULjKK6dbOrrFCmcsKEBN9vD8qGIPgKGQepFLwFNgH8vQ1Epgt7mZQ/exec
 *
 * การ Deploy:
 *   Deploy → Manage deployments → Edit (ดินสอ) deployment เดิม → Version: New version → Deploy
 *   Execute as: Me | Who has access: Anyone   (อย่าสร้าง deployment ใหม่ ไม่งั้น URL เปลี่ยน)
 *
 * หมายเหตุ:
 *   - doGet  : ใช้ดึงงบรายเดือน (JSONP) ให้หน้าเว็บ index.html — อ่านแท็บ "นับหน่วยย่อย-<เดือน>" ด้วยชื่อ
 *   - doPost : ของเดิมที่หน้าเว็บใช้บันทึก (add_criteria/update_criteria/delete_* ฯลฯ)
 *     ถ้าในโปรเจกต์มี doGet/doPost อยู่แล้ว ให้ "รวม" logic เข้าด้วยกัน อย่าให้ชื่อฟังก์ชันซ้ำ
 */

var P4P_SPREADSHEET_ID = '1N-zsUJruW7F50CoUElf0YeFg9cVA2TU4ORFjpyljPJo';
var SNAPSHOT_SHEET = 'ประวัติ P4P'; // แท็บเก็บสแน็ปช็อตรายเดือน (ปิดงวด) — สร้างให้อัตโนมัติถ้ายังไม่มี
var BUDGET_LOG_SHEET = 'ประวัติบันทึกวงเงิน'; // แท็บ log วงเงินรายเดือน (ปุ่ม "บันทึกชีต") — สร้างให้อัตโนมัติถ้ายังไม่มี

/**
 * doGet — รองรับ action=get_month_budget (JSONP)
 * เรียกจากหน้าเว็บ: {EXEC_URL}?action=get_month_budget&month=<เดือนไทย>&callback=<fn>
 * คืนค่า: callbackFn({ ok:true, name:"นับหน่วยย่อย-<เดือน>", rows:[[...],[...]] })
 */
function doGet(e) {
  var cb = (e && e.parameter && e.parameter.callback) ? e.parameter.callback : 'callback';
  var out = { ok: false };
  try {
    if (e.parameter.action === 'get_month_budget') {
      var name = 'นับหน่วยย่อย-' + (e.parameter.month || '');
      var ss = SpreadsheetApp.openById(P4P_SPREADSHEET_ID);
      var sh = ss.getSheetByName(name);
      out = sh
        ? { ok: true, name: name, rows: sh.getDataRange().getValues() }
        : { ok: false, error: 'no_sheet', name: name };
    } else if (e.parameter.action === 'list_snapshots') {
      // รายการงวดที่ปิด/บันทึกไว้ (ไม่ส่ง data ก้อนใหญ่ — เอาแค่สรุป)
      var ss2 = SpreadsheetApp.openById(P4P_SPREADSHEET_ID);
      var sh2 = ss2.getSheetByName(SNAPSHOT_SHEET);
      var list = [];
      if (sh2) {
        var vals = sh2.getDataRange().getValues(); // [periodKey,label,timestamp,summary,data]
        for (var i = 1; i < vals.length; i++) list.push({ periodKey: vals[i][0], label: vals[i][1], timestamp: vals[i][2], summary: vals[i][3] });
      }
      out = { ok: true, snapshots: list };
    } else if (e.parameter.action === 'get_snapshot') {
      // ดึงสแน็ปช็อตเต็ม (รวม data) ของงวดที่ระบุ — ไว้กู้คืน/ดูย้อนหลังข้ามเครื่อง
      var ss3 = SpreadsheetApp.openById(P4P_SPREADSHEET_ID);
      var sh3 = ss3.getSheetByName(SNAPSHOT_SHEET);
      var pk = String(e.parameter.periodKey || '');
      out = { ok: false, error: 'not_found', periodKey: pk };
      if (sh3) {
        var vv = sh3.getDataRange().getValues();
        for (var j = vv.length - 1; j >= 1; j--) { // ล่าสุดก่อน (เผื่อมีซ้ำ)
          if (String(vv[j][0]) === pk) { out = { ok: true, periodKey: pk, label: vv[j][1], timestamp: vv[j][2], summary: vv[j][3], data: vv[j][4] }; break; }
        }
      }
    } else {
      out = { ok: false, error: 'unknown_action' };
    }
  } catch (err) {
    out = { ok: false, error: String(err) };
  }
  return ContentService
    .createTextOutput(cb + '(' + JSON.stringify(out) + ')')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

/**
 * saveMonthSnapshot_ — บันทึกสแน็ปช็อตรายเดือน (ตอนหน้าเว็บ "ปิดงวด")
 * payload: { action:'save_month_snapshot', periodKey, label, timestamp, summary(JSON str), data(JSON str) }
 * เขียนเป็น 1 แถวในแท็บ "ประวัติ P4P" (ถ้าเดือนเดิมมีอยู่แล้ว = เขียนทับแถวนั้น)
 */
function saveMonthSnapshot_(data) {
  var ss = SpreadsheetApp.openById(P4P_SPREADSHEET_ID);
  var sh = ss.getSheetByName(SNAPSHOT_SHEET);
  if (!sh) { sh = ss.insertSheet(SNAPSHOT_SHEET); sh.appendRow(['periodKey', 'label', 'timestamp', 'summary', 'data']); }
  var row = [data.periodKey, data.label || '', data.timestamp || new Date().toLocaleString('th-TH'), data.summary || '', data.data || ''];
  var vals = sh.getDataRange().getValues();
  var found = -1;
  for (var i = 1; i < vals.length; i++) { if (String(vals[i][0]) === String(data.periodKey)) { found = i + 1; break; } }
  if (found > 0) sh.getRange(found, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
  return { ok: true, periodKey: data.periodKey, mode: found > 0 ? 'updated' : 'appended' };
}

/**
 * saveBudgetLog_ — log วงเงินรายเดือน (จากปุ่ม "บันทึกชีต" / pushBudgetToSheet)
 * payload: { action:'save_budget', month, budget8, budget1, budget1Extra, totalBudget, timestamp }
 * ต่อท้ายเป็น 1 แถวในแท็บ "ประวัติบันทึกวงเงิน"
 */
function saveBudgetLog_(data) {
  var ss = SpreadsheetApp.openById(P4P_SPREADSHEET_ID);
  var sh = ss.getSheetByName(BUDGET_LOG_SHEET);
  if (!sh) { sh = ss.insertSheet(BUDGET_LOG_SHEET); sh.appendRow(['timestamp', 'month', 'budget8', 'budget1', 'budget1Extra', 'totalBudget']); }
  sh.appendRow([
    data.timestamp || new Date().toLocaleString('th-TH'),
    data.month || '', data.budget8 || '', data.budget1 || '', data.budget1Extra || '', data.totalBudget || ''
  ]);
  return { ok: true, month: data.month };
}

/* ------------------------------------------------------------------
 * doPost — หน้าเว็บส่ง action มาบันทึกลงชีต
 * ถ้าโปรเจกต์ของคุณมี doPost อยู่แล้ว ให้ "รวม" เคส save_month_snapshot เข้าไป
 * (เรียก saveMonthSnapshot_(data)) อย่าสร้าง doPost ซ้ำสองอัน
 * action อื่นที่หน้าเว็บใช้: add_criteria, update_criteria, delete_criteria,
 *   add_department, delete_department, add_staff ฯลฯ
 * ------------------------------------------------------------------ */
function doPost(e) {
  var data = {};
  try { data = JSON.parse(e.postData.contents); } catch (err) {}
  var out = { ok: false, error: 'unknown_action' };
  try {
    switch (data.action) {
      case 'save_month_snapshot':
        out = saveMonthSnapshot_(data);
        break;
      case 'save_budget':
        out = saveBudgetLog_(data);
        break;
      // case 'update_criteria': ... (โค้ดเดิมของคุณ)
      // case 'add_criteria':    ...
      // case 'add_department':  ...
      // case 'delete_department': ...
    }
  } catch (err) { out = { ok: false, error: String(err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
