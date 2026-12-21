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
var ALLOC_HISTORY_SHEET = 'ยอดจัดสรรรายคน (ประวัติ)'; // แท็บเก็บยอดจัดสรรรายคนทุกเดือนแบบถาวร (ตอนปิดงวด) — เรียกดู/ค้นในชีตได้ตลอด
var SUMMARY_SHEET = 'สรุปวงเงินรายเดือน'; // แท็บสรุปวงเงิน 1 บรรทัด/เดือน (ตอนปิดงวด) — อัปเดตทับงวดเดิมถ้าปิดซ้ำ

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

/**
 * appendAllocationHistory_ — เก็บ "ยอดจัดสรรรายคน" ของงวดหนึ่งลงแท็บถาวร (ตอนปิดงวด)
 * payload: { action:'append_allocation_history', periodKey, period, rows (JSON ของ array อ็อบเจกต์) }
 * ถ้าปิดงวดซ้ำ จะลบแถวเดิมของงวดนั้นก่อนแล้วเขียนใหม่ (กันซ้ำ)
 */
function appendAllocationHistory_(data) {
  var ss = SpreadsheetApp.openById(P4P_SPREADSHEET_ID);
  var sh = ss.getSheetByName(ALLOC_HISTORY_SHEET);
  var cols = ['periodKey', 'เดือน', 'ลำดับ', 'หน่วยงาน', 'รหัสเงินเดือน', 'ชื่อ-สกุล', 'ตำแหน่ง', 'ค่าตัว(เดิม)', 'วันลา', 'ประกันขั้นต่ำ', 'แต้มที่ได้', 'แต้มเกินขั้นต่ำ', 'จัดสรร 8%', '1%', 'รวมรับสุทธิ', 'หมายเหตุ', 'บันทึกเมื่อ'];
  if (!sh) { sh = ss.insertSheet(ALLOC_HISTORY_SHEET); sh.appendRow(cols); }
  var periodKey = String(data.periodKey || '');
  var rows = [];
  try { rows = JSON.parse(data.rows || '[]'); } catch (err) { rows = []; }
  // ลบแถวเดิมของงวดนี้ (เผื่อปิดงวดซ้ำ) — ไล่จากล่างขึ้นบน
  var vals = sh.getDataRange().getValues();
  for (var i = vals.length - 1; i >= 1; i--) { if (String(vals[i][0]) === periodKey) sh.deleteRow(i + 1); }
  var ts = new Date().toLocaleString('th-TH');
  var out = rows.map(function (r) {
    return [periodKey, data.period || '', r['ลำดับ'], r['หน่วยงาน'], r['รหัสเงินเดือน'], r['ชื่อ-สกุล'], r['ตำแหน่ง'],
      r['ค่าตัว(เดิม)'], r['วันลา'], r['ประกันขั้นต่ำ'], r['แต้มที่ได้'], r['แต้มเกินขั้นต่ำ'], r['จัดสรร 8%'], r['1%'], r['รวมรับสุทธิ'], r['หมายเหตุ'], ts];
  });
  if (out.length) sh.getRange(sh.getLastRow() + 1, 1, out.length, cols.length).setValues(out);
  return { ok: true, periodKey: periodKey, count: out.length };
}

/**
 * saveBudgetSummary_ — สรุปวงเงินของงวดหนึ่ง 1 บรรทัด ลงแท็บ "สรุปวงเงินรายเดือน"
 * payload: { action:'save_budget_summary', periodKey, period, budget8, budget1, budget1Extra, totalBudget, allocated, remaining, staffCount, unitCount, timestamp }
 * มีงวดเดิมอยู่แล้ว = อัปเดตแถวนั้น (1 บรรทัด/เดือน), ไม่มี = เพิ่มใหม่
 */
function saveBudgetSummary_(data) {
  var ss = SpreadsheetApp.openById(P4P_SPREADSHEET_ID);
  var sh = ss.getSheetByName(SUMMARY_SHEET);
  var cols = ['periodKey', 'เดือน', 'วงเงิน 8%', 'วงเงิน 1%', '1% (เพิ่มเติม)', 'วงเงินรวม', 'จัดสรรไปแล้ว', 'คงเหลือ', 'จำนวนเจ้าหน้าที่', 'จำนวนหน่วย', 'บันทึกเมื่อ'];
  if (!sh) { sh = ss.insertSheet(SUMMARY_SHEET); sh.appendRow(cols); }
  var periodKey = String(data.periodKey || '');
  var row = [periodKey, data.period || '', data.budget8 || '', data.budget1 || '', data.budget1Extra || '', data.totalBudget || '', data.allocated || '', data.remaining || '', data.staffCount || '', data.unitCount || '', data.timestamp || new Date().toLocaleString('th-TH')];
  var vals = sh.getDataRange().getValues();
  var found = -1;
  for (var i = 1; i < vals.length; i++) { if (String(vals[i][0]) === periodKey) { found = i + 1; break; } }
  if (found > 0) sh.getRange(found, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
  return { ok: true, periodKey: periodKey, mode: found > 0 ? 'updated' : 'appended' };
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
      case 'append_allocation_history':
        out = appendAllocationHistory_(data);
        break;
      case 'save_budget_summary':
        out = saveBudgetSummary_(data);
        break;
      // case 'update_criteria': ... (โค้ดเดิมของคุณ)
      // case 'add_criteria':    ...
      // case 'add_department':  ...
      // case 'delete_department': ...
    }
  } catch (err) { out = { ok: false, error: String(err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
