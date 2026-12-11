/**
 * Backend ของระบบโหวตเมนู (Google Sheets + Apps Script)
 * วางโค้ดนี้ใน Extensions > Apps Script ของ Google Sheet แล้ว Deploy เป็น Web app
 * (Execute as: Me, Who has access: Anyone)
 */
const SHEET_NAME = 'votes';
const ADMIN_PIN = ''; // ตั้งรหัสผู้ดูแล (ใช้ตอนลบโหวตรายคน/รีเซ็ต) ปล่อยว่าง = ไม่ตรวจรหัส
const HEADERS = ['id', 'voterName', 'timestamp', 'mainIds', 'appetizerIds', 'dessertIds'];

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.getRange('A:F').setNumberFormat('@'); // เก็บเป็นข้อความล้วน กัน Sheets แปลงวันที่/สูตร
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  return sh;
}

function parseIds_(s) {
  try {
    const v = JSON.parse(s);
    return Array.isArray(v) ? v : [];
  } catch (err) {
    return [];
  }
}

function readVotes_() {
  const sh = getSheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const rows = sh.getRange(2, 1, n, HEADERS.length).getValues();
  return rows
    .filter((r) => r[0])
    .map((r) => ({
      id: String(r[0]),
      voterName: String(r[1]),
      timestamp: String(r[2]),
      mainIds: parseIds_(r[3]),
      appetizerIds: parseIds_(r[4]),
      dessertIds: parseIds_(r[5]),
    }))
    .sort((a, b) => (a.timestamp < b.timestamp ? -1 : a.timestamp > b.timestamp ? 1 : 0));
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ ok: true, votes: readVotes_() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const body = JSON.parse(e.postData.contents);
    const sh = getSheet_();

    if (body.action === 'add') {
      const v = body.vote || {};
      if (!v.id) return json_({ ok: false, error: 'invalid vote' });
      const ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().flat().map(String) : [];
      if (ids.indexOf(String(v.id)) === -1) {
        sh.appendRow([
          String(v.id),
          String(v.voterName || ''),
          String(v.timestamp || new Date().toISOString()),
          JSON.stringify(v.mainIds || []),
          JSON.stringify(v.appetizerIds || []),
          JSON.stringify(v.dessertIds || []),
        ]);
      }
    } else if (body.action === 'delete' || body.action === 'reset') {
      if (ADMIN_PIN && String(body.pin || '') !== ADMIN_PIN) return json_({ ok: false, error: 'unauthorized' });
      if (body.action === 'delete') {
        const last = sh.getLastRow();
        if (last > 1) {
          const ids = sh.getRange(2, 1, last - 1, 1).getValues().flat().map(String);
          const idx = ids.indexOf(String(body.id));
          if (idx !== -1) sh.deleteRow(idx + 2);
        }
      } else if (sh.getLastRow() > 1) {
        sh.deleteRows(2, sh.getLastRow() - 1);
      }
    } else {
      return json_({ ok: false, error: 'unknown action' });
    }

    return json_({ ok: true, votes: readVotes_() });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
