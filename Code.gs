// วาง SHEET_ID ของไฟล์ Google Sheets DB_MSci_ProjectGoalPlus_2570 แทนที่ข้อความด้านล่าง
const SHEET_ID = '1Aecfsunc0VicgVkuJV_UO_8m3f9LYsba';

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('M-Sci Project Goal+ | ระบบบริหารแผนงาน โครงการ และตัวชี้วัด คณะวิทยาการจัดการ')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getAllDatabaseState() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const readSheet = (sheetName) => {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() < 2) return [];
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    return data.slice(1).map(row => {
      const obj = {};
      headers.forEach((h, i) => {
        obj[h] = row[i];
      });
      if (obj.activitiesJson) {
        try {
          obj.activities = JSON.parse(obj.activitiesJson);
        } catch (err) {
          obj.activities = [];
        }
      }
      if (obj.budget !== undefined && obj.budget !== '') obj.budget = Number(obj.budget);
      if (obj.amount !== undefined && obj.amount !== '') obj.amount = Number(obj.amount);
      if (obj.achievementPct !== undefined && obj.achievementPct !== '') obj.achievementPct = Number(obj.achievementPct);
      if (obj.budgetUsed !== undefined && obj.budgetUsed !== '') obj.budgetUsed = Number(obj.budgetUsed);
      if (obj.isContinuation !== undefined) {
        obj.isContinuation = (obj.isContinuation === true || String(obj.isContinuation).toLowerCase() === 'true' || obj.isContinuation === 'ใช่');
      }
      return obj;
    });
  };

  return {
    projects: readSheet('Projects'),
    disbursements: readSheet('Disbursements'),
    quarterlyReports: readSheet('Quarterly_Reports'),
    users: readSheet('Users')
  };
}

function syncFullDatabaseState(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const writeSheet = (sheetName, headers, rowsArray) => {
      let sheet = ss.getSheetByName(sheetName);
      if (!sheet) sheet = ss.insertSheet(sheetName);
      sheet.clearContents();
      sheet.appendRow(headers);
      if (rowsArray && rowsArray.length > 0) {
        const matrix = rowsArray.map(item => headers.map(h => {
          if (h === 'activitiesJson') return JSON.stringify(item.activities || []);
          return item[h] !== undefined && item[h] !== null ? item[h] : '';
        }));
        sheet.getRange(2, 1, matrix.length, headers.length).setValues(matrix);
      }
    };

    if (payload.projects) {
      writeSheet('Projects', [
        'code', 'title', 'lead', 'unit', 'memoNo', 'budget', 'yymm',
        'krCode', 'approvalStatus', 'requestDate', 'approvedDate', 'activitiesJson'
      ], payload.projects);
    }

    if (payload.disbursements) {
      writeSheet('Disbursements', [
        'id', 'projectCode', 'type', 'status', 'activity', 'formCode', 'amount', 'date'
      ], payload.disbursements);
    }

    if (payload.quarterlyReports) {
      writeSheet('Quarterly_Reports', [
        'id', 'projectCode', 'quarter', 'isContinuation', 'achievementPct',
        'status', 'budgetUsed', 'issues', 'who', 'what', 'why', 'how',
        'when', 'where', 'targetGroup', 'evidenceUrl', 'evidenceFiles'
      ], payload.quarterlyReports);
    }

    if (payload.users) {
      writeSheet('Users', [
        'id', 'username', 'enName', 'name', 'position', 'roleKey', 'email', 'note'
      ], payload.users);
    }

    return { ok: true, updatedAt: new Date().toISOString() };
  } finally {
    lock.releaseLock();
  }
}
