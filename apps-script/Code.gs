// =============================================================
//  AI 시켜놓고 커피 — Google Apps Script 백엔드
//  · 이 스크립트는 "시트에 바인딩된 상태"로 동작합니다.
//    (Google Sheets → 확장 프로그램 → Apps Script로 생성)
//  · 시트와 컬럼은 첫 실행 시 자동 생성됩니다.
// =============================================================

const MEMBERS_SHEET      = 'Members';
const AVAILABILITY_SHEET = 'Availability';
const DATE_KEYS          = ['mon', 'tue', 'wed'];
const DEFAULT_MEMBERS    = ['이상용', '정성민', '황세원', '박건희', '손민지'];

// ── 진입점 ───────────────────────────────────────────────────
function doGet(e) {
  try {
    const action = e.parameter.action;
    const weekId = e.parameter.weekId;
    if (action === 'load') return jsonResponse(loadData(weekId));
    return jsonResponse({ success: false, error: 'Unknown action' });
  } catch (err) {
    return jsonResponse({ success: false, error: err.toString() });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const action = body.action;
    if (action === 'save')        return jsonResponse(saveSubmission(body));
    if (action === 'saveMembers') return jsonResponse(saveMembers(body));
    return jsonResponse({ success: false, error: 'Unknown action' });
  } catch (err) {
    return jsonResponse({ success: false, error: err.toString() });
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── 시트 헬퍼 ────────────────────────────────────────────────
function getSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (name === MEMBERS_SHEET) {
      sheet.getRange(1, 1).setValue('memberName').setFontWeight('bold');
      DEFAULT_MEMBERS.forEach((m, i) => sheet.getRange(i + 2, 1).setValue(m));
    } else if (name === AVAILABILITY_SHEET) {
      sheet.getRange(1, 1, 1, 7)
        .setValues([['weekId', 'memberName', 'mon', 'tue', 'wed', 'unavailable', 'updatedAt']])
        .setFontWeight('bold');
    }
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// ── 데이터 로드 ──────────────────────────────────────────────
function loadData(weekId) {
  const membersSheet = getSheet(MEMBERS_SHEET);
  const availSheet   = getSheet(AVAILABILITY_SHEET);

  const memberLastRow = membersSheet.getLastRow();
  const members = memberLastRow > 1
    ? membersSheet.getRange(2, 1, memberLastRow - 1, 1).getValues()
        .map(r => r[0]).filter(v => v && v.toString().trim())
    : [];

  const availability = {};
  const submittedMembers = {};
  DATE_KEYS.forEach(k => availability[k] = {});

  const lastRow = availSheet.getLastRow();
  if (lastRow > 1) {
    const data = availSheet.getRange(2, 1, lastRow - 1, 7).getValues();
    data.forEach(row => {
      const [rowWeekId, memberName, mon, tue, wed, unavailable] = row;
      if (rowWeekId !== weekId || !memberName) return;
      submittedMembers[memberName] = true;
      if (unavailable) return;
      if (mon) availability.mon[memberName] = true;
      if (tue) availability.tue[memberName] = true;
      if (wed) availability.wed[memberName] = true;
    });
  }

  return { success: true, members, availability, submittedMembers };
}

// ── 참석 제출 ────────────────────────────────────────────────
function saveSubmission(body) {
  const { weekId, memberName, memberDates, isUnavailable } = body;
  if (!weekId || !memberName) return { success: false, error: 'Missing weekId/memberName' };

  const sheet = getSheet(AVAILABILITY_SHEET);
  const dates = memberDates || [];
  const row = [
    weekId,
    memberName,
    dates.indexOf('mon') > -1,
    dates.indexOf('tue') > -1,
    dates.indexOf('wed') > -1,
    !!isUnavailable,
    new Date()
  ];

  const lastRow = sheet.getLastRow();
  let rowIdx = -1;
  if (lastRow > 1) {
    const keys = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (keys[i][0] === weekId && keys[i][1] === memberName) { rowIdx = i + 2; break; }
    }
  }

  if (rowIdx > 0) sheet.getRange(rowIdx, 1, 1, 7).setValues([row]);
  else            sheet.appendRow(row);

  return { success: true };
}

// ── 멤버 목록 저장 ───────────────────────────────────────────
function saveMembers(body) {
  const { members, deletedMember } = body;
  const sheet = getSheet(MEMBERS_SHEET);

  const lastRow = sheet.getLastRow();
  if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, 1).clearContent();
  if (members && members.length) {
    sheet.getRange(2, 1, members.length, 1).setValues(members.map(m => [m]));
  }

  if (deletedMember) {
    const availSheet = getSheet(AVAILABILITY_SHEET);
    const aLastRow = availSheet.getLastRow();
    if (aLastRow > 1) {
      const data = availSheet.getRange(2, 2, aLastRow - 1, 1).getValues();
      for (let i = data.length - 1; i >= 0; i--) {
        if (data[i][0] === deletedMember) availSheet.deleteRow(i + 2);
      }
    }
  }
  return { success: true };
}
