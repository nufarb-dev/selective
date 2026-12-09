/**
 * איסוף הרשמות "ותיקי המקצוע" לגיליון Google
 * ------------------------------------------------------------
 * הוראות התקנה (פעם אחת, כ-5 דקות):
 * 1. ליצור גיליון Google חדש, למשל "הרשמות ותיקים — כנס 2027".
 * 2. בתפריט: הרחבות → Apps Script. למחוק את מה שיש ולהדביק את כל הקובץ הזה.
 * 3. למלא למטה את REGISTRATION_CODES (אותו קוד כמו בעמוד vatikim.html).
 * 4. לשמור, ואז: פריסה (Deploy) → פריסה חדשה → סוג: Web app
 *      Execute as: Me    |    Who has access: Anyone
 * 5. להעתיק את כתובת ה-Web app ולהדביק אותה ב-SUBMIT_URL בקובץ vatikim.html.
 *
 * הסקריפט בודק את הקוד שוב בצד השרת, כך שגם מי שיעקוף את העמוד
 * לא יוכל להירשם בלי קוד תקין.
 */

const REGISTRATION_CODES = [];   // ← אותו קוד/קודים כמו בעמוד, לדוגמה ['VATIK2027']
const SHEET_NAME = 'הרשמות';

const COLUMNS = [
  ['submitted_at', 'תאריך הרשמה'],
  ['first_name', 'שם פרטי'],
  ['last_name', 'שם משפחה'],
  ['id_number', 'ת״ז'],
  ['phone', 'טלפון'],
  ['email', 'דוא״ל'],
  ['license_number', 'מס׳ רישיון'],
  ['professional_status', 'מעמד מקצועי'],
  ['specialization_year', 'שנת מומחיות'],
  ['workplace', 'מקום עבודה'],
  ['days', 'ימי השתתפות'],
  ['lodging', 'לינה'],
  ['roommate', 'שותף/ה לחדר'],
  ['diet', 'תזונה'],
  ['accessibility', 'נגישות'],
  ['notes', 'הערות'],
  ['registration_code', 'קוד'],
];

function doPost(e) {
  const p = (e && e.parameter) || {};
  const norm = s => String(s || '').trim().toUpperCase().replace(/\s+/g, '');
  const valid = REGISTRATION_CODES.map(norm).filter(String);
  if (!valid.includes(norm(p.registration_code))) {
    return ContentService.createTextOutput('invalid code');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(COLUMNS.map(c => c[1]));
      sh.setFrozenRows(1);
      sh.setRightToLeft(true);
      sh.getRange(1, 1, 1, COLUMNS.length).setFontWeight('bold');
    }
    // "'" prefix keeps leading zeros in ID / phone numbers
    sh.appendRow(COLUMNS.map(([key]) => {
      const v = p[key] || '';
      return (key === 'id_number' || key === 'phone') && v ? "'" + v : v;
    }));
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput('ok');
}
