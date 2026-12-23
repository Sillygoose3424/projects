/**
 * Google Apps Script backend for the "Is Furkan online?" comment section.
 * Deploy once as a Web app (Execute as: Me, Access: Anyone) and put the
 * /exec URL into SCRIPT_URL in availability/index.html.
 *
 * Stores comments in the sheet, filters profanity, applies light anti-spam.
 */

const SHEET_NAME = 'comments';
const MIN_SECONDS_BETWEEN = 8;

const BAD_WORDS = [
  'fuck','fuk','fck','shit','shyt','bitch','biatch','asshole','arsehole','arse','bastard',
  'dick','cock','cunt','piss','prick','wanker','slut','whore','douche','tits','bollocks',
  'nigger','nigga','faggot','fag','retard','spastic',
  'scheisse','arsch','arschloch','hurensohn','wichser','fotze','kackbratze',
  'missgeburt','fresse','huren'
];

function doGet(e) {
  return json(listComments());
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const name = sanitize(String(data.name || ''), 30) || 'Anonymous';
    const message = sanitize(String(data.message || ''), 500);
    if (!message) return json({ ok: false, error: 'Empty message' });
    if (containsProfanity(name) || containsProfanity(message)) {
      return json({ ok: false, error: 'Message contains a blocked word' });
    }
    const sheet = getSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      const last = new Date(sheet.getRange(lastRow, 1).getValue()).getTime();
      if (Date.now() - last < MIN_SECONDS_BETWEEN * 1000) {
        return json({ ok: false, error: 'Too fast, wait a few seconds' });
      }
    }
    sheet.appendRow([new Date(), name, message]);
    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: 'Could not save comment' });
  }
}

function listComments() {
  const rows = getSheet().getDataRange().getValues();
  rows.shift();
  return rows
    .filter(r => r[1] || r[2])
    .map(r => ({ date: new Date(r[0]).toISOString(), name: String(r[1]), message: String(r[2]) }))
    .reverse()
    .slice(0, 100);
}

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(['date', 'name', 'message']);
  }
  return sheet;
}

function sanitize(text, max) {
  return text.replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max);
}

function normalize(word) {
  return word.toLowerCase()
    .replace(/@/g, 'a').replace(/4/g, 'a')
    .replace(/0/g, 'o')
    .replace(/[1!|]/g, 'i')
    .replace(/3/g, 'e')
    .replace(/[$5]/g, 's')
    .replace(/7/g, 't')
    .replace(/(.)\1{2,}/g, '$1')
    .replace(/[^a-zäöüß]/g, '');
}

function containsProfanity(text) {
  return text.split(/[\s,.!?;:]+/).some(w => {
    const n = normalize(w);
    return n.length > 1 && BAD_WORDS.some(b => n.includes(b) || (b.length >= 5 && levenshtein(n, b) <= 1));
  });
}

function levenshtein(a, b) {
  const m = a.length, n = b.length;
  if (Math.abs(m - n) > 2) return 99;
  const dp = Array.from({ length: m + 1 }, (_, i) => [i, ...Array(n).fill(0)]);
  for (let j = 0; j <= n; j++) dp[0][j] = j;
  for (let i = 1; i <= m; i++)
    for (let j = 1; j <= n; j++)
      dp[i][j] = Math.min(dp[i-1][j] + 1, dp[i][j-1] + 1, dp[i-1][j-1] + (a[i-1] === b[j-1] ? 0 : 1));
  return dp[m][n];
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
