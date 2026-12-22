/**
 * Google Apps Script backend for the "Is Furkan online?" comment section.
 *
 * SETUP (one time, about 5 minutes):
 * 1. Go to https://sheets.new and create a new Google Sheet.
 * 2. In the sheet: Extensions > Apps Script. Delete everything there,
 *    paste this whole file, and press Ctrl+S.
 * 3. Click Deploy > New deployment. Choose type "Web app".
 *    - Execute as: Me
 *    - Who has access: Anyone
 *    Then Deploy and authorize when Google asks.
 * 4. Copy the "Web app" URL (it ends with /exec).
 * 5. Send that URL to Vibe so it can be wired into the page,
 *    or paste it into the SCRIPT_URL constant at the top of
 *    availability/index.html yourself.
 *
 * Comments are stored in the sheet, profanity is filtered here too,
 * and only the newest 100 comments are returned.
 */

const SHEET_NAME = 'comments';

// English + German profanity. Normalization defeats l33t-speak
// (f@kk0r -> fackor) and repeated letters (suuuck -> suck).
const BAD_WORDS = [
  'fuck','fuk','fck','shit','shyt','bitch','biatch','asshole','arsehole','arse','bastard',
  'dick','cock','cunt','piss','prick','wanker','slut','whore','douche','tits','bollocks',
  'nigger','nigga','faggot','fag','retard','spastic',
  'scheisse','scheiße','arsch','arschloch','hurensohn','wichser','fotze','kackbratze',
  'missgeburt','fresse','huren'
];

function doGet(e) {
  return json({ ok: true, comments: listComments() });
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
    getSheet().appendRow([new Date(), name, message]);
    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: 'Could not save comment' });
  }
}

function listComments() {
  const rows = getSheet().getDataRange().getValues();
  rows.shift(); // drop header row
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
