// Ranking da família da Aula de chunks.
// Projeto do Apps Script ligado à planilha "Ranking Aula de Chunks" (SHEET_ID abaixo)
// e publique como App da Web (Executar como: eu · Quem pode acessar: Qualquer pessoa).
// A planilha guarda uma linha por pessoa e aula; o site soma o XP de cada pessoa.

const SHEET_ID = '1FOLL2X84tewo8H3lfvY-WY2qRtCUwhQJzdb-ThjJiT0';
const SHEET = 'Ranking';

function sheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let s = ss.getSheetByName(SHEET);
  if (!s) {
    s = ss.insertSheet(SHEET);
    s.appendRow(['nome', 'chave', 'aula', 'dia', 'acertos_primeira', 'acertos_depois', 'total', 'xp', 'atualizado', 'emoji']);
  }
  return s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function board_() {
  const v = sheet_().getDataRange().getValues();
  const m = {};
  for (let i = 1; i < v.length; i++) {
    const k = String(v[i][1]);
    if (!m[k]) m[k] = { name: String(v[i][0]), xp: 0, lessons: 0, emoji: '' };
    m[k].xp += Number(v[i][7]) || 0;
    m[k].lessons += 1;
    m[k].name = String(v[i][0]);
    if (v[i][9]) m[k].emoji = String(v[i][9]);
  }
  // emoji mais recente vale para todas as linhas da pessoa
  for (let i = 1; i < v.length; i++) { const k = String(v[i][1]); if (v[i][9]) m[k].emoji = String(v[i][9]); }
  return Object.values(m).sort((a, b) => b.xp - a.xp);
}

function doGet() {
  return json_({ ok: true, board: board_() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    const name = String(d.name || '').trim().slice(0, 30);
    const lesson = String(d.lesson || '').replace(/[^a-z0-9]/gi, '').slice(0, 10);
    if (!name || !lesson) return json_({ ok: false, board: board_() });
    const n = (v, max) => Math.max(0, Math.min(max, Math.round(Number(v) || 0)));
    const row = [name, name.toLowerCase(), lesson, n(d.day, 1000), n(d.firstOk, 50), n(d.retryOk, 50), n(d.total, 50), n(d.xp, 300), new Date(), String(d.emoji || '').slice(0, 8)];
    const s = sheet_();
    const v = s.getDataRange().getValues();
    for (let i = 1; i < v.length; i++) {
      if (String(v[i][1]) === row[1] && String(v[i][2]) === lesson) {
        if (row[7] < (Number(v[i][7]) || 0)) { row[3] = v[i][3]; row[4] = v[i][4]; row[5] = v[i][5]; row[6] = v[i][6]; row[7] = v[i][7]; }
        s.getRange(i + 1, 1, 1, row.length).setValues([row]);
        return json_({ ok: true, board: board_() });
      }
    }
    s.appendRow(row);
    return json_({ ok: true, board: board_() });
  } finally {
    lock.releaseLock();
  }
}
