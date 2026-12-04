/**
 * Model gry – Pilica Koniecpol: zaplecze aplikacji w arkuszu Google.
 *
 * Instalacja (jednorazowo):
 * 1. W arkuszu „Model gry – baza aplikacji”: Rozszerzenia → Apps Script.
 * 2. Usuń wszystko w edytorze, wklej cały ten plik, zmień KLUCZ poniżej na własne hasło, zapisz (Ctrl+S).
 * 3. Wdróż → Nowe wdrożenie → (koło zębate) Aplikacja internetowa.
 *    Wykonaj jako: Ja. Kto ma dostęp: Każdy. Kliknij Wdróż i zaakceptuj uprawnienia.
 * 4. Skopiuj „Adres URL aplikacji internetowej” i wklej go w aplikacji Model gry → Ustawienia, razem z kluczem.
 *
 * Po zmianie tego kodu: Wdróż → Zarządzaj wdrożeniami → edytuj → Wersja: nowa → Wdróż (adres zostaje ten sam).
 */

const KLUCZ = 'zmien-mnie';            // hasło do odczytu i edycji – ustaw własne
const FOLDER = 'Model gry – materiały'; // folder na Dysku na wgrane klipy i zdjęcia

const TABELE = {
  zachowania: ['id', 'faza', 'koncept', 'rodzaj', 'tresc', 'opis', 'pozycje', 'media', 'kolejnosc', 'zmieniono'],
  koncepty: ['id', 'faza', 'nazwa', 'kolejnosc', 'rodzaj', 'opis', 'media']
};
const ARKUSZE = { zachowania: 'Zachowania', koncepty: 'Koncepty' };

function doGet(e) {
  if (String(e.parameter.key || '') !== KLUCZ) return wynik({ ok: false, error: 'klucz' });
  return wynik({ ok: true, data: czytaj() });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return wynik({ ok: false, error: 'json' }); }
  if (String(req.key || '') !== KLUCZ) return wynik({ ok: false, error: 'klucz' });
  try {
    if (req.action === 'start') return wynik({ ok: true, url: startUpload(req) });
    if (req.action === 'chunk') return wynik(Object.assign({ ok: true }, kawalek(req)));
    if (req.action === 'upload') return wynik({ ok: true, file: wgraj(req) });
  } catch (err) {
    return wynik({ ok: false, error: String(err) });
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    (req.ops || []).forEach(function (op) {
      if (!TABELE[op.table]) return;
      if (op.op === 'upsert') zapisz(op.table, op.row);
      else if (op.op === 'delete') usun(op.table, op.id);
    });
    return wynik({ ok: true, data: czytaj() });
  } catch (err) {
    return wynik({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function arkusz(t) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(ARKUSZE[t]);
  if (!sh) {
    sh = ss.insertSheet(ARKUSZE[t]);
    sh.getRange(1, 1, 1, TABELE[t].length).setValues([TABELE[t]]);
  }
  return sh;
}

function czytaj() {
  const res = {};
  Object.keys(TABELE).forEach(function (t) {
    const v = arkusz(t).getDataRange().getDisplayValues();
    const h = v.shift() || [];
    res[t] = v.filter(function (r) { return r[0] !== ''; }).map(function (r) {
      const o = {};
      h.forEach(function (k, i) { o[k] = r[i]; });
      return o;
    });
  });
  return res;
}

function wiersz(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, 1, last - 1, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) if (ids[i][0] === String(id)) return i + 2;
  return -1;
}

function zapisz(t, row) {
  const sh = arkusz(t), cols = TABELE[t];
  if (t === 'zachowania') row.zmieniono = new Date().toISOString();
  const vals = cols.map(function (c) { return row[c] === undefined || row[c] === null ? '' : String(row[c]); });
  let r = wiersz(sh, row.id);
  if (r < 0) r = sh.getLastRow() + 1;
  const rng = sh.getRange(r, 1, 1, cols.length);
  rng.setNumberFormat('@');
  rng.setValues([vals]);
}

function usun(t, id) {
  const sh = arkusz(t);
  const r = wiersz(sh, id);
  if (r > 0) sh.deleteRow(r);
}

function folder() {
  const it = DriveApp.getFoldersByName(FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER);
}

function wgraj(req) {
  const blob = Utilities.newBlob(Utilities.base64Decode(req.data), req.mime || 'application/octet-stream', req.name || 'plik');
  const f = folder().createFile(blob);
  try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (err) {}
  return { id: f.getId(), name: f.getName(), mime: f.getMimeType() };
}

// Wgrywanie dużych plików w kawałkach (sesja wznawialna Dysku Google)
function startUpload(req) {
  const meta = { name: req.name || 'plik', parents: [folder().getId()] };
  const r = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&fields=id', {
    method: 'post',
    contentType: 'application/json; charset=UTF-8',
    payload: JSON.stringify(meta),
    headers: {
      Authorization: 'Bearer ' + ScriptApp.getOAuthToken(),
      'X-Upload-Content-Type': req.mime || 'application/octet-stream',
      'X-Upload-Content-Length': String(req.size)
    },
    muteHttpExceptions: true
  });
  const h = r.getAllHeaders();
  const loc = h.Location || h.location;
  if (!loc) throw new Error('Dysk ' + r.getResponseCode() + ': ' + r.getContentText().slice(0, 200));
  return loc;
}

function kawalek(req) {
  if (!/^https:\/\/www\.googleapis\.com\/upload\/drive\//.test(String(req.url))) throw new Error('zly adres');
  const bytes = Utilities.base64Decode(req.data);
  const start = Number(req.start), end = start + bytes.length - 1;
  const r = UrlFetchApp.fetch(req.url, {
    method: 'put',
    contentType: 'application/octet-stream',
    payload: bytes,
    headers: { 'Content-Range': 'bytes ' + start + '-' + end + '/' + req.total },
    muteHttpExceptions: true
  });
  const code = r.getResponseCode();
  if (code === 308) return { done: false };
  if (code === 200 || code === 201) {
    const id = JSON.parse(r.getContentText()).id;
    const f = DriveApp.getFileById(id);
    try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (err) {}
    return { done: true, file: { id: id, name: f.getName(), mime: f.getMimeType() } };
  }
  throw new Error('Dysk ' + code + ': ' + r.getContentText().slice(0, 200));
}

function wynik(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
