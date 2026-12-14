// Ruh hâli kısa taraması — canlı ders gösterimi için isimsiz yanıt toplama
// Saklanan tek şey: rastgele oturum numarası, soru numarası → yanıt (0-3) ve testin bitip bitmediği.
// Ad, e-posta, IP, cihaz ya da saat bilgisi SAKLANMAZ. Pano oturum numaralarını da görmez.
const SAYFA = 'yanitlar';

function sayfa_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SAYFA);
  if (!s) { s = ss.insertSheet(SAYFA); s.appendRow(['oturum', 'yanitlar', 'bitti']); }
  return s;
}

function doPost(e) {
  const kilit = LockService.getScriptLock();
  kilit.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (typeof d.sid !== 'string' || d.sid.length < 6 || d.sid.length > 64) return cikti_({ ok: false });
    const ans = {};
    for (const k in (d.ans || {})) {
      const n = Number(k), v = Number(d.ans[k]);
      if (Number.isInteger(n) && n >= 1 && n <= 42 && Number.isInteger(v) && v >= 0 && v <= 3) ans[n] = v;
    }
    const s = sayfa_();
    const son = s.getLastRow();
    const idler = son > 1 ? s.getRange(2, 1, son - 1, 1).getValues().map(r => r[0]) : [];
    const satir = [d.sid, JSON.stringify(ans), d.done ? 1 : 0];
    const i = idler.indexOf(d.sid);
    if (i >= 0) s.getRange(i + 2, 1, 1, 3).setValues([satir]); else s.appendRow(satir);
    return cikti_({ ok: true });
  } finally { kilit.releaseLock(); }
}

function doGet() {
  const s = sayfa_();
  const son = s.getLastRow();
  const satirlar = son > 1 ? s.getRange(2, 2, son - 1, 2).getValues() : [];
  return cikti_({ rows: satirlar.map(r => ({ a: JSON.parse(r[0] || '{}'), d: r[1] == 1 })) });
}

function cikti_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
