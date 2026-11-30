/**
 * Mei Piano – máy chủ đồng bộ thư viện bài (Google Apps Script).
 * Triển khai: Deploy → New deployment → Web app → Execute as: Me, Who has access: Anyone.
 * Lần chạy đầu tự tạo bảng tính "Mei Piano – thư viện bài" trong Google Drive của bạn.
 */
const SHEET = 'songs';

function sh_() {
  const p = PropertiesService.getScriptProperties();
  let ss = null;
  const id = p.getProperty('SSID');
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) { ss = SpreadsheetApp.create('Mei Piano – thư viện bài'); p.setProperty('SSID', ss.getId()); }
  let s = ss.getSheetByName(SHEET);
  if (!s) { s = ss.getSheets()[0]; s.setName(SHEET); }
  if (s.getLastRow() === 0) s.getRange(1, 1, 1, 4).setValues([['id', 'updated', 'deleted', 'json']]);
  return s;
}
function rows_(s) { const n = s.getLastRow(); return n < 2 ? [] : s.getRange(2, 1, n - 1, 4).getValues(); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet() {
  const songs = rows_(sh_()).filter(r => r[0]).map(r => {
    let song = null;
    if (!r[2]) { try { song = JSON.parse(r[3] || 'null'); } catch (e) {} }
    return { id: String(r[0]), updated: +r[1] || 0, deleted: !!r[2], song };
  });
  return out_({ ok: true, songs });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const b = JSON.parse(e.postData.contents || '{}');
    const s = sh_();
    const idx = {};
    rows_(s).forEach((r, i) => { idx[String(r[0])] = i + 2; });
    const write = (row) => {
      const r = idx[row[0]];
      if (r) {
        if ((+s.getRange(r, 2).getValue() || 0) > row[1]) return; // bản trên máy chủ mới hơn
        s.getRange(r, 1, 1, 4).setValues([row]);
      } else { s.appendRow(row); idx[row[0]] = s.getLastRow(); }
    };
    for (const it of (b.put || [])) {
      let j = JSON.stringify(it.song || {});
      if (j.length > 49000) j = JSON.stringify(Object.assign({}, it.song, { pics: [] }));
      write([String(it.id), +it.updated || Date.now(), '', j]);
    }
    for (const it of (b.del || [])) write([String(it.id), +it.updated || Date.now(), 1, '']);
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally { lock.releaseLock(); }
}
