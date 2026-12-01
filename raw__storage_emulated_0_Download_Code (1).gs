/*  LEARN 2WIN CIRCLE — BACKEND (Google Apps Script)
 *  HATUA:
 *  1. Fungua Google Sheet mpya > Extensions > Apps Script > bandika code hii (Code.gs).
 *  2. Project Settings > Script properties, ongeza:
 *       ADMIN_PIN     = PIN yako ya admin (mf. 4821)
 *       WEBHOOK_SECRET = (HIARI) neno la siri kwa kampuni ya malipo ya kuthibitisha malipo kiotomatiki
 *       ANTHROPIC_KEY = (HIARI) inatumika tu kusoma maandishi kwenye picha za notes. Quiz haihitaji AI.
 *  3. Deploy > New deployment > Web app > Execute as: Me > Who has access: Anyone > Deploy.
 *  4. Nakili URL (inaishia /exec) > ibandike kwenye Settings ya app, kisha bonyeza "Share link"
 *     na utume link kwa kila mwanachama. Basi.
 *  Data zote = tabs za Sheet hii. Faili za notes (PDF/picha) = folder "Learn2Win Notes" kwenye Drive.
 */
const PROTECTED = ['paid', 'cfg'];
const COLS = ['members','att','msgs','notes','quiz','paid','cfg','dayq','ev','pays'];
const P = () => PropertiesService.getScriptProperties();
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const sheet = c => {
  if (COLS.indexOf(c) < 0) throw new Error('bad collection');
  const ss = SpreadsheetApp.getActive();
  return ss.getSheetByName(c) || (function(){ const s = ss.insertSheet(c); s.appendRow(['id','json','ts']); return s; })();
};

function doGet(e) {
  try {
    if (e.parameter.action !== 'list') return out({ ok: true, ping: 1 });
    const v = sheet(e.parameter.c).getDataRange().getValues().slice(1);
    return out({ ok: true, rows: v.filter(r => r[0]).map(r => ({ id: String(r[0]), d: JSON.parse(r[1] || '{}') })) });
  } catch (err) { return out({ ok: false, error: String(err) }); }
}

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const b = JSON.parse(e.postData.contents), admin = !!P().getProperty('ADMIN_PIN') && b.pin === P().getProperty('ADMIN_PIN');
    if (b.action === 'auth') return out({ ok: admin });
    if (b.action === 'put' || b.action === 'del') {
      if (PROTECTED.indexOf(b.c) >= 0 && !admin) return out({ ok: false, error: 'pin' });
      if (b.c === 'pays' && !admin && (b.action === 'del' || !b.d || b.d.status !== 'pending')) return out({ ok: false, error: 'pin' }); // kubali/kataa malipo = admin tu
      if (b.c === 'pays' && !admin && b.d && b.d.status === 'pending') {            // hali ya "kubali kiotomatiki"
        const pc = getRow('cfg', 'pay');
        if (pc && pc.d.auto) { b.d.status = 'ok'; b.d.auto = true; credit(b.d.uid, +b.d.amount || 0); }
      }
      const s = sheet(b.c), ids = s.getRange(1, 1, s.getLastRow(), 1).getValues().map(r => String(r[0]));
      const i = ids.indexOf(String(b.id));
      if (b.action === 'del') { if (i > 0) s.deleteRow(i + 1); return out({ ok: true }); }
      const row = [String(b.id), JSON.stringify(b.d), Date.now()];
      if (i > 0) s.getRange(i + 1, 1, 1, 3).setValues([row]); else s.appendRow(row);
      return out({ ok: true });
    }
    if (b.action === 'upload') {
      const it = DriveApp.getFoldersByName('Learn2Win Notes'), f = it.hasNext() ? it.next() : DriveApp.createFolder('Learn2Win Notes');
      const file = f.createFile(Utilities.newBlob(Utilities.base64Decode(b.data), b.mime || 'application/octet-stream', (b.sub || '') + ' - ' + b.name));
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      return out({ ok: true, url: file.getUrl() });
    }
    if (b.action === 'webhook') {   // kampuni ya malipo ikiita hapa, malipo yanakubaliwa yenyewe kwa namba ya muamala
      const sec = P().getProperty('WEBHOOK_SECRET');
      if (!sec || b.secret !== sec) return out({ ok: false, error: 'secret' });
      const v = sheet('pays').getDataRange().getValues();
      for (let i = 1; i < v.length; i++) {
        const d = JSON.parse(v[i][1] || '{}');
        if (d.status === 'pending' && String(d.ref).trim().toLowerCase() === String(b.ref).trim().toLowerCase() && (+b.amount || 0) >= (+d.amount || 0)) {
          d.status = 'ok'; d.auto = true; setRow('pays', v[i][0], d); credit(d.uid, +d.amount || 0);
          return out({ ok: true, matched: true });
        }
      }
      return out({ ok: true, matched: false });
    }
    if (b.action === 'ai') {
      const content = (b.images || []).map(x => ({ type: 'image', source: { type: 'base64', media_type: x.type || 'image/jpeg', data: x.data } }));
      content.push({ type: 'text', text: b.prompt });
      return out(callClaude(content));
    }
    return out({ ok: false, error: 'unknown action' });
  } catch (err) { return out({ ok: false, error: String(err) }); }
  finally { lock.releaseLock(); }
}

function callClaude(content) {
  const r = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-api-key': P().getProperty('ANTHROPIC_KEY') || '', 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({ model: 'claude-sonnet-4-6', max_tokens: 4000, messages: [{ role: 'user', content: content }] })
  });
  const j = JSON.parse(r.getContentText());
  if (!j.content) return { ok: false, error: (j.error && j.error.message) || r.getContentText() };
  return { ok: true, text: j.content.map(c => c.text || '').join('') };
}

function getRow(name, id) {
  const s = sheet(name), v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(id)) return { s: s, i: i + 1, d: JSON.parse(v[i][1] || '{}') };
  return null;
}
function setRow(name, id, d) {
  const r = getRow(name, id), row = [String(id), JSON.stringify(d), Date.now()];
  if (r) r.s.getRange(r.i, 1, 1, 3).setValues([row]); else sheet(name).appendRow(row);
}
function credit(uid, amt) { const r = getRow('paid', uid); setRow('paid', uid, { amount: (r ? +r.d.amount || 0 : 0) + amt }); }
