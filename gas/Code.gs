/**
 * 風之市集遊戲紀錄：雲端同步（v1.0）
 * 綁在試算表「風之市集同步」上。
 * - 「成員」分頁：A 通行碼（8 位數字）、B 名字、C 狀態（寫「停用」就不能用）
 * - 「設定」分頁：網頁自動寫入，每人一列，請不要手動改
 * 部署：網頁應用程式，執行身分＝我，存取權＝所有人
 */
const SS = SpreadsheetApp.getActive();

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return out_({ ok: true, app: '風之市集同步' });
}

function member_(code) {
  if (!/^\d{8}$/.test(code)) return '';
  const v = SS.getSheetByName('成員').getDataRange().getDisplayValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]).trim() === code && String(v[i][2]).trim() !== '停用') return String(v[i][1]).trim();
  }
  return '';
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, error: 'bad' }); }
  const cache = CacheService.getScriptCache();
  const fails = +(cache.get('fails') || 0);
  if (fails >= 10) return out_({ ok: false, error: 'locked' });   // 一直輸錯，暫停 30 分鐘
  const name = member_(String(b.code || ''));
  if (!name) { cache.put('fails', String(fails + 1), 1800); return out_({ ok: false, error: 'auth' }); }

  const sh = SS.getSheetByName('設定');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const rows = sh.getDataRange().getValues();
    let r = -1;
    for (let i = 1; i < rows.length; i++) if (String(rows[i][0]) === name) { r = i; break; }

    if (b.action === 'load') {
      let data = null;
      if (r >= 0) { try { data = JSON.parse(rows[r][1] || 'null'); } catch (x) {} }
      return out_({ ok: true, name: name, data: data, at: r >= 0 ? (+rows[r][2] || 0) : 0 });
    }
    if (b.action === 'save') {
      const s = JSON.stringify(b.data || {});
      if (s.length > 45000) return out_({ ok: false, error: 'big' });
      const at = Date.now();
      const row = [name, s, String(at), new Date()];
      if (r < 0) sh.appendRow(row); else sh.getRange(r + 1, 1, 1, 4).setValues([row]);
      return out_({ ok: true, at: at });
    }
    return out_({ ok: false, error: 'bad' });
  } finally {
    lock.releaseLock();
  }
}
