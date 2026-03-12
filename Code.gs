// ============================================================
//  座組帳 - Code.gs
//  Google Apps Script サーバー側処理
// ============================================================

const SS = SpreadsheetApp.getActiveSpreadsheet();
const SH_KOENS   = '公演日程';
const SH_REPLIES = '回答';

// ------------------------------------------------------------
//  Webアプリ エントリーポイント
// ------------------------------------------------------------
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('座組帳')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ------------------------------------------------------------
//  シート初期化
// ------------------------------------------------------------
function initSheets() {
  _getOrCreateSheet(SH_KOENS,   ['id','公演名','日付','曜日','開演時間','会場','備考']);
  _getOrCreateSheet(SH_REPLIES, ['id','公演id','名前','状態','芸種','メモ','更新日時']);
}

function _getOrCreateSheet(name, headers) {
  let sh = SS.getSheetByName(name);
  if (!sh) {
    sh = SS.insertSheet(name);
    sh.appendRow(headers);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length)
      .setBackground('#3d5c36').setFontColor('#f5f0e8').setFontWeight('bold');
  }
  return sh;
}

// ------------------------------------------------------------
//  公演日程
// ------------------------------------------------------------
function getKoens() {
  const sh = SS.getSheetByName(SH_KOENS);
  if (!sh) return [];
  const rows = sh.getDataRange().getValues();
  if (rows.length <= 1) return [];
  return rows.slice(1).filter(r => r[0]).map(r => ({
    id:    r[0],
    name:  r[1],
    date:  r[2] instanceof Date ? Utilities.formatDate(r[2], 'Asia/Tokyo', 'yyyy-MM-dd') : String(r[2]),
    youbi: r[3],
    time:  r[4],
    venue: r[5],
    note:  r[6]
  })).sort((a, b) => a.date.localeCompare(b.date));
}

// 曜日一括登録
// params: { yearMonths:[{year,month},...], dayOfWeek:0-6, name, time, venue, note }
function addKoensByDayOfWeek(params) {
  initSheets();
  const sh = SS.getSheetByName(SH_KOENS);
  const DOW = ['日','月','火','水','木','金','土'];
  const existing = getKoens();
  const added = [];
  params.yearMonths.forEach(function(ym) {
    const daysInMonth = new Date(ym.year, ym.month, 0).getDate();
    for (let d = 1; d <= daysInMonth; d++) {
      const dt = new Date(ym.year, ym.month - 1, d);
      if (dt.getDay() !== parseInt(params.dayOfWeek)) continue;
      const dateStr = Utilities.formatDate(dt, 'Asia/Tokyo', 'yyyy-MM-dd');
      if (existing.find(k => k.date === dateStr)) continue;
      const id = 'k' + dateStr.replace(/-/g, '');
      sh.appendRow([id, params.name || '定例会', dt, DOW[dt.getDay()],
                    params.time || '', params.venue || '', params.note || '']);
      added.push(dateStr);
    }
  });
  return { ok: true, added: added };
}

// 1件追加
function addKoen(params) {
  initSheets();
  const sh = SS.getSheetByName(SH_KOENS);
  const DOW = ['日','月','火','水','木','金','土'];
  const dt = new Date(params.date + 'T00:00:00');
  const id = 'k' + params.date.replace(/-/g, '') + '_' + Date.now();
  sh.appendRow([id, params.name || '定例会', dt, DOW[dt.getDay()],
                params.time || '', params.venue || '', params.note || '']);
  return { ok: true, id: id };
}

// 削除
function deleteKoen(koenId) {
  _deleteRowById(SH_KOENS, koenId);
  const sh = SS.getSheetByName(SH_REPLIES);
  if (!sh) return { ok: true };
  const rows = sh.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (rows[i][1] === koenId) sh.deleteRow(i + 1);
  }
  return { ok: true };
}

// ------------------------------------------------------------
//  回答
// ------------------------------------------------------------
function getReplies() {
  const sh = SS.getSheetByName(SH_REPLIES);
  if (!sh) return [];
  const rows = sh.getDataRange().getValues();
  if (rows.length <= 1) return [];
  return rows.slice(1).filter(r => r[0]).map(r => ({
    id:      r[0],
    koenId:  r[1],
    name:    r[2],
    status:  r[3],
    geishu:  r[4],
    memo:    r[5],
    updated: r[6] instanceof Date ? Utilities.formatDate(r[6], 'Asia/Tokyo', 'MM/dd HH:mm') : ''
  }));
}

// 回答を保存（新規 or 上書き）
function saveReply(params) {
  initSheets();
  const sh = SS.getSheetByName(SH_REPLIES);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][1] === params.koenId && rows[i][2] === params.name) {
      sh.getRange(i + 1, 3, 1, 5).setValues([[
        params.name, params.status, params.geishu || '', params.memo || '', new Date()
      ]]);
      return { ok: true, action: 'updated' };
    }
  }
  const id = 'r' + Date.now();
  sh.appendRow([id, params.koenId, params.name, params.status,
                params.geishu || '', params.memo || '', new Date()]);
  return { ok: true, action: 'created' };
}

// 芸種を更新（番組担当用）
function updateGeishu(params) {
  const sh = SS.getSheetByName(SH_REPLIES);
  if (!sh) return { ok: false };
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][1] === params.koenId && rows[i][2] === params.name) {
      sh.getRange(i + 1, 5).setValue(params.geishu);
      sh.getRange(i + 1, 7).setValue(new Date());
      return { ok: true };
    }
  }
  return { ok: false };
}

// ------------------------------------------------------------
//  番組自動提案
// ------------------------------------------------------------
function generateBangumi(params) {
  const koens   = getKoens().filter(k => params.koenIds.includes(k.id));
  const replies = getReplies();
  const countMap = {};

  const proposals = koens.map(function(koen) {
    const avail = replies.filter(r =>
      r.koenId === koen.id && (r.status === 'ok' || r.status === 'delta')
    );
    if (!avail.length) return { koen: koen, cast: [] };

    const minP  = Math.max(1, parseInt(params.minP) || 3);
    const maxP  = parseInt(params.maxP) || 5;
    const count = Math.min(maxP, Math.max(minP, avail.length > maxP ? maxP : avail.length));

    let pool = avail.slice();
    if (params.countMode === 'equal') {
      pool.sort((a, b) => (countMap[a.name] || 0) - (countMap[b.name] || 0));
    }

    let cast = [];
    if (params.geishuMode === 'equal') {
      const byG = {};
      pool.forEach(p => { const g = p.geishu || 'その他'; (byG[g] = byG[g] || []).push(p); });
      const keys = Object.keys(byG);
      for (let ki = 0; cast.length < count && ki < count + 5; ki++) {
        for (let i = 0; i < keys.length && cast.length < count; i++) {
          const arr = (byG[keys[(ki + i) % keys.length]] || []).filter(p => !cast.includes(p));
          if (arr.length) cast.push(arr[0]);
        }
      }
      pool.forEach(p => { if (cast.length < count && !cast.includes(p)) cast.push(p); });
    } else if (params.geishuMode === 'kodan') {
      cast = pool.filter(p => p.geishu === '講談').concat(pool.filter(p => p.geishu !== '講談')).slice(0, count);
    } else {
      cast = pool.slice(0, count);
    }

    cast.forEach(p => { countMap[p.name] = (countMap[p.name] || 0) + 1; });
    if (params.countMode === 'equal') {
      cast.sort((a, b) => (countMap[a.name] || 0) - (countMap[b.name] || 0));
    }
    return { koen: koen, cast: cast };
  });

  return { ok: true, proposals: proposals };
}

// ------------------------------------------------------------
//  汎用ディスパッチャ（クライアントから呼ぶ）
// ------------------------------------------------------------
function dispatch(action, params) {
  const map = {
    getKoens:            () => getKoens(),
    getReplies:          () => getReplies(),
    addKoen:             () => addKoen(params),
    addKoensByDayOfWeek: () => addKoensByDayOfWeek(params),
    deleteKoen:          () => deleteKoen(params.id),
    saveReply:           () => saveReply(params),
    updateGeishu:        () => updateGeishu(params),
    generateBangumi:     () => generateBangumi(params),
  };
  return (map[action] || (() => ({ ok: false, msg: '不明: ' + action })))();
}

function _deleteRowById(sheetName, id) {
  const sh = SS.getSheetByName(sheetName);
  if (!sh) return;
  const rows = sh.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (rows[i][0] === id) { sh.deleteRow(i + 1); break; }
  }
}
