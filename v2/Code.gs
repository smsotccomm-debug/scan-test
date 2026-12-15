/**
 * 医薬品棚卸し（新版）— Googleスプレッドシートに貼るコード
 *
 * このコードは、スキャン画面（GitHub Pages）から送られた内容を
 * このスプレッドシートに記録し、差異表を作ります。
 * シートは初めて使ったときに自動で作られます。手で作る必要はありません。
 */

// ===== シートの定義 =====
var SHEETS = {
  stores:   ['店舗',       ['店舗名', 'PINハッシュ', '登録日時', '棚番', '期限切迫の月数', '本部の送り先']],
  sessions: ['棚卸',       ['棚卸ID', '店舗名', '棚卸日', '開始日時', '状態', '確定日時', '送信先', '品目数']],
  master:   ['在庫一覧',   ['棚卸ID', 'YJコード', '医薬品名', '需要タイプ名', '単位', '置き場', '在庫数', '単位薬価', 'JANコード', '経過措置期限']],
  counts:   ['記録',       ['ID', '棚卸ID', '店舗名', '日時', '担当', 'YJコード', '医薬品名', '数量', '箱数', '1箱の量', 'バラ', '棚番', '方法', 'コード', '有効期限', 'ロット', 'レシート番号', 'リスト外', '取消']],
  codes:    ['コード学習', ['コード', 'YJコード', '日時']],
  names:    ['品名学習',   ['品名', 'YJコード', '日時']],
  packs:    ['箱の量',     ['キー', '1箱の量', '単位', '日時']],
  keika:    ['経過措置',   ['薬価基準コード', '品名', '経過措置期限', '取込日']]
};
var C = { // 記録シートの列番号（0から）
  id: 0, sess: 1, store: 2, time: 3, staff: 4, yj: 5, name: 6, qty: 7, boxes: 8, pack: 9, loose: 10,
  shelf: 11, method: 12, code: 13, exp: 14, lot: 15, receipt: 16, off: 17, cancel: 18
};
var DEFAULT_NEAR_MONTHS = 6;
var NO_PLACE = /^(入庫歴なし)?$/; // 棚番として扱わない置き場

function sheet_(key) {
  var def = SHEETS[key], ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(def[0]);
  if (!sh) {
    sh = ss.insertSheet(def[0]);
    sh.getRange(1, 1, sh.getMaxRows(), def[1].length).setNumberFormat('@'); // 先頭の0や日付が変わらないよう文字として保存
    sh.getRange(1, 1, 1, def[1].length).setValues([def[1]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
function rows_(key) {
  var sh = sheet_(key), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, SHEETS[key][1].length).getDisplayValues();
}
function append_(key, rows) {
  if (!rows.length) return;
  var sh = sheet_(key), w = SHEETS[key][1].length;
  var start = sh.getLastRow() + 1;
  if (start + rows.length - 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 500);
  var r = sh.getRange(start, 1, rows.length, w);
  r.setNumberFormat('@');
  r.setValues(rows.map(function (x) { return x.slice(0, w).concat(new Array(Math.max(0, w - x.length)).fill('')).map(String); }));
}
function rewrite_(key, rows) {
  var sh = sheet_(key), w = SHEETS[key][1].length, n = sh.getLastRow();
  if (n >= 2) sh.getRange(2, 1, n - 1, w).clearContent();
  append_(key, rows);
}
function now_() { return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss'); }
function today_() { return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd'); }
function hash_(store, pin) {
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, store + ':' + pin, Utilities.Charset.UTF_8);
  return b.map(function (x) { return ('0' + (x & 255).toString(16)).slice(-2); }).join('');
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// ===== 入り口 =====
function doGet() { return out_({ ok: true, app: '医薬品棚卸し（新版）', time: now_() }); }

function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: '送られた内容を読めませんでした' }); }
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    return out_(route_(req));
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

function route_(q) {
  // 店舗名の一覧（スタート画面のプルダウン用。PINは不要、店舗名だけを返します）
  if (q.action === 'stores') return { ok: true, stores: rows_('stores').map(function (r) { return r[0]; }).filter(String) };
  var store = String(q.store || '').trim(), pin = String(q.pin || '').trim();
  if (!store || !pin) throw new Error('店舗名とPINを入れてください');
  if (q.action === 'login') {
    var s = findStore_(store);
    if (!s) return { ok: true, needCreate: true };
    if (s.row[1] !== hash_(store, pin)) throw new Error('PINが違います');
    return { ok: true };
  }
  if (q.action === 'createStore') {
    if (findStore_(store)) throw new Error('この店舗名はすでに登録されています');
    append_('stores', [[store, hash_(store, pin), now_(), '期限切れ\n返品予定\n予製', String(DEFAULT_NEAR_MONTHS), '']]);
    return { ok: true };
  }
  var st = findStore_(store);
  if (!st) throw new Error('店舗が登録されていません');
  if (st.row[1] !== hash_(store, pin)) throw new Error('PINが違います');
  var f = ACTIONS[q.action];
  if (!f) throw new Error('知らない操作です：' + q.action);
  return f(q, st);
}

function findStore_(name) {
  var r = rows_('stores');
  for (var i = 0; i < r.length; i++) if (r[i][0] === name) return { i: i, row: r[i] };
  return null;
}
function storeSettings_(st) {
  return {
    shelves: String(st.row[3] || '').split('\n').map(function (s) { return s.trim(); }).filter(String),
    nearMonths: Number(st.row[4]) || DEFAULT_NEAR_MONTHS,
    mail: String(st.row[5] || '')
  };
}
function setStoreCol_(st, col, value) {
  sheet_('stores').getRange(st.i + 2, col + 1).setNumberFormat('@').setValue(String(value));
  st.row[col] = String(value);
}
// 店舗の今の棚卸（確定していないもので棚卸日がいちばん新しいもの。なければ最後のもの）
// 棚卸日を指定したときは、その棚卸日の棚卸だけを返します（なければ null）
function currentSession_(store, date) {
  var r = rows_('sessions'), open = null, last = null;
  date = String(date || '').trim();
  r.forEach(function (x, i) {
    if (x[1] !== store) return;
    if (date && x[2] !== date) return;
    var o = { i: i, id: x[0], date: x[2], started: x[3], state: x[4], confirmed: x[5], sentTo: x[6] };
    if (!last || o.date >= last.date) last = o;
    if (x[4] !== '確定' && (!open || o.date >= open.date)) open = o;
  });
  return open || last;
}
function needOpen_(sess) {
  if (!sess) throw new Error('この棚卸日の棚卸はまだ始まっていません。設定から在庫一覧CSVを取り込んでください');
  if (sess.state === '確定') throw new Error('この棚卸（' + sess.date + '）は確定済みのため、追加や取消はできません');
}

// ===== 操作 =====
var ACTIONS = {};

ACTIONS.getMaster = function (q, st) {
  var sess = currentSession_(st.row[0], q.date);
  var set = storeSettings_(st);
  var master = [];
  if (sess) {
    rows_('master').forEach(function (r) { if (r[0] === sess.id) master.push(r.slice(1)); });
  }
  var codes = {}; rows_('codes').forEach(function (r) { codes[r[0]] = r[1]; });
  var names = {}; rows_('names').forEach(function (r) { names[r[0]] = r[1]; });
  var packs = {}; rows_('packs').forEach(function (r) { packs[r[0]] = Number(r[1]) || 0; });
  var yjs = {}; master.forEach(function (r) { yjs[r[0]] = 1; });
  var keika = {}; rows_('keika').forEach(function (r) { if (yjs[r[0]]) keika[r[0]] = r[2]; });
  return {
    ok: true, master: master, codes: codes, names: names, packs: packs, keika: keika,
    shelves: set.shelves, nearMonths: set.nearMonths, mail: set.mail,
    session: sess ? sess.id : '', date: sess ? sess.date : String(q.date || ''), started: sess ? sess.started : '',
    state: sess ? sess.state : '', confirmed: sess ? sess.confirmed : ''
  };
};

// 在庫一覧CSVの取り込み。同じ棚卸日の棚卸がまだ確定前なら、在庫一覧だけ入れ替えて数えた分は残す
ACTIONS.uploadMaster = function (q, st) {
  var store = st.row[0];
  var date = String(q.date || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('棚卸日を入れてください');
  var rows = q.rows || [];
  if (!rows.length) throw new Error('CSVに品目がありません');
  var ses = rows_('sessions'), hit = -1;
  ses.forEach(function (x, i) { if (x[1] === store && x[2] === date) hit = i; });
  var id, replaced = false;
  if (hit >= 0) {
    if (ses[hit][4] === '確定') throw new Error(date + ' の棚卸は確定済みです。別の棚卸日を入れてください');
    id = ses[hit][0]; replaced = true;
    sheet_('sessions').getRange(hit + 2, 8).setNumberFormat('@').setValue(String(rows.length));
  } else {
    id = store + '_' + date.replace(/-/g, '');
    append_('sessions', [[id, store, date, now_(), '進行中', '', '', String(rows.length)]]);
  }
  var keep = rows_('master').filter(function (r) { return r[0] !== id; });
  rewrite_('master', keep.concat(rows.map(function (r) { return [id].concat(r.slice(0, 9)); })));
  // CSVの置き場を棚番に足す（入庫歴なし・空欄は除く）
  var shelves = storeSettings_(st).shelves, added = [];
  rows.forEach(function (r) {
    var pl = String(r[4] || '').trim();
    if (pl && !NO_PLACE.test(pl) && shelves.indexOf(pl) < 0) { shelves.push(pl); added.push(pl); }
  });
  if (added.length) setStoreCol_(st, 3, shelves.join('\n'));
  return { ok: true, session: id, count: rows.length, replaced: replaced, shelvesAdded: added };
};

ACTIONS.addCounts = function (q, st) {
  var store = st.row[0], sess = currentSession_(store, q.date);
  needOpen_(sess);
  var entries = q.entries || [];
  var all = rows_('counts');
  var have = {}, receipts = {};
  all.forEach(function (r) {
    if (r[C.sess] !== sess.id) return;
    have[r[C.id]] = 1;
    if (r[C.receipt] && !r[C.cancel]) receipts[r[C.receipt]] = 1;
  });
  var rn = String(q.receiptNo || '').trim().toUpperCase();
  if (rn && receipts[rn] && !entries.every(function (e) { return have[e.id]; })) throw new Error('このレシート（' + rn + '）はもう登録されています');
  var t = now_();
  var add = entries.filter(function (e) { return e.id && !have[e.id]; }).map(function (e) {
    var r = new Array(SHEETS.counts[1].length).fill('');
    r[C.id] = e.id; r[C.sess] = sess.id; r[C.store] = store; r[C.time] = t; r[C.staff] = e.staff || '';
    r[C.yj] = e.yj || ''; r[C.name] = e.name || ''; r[C.qty] = Number(e.qty) || 0;
    r[C.boxes] = e.boxes || ''; r[C.pack] = e.pack || ''; r[C.loose] = e.loose === undefined ? '' : e.loose;
    r[C.shelf] = e.shelf || ''; r[C.method] = e.method || ''; r[C.code] = e.code || '';
    r[C.exp] = e.exp || ''; r[C.lot] = e.lot || ''; r[C.receipt] = rn || ''; r[C.off] = e.yj ? '' : '1';
    return r;
  });
  append_('counts', add);
  var totals = {};
  all.concat(add.map(function (r) { return r.map(String); })).forEach(function (r) {
    if (r[C.sess] !== sess.id || r[C.cancel] || !r[C.yj]) return;
    totals[r[C.yj]] = Math.round(((totals[r[C.yj]] || 0) + Number(r[C.qty])) * 1000) / 1000;
  });
  return { ok: true, added: add.length, totals: totals };
};

ACTIONS.recent = function (q, st) {
  var sess = currentSession_(st.row[0], q.date);
  if (!sess) return { ok: true, list: [] };
  var lim = Math.min(500, Number(q.limit) || 200);
  var list = rows_('counts').filter(function (r) { return r[C.sess] === sess.id && !r[C.cancel]; }).slice(-lim).reverse()
    .map(function (r) { return countObj_(r); });
  return { ok: true, list: list };
};
function countObj_(r) {
  return { id: r[C.id], time: r[C.time], staff: r[C.staff], yj: r[C.yj], name: r[C.name], qty: Number(r[C.qty]) || 0,
    boxes: r[C.boxes], pack: r[C.pack], loose: r[C.loose], shelf: r[C.shelf], method: r[C.method], code: r[C.code],
    exp: r[C.exp], lot: r[C.lot], receipt: r[C.receipt], off: r[C.off] === '1' };
}

ACTIONS.deleteCount = function (q, st) {
  var sess = currentSession_(st.row[0], q.date);
  needOpen_(sess);
  var r = rows_('counts');
  for (var i = 0; i < r.length; i++) {
    if (r[i][C.id] === q.id && r[i][C.sess] === sess.id) {
      sheet_('counts').getRange(i + 2, C.cancel + 1).setNumberFormat('@').setValue(now_());
      return { ok: true };
    }
  }
  throw new Error('取り消す記録が見つかりません');
};

// ===== 数え直し（差異表から、1つの薬の記録を数え直した数に置き換える） =====
// その薬（YJ）の、取り消していない記録をすべて返す（件数の上限なし）
ACTIONS.itemCounts = function (q, st) {
  var sess = currentSession_(st.row[0], q.date);
  if (!sess) throw new Error('まだ棚卸が始まっていません');
  var yj = String(q.yj || '');
  if (!yj) throw new Error('薬が指定されていません');
  var list = rows_('counts').filter(function (r) { return r[C.sess] === sess.id && !r[C.cancel] && r[C.yj] === yj; }).map(countObj_);
  return { ok: true, list: list, state: sess.state };
};
// 棚番ごとに、前の記録を取り消して、数え直した数の記録1件にする
// q.groups = [{ shelf: '棚番', cancelIds: ['前の記録のID', ...], entry: { id, qty, ... } }]
// ほかのスマホでその棚番の記録が増えたり消えたりしていたら、何もせずに知らせる
ACTIONS.replaceCounts = function (q, st) {
  var store = st.row[0], sess = currentSession_(store, q.date);
  needOpen_(sess);
  var yj = String(q.yj || ''), groups = q.groups || [];
  if (!yj || !groups.length) throw new Error('置き換える内容がありません');
  var all = rows_('counts'), have = {}, now = {};
  all.forEach(function (r, i) {
    if (r[C.sess] !== sess.id) return;
    have[r[C.id]] = 1;
    if (r[C.cancel] || r[C.yj] !== yj) return;
    var s = r[C.shelf] || '';
    (now[s] = now[s] || []).push({ id: r[C.id], i: i });
  });
  // 同じ置き換えがもう届いている（通信のやり直し）ときは、そのまま成功にする
  if (groups.every(function (g) { return g.entry && have[g.entry.id]; })) return { ok: true, already: true };
  groups.forEach(function (g) {
    var cur = (now[g.shelf || ''] || []).map(function (x) { return x.id; }).sort().join(',');
    var want = (g.cancelIds || []).slice().sort().join(',');
    if (cur !== want) throw new Error('ほかのスマホで、この薬の「' + (g.shelf || '棚番なし') + '」の記録が変わりました。閉じて、もう一度差異表から開いてください');
  });
  var t = now_(), sh = sheet_('counts'), add = [], canceled = 0;
  groups.forEach(function (g) {
    (now[g.shelf || ''] || []).forEach(function (x) { sh.getRange(x.i + 2, C.cancel + 1).setNumberFormat('@').setValue(t); canceled++; });
    var e = g.entry;
    if (!e || !e.id) return;
    var r = new Array(SHEETS.counts[1].length).fill('');
    r[C.id] = e.id; r[C.sess] = sess.id; r[C.store] = store; r[C.time] = t; r[C.staff] = e.staff || '';
    r[C.yj] = yj; r[C.name] = e.name || ''; r[C.qty] = Number(e.qty) || 0; r[C.loose] = Number(e.qty) || 0;
    r[C.shelf] = g.shelf || ''; r[C.method] = e.method || '数え直し'; r[C.code] = e.code || '';
    r[C.exp] = e.exp || ''; r[C.lot] = e.lot || '';
    add.push(r);
  });
  append_('counts', add);
  return { ok: true, canceled: canceled, added: add.length };
};

// レシートの写真の文字を読む（前の版と同じく、Googleドライブの文字読み取りを使う）
// 写真は一時的にドライブに置いて文字にしたら、すぐ削除します
ACTIONS.ocr = function (q) {
  var img = String(q.image || '');
  if (!img) throw new Error('写真がありません');
  var blob = Utilities.newBlob(Utilities.base64Decode(img), 'image/jpeg', 'receipt.jpg');
  return { ok: true, text: ocrBlob_(blob) };
};
// 写真の文字をGoogleドライブで読み取る（読んだ後の文書はすぐ消します）
function ocrBlob_(blob) {
  var name = 'tana_receipt_' + Date.now(), id = '';
  try {
    if (typeof Drive !== 'undefined' && Drive.Files && Drive.Files.create) {
      // 「サービス」で追加したDrive API（v3）を使う
      id = Drive.Files.create({ name: name, mimeType: 'application/vnd.google-apps.document' }, blob, { ocrLanguage: 'ja', fields: 'id' }).id;
    } else if (typeof Drive !== 'undefined' && Drive.Files && Drive.Files.insert) {
      // Drive API（v2）を追加した場合
      id = Drive.Files.insert({ title: name, mimeType: 'application/vnd.google-apps.document' }, blob, { ocr: true, ocrLanguage: 'ja' }).id;
    } else {
      id = ocrUploadRest_(blob, name);
    }
  } catch (err) {
    throw new Error('ドライブで読み取れませんでした：' + errText_(err));
  }
  try {
    return DocumentApp.openById(id).getBody().getText();
  } finally {
    try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {}
  }
}
function ocrUploadRest_(blob, name) {
  var token = ScriptApp.getOAuthToken();
  var boundary = 'tana' + Date.now();
  var meta = JSON.stringify({ name: name, mimeType: 'application/vnd.google-apps.document' });
  var body = Utilities.newBlob('--' + boundary + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + meta + '\r\n--' + boundary + '\r\nContent-Type: image/jpeg\r\n\r\n').getBytes()
    .concat(blob.getBytes()).concat(Utilities.newBlob('\r\n--' + boundary + '--').getBytes());
  var res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&ocrLanguage=ja&fields=id', {
    method: 'post', contentType: 'multipart/related; boundary=' + boundary, payload: body,
    headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
  if (res.getResponseCode() >= 300) throw new Error('（' + res.getResponseCode() + '）' + googleWhy_(res.getContentText()));
  return JSON.parse(res.getContentText()).id;
}
// Googleが返した断りの理由（reason と message）を取り出す
function googleWhy_(t) {
  try {
    var e = JSON.parse(t).error, r = (e.errors && e.errors[0] && e.errors[0].reason) || e.status || '';
    return (r ? r + '：' : '') + (e.message || '');
  } catch (x) { return String(t || '').slice(0, 300); }
}
function errText_(err) { return String(err && err.message || err).slice(0, 400); }
// GASエディタで「testDrive」を選んで実行すると、ドライブの読み取りを試して結果をログに出します
function testDrive() {
  var blob = UrlFetchApp.fetch('https://www.google.com/images/branding/googlelogo/2x/googlelogo_color_272x92dp.png').getBlob().setName('test.png');
  try {
    var t = ocrBlob_(blob);
    Logger.log('OK：ドライブで読み取れました（読んだ文字：' + t.trim().slice(0, 50) + '）');
  } catch (err) {
    Logger.log('NG：' + errText_(err));
  }
}
// ドライブを使う許可（このままにしておいてください）
function needDrive_() { DriveApp.getRootFolder(); }

ACTIONS.learnCode = function (q) {
  var code = String(q.code || ''), yj = String(q.yj || '');
  if (!code || !yj) return { ok: true };
  var r = rows_('codes');
  for (var i = 0; i < r.length; i++) if (r[i][0] === code) { sheet_('codes').getRange(i + 2, 2, 1, 2).setValues([[yj, now_()]]); return { ok: true }; }
  append_('codes', [[code, yj, now_()]]);
  return { ok: true };
};
// まとめて覚える（MEDISのコード表から、ヒート・箱のコード → 在庫一覧の品目）
ACTIONS.learnCodes = function (q) {
  var list = q.list || [], r = rows_('codes'), idx = {};
  r.forEach(function (x, i) { idx[x[0]] = i; });
  var add = [];
  list.forEach(function (x) {
    var code = String(x.code || ''), yj = String(x.yj || '');
    if (!code || !yj || idx[code] !== undefined) return; // 人が選んで覚えたコードは上書きしない
    add.push([code, yj, now_()]); idx[code] = -1;
  });
  append_('codes', add);
  return { ok: true, added: add.length };
};
ACTIONS.learnNames = function (q) {
  var list = q.list || [], r = rows_('names'), idx = {};
  r.forEach(function (x, i) { idx[x[0]] = i; });
  var add = [];
  list.forEach(function (x) {
    if (!x.name || !x.yj) return;
    if (idx[x.name] !== undefined) sheet_('names').getRange(idx[x.name] + 2, 2, 1, 2).setValues([[x.yj, now_()]]);
    else { add.push([x.name, x.yj, now_()]); idx[x.name] = -1; }
  });
  append_('names', add);
  return { ok: true };
};
// 1箱の量（薬価単位で何個・何g・何mLか）を覚える。キーは読んだコード、コードがなければYJコード
ACTIONS.setPack = function (q) {
  var list = q.list || [], r = rows_('packs'), idx = {};
  r.forEach(function (x, i) { idx[x[0]] = i; });
  var add = [];
  list.forEach(function (x) {
    var key = String(x.key || ''), size = Number(x.size);
    if (!key || !(size > 0)) return;
    if (idx[key] !== undefined && idx[key] >= 0) sheet_('packs').getRange(idx[key] + 2, 2, 1, 3).setValues([[String(size), x.unit || '', now_()]]);
    else if (idx[key] === undefined) { add.push([key, String(size), x.unit || '', now_()]); idx[key] = -1; }
  });
  append_('packs', add);
  return { ok: true };
};
ACTIONS.setShelves = function (q, st) {
  setStoreCol_(st, 3, (q.shelves || []).join('\n'));
  return { ok: true };
};
ACTIONS.setSettings = function (q, st) {
  if (q.nearMonths !== undefined) {
    var n = Number(q.nearMonths);
    if (!(n >= 0 && n <= 36)) throw new Error('期限切迫の月数は0〜36で入れてください');
    setStoreCol_(st, 4, n);
  }
  if (q.mail !== undefined) {
    var m = String(q.mail).trim();
    if (m && !/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(m)) throw new Error('送り先のメールアドレスの形が正しくありません（1件だけ入れてください）');
    setStoreCol_(st, 5, m);
  }
  return { ok: true };
};
// 厚労省の薬価基準収載品目リストから取り出した経過措置の期限（全店共通。取り込むたびに入れ替え）
ACTIONS.uploadKeika = function (q) {
  var rows = (q.rows || []).filter(function (r) { return r[0] && /^\d{4}-\d{2}-\d{2}$/.test(r[2]); });
  if (!rows.length) throw new Error('経過措置の期限が見つかりませんでした');
  var t = today_();
  rewrite_('keika', rows.map(function (r) { return [r[0], r[1] || '', r[2], t]; }));
  return { ok: true, count: rows.length };
};

ACTIONS.report = function (q, st) {
  var sess = currentSession_(st.row[0], q.date);
  if (!sess) throw new Error('まだ棚卸が始まっていません');
  return Object.assign({ ok: true }, buildReport_(sess, st));
};
function buildReport_(sess, st) {
  var set = storeSettings_(st);
  var master = rows_('master').filter(function (r) { return r[0] === sess.id; }).map(function (r) { return r.slice(1); });
  var counts = rows_('counts').filter(function (r) { return r[C.sess] === sess.id && !r[C.cancel]; }).map(countObj_);
  var keika = {}; rows_('keika').forEach(function (r) { keika[r[0]] = r[2]; });
  var packs = {}; rows_('packs').forEach(function (r) { packs[r[0]] = Number(r[1]) || 0; });
  var rep = computeReport(master, counts, { keika: keika, packs: packs, nearMonths: set.nearMonths, today: today_() });
  rep.session = sess.id; rep.date = sess.date; rep.started = sess.started; rep.state = sess.state;
  rep.confirmed = sess.confirmed; rep.sentTo = sess.sentTo; rep.mail = set.mail; rep.nearMonths = set.nearMonths;
  return rep;
}

ACTIONS.details = function (q, st) {
  var sess = currentSession_(st.row[0], q.date);
  if (!sess) throw new Error('まだ棚卸が始まっていません');
  var head = SHEETS.counts[1].slice(0, C.cancel);
  var list = rows_('counts').filter(function (r) { return r[C.sess] === sess.id && !r[C.cancel]; }).map(function (r) { return r.slice(0, C.cancel); });
  return { ok: true, head: head, list: list };
};

// 確定して本部にメールで送る。確定後は追加・取消ができなくなる
ACTIONS.confirmSend = function (q, st) {
  var sess = currentSession_(st.row[0], q.date);
  needOpen_(sess);
  var set = storeSettings_(st);
  if (!set.mail) throw new Error('本部の送り先メールアドレスが設定されていません（設定画面）');
  var rep = buildReport_(sess, st);
  var name = '差異表_' + st.row[0] + '_' + sess.date.replace(/-/g, '') + '.csv';
  var csv = '﻿' + reportCsv(rep).map(function (r) { return r.map(csvCell_).join(','); }).join('\r\n');
  var s = rep.summary;
  var body = [
    st.row[0] + ' の棚卸（棚卸日 ' + sess.date + '）の差異表をお送りします。',
    '',
    '数えた品目：' + s.counted + ' / ' + s.items,
    '差異金額（合計）：' + Math.round(s.amount).toLocaleString() + '円（プラス ' + Math.round(s.plus).toLocaleString() + '円 / マイナス ' + Math.round(s.minus).toLocaleString() + '円）',
    '期限切れの棚で数えた分（薬価）：' + Math.round(s.expiredAmount).toLocaleString() + '円',
    'リストにない品目：' + rep.offList.length + '件',
    '棚番が置き場と違う品目：' + rep.wrongShelf.length + '件',
    '有効期限切れ・' + set.nearMonths + 'か月以内：' + rep.expiry.length + '件',
    '箱の量が未確定（数量に入っていない）：' + rep.boxPending.length + '件',
    '経過措置の期限切れ・' + set.nearMonths + 'か月以内：' + rep.keikaList.length + '件',
    '',
    '詳しくは添付のCSVをご覧ください。',
    '担当：' + (q.staff || '')
  ].join('\n');
  MailApp.sendEmail({
    to: set.mail,
    subject: '【棚卸】' + st.row[0] + ' ' + sess.date + ' 差異表',
    body: body,
    attachments: [Utilities.newBlob(csv, 'text/csv', name)]
  });
  var t = now_();
  sheet_('sessions').getRange(sess.i + 2, 5, 1, 3).setNumberFormat('@').setValues([['確定', t, set.mail]]);
  return { ok: true, sentTo: set.mail, confirmed: t };
};
// 確定を取り消して、また数えられるようにする（店舗のPINが必要）
ACTIONS.reopen = function (q, st) {
  var sess = currentSession_(st.row[0], q.date);
  if (!sess || sess.state !== '確定') throw new Error('確定済みの棚卸はありません');
  sheet_('sessions').getRange(sess.i + 2, 5, 1, 2).setNumberFormat('@').setValues([['進行中', '']]);
  return { ok: true };
};

function csvCell_(v) { var s = String(v == null ? '' : v); return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; }

/*REPORT-START*/
// ===== 差異表の計算（画面とメールで共通） =====
// master: [[YJ, 品名, 需要タイプ, 単位, 置き場, 在庫数, 単位薬価, JAN, 経過措置期限(CSV)], ...]
// counts: [{yj, name, qty, shelf, exp, lot, code, staff, method, off}, ...]
function computeReport(master, counts, opt) {
  opt = opt || {};
  var today = opt.today, near = addMonths_(today, opt.nearMonths == null ? 6 : opt.nearMonths);
  var keika = opt.keika || {};
  var items = {}, order = [];
  master.forEach(function (r) {
    var yj = r[0];
    var it = items[yj];
    if (!it) { it = items[yj] = { yj: yj, name: r[1], unit: r[3], places: [], theory: 0, price: Number(r[6]) || 0, keika: '' }; order.push(yj); }
    if (r[4] && !/^(入庫歴なし)?$/.test(r[4]) && it.places.indexOf(r[4]) < 0) it.places.push(r[4]);
    it.theory = round3_(it.theory + (Number(r[5]) || 0));
    if (r[8]) it.keika = r[8];
  });
  order.forEach(function (yj) { if (!items[yj].keika && keika[yj]) items[yj].keika = keika[yj]; });
  var sums = {}, expd = {}, ret = {}, off = {}, wrong = {}, exp = {};
  var special = function (s) { return /期限切れ|返品予定|予製/.test(s || ''); };
  var packs = opt.packs || {}, pend = {};
  counts.forEach(function (c) {
    var q = Number(c.qty) || 0;
    var it = c.yj ? items[c.yj] : null;
    // 箱の量がわからないまま「箱×N」で送った分は、あとで覚えた箱の量（全店共通）で計算する
    if (Number(c.boxes) > 0 && !(Number(c.pack) > 0)) {
      var sz = Number(packs[c.code]) || 0;
      if (sz) q = round3_(Number(c.boxes) * sz + (Number(c.loose) || 0));
      else {
        var pk = (c.code || '') + '|' + (c.yj || c.name);
        var pe = pend[pk] || (pend[pk] = { yj: c.yj || '', name: it ? it.name : (c.name || ''), code: c.code || '', shelf: c.shelf || '', boxes: 0 });
        pe.boxes += Number(c.boxes);
        if (c.shelf && pe.shelf.split('、').indexOf(c.shelf) < 0) pe.shelf += '、' + c.shelf;
      }
    }
    if (!it) {
      var k = (c.code || '') + '|' + (c.name || '') + '|' + (c.shelf || '');
      var o = off[k] || (off[k] = { name: c.name || '', code: c.code || '', shelf: c.shelf || '', qty: 0, staff: [] });
      o.qty = round3_(o.qty + q);
      if (c.staff && o.staff.indexOf(c.staff) < 0) o.staff.push(c.staff);
    } else {
      sums[c.yj] = round3_((sums[c.yj] || 0) + q);
      if (/期限切れ/.test(c.shelf || '')) expd[c.yj] = round3_((expd[c.yj] || 0) + q);
      if (/返品予定/.test(c.shelf || '')) ret[c.yj] = round3_((ret[c.yj] || 0) + q);
      if (c.shelf && !special(c.shelf) && it.places.length && it.places.indexOf(c.shelf) < 0) {
        var wk = c.yj + '|' + c.shelf;
        var w = wrong[wk] || (wrong[wk] = { yj: c.yj, name: it.name, unit: it.unit, shelf: c.shelf, places: it.places.join('、'), qty: 0 });
        w.qty = round3_(w.qty + q);
      }
    }
    if (c.exp && today) {
      var st = c.exp < today ? '期限切れ' : (c.exp <= near ? '期限切迫' : '');
      if (st) {
        var ek = (c.yj || c.name) + '|' + c.exp + '|' + (c.lot || '') + '|' + (c.shelf || '');
        var e = exp[ek] || (exp[ek] = { yj: c.yj || '', name: it ? it.name : (c.name || ''), unit: it ? it.unit : '', exp: c.exp, lot: c.lot || '', shelf: c.shelf || '', status: st, qty: 0 });
        e.qty = round3_(e.qty + q);
      }
    }
  });
  var list = order.map(function (yj) {
    var it = items[yj], n = sums[yj] || 0, diff = round3_(n - it.theory);
    return { yj: yj, name: it.name, unit: it.unit, place: it.places.join('、'), theory: it.theory, count: n, n: n ? 1 : 0,
      expired: expd[yj] || 0, ret: ret[yj] || 0, diff: diff, price: it.price, amount: Math.round(diff * it.price * 100) / 100, keika: it.keika };
  });
  var keikaList = [];
  if (today) list.forEach(function (x) {
    if (!x.keika) return;
    var s = x.keika < today ? '経過措置切れ' : (x.keika <= near ? '経過措置まもなく' : '');
    if (s && (x.count || x.theory)) keikaList.push({ yj: x.yj, name: x.name, unit: x.unit, keika: x.keika, status: s, theory: x.theory, count: x.count });
  });
  var plus = 0, minus = 0, expAmt = 0, counted = 0;
  list.forEach(function (x) { if (x.amount > 0) plus += x.amount; else minus += x.amount; expAmt += x.expired * x.price; if (x.count) counted++; });
  var byExp = function (a, b) { return a.exp < b.exp ? -1 : a.exp > b.exp ? 1 : 0; };
  return {
    list: list,
    offList: Object.keys(off).map(function (k) { var o = off[k]; o.staff = o.staff.join('、'); return o; }),
    wrongShelf: Object.keys(wrong).map(function (k) { return wrong[k]; }),
    expiry: Object.keys(exp).map(function (k) { return exp[k]; }).sort(byExp),
    keikaList: keikaList.sort(function (a, b) { return a.keika < b.keika ? -1 : 1; }),
    boxPending: Object.keys(pend).map(function (k) { return pend[k]; }),
    summary: { items: list.length, counted: counted, plus: plus, minus: minus, amount: plus + minus, expiredAmount: expAmt }
  };
}
function round3_(n) { return Math.round(n * 1000) / 1000; }
function addMonths_(ymd, m) {
  if (!ymd) return '';
  var p = ymd.split('-').map(Number);
  var y = p[0], mo = p[1] - 1 + Number(m), d = p[2];
  y += Math.floor(mo / 12); mo = ((mo % 12) + 12) % 12;
  var last = new Date(y, mo + 1, 0).getDate();
  var dd = Math.min(d, last);
  return y + '-' + ('0' + (mo + 1)).slice(-2) + '-' + ('0' + dd).slice(-2);
}
// 差異表CSV（区分ごとにまとめて1つのファイル）
function reportCsv(rep) {
  var out = [['区分', 'YJコード', '医薬品名', '単位', '置き場', '理論在庫', '実数', 'うち期限切れ', 'うち返品予定', '差異', '単位薬価', '差異金額', '経過措置期限', '数えた棚番', '有効期限', 'ロット', 'コード', 'メモ']];
  rep.list.forEach(function (x) {
    out.push(['差異表', x.yj, x.name, x.unit, x.place, x.theory, x.count, x.expired, x.ret, x.diff, x.price, x.amount, x.keika || '', '', '', '', '', '']);
  });
  rep.offList.forEach(function (x) {
    out.push(['リストにない品目', '', x.name, '', '', '', x.qty, '', '', '', '', '', '', x.shelf, '', '', x.code, x.staff]);
  });
  rep.wrongShelf.forEach(function (x) {
    out.push(['棚番が置き場と違う', x.yj, x.name, x.unit, x.places, '', x.qty, '', '', '', '', '', '', x.shelf, '', '', '', '']);
  });
  rep.expiry.forEach(function (x) {
    out.push([x.status, x.yj, x.name, x.unit, '', '', x.qty, '', '', '', '', '', '', x.shelf, x.exp, x.lot, '', '']);
  });
  rep.keikaList.forEach(function (x) {
    out.push([x.status, x.yj, x.name, x.unit, '', x.theory, x.count, '', '', '', '', '', x.keika, '', '', '', '', '']);
  });
  (rep.boxPending || []).forEach(function (x) {
    out.push(['箱の量が未確定', x.yj, x.name, '', '', '', '', '', '', '', '', '', '', x.shelf, '', '', x.code, x.boxes + '箱']);
  });
  return out;
}
/*REPORT-END*/
