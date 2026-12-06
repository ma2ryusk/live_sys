/**
 * ============================================================
 *  練習大会 ライブ中継・得点速報 API（Google Apps Script）
 *  - doGet(e)  : ?mode=live_json（またはパラメータなし）で JSON を返す
 *  - onEdit(e) : 対象シート編集時にキャッシュを即時クリア
 *
 *  既存の GAS プロジェクトに doGet / onEdit / CONFIG が既にある場合は
 *  README.md「既存プロジェクトとの共存」を参照してください。
 * ============================================================
 */

/** 設定（シート名・セル位置・列番号などはここで一元管理） */
const CONFIG = {
  // 空欄ならこのスクリプトが紐づいているスプレッドシートを使用
  SPREADSHEET_ID: '',

  // ---- 配信設定シート ----
  SETTINGS_SHEET_NAME: '配信設定',
  SETTINGS_CELLS: {
    TITLE: 'B1',        // 大会タイトル
    VIDEO: 'B2',        // YouTube ライブ URL または 動画ID
    STATUS: 'B3',       // LIVE / STANDBY / ENDED
    ANNOUNCEMENT: 'B4', // 連絡事項・タイムテーブル
    TIMETABLE: 'B5'     // （任意）タイムテーブル専用欄。空欄なら表示しない
  },

  // ---- 得点入力画面（?mode=entry）----
  ENTRY_PAGE_TITLE: '得点入力',
  ENTRY_LIMITS: {            // 入力値の許容範囲
    D: [0, 20], E: [0, 10], ND: [0, 10], SB: [0, 2], HB: [0, 2]
  },
  // 入力画面の SB は有り/無しのボタン。有りのときに入る点数
  ENTRY_SB_VALUE: 0.1,

  // ---- 採点・速報シート ----
  SCORE_SHEET_NAME: '速報集計',
  DATA_START_ROW: 2, // 2行目以降がデータ
  COLUMNS: {         // 1 = A列
    GROUP: 1,  // A: 班
    ORDER: 2,  // B: 試技順
    TEAM: 3,   // C: 所属
    NAME: 4,   // D: 氏名
    EVENT: 5,  // E: 種目
    D: 6,      // F: Dスコア
    E: 7,      // G: Eスコア
    ND: 8,     // H: ND（減点）
    SB: 9,     // I: SB（加点）
    HB: 10,    // J: 高校加点
    SCORE: 11  // K: 決定点
  },

  // 「試技中」を判定する単位: 'event'（種目ごと） / 'group'（班ごと） / 'event_group'（種目×班ごと）
  CURRENT_KEY: 'event',

  // 決定点が数式で「未入力なら 0」になる場合に備え、0 を未入力として扱う
  ZERO_SCORE_AS_EMPTY: true,

  // ---- キャッシュ ----
  CACHE_KEY: 'LIVE_SCORE_JSON_V1',
  CACHE_SECONDS: 20,
  // 上記2シート以外にも、編集時にキャッシュを消したいシート名（例：速報集計が参照している入力シート）
  CACHE_CLEAR_EXTRA_SHEETS: [],
  // true にすると、どのシートを編集してもキャッシュをクリア
  CACHE_CLEAR_ON_ANY_EDIT: false,

  // ---- 既定値 ----
  DEFAULT_TITLE: '練習大会 ライブ中継・速報',
  DEFAULT_STATUS: 'STANDBY',
  TIMEZONE: 'Asia/Tokyo'
};

/* ============================================================
 *  エントリーポイント
 * ============================================================ */

/**
 * Web アプリの GET エントリーポイント。
 * 既存の doGet がある場合は、この関数を削除して既存 doGet 内から
 * liveApi_doGet(e) を呼び出してください。
 */
function doGet(e) {
  return liveApi_doGet(e);
}

/**
 * スプレッドシート編集時（シンプルトリガー）。
 * 既存の onEdit がある場合は、この関数を削除して既存 onEdit 内から
 * liveApi_onEdit(e) を呼び出してください。
 */
function onEdit(e) {
  liveApi_onEdit(e);
}

/* ============================================================
 *  公開モジュール関数（既存コードから呼び出し可能）
 * ============================================================ */

/** GET リクエスト処理本体 */
function liveApi_doGet(e) {
  var params = (e && e.parameter) ? e.parameter : {};
  var mode = params.mode ? String(params.mode) : 'live_json';

  if (mode === 'live_json') {
    return liveApi_jsonOutput_(liveApi_getJsonString());
  }
  if (mode === 'entry') {
    return HtmlService.createHtmlOutputFromFile('entry')
      .setTitle(CONFIG.ENTRY_PAGE_TITLE)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
  }
  return liveApi_jsonOutput_(JSON.stringify({ ok: false, error: 'unsupported mode: ' + mode }));
}

/** 編集時のキャッシュクリア本体 */
function liveApi_onEdit(e) {
  try {
    if (!CONFIG.CACHE_CLEAR_ON_ANY_EDIT) {
      var sheetName = (e && e.range) ? e.range.getSheet().getName() : '';
      var watch = [CONFIG.SETTINGS_SHEET_NAME, CONFIG.SCORE_SHEET_NAME]
        .concat(CONFIG.CACHE_CLEAR_EXTRA_SHEETS || []);
      if (sheetName && watch.indexOf(sheetName) === -1) return;
    }
    CacheService.getScriptCache().remove(CONFIG.CACHE_KEY);
  } catch (err) {
    console.warn('liveApi_onEdit: ' + err);
  }
}

/** 手動でキャッシュを消したいとき（エディタから実行可） */
function liveApi_clearCache() {
  CacheService.getScriptCache().remove(CONFIG.CACHE_KEY);
  console.log('cache cleared: ' + CONFIG.CACHE_KEY);
}

/**
 * 初期セットアップ（エディタから1回実行）
 * 「配信設定」「速報集計」シートが無ければ作成し、見出しとサンプル行を入れる。
 * 既にあるシートの内容は変更しない。初回実行時に権限の承認が行われる。
 */
function liveApi_setupSheets() {
  var ss = CONFIG.SPREADSHEET_ID
    ? SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();

  if (!ss.getSheetByName(CONFIG.SETTINGS_SHEET_NAME)) {
    var st = ss.insertSheet(CONFIG.SETTINGS_SHEET_NAME, 0);
    st.getRange('A1:B5').setValues([
      ['大会タイトル', CONFIG.DEFAULT_TITLE],
      ['YouTube URL / 動画ID', ''],
      ['配信ステータス', 'STANDBY'],
      ['連絡事項', '得点は審判確定後、順次反映されます。'],
      ['タイムテーブル（任意）', '9:00 受付\n9:45 開会式\n10:00〜12:00 第1ローテーション']
    ]);
    st.getRange('A1:A5').setFontWeight('bold').setBackground('#e2e8f0');
    st.getRange('B4:B5').setWrap(true).setVerticalAlignment('top');
    st.setColumnWidth(1, 170);
    st.setColumnWidth(2, 420);
    st.getRange(CONFIG.SETTINGS_CELLS.STATUS).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['LIVE', 'STANDBY', 'ENDED'], true).build()
    );
  }

  if (!ss.getSheetByName(CONFIG.SCORE_SHEET_NAME)) {
    var sc = ss.insertSheet(CONFIG.SCORE_SHEET_NAME, 1);
    sc.getRange(1, 1, 1, 11).setValues([['班', '試技順', '所属', '氏名', '種目', 'Dスコア', 'Eスコア', 'ND', 'SB', '高校加点', '決定点']])
      .setFontWeight('bold').setBackground('#0f2342').setFontColor('#ffffff');
    sc.getRange(2, 1, 2, 11).setValues([
      ['1班', 1, '鯖江高校', 'サンプル 選手1', 'ゆか', 4.8, 8.55, 0, 0.1, 0, ''],
      ['1班', 2, '鯖江高校', 'サンプル 選手2', 'ゆか', '', '', '', '', '', '']
    ]);
    // 決定点 = D + E - ND + SB + 高校加点（D/E が未入力なら空欄）
    sc.getRange('K2:K3').setFormulas([
      [liveApi_scoreFormula_(2)],
      [liveApi_scoreFormula_(3)]
    ]);
    liveApi_applyScoreFormats_(sc);
    sc.setFrozenRows(1);
  }

  // 空の既定シート（シート1 / Sheet1）が残っていれば削除
  ['シート1', 'Sheet1'].forEach(function (n) {
    var s = ss.getSheetByName(n);
    if (s && ss.getSheets().length > 1 && s.getLastRow() === 0) ss.deleteSheet(s);
  });

  liveApi_clearCache();
  console.log('セットアップ完了: ' + ss.getUrl());
}

/** 動作確認用：生成される JSON をログに出力（エディタから実行可） */
function liveApi_debugPayload() {
  var json = JSON.stringify(liveApi_buildPayload());
  console.log('bytes=' + Utilities.newBlob(json).getBytes().length);
  console.log(json);
}

/**
 * キャッシュ付きで JSON 文字列を返す。
 * 同時アクセス時のスタンピード（全員が同時にシートを読む）を LockService で防止。
 */
function liveApi_getJsonString() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get(CONFIG.CACHE_KEY);
  if (hit) return hit;

  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    locked = lock.tryLock(8000);
  } catch (err) {
    locked = false;
  }

  try {
    if (locked) {
      // ロック待ちの間に他の実行がキャッシュを作っていればそれを返す
      hit = cache.get(CONFIG.CACHE_KEY);
      if (hit) return hit;
    }

    var json;
    try {
      // 整形なし（コンパクト形式）で出力
      json = JSON.stringify(liveApi_buildPayload());
    } catch (err) {
      // エラーはキャッシュしない
      return JSON.stringify({
        ok: false,
        error: String((err && err.message) || err),
        generatedAt: liveApi_formatNow_()
      });
    }

    try {
      cache.put(CONFIG.CACHE_KEY, json, CONFIG.CACHE_SECONDS);
    } catch (err) {
      // 100KB 超過などでキャッシュできなくても応答は返す
      console.warn('cache.put failed: ' + err);
    }
    return json;
  } finally {
    if (locked) lock.releaseLock();
  }
}

/** レスポンス用ペイロードを構築 */
function liveApi_buildPayload() {
  var ss = CONFIG.SPREADSHEET_ID
    ? SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('スプレッドシートを取得できません。CONFIG.SPREADSHEET_ID を設定してください。');
  }

  var settings = liveApi_readSettings_(ss);
  var athletes = liveApi_readAthletes_(ss);

  return {
    ok: true,
    version: 1,
    tournamentTitle: settings.title,
    videoId: settings.videoId,
    status: settings.status,
    announcement: settings.announcement,
    timetable: settings.timetable,
    generatedAt: liveApi_formatNow_(),
    athletes: athletes
  };
}

/**
 * あらゆる YouTube URL 形式から 11 桁の動画IDを抽出する。
 * 対応例:
 *   XXXXXXXXXXX
 *   https://youtu.be/XXXXXXXXXXX?si=...
 *   https://www.youtube.com/watch?v=XXXXXXXXXXX&t=10
 *   https://youtube.com/live/XXXXXXXXXXX?feature=share
 *   https://www.youtube.com/embed/XXXXXXXXXXX
 *   https://www.youtube.com/shorts/XXXXXXXXXXX
 *   https://m.youtube.com/watch?app=desktop&v=XXXXXXXXXXX
 */
function liveApi_extractVideoId(input) {
  if (input === null || input === undefined) return '';
  var s = String(input).trim();
  if (!s) return '';
  if (/^[A-Za-z0-9_-]{11}$/.test(s)) return s;

  var patterns = [
    /youtu\.be\/([A-Za-z0-9_-]{11})(?![A-Za-z0-9_-])/,
    /youtube(?:-nocookie)?\.com\/(?:embed|live|shorts|v|e)\/([A-Za-z0-9_-]{11})(?![A-Za-z0-9_-])/,
    /[?&#]v=([A-Za-z0-9_-]{11})(?![A-Za-z0-9_-])/,
    /[?&]vi?=([A-Za-z0-9_-]{11})(?![A-Za-z0-9_-])/
  ];
  for (var i = 0; i < patterns.length; i++) {
    var m = s.match(patterns[i]);
    if (m) return m[1];
  }
  return '';
}

/* ============================================================
 *  内部関数
 * ============================================================ */

function liveApi_jsonOutput_(jsonString) {
  return ContentService
    .createTextOutput(jsonString)
    .setMimeType(ContentService.MimeType.JSON);
}

function liveApi_formatNow_() {
  return Utilities.formatDate(new Date(), CONFIG.TIMEZONE || 'Asia/Tokyo', "yyyy-MM-dd'T'HH:mm:ssXXX");
}

function liveApi_cell_(sheet, a1) {
  if (!sheet || !a1) return '';
  var v = sheet.getRange(a1).getDisplayValue();
  return (v === null || v === undefined) ? '' : String(v);
}

function liveApi_readSettings_(ss) {
  var sheet = ss.getSheetByName(CONFIG.SETTINGS_SHEET_NAME);
  var c = CONFIG.SETTINGS_CELLS;

  var title = liveApi_cell_(sheet, c.TITLE).trim();
  var videoRaw = liveApi_cell_(sheet, c.VIDEO).trim();
  var statusRaw = liveApi_cell_(sheet, c.STATUS).trim();
  var announcement = liveApi_cell_(sheet, c.ANNOUNCEMENT).replace(/\r\n?/g, '\n').replace(/^\s+|\s+$/g, '');
  var timetable = liveApi_cell_(sheet, c.TIMETABLE).replace(/\r\n?/g, '\n').replace(/^\s+|\s+$/g, '');

  return {
    title: title || CONFIG.DEFAULT_TITLE,
    videoId: liveApi_extractVideoId(videoRaw),
    status: liveApi_normalizeStatus_(statusRaw),
    announcement: announcement,
    timetable: timetable
  };
}

function liveApi_normalizeStatus_(raw) {
  var s = String(raw || '').trim().toUpperCase();
  if (s === 'LIVE' || s === 'ON AIR' || s === 'ONAIR' || s === '配信中' || s === 'ライブ') return 'LIVE';
  if (s === 'ENDED' || s === 'END' || s === '終了' || s === '配信終了') return 'ENDED';
  if (s === 'STANDBY' || s === 'WAIT' || s === '待機' || s === '待機中' || s === '準備中') return 'STANDBY';
  return CONFIG.DEFAULT_STATUS;
}

/** 全角数字・記号を半角へ */
function liveApi_toHalfWidth_(s) {
  return String(s)
    .replace(/[０-９．－＋]/g, function (ch) {
      return String.fromCharCode(ch.charCodeAt(0) - 0xFEE0);
    })
    .replace(/[−ー]/g, '-')
    .trim();
}

function liveApi_round3_(n) {
  return Math.round(n * 1000) / 1000;
}

/** 数値に変換できれば数値、できなければ null */
function liveApi_toNumber_(value) {
  if (typeof value === 'number') return isFinite(value) ? value : null;
  if (value === null || value === undefined) return null;
  var s = liveApi_toHalfWidth_(value);
  if (/^[-+]?\d+(\.\d+)?$/.test(s) || /^[-+]?\.\d+$/.test(s)) return parseFloat(s);
  return null;
}

/** D / E / ND / SB 用：数値 → 数値、空欄 → null、それ以外の文字（"-" 等）→ 文字列 */
function liveApi_parseSub_(value, display) {
  var n = liveApi_toNumber_(value);
  if (n !== null) return liveApi_round3_(n);
  var d = String(display === null || display === undefined ? '' : display).trim();
  if (!d || d.charAt(0) === '#') return null;
  return d;
}

/**
 * 決定点の解釈
 *  - 数値         → done
 *  - 空欄 / "-" / エラー値 / （設定により）0 → pending（未採点）
 *  - それ以外の文字（棄権 / DNS など） → skip
 */
function liveApi_parseScore_(value, display) {
  var n = liveApi_toNumber_(value);
  if (n !== null) {
    if (n === 0 && CONFIG.ZERO_SCORE_AS_EMPTY) return { status: 'pending', score: null, note: '' };
    return { status: 'done', score: liveApi_round3_(n), note: '' };
  }
  var d = String(display === null || display === undefined ? '' : display).trim();
  if (!d || d === '-' || d === 'ー' || d === '－' || d.charAt(0) === '#') {
    return { status: 'pending', score: null, note: '' };
  }
  return { status: 'skip', score: null, note: d };
}

function liveApi_parseOrder_(value, display) {
  var n = liveApi_toNumber_(value);
  if (n !== null) return n;
  var d = String(display === null || display === undefined ? '' : display).trim();
  return d || null;
}

function liveApi_currentKey_(a) {
  switch (CONFIG.CURRENT_KEY) {
    case 'group': return 'g:' + a.group;
    case 'event_group': return 'eg:' + a.event + '\u0000' + a.group;
    case 'event':
    default: return 'e:' + a.event;
  }
}

function liveApi_readAthletes_(ss) {
  var sheet = ss.getSheetByName(CONFIG.SCORE_SHEET_NAME);
  if (!sheet) return [];

  var startRow = CONFIG.DATA_START_ROW;
  var lastRow = sheet.getLastRow();
  if (lastRow < startRow) return [];

  var C = CONFIG.COLUMNS;
  var maxCol = Math.max(C.GROUP, C.ORDER, C.TEAM, C.NAME, C.EVENT, C.D, C.E, C.ND, C.SB, C.HB, C.SCORE);
  var numRows = lastRow - startRow + 1;

  var range = sheet.getRange(startRow, 1, numRows, maxCol);
  var values = range.getValues();
  var display = range.getDisplayValues();

  var list = [];
  for (var i = 0; i < numRows; i++) {
    var v = values[i];
    var dv = display[i];

    var name = String(dv[C.NAME - 1] || '').trim();
    if (!name) continue; // 氏名が空欄の行はスキップ

    var sc = liveApi_parseScore_(v[C.SCORE - 1], dv[C.SCORE - 1]);

    list.push({
      row: startRow + i,
      group: String(dv[C.GROUP - 1] || '').trim(),
      order: liveApi_parseOrder_(v[C.ORDER - 1], dv[C.ORDER - 1]),
      team: String(dv[C.TEAM - 1] || '').trim(),
      name: name,
      event: String(dv[C.EVENT - 1] || '').trim(),
      d: liveApi_parseSub_(v[C.D - 1], dv[C.D - 1]),
      e: liveApi_parseSub_(v[C.E - 1], dv[C.E - 1]),
      nd: liveApi_parseSub_(v[C.ND - 1], dv[C.ND - 1]),
      sb: liveApi_parseSub_(v[C.SB - 1], dv[C.SB - 1]),
      hb: liveApi_parseSub_(v[C.HB - 1], dv[C.HB - 1]),
      score: sc.score,
      note: sc.note,
      status: sc.status
    });
  }

  // 未採点の選手のうち、種目（または班）ごとの先頭1名（シートの行順）を current、それ以降を wait
  var seen = {};
  for (var j = 0; j < list.length; j++) {
    var a = list[j];
    if (a.status !== 'pending') continue;
    var key = liveApi_currentKey_(a);
    if (!seen[key]) {
      seen[key] = true;
      a.status = 'current';
    } else {
      a.status = 'wait';
    }
  }

  return list;
}

/* ============================================================
 *  得点入力画面（?mode=entry）用 API
 *  entry.html から google.script.run で呼び出される。
 *  認証なし（入力画面の URL を知っている身内だけで使う前提）。
 * ============================================================ */

/** 入力画面の初期表示・一覧更新用（キャッシュを通さず最新を読む） */
function liveApi_entryLoad() {
  return liveApi_entrySnapshot_();
}

/**
 * 得点の保存・棄権・取消
 * req = { row, name, action: 'score'|'skip'|'clear', d, e, nd, sb, hb, note }
 */
function liveApi_entrySave(req) {
  if (!req || typeof req !== 'object') throw new Error('不正なリクエストです。');

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = liveApi_getSpreadsheet_();
    var sheet = ss.getSheetByName(CONFIG.SCORE_SHEET_NAME);
    if (!sheet) throw new Error('シート「' + CONFIG.SCORE_SHEET_NAME + '」がありません。');

    var C = CONFIG.COLUMNS;
    var row = Math.floor(Number(req.row));
    if (!isFinite(row) || row < CONFIG.DATA_START_ROW || row > sheet.getLastRow()) {
      throw new Error('対象の行が見つかりません。一覧を更新してください。');
    }
    // 行の挿入・並べ替えで別の選手に書き込まないよう氏名を照合
    var nameNow = String(sheet.getRange(row, C.NAME).getDisplayValue() || '').trim();
    if (nameNow !== String(req.name || '').trim()) {
      throw new Error('シートの行が変更されています。一覧を更新してからやり直してください。');
    }

    var scoreCell = sheet.getRange(row, C.SCORE);
    var hasFormula = !!scoreCell.getFormula();
    var action = String(req.action || '');
    var result = null;

    if (action === 'score') {
      var L = CONFIG.ENTRY_LIMITS;
      var d = liveApi_entryNum_(req.d, 'D', L.D, true);
      var e = liveApi_entryNum_(req.e, 'E', L.E, true);
      var nd = Math.abs(liveApi_entryNum_(req.nd, 'ND', L.ND, false));
      var sb = Number(req.sb) > 0 ? CONFIG.ENTRY_SB_VALUE : 0;
      var hb = liveApi_entryNum_(req.hb, '高校加点', L.HB, false);
      var total = liveApi_round3_(Math.max(0, (Math.round(d * 1000) + Math.round(e * 1000) - Math.round(nd * 1000) + Math.round(sb * 1000) + Math.round(hb * 1000)) / 1000));

      sheet.getRange(row, C.D).setValue(d);
      sheet.getRange(row, C.E).setValue(e);
      sheet.getRange(row, C.ND).setValue(nd);
      sheet.getRange(row, C.SB).setValue(sb);
      sheet.getRange(row, C.HB).setValue(hb);
      // 決定点が数式なら数式に任せ、値セルなら計算値を書き込む
      if (!hasFormula) scoreCell.setValue(total);
      result = total;
    } else if (action === 'skip') {
      liveApi_clearSubs_(sheet, row);
      scoreCell.setValue(String(req.note || '棄権').slice(0, 20));
    } else if (action === 'clear') {
      liveApi_clearSubs_(sheet, row);
      if (!hasFormula) scoreCell.clearContent();
    } else {
      throw new Error('不明な操作です: ' + action);
    }

    SpreadsheetApp.flush();
    // スクリプトからの書き込みでは onEdit が発火しないため、ここでキャッシュを消す
    CacheService.getScriptCache().remove(CONFIG.CACHE_KEY);

    var snap = liveApi_entrySnapshot_();
    snap.saved = { row: row, action: action, score: result };
    return snap;
  } finally {
    lock.releaseLock();
  }
}

function liveApi_getSpreadsheet_() {
  return CONFIG.SPREADSHEET_ID
    ? SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
}

function liveApi_entrySnapshot_() {
  var ss = liveApi_getSpreadsheet_();
  var settings = liveApi_readSettings_(ss);
  return {
    title: settings.title,
    status: settings.status,
    athletes: liveApi_readAthletes_(ss),
    loadedAt: liveApi_formatNow_()
  };
}

function liveApi_clearSubs_(sheet, row) {
  var C = CONFIG.COLUMNS;
  [C.D, C.E, C.ND, C.SB, C.HB].forEach(function (col) {
    sheet.getRange(row, col).clearContent();
  });
}

/** 列番号 → 列記号（1 → A） */
function liveApi_colLetter_(n) {
  var s = '';
  while (n > 0) {
    var m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/** 決定点の数式：D + E − ND + SB + 高校加点（D/E 未入力なら空欄） */
function liveApi_scoreFormula_(row) {
  var C = CONFIG.COLUMNS;
  var c = function (col) { return liveApi_colLetter_(col) + row; };
  return '=IF(OR(' + c(C.D) + '="",' + c(C.E) + '=""),"",' +
    c(C.D) + '+' + c(C.E) + '-' + c(C.ND) + '+' + c(C.SB) + '+' + c(C.HB) + ')';
}

/** 表示形式：D は小数1桁、E は小数2桁、決定点は小数3桁 */
function liveApi_applyScoreFormats_(sheet) {
  var C = CONFIG.COLUMNS;
  var start = CONFIG.DATA_START_ROW;
  var rows = Math.max(sheet.getMaxRows() - start + 1, 1);
  sheet.getRange(start, C.D, rows, 1).setNumberFormat('0.0');
  sheet.getRange(start, C.E, rows, 1).setNumberFormat('0.00');
  [C.ND, C.SB, C.HB].forEach(function (col) {
    sheet.getRange(start, col, rows, 1).setNumberFormat('0.0##');
  });
  sheet.getRange(start, C.SCORE, rows, 1).setNumberFormat('0.000');
}

/**
 * 旧レイアウト（J列 = 決定点）から新レイアウト（J列 = 高校加点 / K列 = 決定点）へ移行する。
 * J1 が「決定点」のときだけ実行し、既に移行済みなら何もしない（何度実行しても安全）。
 */
function liveApi_migrateHighSchoolBonus() {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = liveApi_getSpreadsheet_().getSheetByName(CONFIG.SCORE_SHEET_NAME);
    if (!sheet) return 'no sheet';
    var C = CONFIG.COLUMNS;
    var hbHead = String(sheet.getRange(1, C.HB).getDisplayValue()).trim();
    if (hbHead === '高校加点') return 'already migrated';
    if (hbHead !== '決定点') return 'skipped: unexpected header "' + hbHead + '"';

    sheet.insertColumnBefore(C.HB);
    sheet.getRange(1, C.SB).copyTo(sheet.getRange(1, C.HB), { formatOnly: true });
    sheet.getRange(1, C.HB).setValue('高校加点');

    // 決定点の数式を「＋高校加点」入りに更新（値のセルはそのまま）
    var last = sheet.getLastRow();
    var start = CONFIG.DATA_START_ROW;
    var updated = 0;
    if (last >= start) {
      var formulas = sheet.getRange(start, C.SCORE, last - start + 1, 1).getFormulas();
      for (var i = 0; i < formulas.length; i++) {
        if (formulas[i][0]) {
          sheet.getRange(start + i, C.SCORE).setFormula(liveApi_scoreFormula_(start + i));
          updated++;
        }
      }
    }
    liveApi_applyScoreFormats_(sheet);
    SpreadsheetApp.flush();
    CacheService.getScriptCache().remove(CONFIG.CACHE_KEY);
    return 'migrated: formulas updated=' + updated;
  } finally {
    lock.releaseLock();
  }
}

function liveApi_entryNum_(v, label, range, required) {
  var s = (v === null || v === undefined) ? '' : String(v).trim();
  if (s === '') {
    if (required) throw new Error(label + ' を入力してください。');
    return 0;
  }
  var n = liveApi_toNumber_(s);
  if (n === null) throw new Error(label + ' は数値で入力してください。');
  var a = Math.abs(n);
  if (label !== 'ND' && n < range[0]) throw new Error(label + ' は ' + range[0] + ' 以上で入力してください。');
  if (a > range[1]) throw new Error(label + ' は ' + range[1] + ' 以下で入力してください。');
  return liveApi_round3_(n);
}
