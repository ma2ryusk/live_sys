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

  // 観客用 速報ページ（GitHub Pages）の URL。メニュー「速報ページのURLを出力」で配信設定シートに書き出す
  PUBLIC_PAGE_URL: 'https://ma2ryusk.github.io/live_sys/',
  PUBLIC_PAGE_LABEL: '速報ページURL（観客用）',
  PUBLIC_PAGE_QR_LABEL: '速報ページQRコード',
  // GAS Web アプリの URL（/exec）。得点入力画面の URL はこれ + ?mode=entry。空欄なら ScriptApp から取得
  WEBAPP_URL: 'https://script.google.com/macros/s/AKfycbyoM59BTqZ1QXnnuWLX4sFk9_gSvqjqYsDDlv0A9YLT6pIrA1s9CkVDXXAMBbhcZOgP/exec',
  ENTRY_URL_LABEL: '得点入力URL（記録係用）',
  ENTRY_URL_QR_LABEL: '得点入力QRコード',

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
    videoId: liveApi_extractVideoId(videoRaw) || liveApi_videoIdFromLink_(sheet, c.VIDEO),
    status: liveApi_normalizeStatus_(statusRaw),
    announcement: announcement,
    timetable: timetable
  };
}

/** URL を貼ると動画タイトルの表示に変わることがあるため、セルのリンク先からも動画IDを探す */
function liveApi_videoIdFromLink_(sheet, a1) {
  if (!sheet || !a1) return '';
  try {
    var rich = sheet.getRange(a1).getRichTextValue();
    if (!rich) return '';
    var urls = [rich.getLinkUrl()].concat(rich.getRuns().map(function (run) { return run.getLinkUrl(); }));
    for (var i = 0; i < urls.length; i++) {
      var id = liveApi_extractVideoId(urls[i]);
      if (id) return id;
    }
  } catch (err) {
    console.warn('liveApi_videoIdFromLink_: ' + err);
  }
  return '';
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
    // D と E が両方入っていて 0 点なら、未入力ではなく本当の 0 点
    if (sc.status === 'pending' && liveApi_toNumber_(v[C.SCORE - 1]) === 0 &&
        liveApi_toNumber_(v[C.D - 1]) !== null && liveApi_toNumber_(v[C.E - 1]) !== null) {
      sc = { status: 'done', score: 0, note: '' };
    }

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
 * req = { row, name, event, action: 'score'|'skip'|'clear', d, e, nd, sb, hb, note }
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
    // 同じ選手が複数の種目に出るため、種目も照合する
    var eventNow = String(sheet.getRange(row, C.EVENT).getDisplayValue() || '').trim();
    if (req.event !== undefined && req.event !== null && eventNow !== String(req.event).trim()) {
      throw new Error('シートの行が変更されています（種目が違います）。一覧を更新してからやり直してください。');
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
      // 数式が無い行（DNS にした後など）は数式を入れ直し、後からシートで直しても再計算されるようにする
      if (!hasFormula) scoreCell.setFormula(liveApi_scoreFormula_(row));
      result = total;
    } else if (action === 'skip') {
      liveApi_clearSubs_(sheet, row);
      scoreCell.setValue(String(req.note || 'DNS').slice(0, 20));
    } else if (action === 'clear') {
      liveApi_clearSubs_(sheet, row);
      if (!hasFormula) scoreCell.setFormula(liveApi_scoreFormula_(row));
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
  return '=IF(OR(' + c(C.D) + '="",' + c(C.E) + '=""),"",MAX(0,' +
    c(C.D) + '+' + c(C.E) + '-' + c(C.ND) + '+' + c(C.SB) + '+' + c(C.HB) + '))';
}

/** 表示形式：D は小数1桁、E は小数3桁、決定点は小数3桁 */
function liveApi_applyScoreFormats_(sheet) {
  var C = CONFIG.COLUMNS;
  var start = CONFIG.DATA_START_ROW;
  var rows = Math.max(sheet.getMaxRows() - start + 1, 1);
  sheet.getRange(start, C.D, rows, 1).setNumberFormat('0.0');
  sheet.getRange(start, C.E, rows, 1).setNumberFormat('0.000');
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

/* ============================================================
 *  マニュアルシート
 *  エディタから liveApi_createManualSheet を実行するか、
 *  スプレッドシートのメニュー「速報システム → マニュアルを作成／更新」から作成。
 *  既にある場合は内容を作り直す（他のシートには触れない）。
 * ============================================================ */

const MANUAL_SHEET_NAME = 'マニュアル';

/** スプレッドシートを開いたときにメニューを追加 */
function onOpen() {
  liveApi_onOpen();
}

function liveApi_onOpen() {
  try {
    SpreadsheetApp.getUi().createMenu('速報システム')
      .addItem('選手名簿シートを作成', 'liveApi_createRosterSheet')
      .addItem('名簿から速報集計を作成', 'liveApi_buildScoreFromRoster')
      .addSeparator()
      .addItem('速報ページ・入力画面のURLを出力', 'liveApi_writePublicPageUrl')
      .addItem('マニュアルを作成／更新', 'liveApi_createManualSheet')
      .addItem('速報キャッシュをクリア', 'liveApi_clearCache')
      .addToUi();
  } catch (err) {
    console.warn('liveApi_onOpen: ' + err);
  }
}

/** 「マニュアル」シートを作成（既存なら作り直し） */
function liveApi_createManualSheet() {
  var ss = liveApi_getSpreadsheet_();
  // 既存のマニュアルは削除して同じ位置に作り直す
  // （clear() では結合セル・行の高さが残り、行数が変わると本文が結合セルに隠れるため）
  var sheet = ss.getSheetByName(MANUAL_SHEET_NAME);
  var pos = 0;
  if (sheet) {
    pos = sheet.getIndex() - 1;
    if (ss.getSheets().length === 1) ss.insertSheet(); // 最後の 1 枚は削除できないため
    ss.deleteSheet(sheet);
  }
  sheet = ss.insertSheet(MANUAL_SHEET_NAME, Math.min(pos, ss.getSheets().length));

  var C = CONFIG.COLUMNS;
  var col = function (n) { return liveApi_colLetter_(n) + '列'; };
  var cell = CONFIG.SETTINGS_CELLS;
  var set = CONFIG.SETTINGS_SHEET_NAME;
  var score = CONFIG.SCORE_SHEET_NAME;
  var sbv = CONFIG.ENTRY_SB_VALUE;
  var L = CONFIG.ENTRY_LIMITS;
  var currentUnit = { event: '種目ごと', group: '班ごと', event_group: '種目×班ごと' }[CONFIG.CURRENT_KEY] || '種目ごと';

  // ['#', 見出し] = セクション / [項目, 説明] = 本文 / ['', ''] = 空行
  var rows = [
    ['#', '1. このシステムについて'],
    ['概要', 'YouTube ライブ映像と得点速報を 1 画面にまとめた、スマホ向けの速報システムです。このスプレッドシートがデータの元になります。'],
    ['観客用 速報ページ', CONFIG.PUBLIC_PAGE_URL + '（GitHub Pages で公開している index.html）。メニュー「速報システム → 速報ページ・入力画面のURLを出力」で配信設定シートに URL と QR コードを書き出せます。15 秒ごとに自動更新され、映像・試技中の選手・得点・ランキング・連絡事項を表示します。'],
    ['得点入力画面', 'GAS の Web アプリ URL の末尾に ?mode=entry を付けた URL。記録係がスマホで得点を入力すると、この「' + score + '」シートに書き込まれます。'],
    ['反映までの時間', '最大で約 35 秒（API キャッシュ ' + CONFIG.CACHE_SECONDS + ' 秒 ＋ ページの自動更新 15 秒）。シートを手で編集した場合や入力画面から保存した場合はキャッシュが即時クリアされます。'],
    ['', ''],

    ['#', '2. シート「' + set + '」（配信の設定）'],
    [cell.TITLE + '：大会タイトル', '速報ページ上部に表示されます。空欄なら「' + CONFIG.DEFAULT_TITLE + '」。'],
    [cell.VIDEO + '：YouTube URL / 動画ID', 'YouTube の共有 URL をそのまま貼り付け（youtu.be/…、youtube.com/live/…?feature=share、watch?v=…、11 桁の ID 単体いずれも可）。動画IDは自動で取り出されます。'],
    [cell.STATUS + '：配信ステータス', 'LIVE（配信中）／ STANDBY（待機）／ ENDED（終了）。「配信中」「待機」「終了」と日本語でも可。不明な値は ' + CONFIG.DEFAULT_STATUS + ' 扱い。'],
    [cell.ANNOUNCEMENT + '：連絡事項', '速報ページの「進行・連絡事項」に表示。セル内改行（Alt+Enter）もそのまま反映されます。'],
    [cell.TIMETABLE + '：タイムテーブル（任意）', '1 行 1 項目。先頭が時刻（例：9:00 受付）なら表形式で表示されます。空欄なら表示しません。'],
    ['', ''],

    ['#', '3. シート「' + score + '」（選手・得点の一覧）'],
    ['選手の登録（おすすめ）', 'メニュー「速報システム → 選手名簿シートを作成」で「' + ROSTER_SHEET_NAME + '」シートを作り、1 選手 1 行（班・班内の順・所属・氏名・性別）で登録します。種目を選ぶ必要はなく、男子は ' + ROSTER_EVENTS['男子'].length + ' 種目、女子は ' + ROSTER_EVENTS['女子'].length + ' 種目すべてに出場する前提で作られます。出場しない種目は入力画面の「DNS（種目棄権）」で記録してください。メニュー「名簿から速報集計を作成」でこのシートが「種目 → 班 → 班内の順」に並んで作られます。採点済みの得点は引き継がれるので、大会中に選手を追加・変更しても作り直せます。'],
    ['行のルール', CONFIG.DATA_START_ROW - 1 + ' 行目は見出し、' + CONFIG.DATA_START_ROW + ' 行目以降がデータ。氏名が空欄の行は無視されます。行は必ず試技順に並べてください。'],
    [col(C.GROUP) + '：班', '組（例：1班）。入力画面の「組」プルダウンになります。'],
    [col(C.ORDER) + '：試技順', '数字または文字。'],
    [col(C.TEAM) + '：所属', '学校名・クラブ名など。'],
    [col(C.NAME) + '：氏名', '必須。空欄の行は読み飛ばされます。'],
    [col(C.EVENT) + '：種目', 'ゆか・あん馬 など。入力画面の「種目」プルダウンになります。'],
    [col(C.D) + '：Dスコア', '小数 1 桁表示。入力範囲 ' + L.D[0] + '〜' + L.D[1] + '。'],
    [col(C.E) + '：Eスコア', '小数 3 桁表示。入力範囲 ' + L.E[0] + '〜' + L.E[1] + '。'],
    [col(C.ND) + '：ND（減点）', '正の値で入力（マイナス付きで入力しても正の値として扱います）。入力範囲 0〜' + L.ND[1] + '。'],
    [col(C.SB) + '：SB（加点）', '入力画面では「有り（+' + sbv + '）／無し」のボタンで切り替え。'],
    [col(C.HB) + '：高校加点', '入力範囲 ' + L.HB[0] + '〜' + L.HB[1] + '。'],
    [col(C.SCORE) + '：決定点', '決定点 ＝ D ＋ E − ND ＋ SB ＋ 高校加点（0 未満は 0）。小数 3 桁表示。数式でも値でも可。「棄権」「DNS」など文字を入れると棄権扱い。'],
    ['', ''],

    ['#', '4. 選手の状態（速報ページ・入力画面の表示）'],
    ['採点完了', '決定点に数値が入っている。得点と D/E/ND/SB/高校加点の内訳を表示し、ランキング対象。'],
    ['試技中', '決定点が未入力の選手のうち、' + currentUnit + 'にシートの上から最初の 1 名。オレンジ枠で強調。'],
    ['待機', 'それ以外の未入力の選手。'],
    ['DNS・棄権', '決定点に文字（DNS・棄権 等）が入っている。グレー表示・ランキング対象外。'],
    ['0 点の扱い', CONFIG.ZERO_SCORE_AS_EMPTY ? 'D と E が両方入っていれば 0 点として採点完了。どちらかが空欄で決定点が 0 のときは「未入力」として扱います。' : '決定点の 0 は採点完了として扱います。'],
    ['', ''],

    ['#', '5. 得点入力画面の使い方（記録係）'],
    ['① 画面を開く', 'Web アプリ URL の末尾に ?mode=entry を付けてスマホで開く（ログイン不要）。'],
    ['② 選手を選ぶ', '「組」→「種目」→「選手」をプルダウンで選択。組・種目を選ぶと試技中の選手が自動で選ばれます。「◀ 前の選手／次の選手 ▶」でも移動可。選んだ組・種目は端末に記憶されます。'],
    ['③ 得点を入力', 'D / E / ND / 高校加点 を入力し、SB はボタンで有り／無しを切り替え。決定点がその場で計算表示されます。D と E は必須。'],
    ['④ 確定', '「確定して速報に反映」→ 確認 → OK。シートに書き込まれ、同じ組・種目の次の選手に自動で進みます。'],
    ['DNS（種目棄権）', '選手がその種目に出場しないときは「DNS（種目棄権）」を押します。決定点が「DNS」になり、ランキングの対象外になって次の選手に進みます。'],
    ['修正・取消', '採点済みの選手を選ぶと得点の修正ができます。「採点を取り消す」「DNSを取り消す」で未採点に戻ります。'],
    ['決定点が数式の場合', 'K 列の数式は残し、D〜高校加点だけを書き込みます。数式が無い行（DNS を取り消したときなど）には数式を入れ直します。'],
    ['複数台での入力', '一覧は 20 秒ごとに自動更新。種目ごとに分担して入力できます。最新状態は右上「更新」で即取得。'],
    ['エラーが出たとき', '「シートの行が変更されています」→ 入力中に行の挿入・並べ替えがあったため。「更新」を押してやり直してください（別の選手に書き込まれることはありません）。'],
    ['', ''],

    ['#', '6. 当日の流れ'],
    ['開場前', set + ' の ' + cell.STATUS + ' を STANDBY。観客に速報ページの URL（QR コード）を案内。'],
    ['配信開始', 'YouTube で配信開始 → ' + cell.VIDEO + ' に URL を貼る → ' + cell.STATUS + ' を LIVE。'],
    ['競技中', '記録係が入力画面から得点を確定（またはシートの決定点を直接入力）。新しい得点は速報ページ上部に「【速報】」バナーで表示。'],
    ['連絡', cell.ANNOUNCEMENT + ' を書き換えると速報ページの連絡事項に反映。'],
    ['終了', cell.STATUS + ' を ENDED（動画IDが残っていればアーカイブとして再生可能）。'],
    ['', ''],

    ['#', '7. 注意事項'],
    ['入力画面の URL', '認証がないため、URL を知っている人は誰でも得点を書き込めます。入力係以外に共有しないでください（観客には速報ページだけを案内）。'],
    ['個人情報', '速報ページと API は誰でも閲覧できるため、選手氏名・所属は公開情報になります。必要に応じて同意を得るかイニシャル表記に。'],
    ['YouTube 限定公開', '「URL を知っている人なら誰でも見られる」設定です。YouTube 側で「埋め込みを許可」をオンにしてください。'],
    ['シート名・列', 'シート名・セル位置・列の並びを変えるとプログラムが読めなくなります。変更する場合は Code.gs 冒頭の CONFIG も合わせて修正してください。'],
    ['', ''],

    ['#', '8. 困ったとき'],
    ['速報ページが「再接続中…」のまま', 'Web アプリのアクセス権が「全員」か、API URL をブラウザで開いて {"ok":true,...} が表示されるかを確認。'],
    ['得点がなかなか反映されない', 'メニュー「速報システム → 速報キャッシュをクリア」を実行。別シートを参照する数式の場合は CONFIG.CACHE_CLEAR_EXTRA_SHEETS にそのシート名を追加。'],
    ['映像が再生できない', 'YouTube で「埋め込みを許可」がオンか、' + cell.VIDEO + ' の URL が正しいかを確認。'],
    ['「試技中」の選手がずれる', '行が試技順に並んでいるか、前の選手の決定点が入っているかを確認。'],
    ['コードを直したのに反映されない', 'Apps Script の「デプロイ → デプロイを管理 → 編集 → 新バージョン」で再デプロイ（URL は変わりません）。'],
    ['', ''],
    ['', 'このシートはメニュー「速報システム → マニュアルを作成／更新」でいつでも作り直せます。（作成日時：' + Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy/MM/dd HH:mm') + '）']
  ];

  // タイトル行
  sheet.getRange('A1:B1').merge()
    .setValue('練習大会 ライブ速報システム 操作マニュアル')
    .setFontSize(16).setFontWeight('bold').setFontColor('#ffffff').setBackground('#0f2342')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 40);

  var start = 3;
  var values = rows.map(function (r) { return r[0] === '#' ? [r[1], ''] : r; });
  var body = sheet.getRange(start, 1, values.length, 2);
  body.setValues(values).setWrap(true).setVerticalAlignment('top').setFontSize(10);

  rows.forEach(function (r, i) {
    var rowNo = start + i;
    if (r[0] === '#') {
      sheet.getRange(rowNo, 1, 1, 2).merge()
        .setFontSize(12).setFontWeight('bold').setFontColor('#0f2342').setBackground('#dbe4f0');
      sheet.setRowHeight(rowNo, 28);
    } else if (r[0]) {
      sheet.getRange(rowNo, 1).setFontWeight('bold').setBackground('#f1f5f9');
      sheet.getRange(rowNo, 1, 1, 2).setBorder(null, null, true, null, null, null, '#d0d7e2', SpreadsheetApp.BorderStyle.SOLID);
    } else if (r[1]) {
      sheet.getRange(rowNo, 2).setFontColor('#64748b').setFontStyle('italic');
    }
  });

  sheet.setColumnWidth(1, 220);
  sheet.setColumnWidth(2, 640);
  sheet.setFrozenRows(1);
  sheet.setHiddenGridlines(true);
  // 余分な列を削除して見やすく
  if (sheet.getMaxColumns() > 2) sheet.deleteColumns(3, sheet.getMaxColumns() - 2);

  ss.setActiveSheet(sheet);
  return 'マニュアルを作成しました: ' + rows.length + ' 行';
}

/* ============================================================
 *  選手名簿 → 速報集計
 *  「選手名簿」シートに 1 選手 1 行で登録し、性別（男子／女子）を選ぶ。
 *  男子は 6 種目・女子は 4 種目すべてに出場する前提で展開する。
 *  出場しない種目は、入力画面の「DNS（種目棄権）」で記録する。
 *  メニュー「速報システム → 名簿から速報集計を作成」で
 *  速報集計を「種目 → 班 → 班内の順」に並べて作り直す。
 *  採点済みの得点（D〜高校加点・決定点）は 氏名×種目 で引き継ぐ。
 * ============================================================ */

const ROSTER_SHEET_NAME = '選手名簿';
// 性別ごとの全種目（この順に速報集計へ並ぶ）。
// 種目名ごとにランキングを出すため、男女で重なる ゆか・跳馬 は女子側の名前を分けている
const ROSTER_EVENTS = {
  '男子': ['ゆか', 'あん馬', 'つり輪', '跳馬', '平行棒', '鉄棒'],
  '女子': ['女子跳馬', '段違い平行棒', '平均台', '女子ゆか']
};
const ROSTER_HEAD = ['班', '班内の順', '所属', '氏名', '性別']; // A〜E列
const ROSTER_SEX_COL = 5;
const ROSTER_ROWS = 150;     // 性別のプルダウンを用意する行数

/** 「選手名簿」シートを作成。速報集計に選手がいれば名簿に取り込む。既にあれば開くだけ。 */
function liveApi_createRosterSheet() {
  var ss = liveApi_getSpreadsheet_();
  var sheet = ss.getSheetByName(ROSTER_SHEET_NAME);
  if (sheet) {
    var upgraded = liveApi_upgradeRoster_(sheet);
    ss.setActiveSheet(sheet);
    liveApi_toast_(upgraded
      ? '「' + ROSTER_SHEET_NAME + '」の種目チェック欄を「性別」に置き換えました。性別を確認してください。'
      : '「' + ROSTER_SHEET_NAME + '」は既にあります。');
    return upgraded ? 'upgraded' : 'exists';
  }

  // 既存の速報集計から選手と種目を取り込む
  var C = CONFIG.COLUMNS;
  var score = ss.getSheetByName(CONFIG.SCORE_SHEET_NAME);
  var athletes = [], byKey = {};
  if (score && score.getLastRow() >= CONFIG.DATA_START_ROW) {
    var v = score.getRange(CONFIG.DATA_START_ROW, 1, score.getLastRow() - CONFIG.DATA_START_ROW + 1, C.SCORE).getDisplayValues();
    v.forEach(function (r) {
      var name = String(r[C.NAME - 1]).trim();
      if (!name) return;
      var ev = String(r[C.EVENT - 1]).trim();
      var group = String(r[C.GROUP - 1]).trim();
      var k = group + '\u0001' + name;
      if (!byKey[k]) {
        byKey[k] = { group: group, team: String(r[C.TEAM - 1]).trim(), name: name, events: [] };
        athletes.push(byKey[k]);
      }
      if (ev) byKey[k].events.push(ev);
    });
  }

  sheet = ss.insertSheet(ROSTER_SHEET_NAME, 0);
  var width = ROSTER_HEAD.length;
  sheet.getRange(1, 1, 1, width).setValues([ROSTER_HEAD])
    .setFontWeight('bold').setBackground('#0f2342').setFontColor('#ffffff').setHorizontalAlignment('center');

  // 班ごとの順番を振って書き込み
  if (athletes.length) {
    var seq = {};
    var rows = athletes.map(function (a) {
      seq[a.group] = (seq[a.group] || 0) + 1;
      return [a.group, seq[a.group], a.team, a.name].concat([liveApi_guessSex_(a.events)]);
    });
    sheet.getRange(2, 1, rows.length, width).setValues(rows);
  }

  var n = Math.max(ROSTER_ROWS, athletes.length + 50);
  if (sheet.getMaxRows() < n + 1) sheet.insertRowsAfter(sheet.getMaxRows(), n + 1 - sheet.getMaxRows());
  liveApi_formatRosterSex_(sheet, n);
  sheet.getRange(2, 2, n, 1).setHorizontalAlignment('center');
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(4);
  sheet.setColumnWidth(1, 70);
  sheet.setColumnWidth(2, 70);
  sheet.setColumnWidth(3, 130);
  sheet.setColumnWidth(4, 140);
  // 交互の背景色で見やすく
  sheet.getRange(1, 1, n + 1, width).applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, true, false);

  ss.setActiveSheet(sheet);
  liveApi_toast_('「' + ROSTER_SHEET_NAME + '」を作成しました' + (athletes.length ? '（' + athletes.length + ' 名を取り込み）' : '') + '。');
  return 'created: ' + athletes.length;
}

/** 種目名から性別を推定（男女どちらにもある種目しか無ければ空欄＝本人が選ぶ） */
function liveApi_guessSex_(events) {
  var has = function (list) { return events.some(function (ev) { return list.indexOf(ev) !== -1; }); };
  if (has(ROSTER_EVENTS['女子'])) return '女子';
  if (has(['あん馬', 'つり輪', '平行棒', '鉄棒'])) return '男子';
  return '';
}

/** 性別列の見出しの注釈・プルダウン・列幅 */
function liveApi_formatRosterSex_(sheet, n) {
  sheet.getRange(1, 1).setNote('1 選手 1 行で登録し、性別を選びます。種目を選ぶ必要はありません。\n' +
    '男子：' + ROSTER_EVENTS['男子'].join('・') + '\n女子：' + ROSTER_EVENTS['女子'].join('・') + '\n' +
    '出場しない種目は、得点入力画面の「DNS（種目棄権）」で記録します。\n' +
    '登録が終わったらメニュー「速報システム → 名簿から速報集計を作成」。');
  sheet.getRange(2, ROSTER_SEX_COL, n, 1)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(Object.keys(ROSTER_EVENTS), true).setAllowInvalid(false).build())
    .setHorizontalAlignment('center');
  sheet.setColumnWidth(ROSTER_SEX_COL, 80);
}

/** 旧形式（E 列以降が種目のチェック欄）の名簿を「性別」列に置き換える。置き換えたら true */
function liveApi_upgradeRoster_(sheet) {
  var lastCol = Math.max(sheet.getLastColumn(), ROSTER_SEX_COL);
  var rows = Math.max(sheet.getLastRow(), 2);
  var vals = sheet.getRange(1, 1, rows, lastCol).getValues();
  if (String(vals[0][ROSTER_SEX_COL - 1]).trim() === '性別') return false;

  // 見出しがあり、中身がチェック（TRUE/FALSE）だけの列＝旧形式の種目列
  var old = [];
  for (var c = ROSTER_SEX_COL - 1; c < lastCol; c++) {
    var body = vals.slice(1).map(function (r) { return r[c]; });
    if (String(vals[0][c]).trim() && body.some(function (x) { return typeof x === 'boolean'; }) &&
        body.every(function (x) { return x === '' || typeof x === 'boolean'; })) old.push(c);
  }
  var sex = vals.slice(1).map(function (r) {
    if (!String(r[3]).trim()) return [''];
    return [liveApi_guessSex_(old.filter(function (c) { return r[c] === true; }).map(function (c) { return String(vals[0][c]).trim(); }))];
  });

  sheet.insertColumnAfter(ROSTER_SEX_COL - 1);
  for (var i = old.length - 1; i >= 0; i--) sheet.deleteColumn(old[i] + 2); // 1 始まり＋挿入した 1 列分
  sheet.getRange(1, ROSTER_SEX_COL).setValue('性別');
  sheet.getRange(2, ROSTER_SEX_COL, sex.length, 1).setValues(sex);
  liveApi_formatRosterSex_(sheet, Math.min(Math.max(ROSTER_ROWS, rows + 50), sheet.getMaxRows() - 1));
  return true;
}

/** 名簿の内容を読み取る */
function liveApi_readRoster_(sheet) {
  liveApi_upgradeRoster_(sheet);
  var lastRow = sheet.getLastRow();
  var athletes = [], seen = {}, dup = [], noSex = [];
  if (lastRow >= 2) {
    var vals = sheet.getRange(2, 1, lastRow - 1, ROSTER_SEX_COL).getValues();
    vals.forEach(function (r, i) {
      var name = String(r[3]).trim();
      if (!name) return;
      if (seen[name]) dup.push(name);
      seen[name] = true;
      var s = String(r[ROSTER_SEX_COL - 1]).trim();
      var sex = s.charAt(0) === '男' ? '男子' : s.charAt(0) === '女' ? '女子' : '';
      if (!sex) noSex.push(name);
      var ord = r[1];
      athletes.push({
        group: String(r[0]).trim(),
        order: (ord === '' || ord === null || isNaN(Number(ord))) ? Infinity : Number(ord),
        line: i,
        team: String(r[2]).trim(),
        name: name,
        sex: sex,
        events: ROSTER_EVENTS[sex] || []
      });
    });
  }
  if (dup.length) {
    throw new Error('「' + ROSTER_SHEET_NAME + '」に同じ氏名が複数あります：' + dup.join('、') +
      '\n同姓同名の場合は「山田 太郎(2年)」のように区別できる名前にしてください。');
  }
  if (noSex.length) {
    throw new Error('「' + ROSTER_SHEET_NAME + '」の E 列「性別」が選ばれていない選手がいます：' + noSex.join('、') +
      '\n男子か女子を選んでから、もう一度実行してください。');
  }
  var events = [];
  Object.keys(ROSTER_EVENTS).forEach(function (sex) {
    if (athletes.some(function (a) { return a.sex === sex; })) events = events.concat(ROSTER_EVENTS[sex]);
  });
  return { events: events, athletes: athletes };
}

/** 名簿から速報集計を作り直す（採点済みの得点は引き継ぐ） */
function liveApi_buildScoreFromRoster() {
  var ss = liveApi_getSpreadsheet_();
  var ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (e) { /* エディタ実行時 */ }
  var say = function (msg) { if (ui) ui.alert(msg); else console.log(msg); };

  var roster = ss.getSheetByName(ROSTER_SHEET_NAME);
  if (!roster) {
    say('「' + ROSTER_SHEET_NAME + '」シートがありません。メニュー「速報システム → 選手名簿シートを作成」から作成してください。');
    return 'no roster';
  }

  var data;
  try { data = liveApi_readRoster_(roster); } catch (err) { say(err.message); return 'error'; }

  // 班の並び順：名簿に最初に出てきた順
  var groupOrder = {};
  data.athletes.forEach(function (a) { if (!(a.group in groupOrder)) groupOrder[a.group] = Object.keys(groupOrder).length; });
  var sorted = data.athletes.slice().sort(function (a, b) {
    return (groupOrder[a.group] - groupOrder[b.group]) || (a.order === b.order ? 0 : a.order - b.order) || (a.line - b.line);
  });

  // 種目 → 班 → 班内の順 で並べる
  var list = [];
  data.events.forEach(function (ev) {
    var n = 0;
    sorted.forEach(function (a) {
      if (a.events.indexOf(ev) !== -1) list.push({ a: a, event: ev, order: ++n });
    });
  });
  if (!list.length) { say('「' + ROSTER_SHEET_NAME + '」に選手が登録されていません。'); return 'empty'; }

  var C = CONFIG.COLUMNS;
  var start = CONFIG.DATA_START_ROW;
  var score = ss.getSheetByName(CONFIG.SCORE_SHEET_NAME);
  if (!score) {
    liveApi_setupSheets();
    score = ss.getSheetByName(CONFIG.SCORE_SHEET_NAME);
    if (score.getLastRow() >= start) score.getRange(start, 1, score.getLastRow() - start + 1, C.SCORE).clearContent();
  }

  // 名簿に無くなる採点済みの行（氏名・種目）
  var lostOf = function (keep) {
    var names = {};
    list.forEach(function (x) { names[x.a.name + '\u0001' + x.event] = true; });
    return Object.keys(keep).filter(function (k) { return !names[k]; })
      .map(function (k) { return k.replace('\u0001', '・'); });
  };

  // 確認ダイアログはロックの外で出す（ダイアログ表示中に入力画面からの保存が止まらないように）
  var pre = liveApi_collectScores_(score);
  var preLost = lostOf(pre.keep);
  if (ui) {
    var msg = '「' + CONFIG.SCORE_SHEET_NAME + '」を名簿から作り直します。\n\n' +
      '・' + Object.keys(ROSTER_EVENTS).map(function (sex) {
        return sex + ' ' + data.athletes.filter(function (a) { return a.sex === sex; }).length + ' 名';
      }).join('、') + ' / ' + list.length + ' 試技（' + data.events.join('・') + '）\n' +
      '・採点済みの得点 ' + (pre.count - preLost.length) + ' 件は引き継ぎます。';
    if (preLost.length) {
      msg += '\n\n⚠ 次の ' + preLost.length + ' 件は名簿に無いため得点が消えます：\n' + preLost.slice(0, 15).join('\n') +
        (preLost.length > 15 ? '\n…ほか ' + (preLost.length - 15) + ' 件' : '');
    }
    msg += '\n\n実行しますか？';
    if (ui.alert('名簿から速報集計を作成', msg, ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return 'cancelled';
  } else if (preLost.length) {
    throw new Error('名簿に無い採点済みの行があります（' + preLost.join('、') + '）。メニューから実行してください。');
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    // ロック後に読み直す（確認中に入力画面から保存された得点も引き継ぐ）
    var keep = liveApi_collectScores_(score).keep;
    var newLost = lostOf(keep).filter(function (k) { return preLost.indexOf(k) === -1; });
    if (newLost.length) {
      say('確認中に、名簿に無い選手の得点が入力されました（' + newLost.join('、') + '）。\n内容を確認してからもう一度実行してください。');
      return 'aborted';
    }

    var out = list.map(function (x, i) {
      var row = start + i;
      var r = [];
      for (var c = 0; c < C.SCORE; c++) r.push('');
      r[C.GROUP - 1] = x.a.group;
      r[C.ORDER - 1] = x.order;
      r[C.TEAM - 1] = x.a.team;
      r[C.NAME - 1] = x.a.name;
      r[C.EVENT - 1] = x.event;
      var k = keep[x.a.name + '\u0001' + x.event];
      if (k) {
        k.used = true;
        [C.D, C.E, C.ND, C.SB, C.HB].forEach(function (col, j) { r[col - 1] = k.subs[j]; });
        r[C.SCORE - 1] = k.formula ? liveApi_scoreFormula_(row) : k.score;
      } else {
        r[C.SCORE - 1] = liveApi_scoreFormula_(row);
      }
      return r;
    });

    // 書き込み（データ部分をクリアしてから一括）
    var maxRows = score.getMaxRows();
    if (maxRows >= start) score.getRange(start, 1, maxRows - start + 1, C.SCORE).clearContent();
    if (maxRows < start + out.length - 1) score.insertRowsAfter(maxRows, start + out.length - 1 - maxRows);
    score.getRange(start, 1, out.length, C.SCORE).setValues(out);
    liveApi_applyScoreFormats_(score);
    SpreadsheetApp.flush();
    CacheService.getScriptCache().remove(CONFIG.CACHE_KEY);
  } finally {
    lock.releaseLock();
  }

  liveApi_toast_('速報集計を作成しました（' + list.length + ' 試技）。');
  return 'built: ' + list.length;
}

/** 速報集計の採点済みデータを 氏名×種目 で控える */
function liveApi_collectScores_(score) {
  var C = CONFIG.COLUMNS;
  var start = CONFIG.DATA_START_ROW;
  var keep = {}, count = 0;
  var last = score.getLastRow();
  if (last >= start) {
    var rng = score.getRange(start, 1, last - start + 1, C.SCORE);
    var vals = rng.getValues(), forms = rng.getFormulas();
    vals.forEach(function (r, i) {
      var name = String(r[C.NAME - 1]).trim();
      if (!name) return;
      var subs = [C.D, C.E, C.ND, C.SB, C.HB].map(function (col) { return r[col - 1]; });
      var scoreFormula = !!forms[i][C.SCORE - 1];
      var scoreVal = scoreFormula ? '' : r[C.SCORE - 1];
      var has = subs.some(function (x) { return x !== '' && x !== null; }) || (scoreVal !== '' && scoreVal !== null);
      if (!has) return;
      var k = name + '\u0001' + String(r[C.EVENT - 1]).trim();
      if (!keep[k]) count++;
      keep[k] = { subs: subs, formula: scoreFormula, score: scoreVal, used: false };
    });
  }
  return { keep: keep, count: count };
}

function liveApi_toast_(msg) {
  try { liveApi_getSpreadsheet_().toast(msg, '速報システム', 5); } catch (e) { console.log(msg); }
}

/* ============================================================
 *  速報ページ・得点入力画面の URL 出力
 *  「配信設定」シートに次の 4 行を書き出す（URL はリンク、QR はスマホで読み取り用）。
 *    速報ページURL（観客用） / 速報ページQRコード
 *    得点入力URL（記録係用） / 得点入力QRコード
 *  既に出力済みならその行を更新し、無ければ使用中の行の 1 行下（最低でも 7 行目）に追加。
 *  ※これらの行はプログラム（速報 API）からは読みません。
 * ============================================================ */
function liveApi_writePublicPageUrl() {
  var pageUrl = String(CONFIG.PUBLIC_PAGE_URL || '').trim();
  if (!pageUrl) throw new Error('CONFIG.PUBLIC_PAGE_URL が未設定です。');
  var entryUrl = liveApi_entryUrl_();

  var ss = liveApi_getSpreadsheet_();
  var sheet = ss.getSheetByName(CONFIG.SETTINGS_SHEET_NAME);
  if (!sheet) throw new Error('シート「' + CONFIG.SETTINGS_SHEET_NAME + '」がありません。');

  var row = liveApi_findLabelRow_(sheet, CONFIG.PUBLIC_PAGE_LABEL);
  if (!row) row = Math.max(sheet.getLastRow() + 2, 7);

  liveApi_writeUrlRows_(sheet, row, CONFIG.PUBLIC_PAGE_LABEL, CONFIG.PUBLIC_PAGE_QR_LABEL, pageUrl, '');
  if (entryUrl) {
    liveApi_writeUrlRows_(sheet, row + 2, CONFIG.ENTRY_URL_LABEL, CONFIG.ENTRY_URL_QR_LABEL, entryUrl,
      '※入力画面は認証なし。記録係以外に共有しないでください');
  }

  SpreadsheetApp.flush();
  liveApi_toast_((entryUrl ? '速報ページと得点入力画面' : '速報ページ') + 'のURLを「' +
    CONFIG.SETTINGS_SHEET_NAME + '」の ' + row + ' 行目から出力しました。' +
    (entryUrl ? '' : '（Web アプリ URL が不明なため入力URLは出力していません。CONFIG.WEBAPP_URL を設定してください）'));
  return { page: pageUrl, entry: entryUrl };
}

/** 得点入力画面の URL（Web アプリ URL + ?mode=entry）。不明なら '' */
function liveApi_entryUrl_() {
  var base = String(CONFIG.WEBAPP_URL || '').trim();
  if (!base) {
    try { base = String(ScriptApp.getService().getUrl() || ''); } catch (e) { base = ''; }
  }
  if (!base) return '';
  base = base.replace(/[?#].*$/, '');
  return base + '?mode=entry';
}

/** label 行に URL（リンク）、その下の行に QR コードを書く。note は C 列の注意書き */
function liveApi_writeUrlRows_(sheet, row, label, qrLabel, url, note) {
  var esc = function (s) { return String(s).replace(/"/g, '""'); };
  var qrSrc = 'https://api.qrserver.com/v1/create-qr-code/?size=300x300&margin=8&data=' + encodeURIComponent(url);

  sheet.getRange(row, 1, 2, 1).setValues([[label], [qrLabel]])
    .setFontWeight('bold').setBackground('#e2e8f0').setVerticalAlignment('middle');
  sheet.getRange(row, 2).setFormula('=HYPERLINK("' + esc(url) + '","' + esc(url) + '")')
    .setVerticalAlignment('middle');
  sheet.getRange(row + 1, 2).setFormula('=IMAGE("' + esc(qrSrc) + '",4,150,150)');
  sheet.setRowHeight(row + 1, 160);
  if (note) sheet.getRange(row, 3).setValue(note).setFontColor('#b91c1c').setFontWeight('bold');
}

/** A 列から見出しが一致する行番号を探す（無ければ 0） */
function liveApi_findLabelRow_(sheet, label) {
  var last = sheet.getLastRow();
  if (last < 1) return 0;
  var vals = sheet.getRange(1, 1, last, 1).getDisplayValues();
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim() === label) return i + 1;
  }
  return 0;
}
