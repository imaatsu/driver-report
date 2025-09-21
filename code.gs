/***** 設定ここから *****/
const RESPONSES_SHEET_CANDIDATES = ['フォームの回答 1', 'Form Responses 1']; // 自動判別
const REPORT_SHEET_NAME = '日報';
const UNMATCHED_SHEET_NAME = '未マッチ';
const MAX_REASONABLE_KM = 500;                     // 走行距離しきい値
const TZ = 'Asia/Tokyo';
const START_LABELS = ['出発', '開始', 'スタート'];
const END_LABELS   = ['帰着', '帰宅', '終了', 'ゴール'];

// 見出しの表記ゆれ/同義語に対応（先に一致したものを採用）
const COLS = {
  timestamp: ['タイムスタンプ','Timestamp'],
  type:      ['記録種別','記録種類','種別'],
  usage:     ['利用種別','用途','利用区分'],
  car:       ['車両','車両ID','車','車 ID','車両名'],
  driver:    ['運転者','ドライバー','運転手','運転 者'],
  odo:       ['オドメーター(km)','オドメーター','オドメータ','オド','走行距離(開始)'],
  hhmm:      ['時間(hh:mm)','時刻(hh:mm)','時刻','時間']
};
const AUX = { status: 'ステータス', pairId: 'ペアID' };
/***** 設定ここまで *****/


/**
 * 初回準備：ヘッダや補助列を自動作成
 * 実行手順：エディタ上部の実行ボタンから「setup」を1回実行（権限付与）
 */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const resp = getResponsesSheet_(ss);
  ensureAuxColumns_(resp);    // フォーム回答シートに [ステータス][ペアID] を付与
  ensureReportSheet_(ss);     // 日報シートヘッダと表示形式
  ensureUnmatchedSheet_(ss);  // 未マッチシートヘッダ
}


/**
 * フォーム送信トリガー用
 * ※スプレッドシートに「インストール型トリガー：フォーム送信時 onFormSubmit」を設定してください
 *  手動実行時は「最後の回答行」を処理するようにしています。
 */
function onFormSubmit(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // ★自己回復：転記先シートが無くても毎回用意
  ensureReportSheet_(ss);
  ensureUnmatchedSheet_(ss);

  const resp = getResponsesSheet_(ss);
  const report = ss.getSheetByName(REPORT_SHEET_NAME);
  const unmatched = ss.getSheetByName(UNMATCHED_SHEET_NAME);

  // ★手動実行（e無し）でも動かす：最後の行を処理
  const row = (e && e.range && typeof e.range.getRow === 'function')
    ? e.range.getRow()
    : resp.getLastRow();

  if (row <= 1) {
    console.log('処理対象の行がありません（ヘッダのみ）');
    return;
  }

  // イベントから今回行のデータを読み出し（ヘッダ名→値のオブジェクト）
  const { headers, rowObj } = readRowByHeaders_(resp, row);

  // 見出しの表記ゆれに強い取得
  const recTypeRaw = pickByHeaders_(rowObj, headers, COLS.type);
  const recType    = normalizeType_(recTypeRaw);
  const usage      = String(pickByHeaders_(rowObj, headers, COLS.usage) || '').trim();
  const car        = String(pickByHeaders_(rowObj, headers, COLS.car)   || '').trim();
  const driver     = String(pickByHeaders_(rowObj, headers, COLS.driver)|| '').trim();
  const odoRaw     = pickByHeaders_(rowObj, headers, COLS.odo);
  const hhmm       = pickByHeaders_(rowObj, headers, COLS.hhmm);
  const ts         = toDate_(pickByHeaders_(rowObj, headers, COLS.timestamp)) || new Date();

  const odo = toInt_(odoRaw);
  const pairKey = makePairKey_(car, driver);

  // 必須チェック（何が欠落かを理由に出す）
  const missing = [];
  if (!recType) missing.push('記録種別');
  if (!car)     missing.push('車両');
  if (!driver)  missing.push('運転者');
  if (!hhmm)    missing.push('時刻');
  if (odo === null) missing.push('オド');
  if (missing.length) {
    appendUnmatched_(unmatched, {
      ts, recType: recTypeRaw, car, driver, usage,
      odoRaw, hhmm, reason: '必須項目の欠落: ' + missing.join(', ')
    });
    return;
  }

  // 記録種別で分岐
  if (recType === 'START') {
    // 出発：何もしない（後続の帰着でペアリング）。ステータス空のまま待機。
    return;
  }

  if (recType === 'END') {
    // 帰着：直近の未処理 出発 とペアリング
    const auxMap = ensureAuxColumns_(resp); // {statusCol, pairIdCol}
    const statusCol = auxMap.statusCol;
    const pairIdCol = auxMap.pairIdCol;

    // 最新の未処理「出発」を下から検索（見出しゆれ対応）
    const startRow = findLatestUnmatchedStart_(resp, { car, driver });
    if (!startRow) {
      appendUnmatched_(unmatched, {
        ts, recType: recTypeRaw, car, driver, usage,
        odoRaw, hhmm, reason: '対応する未処理「出発」が見つかりません'
      });
      return;
    }

    // 出発側データを取得（再度、見出しゆれ対応で読む）
    const { headers: sHeaders, rowObj: startObj } = readRowByHeaders_(resp, startRow);
    const startTs   = toDate_(pickByHeaders_(startObj, sHeaders, COLS.timestamp)) || ts;
    const startHHMM = pickByHeaders_(startObj, sHeaders, COLS.hhmm);
    const startOdo  = toInt_(pickByHeaders_(startObj, sHeaders, COLS.odo));

    // 日時の組み立て（送信日の「日付」＋フォームの「hh:mm」）
    let startDT = composeDateTime_(startTs, startHHMM);
    let endDT   = composeDateTime_(ts, hhmm);

    // 深夜跨ぎ補正：帰着 < 出発 なら翌日に繰り上げ
    if (endDT.getTime() < startDT.getTime()) {
      endDT = new Date(endDT.getTime() + 24 * 60 * 60 * 1000);
    }

    // 走行距離＆使用時間
    const dist = (toInt_(odo) !== null && toInt_(startOdo) !== null)
      ? (odo - startOdo) : null;
    const hours = round2_((endDT - startDT) / (1000 * 60 * 60));

    // エラーフラグ
    let err = '';
    if (dist === null || dist < 0) err = 'オド差が負または不正';
    else if (dist > MAX_REASONABLE_KM) err = `距離がしきい値(${MAX_REASONABLE_KM}km)超過`;

    // ペアID採番
    const pairId = Utilities.getUuid();

    // 日報へ追記
    appendReport_(report, {
      startDT, endDT, car, driver, usage,
      startOdo, endOdo: odo,
      startHHMM, endHHMM: hhmm,
      dist, hours, err, pairId
    });

    // 回答シートの「ステータス」「ペアID」を両行に書き込み
    resp.getRange(startRow, statusCol).setValue('処理済み');
    resp.getRange(startRow, pairIdCol).setValue(pairId);
    resp.getRange(row,      statusCol).setValue('処理済み');
    resp.getRange(row,      pairIdCol).setValue(pairId);

    return;
  }
}


/* ========= ヘルパ ========= */

// 回答シート（日本語/英語名どちらでもOK）を取得
function getResponsesSheet_(ss) {
  for (const name of RESPONSES_SHEET_CANDIDATES) {
    const sh = ss.getSheetByName(name);
    if (sh) return sh;
  }
  throw new Error('フォーム回答シート（フォームの回答 1 / Form Responses 1）が見つかりません。');
}

// 回答シートに補助列を付与
function ensureAuxColumns_(resp) {
  const headers = resp.getRange(1, 1, 1, resp.getLastColumn()).getValues()[0];
  let statusCol = headers.indexOf(AUX.status) + 1;
  let pairIdCol = headers.indexOf(AUX.pairId) + 1;

  if (!statusCol) {
    resp.getRange(1, resp.getLastColumn() + 1).setValue(AUX.status);
    statusCol = resp.getLastColumn();
  }
  if (!pairIdCol) {
    resp.getRange(1, resp.getLastColumn() + 1).setValue(AUX.pairId);
    pairIdCol = resp.getLastColumn();
  }
  return { statusCol, pairIdCol };
}

// 日報シートを作成＆整形
function ensureReportSheet_(ss) {
  let sh = ss.getSheetByName(REPORT_SHEET_NAME);
  if (!sh) sh = ss.insertSheet(REPORT_SHEET_NAME);
  const headers = [
    '日時(出発)','日時(帰着)','車両ID','運転者','利用種別',
    'オドメーター(出発,km)','オドメーター(帰着,km)',
    '時刻(出発)','時刻(帰着)',
    '走行距離(km)','使用時間(h)','エラーフラグ','ペアID'
  ];
  if (sh.getLastRow() === 0) sh.appendRow(headers);
  sh.getRange('A:A').setNumberFormat('yyyy/MM/dd HH:mm');
  sh.getRange('B:B').setNumberFormat('yyyy/MM/dd HH:mm');
  sh.getRange('F:G').setNumberFormat('0');      // オドメーターは整数
  sh.getRange('J:J').setNumberFormat('0');      // 走行距離は整数
  sh.getRange('K:K').setNumberFormat('0.00');   // 使用時間(h)小数2桁
}

// 未マッチシートを作成
function ensureUnmatchedSheet_(ss) {
  let sh = ss.getSheetByName(UNMATCHED_SHEET_NAME);
  if (!sh) sh = ss.insertSheet(UNMATCHED_SHEET_NAME);
  const headers = [
    '受信日時','記録種別','車両ID','運転者','利用種別',
    'オドメーター(km)','時刻(hh:mm)','理由','ペア候補キー'
  ];
  if (sh.getLastRow() === 0) sh.appendRow(headers);
  sh.getRange('A:A').setNumberFormat('yyyy/MM/dd HH:mm');
}

// 日報へ追記
function appendReport_(report, rec) {
  report.appendRow([
    rec.startDT, rec.endDT, rec.car, rec.driver, rec.usage,
    rec.startOdo, rec.endOdo,
    rec.startHHMM, rec.endHHMM,
    rec.dist, rec.hours, rec.err, rec.pairId
  ]);
}

// 未マッチへ追記
function appendUnmatched_(unmatched, info) {
  unmatched.appendRow([
    info.ts, info.recType, info.car, info.driver, info.usage,
    info.odoRaw, info.hhmm, info.reason, makePairKey_(info.car, info.driver)
  ]);
}

// 指定行をヘッダ名→値のオブジェクトにして返す
function readRowByHeaders_(sheet, row) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const vals = sheet.getRange(row, 1, 1, sheet.getLastColumn()).getValues()[0];
  const obj = {};
  headers.forEach((h, i) => obj[h] = vals[i]);
  return { headers, rowObj: obj };
}

// 見出しの表記ゆれに強い値取り出し
function pickByHeaders_(rowObj, headers, candidates) {
  // exact match → スペース除去の部分一致 の順で拾う
  const list = Array.isArray(candidates) ? candidates : [candidates];
  for (const key of list) if (rowObj.hasOwnProperty(key)) return rowObj[key];

  const norm = s => String(s||'').replace(/\s+/g,'').toLowerCase();
  const headersNorm = headers.map(h => norm(h));
  for (const key of list) {
    const target = norm(key);
    const idx = headersNorm.findIndex(hn => hn.includes(target));
    if (idx !== -1) return rowObj[headers[idx]];
  }
  return '';
}

// 見出しインデックス（exact→部分一致）
function findHeaderIndex_(headers, candidates) {
  const list = Array.isArray(candidates) ? candidates : [candidates];
  // exact
  for (let i=0;i<headers.length;i++) {
    if (list.includes(headers[i])) return i;
  }
  // 部分一致（空白除去・小文字化）
  const norm = s => String(s||'').replace(/\s+/g,'').toLowerCase();
  const headersNorm = headers.map(h => norm(h));
  for (let i=0;i<headers.length;i++) {
    for (const key of list) {
      if (headersNorm[i].includes(norm(key))) return i;
    }
  }
  return -1;
}

// 最新の未処理「出発」を下から探索（見出しゆれ対応）
function findLatestUnmatchedStart_(resp, key) {
  const lastRow = resp.getLastRow();
  if (lastRow <= 1) return null;

  const headers = resp.getRange(1, 1, 1, resp.getLastColumn()).getValues()[0];
  const data = resp.getRange(2, 1, lastRow - 1, resp.getLastColumn()).getValues();

  const typeIdx   = findHeaderIndex_(headers, COLS.type);
  const carIdx    = findHeaderIndex_(headers, COLS.car);
  const drvIdx    = findHeaderIndex_(headers, COLS.driver);
  const statusIdx = headers.indexOf(AUX.status); // 追加列はexact

  for (let i = data.length - 1; i >= 0; i--) {
    const r = data[i];
    const type = normalizeType_(r[typeIdx]);
    const car  = String(r[carIdx] || '').trim();
    const drv  = String(r[drvIdx] || '').trim();
    const status = statusIdx > -1 ? String(r[statusIdx] || '').trim() : '';

    if (type === 'START' && car === key.car && drv === key.driver && !status) {
      return i + 2; // 実シート行番号（ヘッダ分+1）
    }
  }
  return null;
}

// 記録種別の正規化
function normalizeType_(val) {
  const s = String(val || '').trim();
  if (!s) return null;
  if (START_LABELS.some(x => s.includes(x))) return 'START';
  if (END_LABELS.some(x => s.includes(x))) return 'END';
  return null;
}

// キー作成（車両｜運転者）
function makePairKey_(car, driver) {
  return `${String(car||'').trim()}|${String(driver||'').trim()}`;
}

// 整数化（空なら null）
function toInt_(v) {
  if (v === null || v === undefined || v === '') return null;
  const n = Math.floor(Number(String(v).replace(/[, ]/g, '')));
  return Number.isFinite(n) ? n : null;
}

// Date or string を Date に
function toDate_(v){ try{ return v ? new Date(v) : null; }catch(e){ return null; } }

// "hh:mm" 抽出（時刻型(Date)にも対応）
function extractHM_(v) {
  if (v instanceof Date) return { h: v.getHours(), m: v.getMinutes() };
  const s = String(v||'').trim();
  const m = s.match(/(\d{1,2}):(\d{2})/);
  if (m) return { h: parseInt(m[1],10), m: parseInt(m[2],10) };
  return { h:0, m:0 };
}

// 日付＋時刻を合成
function composeDateTime_(dateLike, hhmmLike) {
  const base = new Date(dateLike);
  const { h, m } = extractHM_(hhmmLike);
  return new Date(base.getFullYear(), base.getMonth(), base.getDate(), h||0, m||0, 0);
}

// 小数2桁丸め
function round2_(n) {
  return Math.round(n * 100) / 100;
}
