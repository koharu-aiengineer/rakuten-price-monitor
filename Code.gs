// ============================================================
// 設定：ここを編集してください
// ============================================================

const RAKUTEN_APP_ID    = '';  // 楽天ウェブサービス アプリケーションID
const RAKUTEN_ACCESS_KEY = ''; // 楽天ウェブサービス アクセスキー

const SEARCH_KEYWORDS = [
  'ミネラルウォーター 2L 6本セット',
  'おむつ パンツ Mサイズ',
];

const HITS_PER_KEYWORD   = 5;
const REQUEST_INTERVAL_MS = 1000;
const SHEET_NAME         = '価格履歴';

/** キーワードごとの行の背景色 */
const KEYWORD_COLORS = {
  'ミネラルウォーター 2L 6本セット': '#D6EAF8', // 水色
  'おむつ パンツ Mサイズ':           '#FDE8D8', // オレンジ
};

const RAKUTEN_API_URL = 'https://openapi.rakuten.co.jp/ichibams/api/IchibaItem/Search/20260401';

// ============================================================
// メイン処理
// ============================================================

function main() {
  if (!RAKUTEN_APP_ID) { Logger.log('エラー: RAKUTEN_APP_ID が未設定'); return; }
  const sheet = getOrCreateSheet();
  initializeSheet(sheet);
  for (const keyword of SEARCH_KEYWORDS) {
    Logger.log(`検索中: ${keyword}`);
    const products = fetchRakutenProducts(keyword);
    if (products.length > 0) {
      recordToSheet(sheet, products);
      Logger.log(`  → ${products.length} 件を記録しました。`);
    } else {
      Logger.log(`  → 取得件数 0 件（スキップ）`);
    }
    Utilities.sleep(REQUEST_INTERVAL_MS);
  }
  Logger.log('完了');
}

// ============================================================
// 楽天API
// ============================================================

function fetchRakutenProducts(keyword) {
  const params = {
    applicationId: RAKUTEN_APP_ID,
    accessKey: RAKUTEN_ACCESS_KEY,
    keyword: keyword,
    hits: HITS_PER_KEYWORD,
    sort: 'standard',
    format: 'json',
    genreId: 0,
  };
  const queryString = Object.entries(params)
    .map(([k, v]) => `${encodeURIComponent(k)}=${encodeURIComponent(v)}`)
    .join('&');
  const url = `${RAKUTEN_API_URL}?${queryString}`;
  try {
    const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    const statusCode = response.getResponseCode();
    if (statusCode !== 200) {
      Logger.log(`APIエラー: ${statusCode} (keyword: ${keyword})`);
      Logger.log('レスポンス: ' + response.getContentText());
      return [];
    }
    const json = JSON.parse(response.getContentText());
    if (!json.Items || json.Items.length === 0) return [];
    const now = formatDate(new Date());
    return json.Items.map(({Item: item}) => ({
      date: now,
      keyword: keyword,
      name: item.itemName || '',
      price: item.itemPrice || 0,
      availability: item.availability === 1 ? '在庫あり' : '在庫なし',
      url: item.itemUrl || '',
    }));
  } catch (e) {
    Logger.log(`例外発生 (keyword: ${keyword}): ${e.message}`);
    return [];
  }
}

// ============================================================
// スプレッドシート操作
// ============================================================

function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  return sheet;
}

function initializeSheet(sheet) {
  if (sheet.getLastRow() === 0) {
    const headers = ['日付', '商品名', '価格（円）', '在庫', '商品URL'];
    sheet.appendRow(headers);
    const r = sheet.getRange(1, 1, 1, headers.length);
    r.setFontWeight('bold');
    r.setBackground('#4A90D9');
    r.setFontColor('#FFFFFF');
    sheet.setFrozenRows(1);
  }
}

function recordToSheet(sheet, products) {
  const rows = products.map((p) => [p.date, p.name, p.price, p.availability, p.url]);
  if (rows.length > 0) {
    const startRow = sheet.getLastRow() + 1;
    const range = sheet.getRange(startRow, 1, rows.length, rows[0].length);
    range.setValues(rows);
    const color = KEYWORD_COLORS[products[0].keyword] || null;
    if (color) range.setBackground(color);
  }
}

// ============================================================
// ユーティリティ
// ============================================================

function formatDate(date) {
  const pad = (n) => String(n).padStart(2, '0');
  return `${date.getFullYear()}/${pad(date.getMonth()+1)}/${pad(date.getDate())} ${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}`;
}

// ============================================================
// トリガー管理（手動で一度だけ実行してください）
// ============================================================

function createDailyTrigger() {
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === 'main')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('main').timeBased().everyDays(1).atHour(9).create();
  Logger.log('トリガーを登録しました（毎日 9:00 実行）。');
}
