/**
 * 0050 地板股與布林通道雲端全自動觀測後端 API & 排程引擎 v4.3
 * 支援：doGet(支援標準JSON、JSONP跨域讀取與寫入指令穿透)、doPost、每日 13:05 自動抓價與雙核心共振警報
 * v4.3 變更：
 *  - 週六、週日不執行（排程被觸發也會直接結束，不抓行情、不寫入、不通知）
 *  - 新增 setupTriggers()：在編輯器執行一次，自動建立「週一到週五」13:05 盤中與 14:35 收盤排程（並刪掉舊的每日排程）
 *  - 盤中量能改依「實際執行時間」推估全日量，排程早一點或晚一點都算得準
 *  - 核對結果會記錄除息資料抓取狀態，方便除錯
 * v4.2 變更：
 *  - 新增 verifyWithTwse_()：網頁每次打開時呼叫 ?action=VERIFY，自動向證交所核對近 4 個月日成交資料
 *    （收盤價、成交量不符就覆蓋、缺漏就補上、非交易日的假資料移除，並帶入除息金額）
 *  - 30 分鐘內重複打開不會重抓；過去月份的證交所資料會快取 6 小時，避免被證交所限流
 * v4.1 變更：
 *  - 13:05 盤中寫入的是「暫估」列；新增 runAfterCloseFix（請排 14:30～15:30）用收盤價與全日量覆蓋，指標不再被盤中估值污染
 *  - 同一天重複執行不會再新增重複列；非交易日（行情日期不是今天）自動略過
 *  - LINE Notify 已於 2025/3/31 停止服務，改用 Telegram Bot（填 TG_BOT_TOKEN / TG_CHAT_ID 即可）
 *  - 同一個訊號只通知一次（狀態有變化才發信 / 推播）
 */
const TARGETS = [
  { code: '0050', name: '元大台灣50', floor95: -4.89, floor96: -5.38 },
  { code: '2330', name: '台積電', floor95: -5.65, floor96: -6.40 },
  { code: '00631L', name: '元大台灣50正2', floor95: -9.80, floor96: -10.95 }
];
const ALERT_EMAIL = '';   // 填入你要收警報的 Email
const TG_BOT_TOKEN = '';   // Telegram：找 @BotFather 建立機器人取得
const TG_CHAT_ID = '';     // Telegram：你和機器人的聊天室 ID
const VERIFY_MONTHS = 4;              // 核對近幾個月（約 80 個交易日，足夠 60 日圖表＋20 日均線暖身）
const VERIFY_MIN_INTERVAL_MIN = 30;   // 幾分鐘內重複打開網頁不重抓

function doGet(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const params = (e && e.parameter) ? e.parameter : {};

  // v4.2：網頁打開時自動向證交所核對真實資料
  let verify = null;
  if (params.action === 'TRIGGERS') {
    let list = [];
    try { list = listTriggers_(); } catch (err) { list = [{ error: String(err) }]; }
    return ContentService.createTextOutput(JSON.stringify({ status: 'ok', version: 'v4.3', triggers: list }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (params.action === 'VERIFY') {
    try { verify = verifyWithTwse_(params.force === '1'); }
    catch (err) { verify = { status: 'error', message: String(err) }; }
  }

  // 支援從前端透過 JSONP 參數寫入單筆紀錄 (穿透沙盒 POST 限制)
  if (params.action === 'APPEND_LOG' && params.payload) {
    try {
      const item = JSON.parse(decodeURIComponent(params.payload));
      const logSheet = getOrCreateSheet(ss, 'DECISION_LOGS');
      logSheet.appendRow([
        item.date, item.source || '網頁端同步', item.close, item.ma20,
        item.biasPct, item.volRatio, item.signalType, item.adviceText
      ]);
    } catch (err) {}
  }

  // 支援從前端透過 JSONP 參數同步帳本
  if (params.action === 'SYNC_LEDGER' && params.ledger) {
    try {
      const l = JSON.parse(decodeURIComponent(params.ledger));
      saveLedgerToSheet(ss, l);
    } catch (err) {}
  }

  const payload = {
    status: 'ok',
    version: 'v4.3',
    verify: verify,
    lastVerify: JSON.parse(PropertiesService.getScriptProperties().getProperty('LAST_VERIFY_SUMMARY') || 'null'),
    updatedAt: Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy/MM/dd HH:mm:ss'),
    series: {},
    logs: [],
    ledger: null
  };

  TARGETS.forEach(t => {
    const sheet = getOrCreateSheet(ss, `DATA_${t.code}`);
    const rows = sheet.getDataRange().getValues().slice(1);
    payload.series[t.code] = rows.map(r => ({
      date: r[0], weekday: r[1], close: Number(r[2]), dividend: Number(r[3] || 0), volume: Number(r[4])
    }));
  });

  const logSheet = getOrCreateSheet(ss, 'DECISION_LOGS');
  const logRows = logSheet.getDataRange().getValues().slice(1).slice(-40);
  payload.logs = logRows.map(r => ({
    date: r[0], source: r[1], close: Number(r[2]), ma20: Number(r[3]),
    biasPct: Number(r[4]), volRatio: Number(r[5]), signalType: r[6], adviceText: r[7]
  }));

  const ledgerSheet = getOrCreateSheet(ss, 'TISA_LEDGER');
  if (ledgerSheet.getLastRow() >= 2) {
    const lr = ledgerSheet.getRange(2, 1, 1, 9).getValues()[0];
    payload.ledger = {
      monthsCompleted: Number(lr[0]), targetMonths: Number(lr[1]), monthlyAmount: Number(lr[2]),
      reserveInitial: Number(lr[3]), reserveRemaining: Number(lr[4]), totalInvested: Number(lr[5]),
      totalUnits: Number(lr[6]), dipBuyCount: Number(lr[7]), pureDcaAvgCost: Number(lr[8])
    };
  }

  const jsonStr = JSON.stringify(payload);
  if (params.callback) {
    return ContentService.createTextOutput(`${params.callback}(${jsonStr})`)
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(jsonStr)
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const data = JSON.parse(e.postData.contents);

  if (data.action === 'SEED_INIT' && data.series) {
    TARGETS.forEach(t => {
      const sheet = getOrCreateSheet(ss, `DATA_${t.code}`);
      if (sheet.getLastRow() <= 1 && Array.isArray(data.series[t.code])) {
        const rows = data.series[t.code].map(d => [d.date, d.weekday, d.close, d.dividend || 0, d.volume]);
        if (rows.length > 0) sheet.getRange(2, 1, rows.length, 5).setValues(rows);
      }
    });
    if (data.ledger) saveLedgerToSheet(ss, data.ledger);
    return ContentService.createTextOutput(JSON.stringify({ status: 'seeded' })).setMimeType(ContentService.MimeType.JSON);
  }

  if (data.action === 'SYNC_LEDGER' && data.ledger) {
    saveLedgerToSheet(ss, data.ledger);
  }

  if (data.logEntry) {
    const item = data.logEntry;
    const logSheet = getOrCreateSheet(ss, 'DECISION_LOGS');
    logSheet.appendRow([
      item.date, item.source || '網頁端同步', item.close, item.ma20,
      item.biasPct, item.volRatio, item.signalType, item.adviceText
    ]);
  }

  return ContentService.createTextOutput(JSON.stringify({ status: 'saved' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function saveLedgerToSheet(ss, l) {
  const sheet = getOrCreateSheet(ss, 'TISA_LEDGER');
  sheet.getRange(2, 1, 1, 9).setValues([[
    l.monthsCompleted, l.targetMonths, l.monthlyAmount,
    l.reserveInitial, l.reserveRemaining, l.totalInvested,
    l.totalUnits, l.dipBuyCount, l.pureDcaAvgCost
  ]]);
}

function fetchTwseQuotes() {
  const query = TARGETS.map(t => `tse_${t.code}.tw`).join('|');
  const res = UrlFetchApp.fetch(`https://mis.twse.com.tw/stock/api/getStockInfo.jsp?ex_ch=${query}&_=${Date.now()}`, { muteHttpExceptions: true });
  const arr = (JSON.parse(res.getContentText()).msgArray) || [];
  const map = {};
  arr.forEach(info => { map[info.c] = info; });   // 用代號對應，不依賴回傳順序
  return map;
}

// 寫入或覆蓋「今天」那一列（避免重複列）
function upsertTodayRow(sheet, todayStr, wdStr, price, volume) {
  const last = sheet.getLastRow();
  if (last >= 2) {
    const lastDate = Utilities.formatDate(new Date(sheet.getRange(last, 1).getValue()), 'Asia/Taipei', 'yyyy/MM/dd');
    if (lastDate === todayStr) {
      sheet.getRange(last, 1, 1, 5).setValues([[todayStr, wdStr, price, 0, volume]]);
      return;
    }
  }
  sheet.appendRow([todayStr, wdStr, price, 0, volume]);
}

// 13:05 盤中：估算全日量，給 13:30 基金截止前判斷用
function isWeekend_() {
  const u = Number(Utilities.formatDate(new Date(), 'Asia/Taipei', 'u'));   // 1=一 … 6=六 7=日
  return u >= 6;
}

function runDailyAutoMonitor() { if (isWeekend_()) return; runMonitor_(false); }
// 14:30 收盤後：用實際收盤價與全日成交量覆蓋今天的列
function runAfterCloseFix() { if (isWeekend_()) return; runMonitor_(true); verifyWithTwse_(true); }

// ===== v4.3 一鍵設定平日排程：在 Apps Script 編輯器選這個函式按「執行」一次即可 =====
function setupTriggers() {
  const names = ['runDailyAutoMonitor', 'runAfterCloseFix'];
  ScriptApp.getProjectTriggers().forEach(t => {
    if (names.indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  const days = [ScriptApp.WeekDay.MONDAY, ScriptApp.WeekDay.TUESDAY, ScriptApp.WeekDay.WEDNESDAY, ScriptApp.WeekDay.THURSDAY, ScriptApp.WeekDay.FRIDAY];
  days.forEach(d => {
    ScriptApp.newTrigger('runDailyAutoMonitor').timeBased().onWeekDay(d).atHour(13).nearMinute(5).inTimezone('Asia/Taipei').create();
    ScriptApp.newTrigger('runAfterCloseFix').timeBased().onWeekDay(d).atHour(14).nearMinute(35).inTimezone('Asia/Taipei').create();
  });
  return listTriggers_();
}

function listTriggers_() {
  return ScriptApp.getProjectTriggers().map(t => ({
    fn: t.getHandlerFunction(),
    type: String(t.getEventType()),
    id: t.getUniqueId()
  }));
}

function runMonitor_(isClose) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const quotes = fetchTwseQuotes();
  const now = new Date();
  const todayStr = Utilities.formatDate(now, 'Asia/Taipei', 'yyyy/MM/dd');
  const todayKey = Utilities.formatDate(now, 'Asia/Taipei', 'yyyyMMdd');
  const wdStr = ['日', '一', '二', '三', '四', '五', '六'][Number(Utilities.formatDate(now, 'Asia/Taipei', 'u')) % 7];

  const buySignals = {};
  const alertMessages = [];

  TARGETS.forEach(cfg => {
    const info = quotes[cfg.code];
    if (!info || info.d !== todayKey) return;          // 非交易日或尚無今日行情
    const price = parseFloat(info.z !== '-' ? info.z : (info.pz || info.y));
    const yClose = parseFloat(info.y);
    if (!(price > 0) || !(yClose > 0)) return;
    const dropPct = ((price - yClose) / yClose) * 100;
    const vol = parseInt(info.v, 10) || 0;
    // 盤中：依實際經過的交易分鐘數推估全日量（09:00 開盤、13:30 收盤，共 270 分鐘）
    const hm = Utilities.formatDate(now, 'Asia/Taipei', 'HH:mm').split(':').map(Number);
    const elapsed = Math.min(270, Math.max(30, (hm[0] - 9) * 60 + hm[1]));
    const volume = isClose ? vol : Math.round(vol * (270 / elapsed));

    const sheet = getOrCreateSheet(ss, `DATA_${cfg.code}`);
    upsertTodayRow(sheet, todayStr, wdStr, price, volume);

    const hist = sheet.getDataRange().getValues().slice(1).slice(-20);
    if (hist.length < 20) return;

    const ma20 = hist.reduce((s, r) => s + Number(r[2]), 0) / 20;
    const avgVol20 = hist.reduce((s, r) => s + Number(r[4]), 0) / 20;
    const biasPct = ((price - ma20) / ma20) * 100;
    const volRatio = volume / avgVol20;

    let signalType = 'HOLD';
    let advice = `${cfg.code} 乖離 ${biasPct.toFixed(2)}%，量比 ${volRatio.toFixed(2)}x，維持定期定額紀律。`;

    if (dropPct <= -9.5) {
      signalType = 'FORBIDDEN';
      advice = `🔒【${cfg.code} 跌停鎖死禁忌】跌幅 ${dropPct.toFixed(2)}%，今日嚴禁抄底！`;
    } else if (biasPct <= cfg.floor95 && volRatio >= 2.0) {
      signalType = 'BUY';
      buySignals[cfg.code] = true;
      advice = `⚡【${cfg.code} 地板爆量買訊】負乖離 ${biasPct.toFixed(2)}% (門檻 ${cfg.floor95}%)，${isClose ? '收盤' : '預估'}量 ${volRatio.toFixed(2)}x` + (isClose ? '。' : '，請於 13:30 前加碼！');
    }

    // 只有「狀態改變」才通知，避免每天收到一樣的訊息
    const props = PropertiesService.getScriptProperties();
    const stateKey = `LAST_SIGNAL_${cfg.code}`;
    if (signalType !== 'HOLD' && props.getProperty(stateKey) !== `${todayKey}_${signalType}`) {
      alertMessages.push(advice);
      props.setProperty(stateKey, `${todayKey}_${signalType}`);
    }

    if (cfg.code === '0050') {
      const logSheet = getOrCreateSheet(ss, 'DECISION_LOGS');
      logSheet.appendRow([todayStr, isClose ? '雲端排程（收盤校正）' : '雲端排程（13:05 盤中）', price, ma20.toFixed(2), biasPct.toFixed(2), volRatio.toFixed(2), signalType, advice]);
    }
  });

  if (buySignals['0050'] && buySignals['2330']) {
    alertMessages.unshift('🔥🔥【最高等級警報：0050 + 2330 雙核心共振超跌】請立即執行 TISA 重壓加碼！');
  }

  if (alertMessages.length > 0) {
    const body = alertMessages.join('\n\n');
    if (ALERT_EMAIL && ALERT_EMAIL.includes('@')) {
      MailApp.sendEmail(ALERT_EMAIL, '📊 0050 多標的地板股雲端自動化警報', body);
    }
    if (TG_BOT_TOKEN && TG_CHAT_ID) {
      UrlFetchApp.fetch(`https://api.telegram.org/bot${TG_BOT_TOKEN}/sendMessage`, {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify({ chat_id: TG_CHAT_ID, text: body }),
        muteHttpExceptions: true
      });
    }
  }
}

// ===== v4.2 證交所真實資料核對與回補 =====
function twseJson_(url, cacheKey, cacheSec) {
  const cache = CacheService.getScriptCache();
  if (cacheKey) {
    const hit = cache.get(cacheKey);
    if (hit) return JSON.parse(hit);
  }
  let json = null;
  for (let attempt = 0; attempt < 2 && !json; attempt++) {
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' } });
    if (res.getResponseCode() === 200) {
      try { json = JSON.parse(res.getContentText()); } catch (e) { json = null; }
    }
    if (!json) Utilities.sleep(1500);
  }
  if (json && json.stat === 'OK' && cacheKey) {
    try { cache.put(cacheKey, JSON.stringify(json), cacheSec || 21600); } catch (e) {}
  }
  Utilities.sleep(400);   // 對證交所客氣一點
  return json;
}

function rocToDate_(roc) {   // '115/12/01' 或 '115年12月01日' → '2026/12/01'
  const m = String(roc).match(/(\d+)\D+(\d+)\D+(\d+)/);
  if (!m) return '';
  return `${Number(m[1]) + 1911}/${('0' + m[2]).slice(-2)}/${('0' + m[3]).slice(-2)}`;
}
function num_(v) { return Number(String(v).replace(/,/g, '')); }

function fetchStockDays_(code, months) {
  const out = [];
  const now = new Date();
  const thisMonth = Utilities.formatDate(now, 'Asia/Taipei', 'yyyyMM');
  for (let k = months - 1; k >= 0; k--) {
    const d = new Date(now.getFullYear(), now.getMonth() - k, 1);
    const ym = Utilities.formatDate(d, 'Asia/Taipei', 'yyyyMM');
    const url = `https://www.twse.com.tw/rwd/zh/afterTrading/STOCK_DAY?date=${ym}01&stockNo=${code}&response=json`;
    const json = twseJson_(url, ym === thisMonth ? null : `SD_${code}_${ym}`, 21600);
    if (!json || json.stat !== 'OK' || !Array.isArray(json.data)) continue;
    const f = json.fields || [];
    const iDate = Math.max(0, f.indexOf('日期'));
    const iVol = f.indexOf('成交股數') >= 0 ? f.indexOf('成交股數') : 1;
    const iClose = f.indexOf('收盤價') >= 0 ? f.indexOf('收盤價') : 6;
    json.data.forEach(r => {
      const close = num_(r[iClose]);
      if (!(close > 0)) return;   // '--' 無成交
      out.push({ date: rocToDate_(r[iDate]), close: close, volume: Math.round(num_(r[iVol]) / 1000) });   // 股 → 張
    });
  }
  return out;
}

let DIV_STATUS = '';
function fetchDividends_(months) {
  const now = new Date();
  const start = Utilities.formatDate(new Date(now.getFullYear(), now.getMonth() - months + 1, 1), 'Asia/Taipei', 'yyyyMMdd');
  const end = Utilities.formatDate(now, 'Asia/Taipei', 'yyyyMMdd');
  const json = twseJson_(`https://www.twse.com.tw/rwd/zh/exRight/TWT49U?startDate=${start}&endDate=${end}&response=json`, `DIV_${start}_${end}`, 21600);
  const map = {};
  DIV_STATUS = !json ? '無回應' : (json.stat !== 'OK' ? `stat=${json.stat}` : `ok:${(json.data || []).length}筆`);
  if (!json || json.stat !== 'OK' || !Array.isArray(json.data)) return map;
  const f = json.fields || [];
  const iDate = Math.max(0, f.indexOf('資料日期'));
  const iCode = f.indexOf('股票代號') >= 0 ? f.indexOf('股票代號') : 1;
  const iAmt = f.indexOf('權值+息值') >= 0 ? f.indexOf('權值+息值') : 5;
  json.data.forEach(r => {
    const code = String(r[iCode]).trim();
    (map[code] = map[code] || {})[rocToDate_(r[iDate])] = num_(r[iAmt]) || 0;
  });
  return map;
}

function verifyWithTwse_(force) {
  const props = PropertiesService.getScriptProperties();
  const lastAt = Number(props.getProperty('LAST_VERIFY_AT') || 0);
  if (!force && Date.now() - lastAt < VERIFY_MIN_INTERVAL_MIN * 60000) {
    return { status: 'cached', summary: JSON.parse(props.getProperty('LAST_VERIFY_SUMMARY') || 'null') };
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { status: 'busy' };
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const wds = ['日', '一', '二', '三', '四', '五', '六'];
    const divs = fetchDividends_(VERIFY_MONTHS);
    const result = { at: Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy/MM/dd HH:mm'), targets: {}, divStatus: DIV_STATUS };

    TARGETS.forEach(t => {
      const real = fetchStockDays_(t.code, VERIFY_MONTHS);
      if (real.length < 20) { result.targets[t.code] = { error: '證交所資料取得失敗，保留原資料' }; return; }

      const sheet = getOrCreateSheet(ss, `DATA_${t.code}`);
      const oldRows = sheet.getLastRow() >= 2 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues() : [];
      const oldMap = {};
      oldRows.forEach(r => {
        const key = (r[0] instanceof Date) ? Utilities.formatDate(r[0], 'Asia/Taipei', 'yyyy/MM/dd') : String(r[0]).slice(0, 10).replace(/-/g, '/');
        oldMap[key] = r;
      });

      const firstReal = real[0].date, lastReal = real[real.length - 1].date;
      const realSet = {};
      let fixed = 0, added = 0;
      const rows = real.map(d => {
        realSet[d.date] = true;
        const o = oldMap[d.date];
        if (!o) added++;
        else if (Math.abs(Number(o[2]) - d.close) > 0.005 || Math.abs(Number(o[4]) - d.volume) > Math.max(1, d.volume * 0.01)) fixed++;
        const [y, m, dd] = d.date.split('/').map(Number);
        return [d.date, wds[new Date(y, m - 1, dd).getDay()], d.close, (divs[t.code] && divs[t.code][d.date]) || 0, d.volume];
      });
      // 證交所還沒公布的今天（盤中暫估列）保留在最後
      Object.keys(oldMap).filter(k => k > lastReal).sort().forEach(k => {
        const o = oldMap[k];
        rows.push([k, o[1], Number(o[2]), Number(o[3]) || 0, Number(o[4])]);
      });
      const removed = Object.keys(oldMap).filter(k => k >= firstReal && k <= lastReal && !realSet[k]).length;

      sheet.getRange(2, 1, Math.max(sheet.getMaxRows() - 1, 1), 5).clearContent();
      sheet.getRange(2, 1, rows.length, 1).setNumberFormat('@');   // 日期存成文字，避免時區轉換
      sheet.getRange(2, 1, rows.length, 5).setValues(rows);
      result.targets[t.code] = { rows: rows.length, fixed: fixed, added: added, removed: removed, lastReal: lastReal };
    });

    props.setProperty('LAST_VERIFY_AT', String(Date.now()));
    props.setProperty('LAST_VERIFY_SUMMARY', JSON.stringify(result));
    return { status: 'ok', summary: result };
  } finally {
    lock.releaseLock();
  }
}

function getOrCreateSheet(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (name.startsWith('DATA_')) sheet.appendRow(['日期', '星期', '收盤價', '配息', '成交量']);
    else if (name === 'TISA_LEDGER') sheet.appendRow(['已扣期數', '目標期數', '月扣金額', '初始預備金', '剩餘預備金', '總投入本金', '總持有單位', '低檔加碼次數', '純定期定額均價']);
    else sheet.appendRow(['日期', '來源', '0050收盤', '20MA', '乖離率', '量比', '燈號', '建議']);
  }
  return sheet;
}