/**
 * ============================================================================
 * MOPS Radar — 台股重大訊息與法說會自動爬蟲後端 (Google Apps Script)
 * 涵蓋市場：上市 (TWSE OpenAPI) / 上櫃 (TPEx OpenAPI) / 興櫃 (MOPS)
 * 核心功能：
 *   1. 輸入 4 碼代號自動辨識公司簡稱與市場別（上市/上櫃/興櫃），並每日自動校正轉板
 *   2. 每 30 / 60 分鐘定時抓取追蹤名單之重大訊息
 *   3. 透過 Gemini API 自動摘要、區分 P1 重大事件 / P2 關注 / P3 例行公告
 *   4. 自動解析法說會地點，並持續追蹤 MOPS 會後上傳之簡報 PDF 連結
 *   5. 主動推播（支援 Telegram Bot / LINE Messaging API / Email）
 *   6. 提供 REST API (doGet / doPost) 供 PWA 前端即時查詢、增刪股票與同步資料
 * ============================================================================
 */

const CONFIG = {
  // 官方資料端點（重訊與公司基本資料）
  TWSE_MOPS_API: 'https://openapi.twse.com.tw/v1/opendata/t187ap04_L',
  TPEX_MOPS_API: 'https://www.tpex.org.tw/openapi/v1/mopsfin_t187ap04_O',
  TWSE_COMPANY_API: 'https://openapi.twse.com.tw/v1/opendata/t187ap03_L',
  TPEX_COMPANY_API: 'https://www.tpex.org.tw/openapi/v1/mopsfin_t187ap03_O',
  MOPS_ROTC_URL: 'https://mopsov.twse.com.tw/mops/web/ajax_t05st01',
  MOPS_CONF_URL: 'https://mopsov.twse.com.tw/mops/web/ajax_t100sb07_1',
  MOPS_PORTAL_URL: 'https://mops.twse.com.tw/mops/web/t05st01',
  MOPS_CONF_PORTAL: 'https://mops.twse.com.tw/mops/web/t100sb07_1',

  // Gemini 模型
  GEMINI_MODEL: 'gemini-2.5-flash',

  // 公司名錄快取效期（24 小時）
  DIRECTORY_TTL_MS: 24 * 60 * 60 * 1000,

  // 工作表名稱
  SHEETS: {
    WATCHLIST: 'Watchlist',
    ANNOUNCEMENTS: 'Announcements',
    CONFERENCES: 'Conferences',
    DIRECTORY: 'CompanyDirectory',
    LOGS: 'SystemLog'
  }
};

/**
 * 步驟 1：首次使用請執行此函式初始化 Google Sheets 工作表結構並建立上市櫃公司名錄
 */
function initSpreadsheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  ensureSheet_(ss, CONFIG.SHEETS.WATCHLIST, [
    'ticker', 'name', 'market', 'tags', 'addedAt'
  ]);

  ensureSheet_(ss, CONFIG.SHEETS.ANNOUNCEMENTS, [
    'id', 'ticker', 'companyName', 'market', 'publishDate', 'publishTime',
    'subject', 'content', 'importance', 'category', 'aiSummary', 'impactTags',
    'isConf', 'confDate', 'confTime', 'confLocation', 'confSlideUrl', 'confSlideStatus',
    'sourceUrl', 'isRead', 'isStarred', 'createdAt'
  ]);

  ensureSheet_(ss, CONFIG.SHEETS.CONFERENCES, [
    'confId', 'ticker', 'companyName', 'market', 'confDate', 'confTime',
    'location', 'host', 'slideUrl', 'slideStatus', 'lastCheckedAt', 'notifiedSlide'
  ]);

  ensureSheet_(ss, CONFIG.SHEETS.DIRECTORY, [
    'ticker', 'name', 'market', 'updatedAt'
  ]);

  ensureSheet_(ss, CONFIG.SHEETS.LOGS, [
    'timestamp', 'action', 'status', 'newCount', 'message'
  ]);

  // 立即同步官方上市＋上櫃公司名錄
  refreshCompanyDirectory_(true);

  const wlSheet = ss.getSheetByName(CONFIG.SHEETS.WATCHLIST);
  if (wlSheet.getLastRow() === 1) {
    wlSheet.appendRow(['2330', '台積電', '上市', '權值股,半導體', new Date().toISOString()]);
    wlSheet.appendRow(['6274', '台燿', '上櫃', 'CCL,AI伺服器', new Date().toISOString()]);
  }

  logEvent_('INIT', 'OK', 0, '工作表初始化與上市櫃公司名錄同步完成');
}

/**
 * 步驟 2：建立定時爬蟲觸發器（可傳入 30 或 60 分鐘）
 */
function setupTriggers30Min() { setupTriggers(30); }
function setupTriggers60Min() { setupTriggers(60); }

function setupTriggers(intervalMinutes) {
  const mins = intervalMinutes === 60 ? 60 : 30;
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'runMopsCrawler') {
      ScriptApp.deleteTrigger(t);
    }
  });

  if (mins === 60) {
    ScriptApp.newTrigger('runMopsCrawler').timeBased().everyHours(1).create();
  } else {
    ScriptApp.newTrigger('runMopsCrawler').timeBased().everyMinutes(30).create();
  }
  logEvent_('SETUP_TRIGGER', 'OK', 0, '已建立每 ' + mins + ' 分鐘自動排程');
}

/**
 * 同步官方上市 (t187ap03_L) 與上櫃 (mopsfin_t187ap03_O) 公司名錄至 CompanyDirectory 工作表
 * 每 24 小時自動刷新一次，避免重複呼叫並支援自動偵測轉板
 */
function refreshCompanyDirectory_(force) {
  const props = PropertiesService.getScriptProperties();
  const lastSync = Number(props.getProperty('DIRECTORY_LAST_SYNC') || '0');
  const now = Date.now();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dirSheet = ensureSheet_(ss, CONFIG.SHEETS.DIRECTORY, ['ticker', 'name', 'market', 'updatedAt']);

  if (!force && dirSheet.getLastRow() > 1 && (now - lastSync) < CONFIG.DIRECTORY_TTL_MS) {
    return false;
  }

  const rows = [];
  const isoNow = new Date().toISOString();

  // 上市公司名錄
  try {
    const resL = UrlFetchApp.fetch(CONFIG.TWSE_COMPANY_API, { muteHttpExceptions: true });
    if (resL.getResponseCode() === 200) {
      const listL = JSON.parse(resL.getContentText());
      listL.forEach(item => {
        const ticker = String(item['公司代號'] || '').trim();
        const name = String(item['公司簡稱'] || item['公司名稱'] || '').trim();
        if (ticker) rows.push([ticker, name || ticker, '上市', isoNow]);
      });
    }
  } catch (err) {
    logEvent_('DIR_TWSE', 'WARN', 0, err.message);
  }

  // 上櫃公司名錄
  try {
    const resO = UrlFetchApp.fetch(CONFIG.TPEX_COMPANY_API, { muteHttpExceptions: true });
    if (resO.getResponseCode() === 200) {
      const listO = JSON.parse(resO.getContentText());
      listO.forEach(item => {
        const ticker = String(item['公司代號'] || item['SecuritiesCompanyCode'] || '').trim();
        const name = String(item['公司簡稱'] || item['公司名稱'] || item['CompanyAbbreviation'] || '').trim();
        if (ticker) rows.push([ticker, name || ticker, '上櫃', isoNow]);
      });
    }
  } catch (err) {
    logEvent_('DIR_TPEX', 'WARN', 0, err.message);
  }

  if (rows.length > 0) {
    dirSheet.clearContents();
    dirSheet.appendRow(['ticker', 'name', 'market', 'updatedAt']);
    dirSheet.getRange(2, 1, rows.length, 4).setValues(rows);
    props.setProperty('DIRECTORY_LAST_SYNC', String(now));
    logEvent_('DIR_SYNC', 'OK', rows.length, '已更新上市櫃公司名錄共 ' + rows.length + ' 筆');
    return true;
  }
  return false;
}

/**
 * 讀取公司名錄成 Map：{ ticker: { name, market } }
 */
function getDirectoryMap_() {
  refreshCompanyDirectory_(false);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.SHEETS.DIRECTORY);
  const map = {};
  if (!sheet || sheet.getLastRow() <= 1) return map;

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const ticker = String(data[i][0] || '').trim();
    if (!ticker) continue;
    map[ticker] = {
      name: String(data[i][1] || ticker).trim(),
      market: String(data[i][2] || '上市').trim()
    };
  }
  return map;
}

/**
 * 依據股票代號自動解析正確的「公司簡稱」與「市場別（上市/上櫃/興櫃）」
 */
function resolveTickerInfo_(ticker, fallbackName, fallbackMarket) {
  const code = String(ticker || '').trim().toUpperCase();
  const dirMap = getDirectoryMap_();

  if (dirMap[code]) {
    return {
      ticker: code,
      name: dirMap[code].name,
      market: dirMap[code].market,
      autoDetected: true
    };
  }

  // 不在上市/上櫃官方名錄 → 嘗試查詢 MOPS 興櫃確認簡稱
  const rotcName = probeRotcCompanyName_(code);
  return {
    ticker: code,
    name: rotcName || (fallbackName && fallbackName.trim()) || code,
    market: (fallbackMarket && fallbackMarket !== '自動偵測') ? fallbackMarket : '興櫃',
    autoDetected: Boolean(rotcName)
  };
}

/**
 * 向 MOPS 興櫃介面驗證代號並擷取公司簡稱
 */
function probeRotcCompanyName_(ticker) {
  try {
    const now = new Date();
    const res = UrlFetchApp.fetch(CONFIG.MOPS_ROTC_URL, {
      method: 'post',
      payload: {
        encodeURIComponent: '1',
        step: '1',
        firstin: '1',
        off: '1',
        TYPEK: 'rotc',
        co_id: ticker,
        year: String(now.getFullYear() - 1911),
        month: String(now.getMonth() + 1).padStart(2, '0')
      },
      muteHttpExceptions: true,
      headers: { 'User-Agent': 'Mozilla/5.0 (compatible; PersonalMopsRadar/1.0)' }
    });
    if (res.getResponseCode() !== 200) return '';
    const html = res.getContentText();
    const trMatch = html.match(/<tr[^>]*class=['"]?(?:even|odd)['"]?[^>]*>[\s\S]*?<\/tr>/i);
    if (!trMatch) return '';
    const tds = (trMatch[0].match(/<td[^>]*>[\s\S]*?<\/td>/gi) || []).map(stripHtml_);
    return tds.length >= 2 ? tds[1] : '';
  } catch (err) {
    return '';
  }
}

/**
 * 自動校正追蹤清單中所有公司的市場別與簡稱（處理誤填或興櫃轉上櫃、上櫃轉上市）
 */
function reconcileWatchlistMarkets_() {
  const dirMap = getDirectoryMap_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.SHEETS.WATCHLIST);
  if (!sheet || sheet.getLastRow() <= 1) return 0;

  const rows = sheet.getDataRange().getValues();
  let fixedCount = 0;

  for (let i = 1; i < rows.length; i++) {
    const ticker = String(rows[i][0] || '').trim().toUpperCase();
    if (!ticker) continue;
    const currentName = String(rows[i][1] || '').trim();
    const currentMarket = String(rows[i][2] || '').trim();

    if (dirMap[ticker]) {
      const official = dirMap[ticker];
      if (currentMarket !== official.market || !currentName || currentName === ticker) {
        sheet.getRange(i + 1, 2).setValue(official.name);
        sheet.getRange(i + 1, 3).setValue(official.market);
        fixedCount++;
      }
    } else if (!currentMarket || currentMarket === '自動偵測') {
      sheet.getRange(i + 1, 3).setValue('興櫃');
      fixedCount++;
    }
  }

  if (fixedCount > 0) {
    logEvent_('RECONCILE_MKT', 'OK', fixedCount, '已自動校正 ' + fixedCount + ' 檔追蹤公司之市場別/簡稱');
  }
  return fixedCount;
}

/**
 * 核心排程主程式：校正市場別 → 抓取上市/上櫃/興櫃重訊 → AI 分級摘要 → 法說會簡報追蹤 → 主動推播
 */
function runMopsCrawler() {
  // 先檢查並自動校正追蹤清單之市場別（每 24 小時刷新一次官方名錄）
  reconcileWatchlistMarkets_();

  const watchlist = getWatchlistMap_();
  const tickers = Object.keys(watchlist);
  if (tickers.length === 0) {
    logEvent_('CRAWL', 'SKIP', 0, '追蹤清單為空');
    return { ok: true, newCount: 0, message: '追蹤清單為空' };
  }

  const existingIds = getExistingAnnouncementIds_();
  const rawItems = [];

  // 1. 上市 (TWSE OpenAPI)
  const listedTickers = tickers.filter(t => watchlist[t].market === '上市');
  if (listedTickers.length > 0) {
    try {
      rawItems.push(...fetchTwseMaterialInfo_(watchlist));
    } catch (err) {
      logEvent_('FETCH_TWSE', 'ERROR', 0, err.message);
    }
  }

  // 2. 上櫃 (TPEx OpenAPI)
  const otcTickers = tickers.filter(t => watchlist[t].market === '上櫃');
  if (otcTickers.length > 0) {
    try {
      rawItems.push(...fetchTpexMaterialInfo_(watchlist));
    } catch (err) {
      logEvent_('FETCH_TPEX', 'ERROR', 0, err.message);
    }
  }

  // 3. 興櫃 (MOPS ROTC 查詢，帶節流避免觸發流量限制)
  const rotcTickers = tickers.filter(t => watchlist[t].market === '興櫃');
  if (rotcTickers.length > 0) {
    try {
      rawItems.push(...fetchRotcMaterialInfo_(rotcTickers, watchlist));
    } catch (err) {
      logEvent_('FETCH_ROTC', 'ERROR', 0, err.message);
    }
  }

  // 4. 過濾出尚未收錄的新重訊
  const newItems = rawItems.filter(item => !existingIds.has(item.id));
  const processedAlerts = [];
  const annSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEETS.ANNOUNCEMENTS);

  newItems.forEach(item => {
    const ai = analyzeWithGemini_(item.companyName, item.ticker, item.subject, item.content);

    let confInfo = {
      isConf: ai.isConf || /法人說明會|法說會/.test(item.subject),
      confDate: ai.confDate || '',
      confTime: ai.confTime || '',
      confLocation: ai.confLocation || '',
      confSlideUrl: '',
      confSlideStatus: ''
    };

    if (confInfo.isConf) {
      const parsed = extractConferenceFromText_(item.content);
      confInfo.confDate = confInfo.confDate || parsed.date;
      confInfo.confTime = confInfo.confTime || parsed.time;
      confInfo.confLocation = confInfo.confLocation || parsed.location;

      const mopsSlide = queryMopsConferenceSlide_(item.ticker, item.market);
      if (mopsSlide && mopsSlide.slideUrl) {
        confInfo.confSlideUrl = mopsSlide.slideUrl;
        confInfo.confSlideStatus = '已上傳';
        if (!confInfo.confLocation && mopsSlide.location) {
          confInfo.confLocation = mopsSlide.location;
        }
      } else {
        confInfo.confSlideStatus = '待上傳（追蹤中）';
      }
      upsertConferenceRecord_(item, confInfo);
    }

    const row = [
      item.id,
      item.ticker,
      item.companyName,
      item.market,
      item.publishDate,
      item.publishTime,
      item.subject,
      item.content,
      ai.importance,
      ai.category,
      ai.summary,
      (ai.impactTags || []).join(','),
      confInfo.isConf,
      confInfo.confDate,
      confInfo.confTime,
      confInfo.confLocation,
      confInfo.confSlideUrl,
      confInfo.confSlideStatus,
      item.sourceUrl,
      false,
      false,
      new Date().toISOString()
    ];

    annSheet.appendRow(row);
    processedAlerts.push({ ...item, ...ai, ...confInfo });
  });

  // 5. 巡檢「尚待上傳簡報」的法說會清單
  const newlyUploadedSlides = checkPendingConferenceSlides_();

  // 6. 主動推播（預設推播 P1 與 P2）
  const notifyThreshold = PropertiesService.getScriptProperties().getProperty('NOTIFY_LEVEL') || 'P2';
  const toNotify = processedAlerts.filter(a => {
    if (notifyThreshold === 'P1') return a.importance === 'P1';
    if (notifyThreshold === 'ALL') return true;
    return a.importance === 'P1' || a.importance === 'P2';
  });

  if (toNotify.length > 0 || newlyUploadedSlides.length > 0) {
    sendNotifications_(toNotify, newlyUploadedSlides);
  }

  logEvent_(
    'CRAWL',
    'OK',
    processedAlerts.length,
    '新增重訊 ' + processedAlerts.length + ' 筆，補齊法說簡報 ' + newlyUploadedSlides.length + ' 筆'
  );

  return {
    ok: true,
    newCount: processedAlerts.length,
    slidesUpdated: newlyUploadedSlides.length,
    syncedAt: new Date().toISOString()
  };
}

/**
 * 抓取上市 (TWSE) 每日重大訊息 OpenAPI
 */
function fetchTwseMaterialInfo_(watchlist) {
  const res = UrlFetchApp.fetch(CONFIG.TWSE_MOPS_API, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) return [];
  const data = JSON.parse(res.getContentText());
  const results = [];

  data.forEach(row => {
    const ticker = String(row['公司代號'] || '').trim();
    if (!watchlist[ticker] || watchlist[ticker].market !== '上市') return;

    const rocDate = String(row['發言日期'] || '').trim();
    const pubDate = formatRocDate_(rocDate);
    const pubTime = formatTimeStr_(String(row['發言時間'] || '').trim());
    const seq = String(row['序號'] || '1').trim();
    const subject = String(row['主旨'] || '').trim();
    const content = String(row['說明'] || '').trim();

    results.push({
      id: `L_${ticker}_${rocDate}_${seq}`,
      ticker: ticker,
      companyName: String(row['公司名稱'] || watchlist[ticker].name).trim(),
      market: '上市',
      publishDate: pubDate,
      publishTime: pubTime,
      subject: subject,
      content: content,
      sourceUrl: CONFIG.MOPS_PORTAL_URL
    });
  });

  return results;
}

/**
 * 抓取上櫃 (TPEx) 每日重大訊息 OpenAPI
 */
function fetchTpexMaterialInfo_(watchlist) {
  const res = UrlFetchApp.fetch(CONFIG.TPEX_MOPS_API, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) return [];
  const data = JSON.parse(res.getContentText());
  const results = [];

  data.forEach(row => {
    const ticker = String(row['公司代號'] || row['SecuritiesCompanyCode'] || '').trim();
    if (!watchlist[ticker] || watchlist[ticker].market !== '上櫃') return;

    const rocDate = String(row['發言日期'] || '').trim();
    const pubDate = formatRocDate_(rocDate);
    const pubTime = formatTimeStr_(String(row['發言時間'] || '').trim());
    const seq = String(row['序號'] || '1').trim();
    const subject = String(row['主旨'] || '').trim();
    const content = String(row['說明'] || '').trim();

    results.push({
      id: `O_${ticker}_${rocDate}_${seq}`,
      ticker: ticker,
      companyName: String(row['公司名稱'] || watchlist[ticker].name).trim(),
      market: '上櫃',
      publishDate: pubDate,
      publishTime: pubTime,
      subject: subject,
      content: content,
      sourceUrl: CONFIG.MOPS_PORTAL_URL
    });
  });

  return results;
}

/**
 * 抓取興櫃 (ROTC) 當日重大訊息（透過 MOPS 查詢介面 + 禮貌節流）
 */
function fetchRotcMaterialInfo_(rotcTickers, watchlist) {
  const results = [];
  const now = new Date();
  const rocYear = String(now.getFullYear() - 1911);
  const month = String(now.getMonth() + 1).padStart(2, '0');

  rotcTickers.forEach(ticker => {
    Utilities.sleep(1200);
    const payload = {
      encodeURIComponent: '1',
      step: '1',
      firstin: '1',
      off: '1',
      TYPEK: 'rotc',
      co_id: ticker,
      year: rocYear,
      month: month
    };

    const res = UrlFetchApp.fetch(CONFIG.MOPS_ROTC_URL, {
      method: 'post',
      payload: payload,
      muteHttpExceptions: true,
      headers: { 'User-Agent': 'Mozilla/5.0 (compatible; PersonalMopsRadar/1.0)' }
    });

    if (res.getResponseCode() !== 200) return;
    const html = res.getContentText();
    if (html.indexOf('安全性考量') !== -1 || html.indexOf('查無資料') !== -1) return;

    const trMatches = html.match(/<tr[^>]*class=['"]?(?:even|odd)['"]?[^>]*>[\s\S]*?<\/tr>/gi) || [];
    trMatches.slice(0, 5).forEach((tr, idx) => {
      const tds = (tr.match(/<td[^>]*>[\s\S]*?<\/td>/gi) || []).map(stripHtml_);
      if (tds.length >= 5) {
        const pubDate = formatRocDate_(tds[2].replace(/\//g, ''));
        const pubTime = tds[3];
        const subject = tds[4];
        const id = `R_${ticker}_${pubDate.replace(/-/g, '')}_${pubTime.replace(/:/g, '')}_${idx}`;
        results.push({
          id: id,
          ticker: ticker,
          companyName: watchlist[ticker].name || tds[1],
          market: '興櫃',
          publishDate: pubDate,
          publishTime: pubTime,
          subject: subject,
          content: subject + '（興櫃完整條文請點選公開資訊觀測站原始連結查閱）',
          sourceUrl: CONFIG.MOPS_PORTAL_URL
        });
      }
    });
  });

  return results;
}

/**
 * 查詢 MOPS 法人說明會專區 (t100sb07_1) 取得地點與會後上傳簡報 PDF 連結
 */
function queryMopsConferenceSlide_(ticker, market) {
  Utilities.sleep(1000);
  const now = new Date();
  const rocYear = String(now.getFullYear() - 1911);
  const typek = market === '上櫃' ? 'otc' : (market === '興櫃' ? 'rotc' : 'sii');

  const res = UrlFetchApp.fetch(CONFIG.MOPS_CONF_URL, {
    method: 'post',
    payload: {
      encodeURIComponent: '1',
      step: '1',
      firstin: '1',
      off: '1',
      TYPEK: typek,
      co_id: ticker,
      year: rocYear
    },
    muteHttpExceptions: true,
    headers: { 'User-Agent': 'Mozilla/5.0 (compatible; PersonalMopsRadar/1.0)' }
  });

  if (res.getResponseCode() !== 200) return null;
  const html = res.getContentText();
  if (html.indexOf('安全性考量') !== -1 || html.indexOf('查無資料') !== -1) return null;

  const pdfMatch = html.match(/([0-9A-Za-z_-]+\.(?:pdf|PDF))/);
  const locMatch = html.match(/召開法人說明會之地點[：:]\s*([^<\n]+)/);

  return {
    location: locMatch ? locMatch[1].trim() : '',
    slideUrl: pdfMatch ? `https://mopsov.twse.com.tw/nas/STR/${pdfMatch[1]}` : ''
  };
}

function extractConferenceFromText_(text) {
  const dateMatch = text.match(/召開法人說明會之日期[：:]\s*([^\n\r]+)/);
  const timeMatch = text.match(/召開法人說明會之時間[：:]\s*([^\n\r]+)/);
  const locMatch = text.match(/召開法人說明會之地點[：:]\s*([^\n\r]+)/);
  return {
    date: dateMatch ? dateMatch[1].trim() : '',
    time: timeMatch ? timeMatch[1].trim() : '',
    location: locMatch ? locMatch[1].trim() : ''
  };
}

function checkPendingConferenceSlides_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const confSheet = ss.getSheetByName(CONFIG.SHEETS.CONFERENCES);
  const rows = confSheet.getDataRange().getValues();
  const updated = [];

  for (let i = 1; i < rows.length; i++) {
    const status = rows[i][9];
    if (status === '已上傳') continue;

    const ticker = String(rows[i][1]);
    const market = String(rows[i][3]);
    const res = queryMopsConferenceSlide_(ticker, market);

    confSheet.getRange(i + 1, 11).setValue(new Date().toISOString());
    if (res && res.slideUrl) {
      confSheet.getRange(i + 1, 9).setValue(res.slideUrl);
      confSheet.getRange(i + 1, 10).setValue('已上傳');
      confSheet.getRange(i + 1, 12).setValue(true);
      updated.push({
        ticker: ticker,
        companyName: rows[i][2],
        confDate: rows[i][4],
        location: rows[i][6] || res.location,
        slideUrl: res.slideUrl
      });
    }
  }
  return updated;
}

/**
 * 使用 Gemini API 進行 AI 自動摘要與重要性分級 (P1 / P2 / P3)
 */
function analyzeWithGemini_(companyName, ticker, subject, content) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    return heuristicFallback_(subject, content);
  }

  const prompt = [
    '你是台灣股市專業基本面分析師。請分析以下公開資訊觀測站重大訊息，回傳純 JSON（不要 Markdown 圍欄）：',
    `公司：${ticker} ${companyName}`,
    `主旨：${subject}`,
    `完整說明：${content.slice(0, 2500)}`,
    '',
    '分級標準：',
    '- P1（重大事件）：併購/收購、私募/現增/減資/庫藏股、重大資本支出/建廠、財報/盈餘/股利政策、法人說明會、重大訴訟/資安/停工、董事長/總經理/財務長異動、澄清重大媒體報導。',
    '- P2（關注追蹤）：月營收公告、子公司重大資金貸與/背書保證、受邀海外路演、重要子公司營運異動。',
    '- P3（例行公告）：更名公告期間提醒、例行性每季/每月申報、一般行政或無實質財務影響之通知。',
    '',
    'JSON 格式：',
    '{"importance":"P1|P2|P3","category":"法說會|營收財報|資本異動|營運重大|公司治理|例行行政","summary":"60字內精準白話重點摘要，含關鍵數字","impactTags":["標籤1","標籤2"],"isConf":true/false,"confDate":"","confTime":"","confLocation":""}'
  ].join('\n');

  try {
    const url = `https://generativelanguage.googleapis.com/v1beta/models/${CONFIG.GEMINI_MODEL}:generateContent?key=${apiKey}`;
    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({
        contents: [{ parts: [{ text: prompt }] }],
        generationConfig: { responseMimeType: 'application/json', temperature: 0.1 }
      }),
      muteHttpExceptions: true
    });

    if (res.getResponseCode() === 200) {
      const body = JSON.parse(res.getContentText());
      const text = body.candidates[0].content.parts[0].text;
      return JSON.parse(text);
    }
  } catch (err) {
    logEvent_('GEMINI_AI', 'WARN', 0, '改用規則分級：' + err.message);
  }

  return heuristicFallback_(subject, content);
}

function heuristicFallback_(subject, content) {
  const full = subject + ' ' + content;
  const isConf = /法人說明會|法說會/.test(subject);
  let importance = 'P3';
  let category = '例行行政';

  if (isConf) {
    importance = 'P1';
    category = '法說會';
  } else if (/併購|私募|減資|庫藏股|股利|財報|資本支出|澄清媒體|停工|資安|董事長|總經理/.test(full)) {
    importance = 'P1';
    category = '營運重大';
  } else if (/營收|背書保證|資金貸與|路演|子公司/.test(full)) {
    importance = 'P2';
    category = '營收財報';
  }

  return {
    importance,
    category,
    summary: subject.slice(0, 75),
    impactTags: [category],
    isConf,
    confDate: '',
    confTime: '',
    confLocation: ''
  };
}

/**
 * 主動推播（支援 Telegram Bot / LINE Messaging API / Email）
 */
function sendNotifications_(alerts, slides) {
  const props = PropertiesService.getScriptProperties();
  const lines = ['📊 MOPS Radar 重訊即時快報'];

  alerts.forEach(a => {
    const icon = a.importance === 'P1' ? '🔴' : (a.importance === 'P2' ? '🟡' : '⚪');
    lines.push(`\n${icon} [${a.importance}] ${a.ticker} ${a.companyName} (${a.market})`);
    lines.push(`主旨：${a.subject}`);
    lines.push(`AI 重點：${a.summary}`);
    if (a.isConf) {
      lines.push(`📍 法說地點：${a.confLocation || '請見內文'} (${a.confDate} ${a.confTime})`);
      lines.push(`📎 簡報狀態：${a.confSlideUrl || a.confSlideStatus}`);
    }
  });

  slides.forEach(s => {
    lines.push(`\n📎 [法說簡報已上傳] ${s.ticker} ${s.companyName}`);
    lines.push(`下載連結：${s.slideUrl}`);
  });

  const text = lines.join('\n');

  const tgToken = props.getProperty('TELEGRAM_BOT_TOKEN');
  const tgChatId = props.getProperty('TELEGRAM_CHAT_ID');
  if (tgToken && tgChatId) {
    UrlFetchApp.fetch(`https://api.telegram.org/bot${tgToken}/sendMessage`, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({ chat_id: tgChatId, text: text }),
      muteHttpExceptions: true
    });
  }

  const lineToken = props.getProperty('LINE_CHANNEL_ACCESS_TOKEN');
  const lineUserId = props.getProperty('LINE_USER_ID');
  if (lineToken && lineUserId) {
    UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + lineToken },
      payload: JSON.stringify({
        to: lineUserId,
        messages: [{ type: 'text', text: text.slice(0, 4800) }]
      }),
      muteHttpExceptions: true
    });
  }

  const notifyEmail = props.getProperty('NOTIFY_EMAIL');
  if (notifyEmail) {
    MailApp.sendEmail({
      to: notifyEmail,
      subject: `[MOPS Radar] ${alerts.length} 則新重訊 / ${slides.length} 份法說簡報更新`,
      body: text
    });
  }
}

/**
 * ============================================================================
 * Web App API：供 PWA 前端查詢代號、讀取資料與即時增刪股票
 * ============================================================================
 */
function doGet(e) {
  if (!verifyToken_(e)) return jsonResponse_({ ok: false, error: 'Unauthorized' });

  const action = (e.parameter && e.parameter.action) || 'sync';

  // 即時查詢單一股票代號對應之官方公司簡稱與上市/上櫃/興櫃市場別
  if (action === 'lookup') {
    const ticker = String((e.parameter && e.parameter.ticker) || '').trim();
    if (!ticker) return jsonResponse_({ ok: false, error: 'Missing ticker' });
    return jsonResponse_({ ok: true, result: resolveTickerInfo_(ticker) });
  }

  if (action === 'crawl') {
    return jsonResponse_(runMopsCrawler());
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return jsonResponse_({
    ok: true,
    syncedAt: new Date().toISOString(),
    watchlist: sheetToObjects_(ss.getSheetByName(CONFIG.SHEETS.WATCHLIST)),
    announcements: sheetToObjects_(ss.getSheetByName(CONFIG.SHEETS.ANNOUNCEMENTS)).reverse().slice(0, 200),
    conferences: sheetToObjects_(ss.getSheetByName(CONFIG.SHEETS.CONFERENCES)).reverse().slice(0, 50)
  });
}

function doPost(e) {
  if (!verifyToken_(e)) return jsonResponse_({ ok: false, error: 'Unauthorized' });

  const body = JSON.parse(e.postData.contents || '{}');
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  if (body.action === 'addTicker') {
    const sheet = ss.getSheetByName(CONFIG.SHEETS.WATCHLIST);
    const existing = getWatchlistMap_();
    const code = String(body.ticker || '').trim().toUpperCase();
    if (!code) return jsonResponse_({ ok: false, error: 'Missing ticker' });

    // 無論前端是否填寫公司名與市場別，一律以官方名錄自動辨識與校正
    const resolved = resolveTickerInfo_(code, body.name, body.market);
    if (!existing[code]) {
      sheet.appendRow([
        resolved.ticker,
        resolved.name,
        resolved.market,
        String(body.tags || '').trim(),
        new Date().toISOString()
      ]);
    }
    return jsonResponse_({
      ok: true,
      resolved: resolved,
      watchlist: sheetToObjects_(sheet)
    });
  }

  if (body.action === 'removeTicker') {
    const sheet = ss.getSheetByName(CONFIG.SHEETS.WATCHLIST);
    const rows = sheet.getDataRange().getValues();
    for (let i = rows.length - 1; i >= 1; i--) {
      if (String(rows[i][0]).trim() === String(body.ticker).trim()) {
        sheet.deleteRow(i + 1);
      }
    }
    return jsonResponse_({ ok: true, watchlist: sheetToObjects_(sheet) });
  }

  if (body.action === 'updateStatus') {
    const sheet = ss.getSheetByName(CONFIG.SHEETS.ANNOUNCEMENTS);
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(body.id)) {
        if (typeof body.isRead === 'boolean') sheet.getRange(i + 1, 20).setValue(body.isRead);
        if (typeof body.isStarred === 'boolean') sheet.getRange(i + 1, 21).setValue(body.isStarred);
        break;
      }
    }
    return jsonResponse_({ ok: true });
  }

  return jsonResponse_({ ok: false, error: 'Unknown action' });
}

/* ==================== 工具函式 ==================== */
function verifyToken_(e) {
  const expected = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
  if (!expected) return true;
  const provided = (e && e.parameter && e.parameter.token) || '';
  return provided === expected;
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function ensureSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getWatchlistMap_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEETS.WATCHLIST);
  const rows = sheet.getDataRange().getValues();
  const map = {};
  for (let i = 1; i < rows.length; i++) {
    const ticker = String(rows[i][0] || '').trim();
    if (!ticker) continue;
    map[ticker] = {
      ticker,
      name: String(rows[i][1] || ticker).trim(),
      market: String(rows[i][2] || '上市').trim(),
      tags: String(rows[i][3] || '').trim()
    };
  }
  return map;
}

function getExistingAnnouncementIds_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEETS.ANNOUNCEMENTS);
  const rows = sheet.getDataRange().getValues();
  const set = new Set();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0]) set.add(String(rows[i][0]));
  }
  return set;
}

function upsertConferenceRecord_(item, confInfo) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEETS.CONFERENCES);
  sheet.appendRow([
    'CONF_' + item.id,
    item.ticker,
    item.companyName,
    item.market,
    confInfo.confDate,
    confInfo.confTime,
    confInfo.confLocation,
    '',
    confInfo.confSlideUrl,
    confInfo.confSlideStatus,
    new Date().toISOString(),
    Boolean(confInfo.confSlideUrl)
  ]);
}

function sheetToObjects_(sheet) {
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  const headers = data[0];
  return data.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, idx) => { obj[h] = row[idx]; });
    return obj;
  });
}

function formatRocDate_(rocStr) {
  const clean = rocStr.replace(/\D/g, '');
  if (clean.length === 7) {
    const y = parseInt(clean.slice(0, 3), 10) + 1911;
    return `${y}-${clean.slice(3, 5)}-${clean.slice(5, 7)}`;
  }
  return rocStr;
}

function formatTimeStr_(t) {
  const clean = t.replace(/\D/g, '');
  if (clean.length === 6) return `${clean.slice(0, 2)}:${clean.slice(2, 4)}:${clean.slice(4, 6)}`;
  return t;
}

function stripHtml_(s) {
  return String(s || '').replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').trim();
}

function logEvent_(action, status, newCount, message) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEETS.LOGS);
  if (sheet) sheet.appendRow([new Date().toISOString(), action, status, newCount, message]);
}
