/**
 * ============================================================================
 * MOPS Radar — 台股重大訊息、可轉債 CB、除權息／現增與處置注意自動爬蟲後端 (v2.1)
 * 平台：Google Apps Script + Google Sheets（零主機費）
 * 涵蓋來源：
 *   1. 即時重訊：上市 (TWSE OpenAPI) / 上櫃 (TPEx OpenAPI) / 興櫃 (MOPS)
 *   2. 當月歷史回補與轉板相容：新增股票或執行 backfillWatchlistHistory() 時，
 *      自動查詢 MOPS (ajax_t05st01) 補抓當月歷史重訊（含興櫃轉上櫃、上櫃轉上市過渡期）
 *   3. 市場公告與處置注意：TWSE 處置/注意/除權息預告 OpenAPI、TPEx 處置/注意 OpenAPI
 *   4. 債券訊息市場公告專區：MOPS t59sb08（自動回溯近 3 天全市場公告，追蹤 CB 轉換價調整/贖回/停止過戶）
 *   5. 法說會專區：MOPS t100sb07_1（自動解析地點並追蹤會後簡報 PDF 上架）
 *   6. 公司名錄自動辨識與每日轉板校正：TWSE t187ap03_L + TPEx mopsfin_t187ap03_O
 * ============================================================================
 */

const CONFIG = {
  // 官方資料端點（重訊與公司名錄）
  TWSE_MOPS_API: 'https://openapi.twse.com.tw/v1/opendata/t187ap04_L',
  TPEX_MOPS_API: 'https://www.tpex.org.tw/openapi/v1/mopsfin_t187ap04_O',
  TWSE_COMPANY_API: 'https://openapi.twse.com.tw/v1/opendata/t187ap03_L',
  TPEX_COMPANY_API: 'https://www.tpex.org.tw/openapi/v1/mopsfin_t187ap03_O',

  // 官方市場公告端點（處置、注意、除權息）
  TWSE_PUNISH_API: 'https://openapi.twse.com.tw/v1/announcement/punish',
  TWSE_NOTICE_API: 'https://openapi.twse.com.tw/v1/announcement/notice',
  TWSE_EXRIGHT_API: 'https://openapi.twse.com.tw/v1/exchangeReport/TWT48U_ALL',
  TPEX_DISPOSAL_API: 'https://www.tpex.org.tw/openapi/v1/tpex_disposal_information',
  TPEX_WARNING_API: 'https://www.tpex.org.tw/openapi/v1/tpex_trading_warning_information',

  // MOPS 網頁端點（三市場當月歷史重訊、法說簡報、債券訊息市場公告專區）
  MOPS_MONTHLY_URL: 'https://mopsov.twse.com.tw/mops/web/ajax_t05st01',
  MOPS_CONF_URL: 'https://mopsov.twse.com.tw/mops/web/ajax_t100sb07_1',
  MOPS_BOND_ANNOUNCE_URL: 'https://mopsov.twse.com.tw/mops/web/ajax_t59sb08',

  // 官方查閱網址
  MOPS_PORTAL_URL: 'https://mopsov.twse.com.tw/mops/web/t05st01',
  MOPS_CONF_PORTAL: 'https://mopsov.twse.com.tw/mops/web/t100sb07_1',
  MOPS_BOND_PORTAL: 'https://mopsov.twse.com.tw/mops/web/t59sb08',

  // Gemini 模型
  GEMINI_MODEL: 'gemini-2.5-flash',

  // 公司名錄快取效期（24 小時）
  DIRECTORY_TTL_MS: 24 * 60 * 60 * 1000,

  // 債券／市場公告節流間隔（預設每 60 分鐘掃描一次）
  MARKET_BULLETIN_TTL_MS: 55 * 60 * 1000,

  // 工作表名稱（與舊版完全相容，升級不需重建試算表）
  SHEETS: {
    WATCHLIST: 'Watchlist',
    ANNOUNCEMENTS: 'Announcements',
    CONFERENCES: 'Conferences',
    DIRECTORY: 'CompanyDirectory',
    FUNDING_RADAR: 'FundingRadar',
    FUNDING_META: 'FundingRadarMeta',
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

  ensureSheet_(ss, CONFIG.SHEETS.FUNDING_RADAR, [
    'rank', 'ticker', 'name', 'market', 'industry', 'specialTags', 'quarter',
    'fundingGapScore', 'gapTypes', 'recommendedTool', 'overallLight',
    'remainingCbCapYi', 'debtRatioPct', 'cashYi', 'capexYi', 'payloadJson', 'updatedAt'
  ]);

  ensureSheet_(ss, CONFIG.SHEETS.FUNDING_META, [
    'key', 'value', 'updatedAt'
  ]);

  ensureSheet_(ss, CONFIG.SHEETS.LOGS, [
    'timestamp', 'action', 'status', 'newCount', 'message'
  ]);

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
 * 【手動一鍵回補】強制刷新官方名錄、校正轉板，並補抓所有追蹤公司「本月歷史重訊」（不發推播洗版）
 * 適合在剛升級、剛新增多檔股票、或遇公司剛興櫃轉上櫃／上櫃轉上市時執行一次
 */
function backfillWatchlistHistory() {
  refreshCompanyDirectory_(true);
  reconcileWatchlistMarkets_();

  const watchlist = getWatchlistMap_();
  const tickers = Object.keys(watchlist);
  if (tickers.length === 0) return { ok: true, added: 0 };

  let totalAdded = 0;
  tickers.forEach(ticker => {
    const info = watchlist[ticker];
    totalAdded += backfillSingleTicker_(info, true);
  });

  logEvent_('BACKFILL', 'OK', totalAdded, '完成全名單當月歷史重訊回補，共補入 ' + totalAdded + ' 筆');
  return { ok: true, added: totalAdded };
}

/**
 * 針對單一公司回補當月歷史重訊（含跨板相容：上櫃自動兼查興櫃，上市自動兼查上櫃）
 */
function backfillSingleTicker_(companyInfo, includePriorMarket) {
  const existingKeys = getExistingDedupeKeys_();
  const marketsToCheck = [companyInfo.market];

  // 若剛轉板（例如興櫃轉上櫃、上櫃轉上市），同月內兼查原市場避免遺漏轉板前公告
  if (includePriorMarket) {
    if (companyInfo.market === '上櫃') marketsToCheck.push('興櫃');
    if (companyInfo.market === '上市') marketsToCheck.push('上櫃');
  }

  const collected = [];
  marketsToCheck.forEach(mkt => {
    try {
      collected.push(...fetchMopsMonthlyHistory_(companyInfo.ticker, mkt, companyInfo.name));
    } catch (err) {
      logEvent_('BACKFILL_ITEM', 'WARN', 0, companyInfo.ticker + '(' + mkt + '): ' + err.message);
    }
  });

  const newItems = collected.filter(item => !isDuplicateItem_(item, existingKeys));
  if (newItems.length === 0) return 0;

  saveNewItems_(newItems, existingKeys);
  return newItems.length;
}

/**
 * 同步官方上市 (t187ap03_L) 與上櫃 (mopsfin_t187ap03_O) 公司名錄至 CompanyDirectory 工作表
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

  const rotcName = probeRotcCompanyName_(code);
  return {
    ticker: code,
    name: rotcName || (fallbackName && fallbackName.trim()) || code,
    market: (fallbackMarket && fallbackMarket !== '自動偵測') ? fallbackMarket : '興櫃',
    autoDetected: Boolean(rotcName)
  };
}

function probeRotcCompanyName_(ticker) {
  try {
    const now = new Date();
    const res = UrlFetchApp.fetch(CONFIG.MOPS_MONTHLY_URL, {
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
 * 核心排程主程式（每 30 / 60 分鐘自動執行）
 */
function runMopsCrawler(forceBulletins) {
  reconcileWatchlistMarkets_();

  const watchlist = getWatchlistMap_();
  const tickers = Object.keys(watchlist);
  if (tickers.length === 0) {
    logEvent_('CRAWL', 'SKIP', 0, '追蹤清單為空');
    return { ok: true, newCount: 0, message: '追蹤清單為空' };
  }

  const existingKeys = getExistingDedupeKeys_();
  const rawItems = [];

  // 1. 上市重大訊息 (TWSE OpenAPI 當日即時)
  if (tickers.some(t => watchlist[t].market === '上市')) {
    try {
      rawItems.push(...fetchTwseMaterialInfo_(watchlist));
    } catch (err) {
      logEvent_('FETCH_TWSE', 'ERROR', 0, err.message);
    }
  }

  // 2. 上櫃重大訊息 (TPEx OpenAPI 當日即時)
  if (tickers.some(t => watchlist[t].market === '上櫃')) {
    try {
      rawItems.push(...fetchTpexMaterialInfo_(watchlist));
    } catch (err) {
      logEvent_('FETCH_TPEX', 'ERROR', 0, err.message);
    }
  }

  // 3. 興櫃重大訊息 (MOPS ROTC 當月最新 30 筆，不再截斷月底資料)
  const rotcTickers = tickers.filter(t => watchlist[t].market === '興櫃');
  rotcTickers.forEach(ticker => {
    try {
      rawItems.push(...fetchMopsMonthlyHistory_(ticker, '興櫃', watchlist[ticker].name));
    } catch (err) {
      logEvent_('FETCH_ROTC', 'ERROR', 0, ticker + ': ' + err.message);
    }
  });

  // 4. 處置／注意交易、除權息預告、債券訊息市場公告（近 3 天回溯，節流每 60 分鐘掃一次）
  const props = PropertiesService.getScriptProperties();
  const lastBulletinSync = Number(props.getProperty('BULLETIN_LAST_SYNC') || '0');
  const shouldScanBulletins = Boolean(forceBulletins) || (Date.now() - lastBulletinSync) >= CONFIG.MARKET_BULLETIN_TTL_MS;

  if (shouldScanBulletins) {
    try {
      rawItems.push(...fetchDisposalAndNotice_(watchlist));
    } catch (err) {
      logEvent_('FETCH_PUNISH', 'WARN', 0, err.message);
    }
    try {
      rawItems.push(...fetchExRightPreannounce_(watchlist));
    } catch (err) {
      logEvent_('FETCH_EXRIGHT', 'WARN', 0, err.message);
    }
    try {
      rawItems.push(...fetchMopsBondMarketAnnouncements_(watchlist));
    } catch (err) {
      logEvent_('FETCH_BOND', 'WARN', 0, err.message);
    }
    props.setProperty('BULLETIN_LAST_SYNC', String(Date.now()));
  }

  // 5. 過濾新公告（依 ID 與「代號+日期+主旨」雙重去重）並寫入試算表
  const newItems = rawItems.filter(item => !isDuplicateItem_(item, existingKeys));
  const processedAlerts = saveNewItems_(newItems, existingKeys);

  // 6. 巡檢待上傳簡報之法說會
  const newlyUploadedSlides = checkPendingConferenceSlides_();

  // 7. 主動推播（預設推播 P1 與 P2）
  const notifyThreshold = props.getProperty('NOTIFY_LEVEL') || 'P2';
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
    '新增公告 ' + processedAlerts.length + ' 筆，補齊法說簡報 ' + newlyUploadedSlides.length + ' 筆'
  );

  return {
    ok: true,
    newCount: processedAlerts.length,
    slidesUpdated: newlyUploadedSlides.length,
    syncedAt: new Date().toISOString()
  };
}

/**
 * 將新公告送交 AI 分級摘要、追蹤法說簡報並寫入 Announcements 工作表
 */
function saveNewItems_(newItems, existingKeys) {
  const processedAlerts = [];
  const annSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEETS.ANNOUNCEMENTS);

  newItems.forEach(item => {
    // 避免同一輪同時從 OpenAPI 與 MOPS 抓到重複公告
    if (isDuplicateItem_(item, existingKeys)) return;
    markItemSeen_(item, existingKeys);

    const ai = item.presetAi
      ? item.presetAi
      : analyzeWithGemini_(item.companyName, item.ticker, item.subject, item.content, item.categoryHint);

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

  return processedAlerts;
}

/**
 * 查詢 MOPS 當月歷史重大訊息（通用支援 上市 sii / 上櫃 otc / 興櫃 rotc）
 * - 修正：改取最新 30 筆（slice(-30)），不再因 MOPS 由舊到新排序而截斷月底公告
 * - 月初（1～3 日）自動兼查上個月，避免跨月漏抓
 */
function fetchMopsMonthlyHistory_(ticker, market, companyName) {
  const results = [];
  const typek = market === '上櫃' ? 'otc' : (market === '興櫃' ? 'rotc' : 'sii');
  const now = new Date();
  const monthsToQuery = [{ year: now.getFullYear(), month: now.getMonth() + 1 }];

  if (now.getDate() <= 3) {
    const prev = new Date(now.getFullYear(), now.getMonth() - 1, 1);
    monthsToQuery.push({ year: prev.getFullYear(), month: prev.getMonth() + 1 });
  }

  monthsToQuery.forEach(ym => {
    Utilities.sleep(1100);
    const rocYear = String(ym.year - 1911);
    const monthStr = String(ym.month).padStart(2, '0');

    const res = UrlFetchApp.fetch(CONFIG.MOPS_MONTHLY_URL, {
      method: 'post',
      payload: {
        encodeURIComponent: '1',
        step: '1',
        firstin: '1',
        off: '1',
        TYPEK: typek,
        co_id: ticker,
        year: rocYear,
        month: monthStr
      },
      muteHttpExceptions: true,
      headers: { 'User-Agent': 'Mozilla/5.0 (compatible; PersonalMopsRadar/1.0)' }
    });

    if (res.getResponseCode() !== 200) return;
    const html = res.getContentText();
    if (html.indexOf('安全性考量') !== -1 || html.indexOf('查無資料') !== -1) return;

    const trMatches = html.match(/<tr[^>]*class=['"]?(?:even|odd)['"]?[^>]*>[\s\S]*?<\/tr>/gi) || [];
    // MOPS 表格由月初排到月底，改取最後 30 筆確保最新日期不被截斷
    trMatches.slice(-30).forEach(tr => {
      const tds = (tr.match(/<td[^>]*>[\s\S]*?<\/td>/gi) || []).map(stripHtml_);
      if (tds.length >= 5) {
        const pubDate = formatRocDate_(tds[2].replace(/\//g, ''));
        const pubTime = formatTimeStr_(tds[3]);
        const subject = tds[4];
        const seqMatch = tr.match(/seq_no\.value\s*=\s*['"]?(\d+)['"]?/i);
        const spokeDateMatch = tr.match(/spoke_date\.value\s*=\s*['"]?(\d{8})['"]?/i);
        const spokeTimeMatch = tr.match(/spoke_time\.value\s*=\s*['"]?(\d{5,6})['"]?/i);
        const seqNo = seqMatch ? seqMatch[1] : '';
        const directUrl = seqNo
          ? buildMopsDirectUrl_(
              market,
              ticker,
              spokeDateMatch ? `${spokeDateMatch[1].slice(0, 4)}-${spokeDateMatch[1].slice(4, 6)}-${spokeDateMatch[1].slice(6, 8)}` : pubDate,
              spokeTimeMatch ? spokeTimeMatch[1] : pubTime,
              seqNo
            )
          : buildMopsMonthlyListUrl_(market, ticker, pubDate);
        const stableKey = subject.replace(/\s+/g, '').slice(0, 14);
        const id = `MOPS_${typek}_${ticker}_${pubDate.replace(/-/g, '')}_${pubTime.replace(/:/g, '')}_${seqNo || stableKey}`;
        results.push({
          id,
          ticker,
          companyName: companyName || tds[1] || ticker,
          market,
          publishDate: pubDate,
          publishTime: pubTime,
          subject,
          content: subject + '（歷史回補／MOPS 查詢資料，詳細條文請點選公開資訊觀測站原始連結查閱）',
          sourceUrl: directUrl
        });
      }
    });
  });

  return results;
}

/**
 * 抓取上市／上櫃「處置股票」與「注意交易資訊」官方 OpenAPI
 */
function fetchDisposalAndNotice_(watchlist) {
  const results = [];
  const todayIso = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');

  const twsePunish = fetchJsonSafe_(CONFIG.TWSE_PUNISH_API);
  twsePunish.forEach(row => {
    const ticker = String(row['Code'] || row['證券代號'] || '').trim();
    if (!watchlist[ticker]) return;
    const dateStr = formatRocDate_(String(row['Date'] || row['公布日期'] || todayIso));
    const period = String(row['DispositionPeriod'] || row['處置起迄時間'] || '').trim();
    const measures = String(row['DispositionMeasures'] || row['處置措施'] || '').trim();
    const detail = String(row['DispositionDetail'] || row['處置內容'] || '').trim();
    results.push({
      id: `PUNISH_L_${ticker}_${dateStr.replace(/-/g, '')}`,
      ticker,
      companyName: watchlist[ticker].name,
      market: watchlist[ticker].market,
      publishDate: dateStr,
      publishTime: '18:00:00',
      subject: `【處置公告】${watchlist[ticker].name}（${ticker}）列入集中市場處置股票`,
      content: `處置期間：${period}\n處置措施：${measures}\n處置內容：${detail}`,
      sourceUrl: 'https://www.twse.com.tw/zh/announcement/punish.html',
      categoryHint: '處置注意',
      presetAi: {
        importance: 'P1',
        category: '處置注意',
        summary: `列入處置股票（期間：${period || '見內文'}），採分盤集合競價或預收款券，流動性將受影響。`,
        impactTags: ['處置股', '流動性風險'],
        isConf: false
      }
    });
  });

  const twseNotice = fetchJsonSafe_(CONFIG.TWSE_NOTICE_API);
  twseNotice.forEach(row => {
    const ticker = String(row['Code'] || row['證券代號'] || '').trim();
    if (!watchlist[ticker]) return;
    const dateStr = formatRocDate_(String(row['Date'] || row['公布日期'] || todayIso));
    const reason = String(row['TradingInfoForAttention'] || row['注意交易資訊'] || '').trim();
    const count = String(row['NumberOfAnnouncement'] || row['累計次數'] || '').trim();
    results.push({
      id: `NOTICE_L_${ticker}_${dateStr.replace(/-/g, '')}`,
      ticker,
      companyName: watchlist[ticker].name,
      market: watchlist[ticker].market,
      publishDate: dateStr,
      publishTime: '18:00:00',
      subject: `【注意股公告】${watchlist[ticker].name}（${ticker}）列入集中市場注意交易資訊`,
      content: `累計次數：${count}\n注意交易資訊：${reason}`,
      sourceUrl: 'https://www.twse.com.tw/zh/announcement/notice.html',
      categoryHint: '處置注意',
      presetAi: {
        importance: 'P2',
        category: '處置注意',
        summary: `列入注意交易資訊（累計 ${count || '1'} 次）：${reason.slice(0, 55)}`,
        impactTags: ['注意股', '異常波動'],
        isConf: false
      }
    });
  });

  const tpexDisposal = fetchJsonSafe_(CONFIG.TPEX_DISPOSAL_API);
  tpexDisposal.forEach(row => {
    const ticker = String(row['SecuritiesCompanyCode'] || row['證券代號'] || '').trim();
    if (!watchlist[ticker]) return;
    const dateStr = formatRocDate_(String(row['Date'] || row['公布日期'] || todayIso));
    const period = String(row['DispositionPeriod'] || row['處置起迄時間'] || '').trim();
    const measures = String(row['DispositionMeasures'] || row['處置措施'] || '').trim();
    results.push({
      id: `PUNISH_O_${ticker}_${dateStr.replace(/-/g, '')}`,
      ticker,
      companyName: watchlist[ticker].name,
      market: watchlist[ticker].market,
      publishDate: dateStr,
      publishTime: '18:00:00',
      subject: `【處置公告】${watchlist[ticker].name}（${ticker}）列入櫃買市場處置有價證券`,
      content: `處置期間：${period}\n處置措施：${measures}`,
      sourceUrl: 'https://www.tpex.org.tw/zh-tw/announce/market/disposal.html',
      categoryHint: '處置注意',
      presetAi: {
        importance: 'P1',
        category: '處置注意',
        summary: `列入上櫃處置股票（期間：${period || '見內文'}），請留意分盤撮合與預收款券限制。`,
        impactTags: ['處置股', '上櫃處置'],
        isConf: false
      }
    });
  });

  const tpexWarn = fetchJsonSafe_(CONFIG.TPEX_WARNING_API);
  tpexWarn.forEach(row => {
    const ticker = String(row['SecuritiesCompanyCode'] || row['證券代號'] || '').trim();
    if (!watchlist[ticker]) return;
    const dateStr = formatRocDate_(String(row['Date'] || row['公布日期'] || todayIso));
    const reason = String(row['TradingInformation'] || row['注意交易資訊'] || '').trim();
    results.push({
      id: `NOTICE_O_${ticker}_${dateStr.replace(/-/g, '')}`,
      ticker,
      companyName: watchlist[ticker].name,
      market: watchlist[ticker].market,
      publishDate: dateStr,
      publishTime: '18:00:00',
      subject: `【注意股公告】${watchlist[ticker].name}（${ticker}）列入櫃買注意交易資訊`,
      content: `注意交易資訊：${reason}`,
      sourceUrl: 'https://www.tpex.org.tw/zh-tw/announce/market/attention.html',
      categoryHint: '處置注意',
      presetAi: {
        importance: 'P2',
        category: '處置注意',
        summary: `列入上櫃注意交易資訊：${reason.slice(0, 60)}`,
        impactTags: ['注意股', '上櫃注意'],
        isConf: false
      }
    });
  });

  return results;
}

/**
 * 抓取上市除權息預告表 (TWSE TWT48U_ALL)
 */
function fetchExRightPreannounce_(watchlist) {
  const results = [];
  const rows = fetchJsonSafe_(CONFIG.TWSE_EXRIGHT_API);

  rows.forEach(row => {
    const ticker = String(row['Code'] || row['股票代號'] || '').trim();
    if (!watchlist[ticker]) return;

    const exDate = formatRocDate_(String(row['Date'] || row['除權息日期'] || '').trim());
    const type = String(row['Exdividend'] || row['除權息'] || '除權息').trim();
    const cashDiv = String(row['CashDividend'] || row['現金股利'] || '0').trim();
    const stockRatio = String(row['FreeDistributionRate'] || row['無償配股率'] || '0').trim();
    const cashIncRatio = String(row['CashCapitalIncreaseRate'] || row['現金增資認股率'] || '0').trim();
    const cashIncPrice = String(row['CashCapitalIncreasePrice'] || row['現金增資認購價'] || '').trim();

    const isCashInc = Number(cashIncRatio) > 0;
    const cat = isCashInc ? '現金增資' : '除權息';
    const summaryParts = [];
    if (Number(cashDiv) > 0) summaryParts.push(`現金股利 ${cashDiv} 元`);
    if (Number(stockRatio) > 0) summaryParts.push(`無償配股率 ${stockRatio}`);
    if (isCashInc) summaryParts.push(`現金增資認購價 ${cashIncPrice} 元（認股率 ${cashIncRatio}）`);

    results.push({
      id: `EXR_${ticker}_${exDate.replace(/-/g, '')}_${cat}`,
      ticker,
      companyName: watchlist[ticker].name,
      market: watchlist[ticker].market,
      publishDate: exDate,
      publishTime: '08:00:00',
      subject: `【${cat}預告】${watchlist[ticker].name}（${ticker}）${exDate} ${type}基準資訊`,
      content: `除權息／基準日期：${exDate}\n類別：${type}\n現金股利：${cashDiv}\n無償配股率：${stockRatio}\n現金增資認股率：${cashIncRatio}\n現金增資認購價：${cashIncPrice}`,
      sourceUrl: 'https://www.twse.com.tw/zh/announcement/ex-right/twt48u.html',
      categoryHint: cat,
      presetAi: {
        importance: isCashInc ? 'P1' : 'P2',
        category: cat,
        summary: `預計 ${exDate} 進行${type}：${summaryParts.join('、') || '請見原始預告表'}。`,
        impactTags: isCashInc ? ['現金增資', '認購價'] : ['除權息', '股利'],
        isConf: false
      }
    });
  });

  return results;
}

/**
 * 抓取 MOPS「債券訊息市場公告專區」(ajax_t59sb08)
 * 升級為自動回溯近 3 天（今天往前推 2 天）避免跨日漏抓
 */
function fetchMopsBondMarketAnnouncements_(watchlist) {
  const results = [];
  const now = new Date();
  const start = new Date(now.getTime() - 2 * 24 * 60 * 60 * 1000);
  const sdate = toRocYmd_(start);
  const edate = toRocYmd_(now);
  const isoDate = Utilities.formatDate(now, 'Asia/Taipei', 'yyyy-MM-dd');

  Utilities.sleep(1000);
  const res = UrlFetchApp.fetch(CONFIG.MOPS_BOND_ANNOUNCE_URL, {
    method: 'post',
    payload: {
      encodeURIComponent: '1',
      step: '1',
      firstin: '1',
      off: '1',
      sdate: sdate,
      edate: edate,
      bond_kind: ''
    },
    muteHttpExceptions: true,
    headers: { 'User-Agent': 'Mozilla/5.0 (compatible; PersonalMopsRadar/1.0)' }
  });

  if (res.getResponseCode() !== 200) return [];
  const html = res.getContentText();
  if (html.indexOf('安全性考量') !== -1 || html.indexOf('查無資料') !== -1) return [];

  const trMatches = html.match(/<tr[^>]*class=['"]?(?:even|odd)['"]?[^>]*>[\s\S]*?<\/tr>/gi) || [];
  trMatches.forEach((tr) => {
    const tds = (tr.match(/<td[^>]*>[\s\S]*?<\/td>/gi) || []).map(stripHtml_);
    if (tds.length < 4) return;
    const rowText = tds.join(' ');
    const matchedTicker = Object.keys(watchlist).find(t =>
      rowText.indexOf(t) !== -1 || (watchlist[t].name && rowText.indexOf(watchlist[t].name) !== -1)
    );
    if (!matchedTicker) return;

    const subject = `【債券／CB 市場公告】${tds.slice(0, 5).join(' · ')}`;
    const stableKey = subject.replace(/\s+/g, '').slice(0, 18);
    results.push({
      id: `BOND_${matchedTicker}_${edate}_${stableKey}`,
      ticker: matchedTicker,
      companyName: watchlist[matchedTicker].name,
      market: watchlist[matchedTicker].market,
      publishDate: isoDate,
      publishTime: Utilities.formatDate(now, 'Asia/Taipei', 'HH:mm:ss'),
      subject: subject,
      content: rowText,
      sourceUrl: CONFIG.MOPS_BOND_PORTAL,
      categoryHint: '可轉債CB'
    });
  });

  return results;
}

function fetchTwseMaterialInfo_(watchlist) {
  const data = fetchJsonSafe_(CONFIG.TWSE_MOPS_API);
  const results = [];
  const seqCounter = {};

  data.forEach(row => {
    const ticker = String(row['公司代號'] || '').trim();
    const rocDate = String(row['發言日期'] || '').trim();
    const dayKey = `${ticker}_${rocDate}`;
    seqCounter[dayKey] = (seqCounter[dayKey] || 0) + 1;
    const inferredSeq = String(row['序號'] || seqCounter[dayKey]).trim();

    if (!watchlist[ticker] || watchlist[ticker].market !== '上市') return;

    const pubDate = formatRocDate_(rocDate);
    const pubTime = formatTimeStr_(String(row['發言時間'] || '').trim());
    const subject = String(row['主旨'] || row['主旨 '] || '').trim();
    const content = String(row['說明'] || '').trim();

    results.push({
      id: `L_${ticker}_${rocDate}_${inferredSeq}`,
      ticker,
      companyName: String(row['公司名稱'] || watchlist[ticker].name).trim(),
      market: '上市',
      publishDate: pubDate,
      publishTime: pubTime,
      subject,
      content,
      sourceUrl: buildMopsDirectUrl_('上市', ticker, pubDate, pubTime, inferredSeq)
    });
  });

  return results;
}

function fetchTpexMaterialInfo_(watchlist) {
  const data = fetchJsonSafe_(CONFIG.TPEX_MOPS_API);
  const results = [];
  const seqCounter = {};

  data.forEach(row => {
    const ticker = String(row['公司代號'] || row['SecuritiesCompanyCode'] || '').trim();
    const rocDate = String(row['發言日期'] || '').trim();
    const dayKey = `${ticker}_${rocDate}`;
    seqCounter[dayKey] = (seqCounter[dayKey] || 0) + 1;
    const inferredSeq = String(row['序號'] || seqCounter[dayKey]).trim();

    if (!watchlist[ticker] || watchlist[ticker].market !== '上櫃') return;

    const pubDate = formatRocDate_(rocDate);
    const pubTime = formatTimeStr_(String(row['發言時間'] || '').trim());
    const subject = String(row['主旨'] || row['主旨 '] || '').trim();
    const content = String(row['說明'] || '').trim();

    results.push({
      id: `O_${ticker}_${rocDate}_${inferredSeq}`,
      ticker,
      companyName: String(row['公司名稱'] || row['CompanyName'] || watchlist[ticker].name).trim(),
      market: '上櫃',
      publishDate: pubDate,
      publishTime: pubTime,
      subject,
      content,
      sourceUrl: buildMopsDirectUrl_('上櫃', ticker, pubDate, pubTime, inferredSeq)
    });
  });

  return results;
}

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
        ticker,
        companyName: rows[i][2],
        confDate: rows[i][4],
        location: rows[i][6] || res.location,
        slideUrl: res.slideUrl
      });
    }
  }
  return updated;
}

function analyzeWithGemini_(companyName, ticker, subject, content, categoryHint) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    return heuristicFallback_(subject, content, categoryHint);
  }

  const prompt = [
    '你是台灣股市與可轉債(CB)專業分析師。請分析以下公開資訊觀測站公告，回傳純 JSON（不要 Markdown 圍欄）：',
    `公司：${ticker} ${companyName}`,
    `主旨：${subject}`,
    `完整說明：${content.slice(0, 2500)}`,
    '',
    '分級標準：',
    '- P1（重大事件）：可轉債(CB)轉換價格調整/強制贖回/提前收回/賣回/停止過戶、現金增資(訂價/認股基準日/繳款期)、除權息基準日與股利政策、併購/私募/減資/庫藏股、處置股票、法人說明會、重大訴訟/資安/高層異動。',
    '- P2（關注追蹤）：月營收公告、注意交易資訊、子公司資金貸與/背書保證、海外路演。',
    '- P3（例行公告）：更名公告期間提醒、例行性每月申報、無實質財務與籌碼影響之行政通知。',
    '',
    'category 必須從以下擇一：法說會|可轉債CB|現金增資|除權息|處置注意|營收財報|資本異動|營運重大|公司治理|例行行政',
    'JSON 格式：',
    '{"importance":"P1|P2|P3","category":"上述類別擇一","summary":"65字內精準白話重點摘要，務必保留轉換價、認購價、股利金額、贖回/停止過戶日期等關鍵數字","impactTags":["標籤1","標籤2"],"isConf":true/false,"confDate":"","confTime":"","confLocation":""}'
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

  return heuristicFallback_(subject, content, categoryHint);
}

function heuristicFallback_(subject, content, categoryHint) {
  const full = subject + ' ' + content;
  const isConf = /法人說明會|法說會/.test(subject);
  let importance = 'P3';
  let category = categoryHint || '例行行政';

  if (isConf) {
    importance = 'P1';
    category = '法說會';
  } else if (/轉換公司債|可轉債|轉換價格|債券贖回|提前贖回|停止轉換|債券停止過戶|債券市場公告/.test(full)) {
    importance = 'P1';
    category = '可轉債CB';
  } else if (/現金增資|現增|認股基準日|繳款期間/.test(full)) {
    importance = 'P1';
    category = '現金增資';
  } else if (/除權|除息|現金股利|股票股利|配息|配股/.test(full)) {
    importance = 'P1';
    category = '除權息';
  } else if (/處置股票|處置有價證券|注意交易資訊|注意股/.test(full)) {
    importance = /處置/.test(full) ? 'P1' : 'P2';
    category = '處置注意';
  } else if (/併購|私募|減資|庫藏股|財報|資本支出|澄清媒體|停工|資安|董事長|總經理/.test(full)) {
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

function sendNotifications_(alerts, slides) {
  const props = PropertiesService.getScriptProperties();
  const lines = ['📊 MOPS Radar 重訊與市場公告快報'];

  alerts.forEach(a => {
    const icon = a.importance === 'P1' ? '🔴' : (a.importance === 'P2' ? '🟡' : '⚪');
    lines.push(`\n${icon} [${a.importance}·${a.category}] ${a.ticker} ${a.companyName} (${a.market})`);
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
      subject: `[MOPS Radar] ${alerts.length} 則新公告 / ${slides.length} 份法說簡報更新`,
      body: text
    });
  }
}

/* ==================== Web App API ==================== */
function doGet(e) {
  if (!verifyToken_(e)) return jsonResponse_({ ok: false, error: 'Unauthorized' });

  const action = (e.parameter && e.parameter.action) || 'sync';

  if (action === 'lookup') {
    const ticker = String((e.parameter && e.parameter.ticker) || '').trim();
    if (!ticker) return jsonResponse_({ ok: false, error: 'Missing ticker' });
    return jsonResponse_({ ok: true, result: resolveTickerInfo_(ticker) });
  }

  if (action === 'crawl') {
    return jsonResponse_(runMopsCrawler(true));
  }

  if (action === 'backfill') {
    return jsonResponse_(backfillWatchlistHistory());
  }

  if (action === 'fundingRadar') {
    return jsonResponse_({
      ok: true,
      fundingRadar: readFundingRadarData_(SpreadsheetApp.getActiveSpreadsheet())
    });
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const allAnnouncements = sheetToObjects_(ss.getSheetByName(CONFIG.SHEETS.ANNOUNCEMENTS));
  allAnnouncements.sort((a, b) => {
    const ka = announcementSortKey_(a);
    const kb = announcementSortKey_(b);
    if (kb !== ka) return kb > ka ? 1 : -1;
    return String(b.createdAt || '') > String(a.createdAt || '') ? 1 : -1;
  });

  return jsonResponse_({
    ok: true,
    syncedAt: new Date().toISOString(),
    watchlist: sheetToObjects_(ss.getSheetByName(CONFIG.SHEETS.WATCHLIST)),
    announcements: allAnnouncements.slice(0, 250),
    conferences: sheetToObjects_(ss.getSheetByName(CONFIG.SHEETS.CONFERENCES)).reverse().slice(0, 50),
    fundingRadar: readFundingRadarData_(ss)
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

    const resolved = resolveTickerInfo_(code, body.name, body.market);
    let backfilledCount = 0;
    if (!existing[code]) {
      sheet.appendRow([
        resolved.ticker,
        resolved.name,
        resolved.market,
        String(body.tags || '').trim(),
        new Date().toISOString()
      ]);
      // 新增股票時自動回補當月歷史重訊（含轉板過渡期）
      backfilledCount = backfillSingleTicker_(resolved, true);
    }
    return jsonResponse_({
      ok: true,
      resolved: resolved,
      backfilledCount: backfilledCount,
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

  if (body.action === 'syncFundingRadar') {
    const items = Array.isArray(body.items) ? body.items : [];
    const meta = body.meta || {};
    const savedCount = saveFundingRadarData_(ss, meta, items);
    logEvent_('FUNDING_SYNC', 'OK', savedCount, '已同步籌資案源雷達名單共 ' + savedCount + ' 筆');
    return jsonResponse_({ ok: true, savedCount: savedCount, syncedAt: new Date().toISOString() });
  }

  return jsonResponse_({ ok: false, error: 'Unknown action' });
}

function saveFundingRadarData_(ss, meta, items) {
  const radarHeaders = [
    'rank', 'ticker', 'name', 'market', 'industry', 'specialTags', 'quarter',
    'fundingGapScore', 'gapTypes', 'recommendedTool', 'overallLight',
    'remainingCbCapYi', 'debtRatioPct', 'cashYi', 'capexYi', 'payloadJson', 'updatedAt'
  ];
  const radarSheet = ensureSheet_(ss, CONFIG.SHEETS.FUNDING_RADAR, radarHeaders);
  const metaSheet = ensureSheet_(ss, CONFIG.SHEETS.FUNDING_META, ['key', 'value', 'updatedAt']);

  const isoNow = new Date().toISOString();
  radarSheet.clearContents();
  radarSheet.appendRow(radarHeaders);

  if (items.length > 0) {
    const rows = items.map((item, idx) => {
      const metrics = item.metrics || {};
      const comp = item.compliance || {};
      return [
        item.rank || (idx + 1),
        String(item.ticker || ''),
        String(item.name || ''),
        String(item.market || ''),
        String(item.industry || ''),
        Array.isArray(item.special_tags) ? item.special_tags.join(',') : '',
        String(metrics.quarter || ''),
        Number(item.funding_gap_score || 0),
        Array.isArray(item.gap_types) ? item.gap_types.join(',') : '',
        String(item.recommended_tool || ''),
        String(comp.overall_light || ''),
        comp.remaining_cb_cap_yi != null ? comp.remaining_cb_cap_yi : '',
        metrics.debt_ratio_pct != null ? metrics.debt_ratio_pct : '',
        metrics.cash_yi != null ? metrics.cash_yi : '',
        metrics.capex_yi != null ? metrics.capex_yi : '',
        JSON.stringify(item),
        isoNow
      ];
    });
    radarSheet.getRange(2, 1, rows.length, radarHeaders.length).setValues(rows);
  }

  metaSheet.clearContents();
  metaSheet.appendRow(['key', 'value', 'updatedAt']);
  metaSheet.appendRow(['meta_json', JSON.stringify(meta || {}), isoNow]);
  return items.length;
}

function readFundingRadarData_(ss) {
  const radarSheet = ss.getSheetByName(CONFIG.SHEETS.FUNDING_RADAR);
  const metaSheet = ss.getSheetByName(CONFIG.SHEETS.FUNDING_META);
  let meta = null;
  if (metaSheet && metaSheet.getLastRow() > 1) {
    const mRows = metaSheet.getDataRange().getValues();
    for (let i = 1; i < mRows.length; i++) {
      if (String(mRows[i][0]) === 'meta_json' && mRows[i][1]) {
        try { meta = JSON.parse(String(mRows[i][1])); } catch (err) { meta = null; }
      }
    }
  }

  const items = [];
  if (radarSheet && radarSheet.getLastRow() > 1) {
    const rows = radarSheet.getDataRange().getValues();
    const payloadIdx = rows[0].indexOf('payloadJson');
    for (let i = 1; i < rows.length; i++) {
      if (payloadIdx >= 0 && rows[i][payloadIdx]) {
        try {
          items.push(JSON.parse(String(rows[i][payloadIdx])));
        } catch (err) {
          // 忽略單筆損毀資料，避免整體畫面空白
        }
      }
    }
  }
  return { meta: meta, items: items };
}

/* ==================== 工具函式 ==================== */
function verifyToken_(e) {
  const expected = String(PropertiesService.getScriptProperties().getProperty('API_TOKEN') || '').trim();
  if (!expected) return true;
  const provided = String((e && e.parameter && e.parameter.token) || '').trim();
  return provided === expected;
}

function fetchJsonSafe_(url) {
  try {
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return [];
    const parsed = JSON.parse(res.getContentText());
    return Array.isArray(parsed) ? parsed : [];
  } catch (err) {
    return [];
  }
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

function getExistingDedupeKeys_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEETS.ANNOUNCEMENTS);
  const rows = sheet.getDataRange().getValues();
  const ids = new Set();
  const sigs = new Set();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0]) ids.add(String(rows[i][0]));
    const sig = buildContentSignature_(rows[i][1], rows[i][4], rows[i][6]);
    if (sig) sigs.add(sig);
  }
  return { ids, sigs };
}

function buildContentSignature_(ticker, publishDate, subject) {
  const t = String(ticker || '').trim();
  const d = String(publishDate || '').trim();
  const s = String(subject || '').replace(/\s+/g, '').slice(0, 24);
  return t && d && s ? `${t}|${d}|${s}` : '';
}

function isDuplicateItem_(item, keys) {
  if (keys.ids.has(String(item.id))) return true;
  const sig = buildContentSignature_(item.ticker, item.publishDate, item.subject);
  return Boolean(sig && keys.sigs.has(sig));
}

function markItemSeen_(item, keys) {
  keys.ids.add(String(item.id));
  const sig = buildContentSignature_(item.ticker, item.publishDate, item.subject);
  if (sig) keys.sigs.add(sig);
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

function toRocYmd_(dateObj) {
  const y = String(dateObj.getFullYear() - 1911);
  const m = String(dateObj.getMonth() + 1).padStart(2, '0');
  const d = String(dateObj.getDate()).padStart(2, '0');
  return y + m + d;
}

function formatRocDate_(rocStr) {
  const clean = String(rocStr || '').replace(/\D/g, '');
  if (clean.length === 7) {
    const y = parseInt(clean.slice(0, 3), 10) + 1911;
    return `${y}-${clean.slice(3, 5)}-${clean.slice(5, 7)}`;
  }
  if (clean.length === 8) {
    return `${clean.slice(0, 4)}-${clean.slice(4, 6)}-${clean.slice(6, 8)}`;
  }
  return String(rocStr || '');
}

function announcementSortKey_(a) {
  const rawDate = a && a.publishDate;
  const dStr = rawDate instanceof Date
    ? Utilities.formatDate(rawDate, 'Asia/Taipei', 'yyyyMMdd')
    : String(rawDate || '').replace(/\D/g, '').slice(0, 8).padEnd(8, '0');
  const rawTime = a && a.publishTime;
  let tStr = rawTime instanceof Date
    ? Utilities.formatDate(rawTime, 'Asia/Taipei', 'HHmmss')
    : String(rawTime || '').replace(/\D/g, '');
  if (tStr.length === 5 || tStr.length === 6) tStr = tStr.padStart(6, '0');
  else tStr = tStr.padEnd(6, '0').slice(0, 6);
  return dStr + tStr;
}

function formatTimeStr_(t) {
  const clean = String(t || '').replace(/\D/g, '');
  if (clean.length === 5 || clean.length === 6) {
    const padded = clean.padStart(6, '0');
    return `${padded.slice(0, 2)}:${padded.slice(2, 4)}:${padded.slice(4, 6)}`;
  }
  return String(t || '');
}

function buildMopsDirectUrl_(market, ticker, isoDate, timeStr, seqNo) {
  const typek = market === '上櫃' ? 'otc' : (market === '興櫃' ? 'rotc' : 'sii');
  const ymd = String(isoDate || '').replace(/\D/g, '');
  const hms = String(timeStr || '').replace(/\D/g, '').padStart(6, '0');
  const seq = String(seqNo || '').replace(/\D/g, '');
  if (ymd.length === 8 && hms.length === 6 && seq) {
    const rocYear = parseInt(ymd.slice(0, 4), 10) - 1911;
    return `https://mopsov.twse.com.tw/mops/web/ajax_t05st01?encodeURIComponent=1&step=2&firstin=1&off=1&TYPEK=${typek}&co_id=${encodeURIComponent(ticker)}&spoke_date=${ymd}&spoke_time=${hms}&seq_no=${seq}&year=${rocYear}`;
  }
  return buildMopsMonthlyListUrl_(market, ticker, isoDate);
}

function buildMopsMonthlyListUrl_(market, ticker, isoDate) {
  const typek = market === '上櫃' ? 'otc' : (market === '興櫃' ? 'rotc' : 'sii');
  const ymd = String(isoDate || '').replace(/\D/g, '');
  if (ymd.length >= 6 && ticker) {
    const rocYear = parseInt(ymd.slice(0, 4), 10) - 1911;
    const month = ymd.slice(4, 6);
    return `https://mopsov.twse.com.tw/mops/web/ajax_t05st01?encodeURIComponent=1&step=1&firstin=1&off=1&TYPEK=${typek}&co_id=${encodeURIComponent(ticker)}&year=${rocYear}&month=${month}`;
  }
  return CONFIG.MOPS_PORTAL_URL;
}

function stripHtml_(s) {
  return String(s || '').replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').trim();
}

function logEvent_(action, status, newCount, message) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEETS.LOGS);
  if (sheet) sheet.appendRow([new Date().toISOString(), action, status, newCount, message]);
}
