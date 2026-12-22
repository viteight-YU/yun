const CONFIG = {
  FOLDER_ID: '請填入您的_GOOGLE_DRIVE_資料夾_ID',
  SOW_FILE_NAME: '母豬場日常管理與生產數據彙整總表.xlsx',
  NUR_FILE_NAME: '保育場日常管理與生產數據彙整總表.xlsx',
  SOW_SHEETS: ['文政場', '秉豐場', '上春(黃楷臣)場', '鄉福場', '易畜場'],
  NUR_SKIP_SHEETS: ['空白週報範本', '批次彙總與存欄分析']
};

function doGet(e) {
  const callback = e && e.parameter && e.parameter.callback ? e.parameter.callback : '';
  try {
    const payload = buildDashboardPayload();
    const json = JSON.stringify({ ok: true, updatedAt: new Date().toISOString(), data: payload });
    if (callback) {
      return ContentService.createTextOutput(`${callback}(${json})`)
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(json)
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    const errJson = JSON.stringify({ ok: false, error: String(err && err.message ? err.message : err) });
    return ContentService.createTextOutput(callback ? `${callback}(${errJson})` : errJson)
      .setMimeType(callback ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON);
  }
}

function buildDashboardPayload() {
  const sowFile = findLatestFile_(CONFIG.FOLDER_ID, CONFIG.SOW_FILE_NAME);
  const nurFile = findLatestFile_(CONFIG.FOLDER_ID, CONFIG.NUR_FILE_NAME);

  const sowResult = sowFile ? parseSowWorkbook_(openAsTempSheet_(sowFile)) : {};
  const nurResult = nurFile ? parseNurseryWorkbook_(openAsTempSheet_(nurFile)) : { summary: {}, batches: [] };

  return {
    sowFarms: sowResult,
    nurserySummary: nurResult.summary,
    batches: nurResult.batches,
    sourceFiles: {
      sow: sowFile ? { name: sowFile.getName(), updated: sowFile.getLastUpdated().toISOString() } : null,
      nursery: nurFile ? { name: nurFile.getName(), updated: nurFile.getLastUpdated().toISOString() } : null
    }
  };
}

function findLatestFile_(folderId, exactName) {
  const folder = DriveApp.getFolderById(folderId);
  const files = folder.getFilesByName(exactName);
  let best = null;
  while (files.hasNext()) {
    const f = files.next();
    if (!best || f.getLastUpdated() > best.getLastUpdated()) {
      best = f;
    }
  }
  return best;
}

/**
 * 透過 Drive 進階服務（Drive API v2/v3 相容）將 .xlsx 轉為暫存 Google Sheet 讀取，
 * 讀取完畢後移至垃圾桶，避免 Drive 殘留大量暫存檔。
 */
function openAsTempSheet_(file) {
  const mime = file.getMimeType();
  if (mime === MimeType.GOOGLE_SHEETS) {
    return SpreadsheetApp.openById(file.getId());
  }
  // 需在 GAS 左側「服務」啟用 Drive API
  const blob = file.getBlob();
  const tempMeta = {
    title: `[TEMP_PARSE] ${file.getName()}`,
    mimeType: MimeType.GOOGLE_SHEETS,
    parents: [{ id: CONFIG.FOLDER_ID }]
  };
  const created = Drive.Files.insert(tempMeta, blob, { convert: true });
  const ss = SpreadsheetApp.openById(created.id);
  // 執行後清理暫存檔
  try {
    DriveApp.getFileById(created.id).setTrashed(true);
  } catch (e) {}
  return ss;
}

function parseSowWorkbook_(ss) {
  const out = {};
  CONFIG.SOW_SHEETS.forEach(sheetName => {
    const sh = ss.getSheetByName(sheetName);
    if (!sh) return;
    const values = sh.getDataRange().getValues();
    if (values.length < 2) return;

    const rowMap = {};
    for (let r = 1; r < values.length; r++) {
      const cat = String(values[r][0] || '').trim();
      const item = String(values[r][1] || '').trim();
      rowMap[r] = { cat, item };
    }

    const findRow = (itemExact, catContains) => {
      for (const r in rowMap) {
        const { cat, item } = rowMap[r];
        if (item === itemExact && (!catContains || cat.indexOf(catContains) !== -1)) {
          return Number(r);
        }
      }
      return null;
    };

    const rFarrowSows = findRow('生產母豬數', '分娩');
    const rTotBorn = findRow('總仔豬數', '分娩');
    const rLiveBorn = findRow('總活仔數', '分娩');
    const rFarrowCurr = values.length > 17 ? 17 : null;
    const rLactCurr = findRow('總仔豬數', '哺乳');

    const rTotSows = findRow('全場總母豬數', '現況');
    const rMated = findRow('已配種母豬數', '現況');
    const rLact = findRow('哺乳母豬數', '現況');
    const rUnmated = findRow('未配種母豬數', '現況');
    const rGilt = findRow('新女豬', '現況');
    const rBoar = findRow('公豬數', '現況');

    const dates = values[0].slice(2).map(formatDateCell_);

    // 掃描分娩批次（生產母豬數 > 0 的連續區段）
    const segments = [];
    let activeStart = null;
    if (rFarrowSows !== null) {
      for (let c = 2; c < values[0].length; c++) {
        const n = toNum_(values[rFarrowSows][c]);
        if (n > 0 && activeStart === null) activeStart = c;
        else if (!(n > 0) && activeStart !== null) {
          segments.push([activeStart, c - 1]);
          activeStart = null;
        }
      }
      if (activeStart !== null) segments.push([activeStart, values[0].length - 1]);
    }

    const recentBatches = segments.slice(-2).map(([sc, ec]) => {
      const sows = Math.round(toNum_(values[rFarrowSows]?.[ec]));
      const totalBorn = Math.round(toNum_(values[rTotBorn]?.[ec]));
      const liveBorn = Math.round(toNum_(values[rLiveBorn]?.[ec]));
      let curr = rFarrowCurr !== null ? toNum_(values[rFarrowCurr]?.[ec]) : 0;
      if (!curr && rLactCurr !== null) curr = toNum_(values[rLactCurr]?.[ec]);
      const currentPigs = Math.round(curr);

      return {
        startDate: dates[sc - 2] || '-',
        endDate: dates[ec - 2] || '-',
        sows,
        totalBorn,
        liveBorn,
        currentPigs,
        avgTotalBorn: sows > 0 ? Number((totalBorn / sows).toFixed(2)) : 0,
        avgLiveBorn: sows > 0 ? Number((liveBorn / sows).toFixed(2)) : 0,
        avgCurrentPigs: sows > 0 ? Number((currentPigs / sows).toFixed(2)) : 0
      };
    });

    let lastStatusCol = null;
    if (rTotSows !== null) {
      for (let c = values[0].length - 1; c >= 2; c--) {
        if (toNum_(values[rTotSows][c]) > 0) {
          lastStatusCol = c;
          break;
        }
      }
    }

    const getStatusVal = rIdx => (rIdx !== null && lastStatusCol !== null) ? Math.round(toNum_(values[rIdx][lastStatusCol])) : 0;

    out[sheetName] = {
      recentBatches,
      status: {
        date: lastStatusCol !== null ? (dates[lastStatusCol - 2] || '-') : '-',
        totalSows: getStatusVal(rTotSows),
        matedSows: getStatusVal(rMated),
        lactatingSows: getStatusVal(rLact),
        unmatedSows: getStatusVal(rUnmated),
        gilts: getStatusVal(rGilt),
        boars: getStatusVal(rBoar)
      }
    };
  });
  return out;
}

function parseNurseryWorkbook_(ss) {
  const summary = {};
  const batches = [];

  ss.getSheets().forEach(sh => {
    const name = sh.getName().trim();
    if (CONFIG.NUR_SKIP_SHEETS.indexOf(name) !== -1) return;

    const values = sh.getDataRange().getValues();
    if (values.length < 3) return;

    const headerRow = values[1] || [];
    let lastTotalCol = -1;
    for (let c = 6; c < headerRow.length; c++) {
      if (String(headerRow[c] || '').trim() === '合計') lastTotalCol = c;
    }
    if (lastTotalCol < 0) lastTotalCol = headerRow.length - 1;

    const farmBatches = [];
    for (let r = 2; r < values.length; r++) {
      const penRaw = String(values[r][0] || '').trim();
      const batchRaw = String(values[r][3] || '').trim();
      const initRaw = values[r][5];
      if (!batchRaw || penRaw.indexOf('異動') === 0 || penRaw.indexOf('備註') === 0) continue;

      const initHead = toNum_(initRaw);
      if (initHead <= 0) continue;

      const wtNum = Number(values[r][4]);
      const avgWt = isFinite(wtNum) && values[r][4] !== '' ? Number(wtNum.toFixed(2)) : null;

      let sumIn = 0, sumOutSell = 0, sumDead = 0, latestHead = initHead;
      for (let c = 6; c + 6 <= lastTotalCol; c += 7) {
        sumIn += toNum_(values[r][c]);
        sumOutSell += toNum_(values[r][c + 1]) + toNum_(values[r][c + 2]);
        sumDead += toNum_(values[r][c + 5]);
        const totVal = values[r][c + 6];
        if (totVal !== '' && totVal !== null && isFinite(Number(totVal))) {
          latestHead = Number(totVal);
        }
      }

      const denom = initHead + sumIn;
      const survivalRate = denom > 0 ? Number(((1 - sumDead / denom) * 100).toFixed(1)) : 100.0;

      const item = {
        farm: name,
        pen: penRaw || '-',
        v: String(values[r][1] || '-').trim() || '-',
        source: String(values[r][2] || '-').trim() || '-',
        batch: batchRaw,
        avgWt,
        initHead: Math.round(initHead),
        in: Math.round(sumIn),
        outSell: Math.round(sumOutSell),
        dead: Math.round(sumDead),
        currentHead: Math.round(latestHead),
        survivalRate
      };
      farmBatches.push(item);
      batches.push(item);
    }

    const totalInit = farmBatches.reduce((a, b) => a + b.initHead, 0);
    const totalCurrent = farmBatches.reduce((a, b) => a + b.currentHead, 0);
    const totalSellOut = farmBatches.reduce((a, b) => a + b.outSell, 0);
    const totalDead = farmBatches.reduce((a, b) => a + b.dead, 0);
    const totalIn = farmBatches.reduce((a, b) => a + b.in, 0);
    const denomAll = totalInit + totalIn;

    summary[name] = {
      batchCount: farmBatches.length,
      totalInit,
      totalCurrent,
      totalSellOut,
      totalDead,
      survivalRate: denomAll > 0 ? Number(((1 - totalDead / denomAll) * 100).toFixed(1)) : 100.0
    };
  });

  return { summary, batches };
}

function toNum_(v) {
  if (v === '' || v === null || v === undefined) return 0;
  const n = Number(v);
  return isFinite(n) ? n : 0;
}

function formatDateCell_(v) {
  if (!v) return '-';
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime())) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  const s = String(v).trim();
  const m = s.match(/^(\d{1,2})\/(\d{1,2})$/);
  if (m) return `2026-${String(m[1]).padStart(2, '0')}-${String(m[2]).padStart(2, '0')}`;
  return s.split(' ')[0];
}
function fetchJsonp(url, timeoutMs = 12000) {
  return new Promise((resolve, reject) => {
    const cbName = '__gas_cb_' + Date.now() + '_' + Math.random().toString(36).slice(2);
    const script = document.createElement('script');
    const sep = url.includes('?') ? '&' : '?';
    const timer = setTimeout(() => {
      cleanup();
      reject(new Error('JSONP 逾時'));
    }, timeoutMs);

    function cleanup() {
      clearTimeout(timer);
      delete window[cbName];
      if (script.parentNode) script.parentNode.removeChild(script);
    }

    window[cbName] = (data) => {
      cleanup();
      resolve(data);
    };

    script.onerror = () => {
      cleanup();
      reject(new Error('Script 載入失敗（請確認部署為「所有人」且無擋廣告/防火牆）'));
    };

    script.src = `${url}${sep}callback=${encodeURIComponent(cbName)}&t=${Date.now()}`;
    document.body.appendChild(script);
  });
}

async function fetchJson(url) {
  try {
    const sep = url.includes('?') ? '&' : '?';
    const res = await fetch(`${url}${sep}t=${Date.now()}`, { cache: 'no-store' });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    return await res.json();
  } catch (fetchErr) {
    // 若 fetch 因 CORS 失敗，改走 JSONP 備援
    return await fetchJsonp(url);
  }
}
