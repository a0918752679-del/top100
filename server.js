const express = require('express');
const cors = require('cors');
const path = require('path');
const fs = require('fs');
const vm = require('vm');
const XLSX = require('xlsx');
const { google } = require('googleapis');

const app = express();
app.use(cors());
app.use(express.json({ limit: '20mb' }));
app.use(express.static(path.join(__dirname, 'public')));
app.use('/templates', express.static(path.join(__dirname, 'templates')));

const VERSION = '1.0.0-zeabur-gsheet-top100';
const PUBLIC_DIR = path.join(__dirname, 'public');
const DATA_JS = path.join(PUBLIC_DIR, 'data.js');

const SHEETS = {
  monitor: process.env.SHEET_MONITOR || '監測點位匯入',
  complaint: process.env.SHEET_COMPLAINT || '陳情案件匯入',
  ranking: process.env.SHEET_RANKING || '百大排行輸出',
  settings: process.env.SHEET_SETTINGS || '系統設定'
};

const HEADERS = {
  monitor: ['資料圖層','資料類型','年份','廠商','行政區','路段','地址','日期','緯度','經度','設備機號','執行場次','監測天數','告發件數','通知到檢件數','超標車輛','夜間案件','備註'],
  complaint: ['資料來源','年份','日期','行政區','路段','地址','緯度','經度','案件量','中央檢舉量','市政信箱量','警察案件量','超標車輛','夜間案件','夜間比例','備註'],
  ranking: ['rank','grade','score','district','road','address','lat','lng','檢舉量','市政信箱量','超標車輛','夜間比例','歷年執行次數','最近架設點距離m','500m內固定點','500m內移動點','gap_level','reason','updated_at'],
  settings: ['設定項目','設定值','說明']
};

let cache = { data: loadEmbeddedData(), source: 'embedded', updatedAt: null };

function loadEmbeddedData() {
  try {
    const code = fs.readFileSync(DATA_JS, 'utf8');
    const sandbox = { window: {}, console };
    vm.createContext(sandbox);
    vm.runInContext(code, sandbox, { timeout: 3000 });
    return sandbox.window.NOISE_DATA || { summary: {}, points: [], candidates: [] };
  } catch (err) {
    console.error('loadEmbeddedData failed', err);
    return { summary: {}, points: [], candidates: [] };
  }
}

function getWeights() {
  return {
    central: Number(process.env.WEIGHT_CENTRAL || 30),
    local: Number(process.env.WEIGHT_LOCAL || 25),
    hot: Number(process.env.WEIGHT_HOT || 25),
    night: Number(process.env.WEIGHT_NIGHT || 10),
    gap: Number(process.env.WEIGHT_GAP || 10),
  };
}
function coverageDistance() { return Number(process.env.COVERAGE_DISTANCE_M || 500); }
function nowIso() { return new Date().toISOString(); }
function num(v, fallback = 0) { const n = Number(v); return Number.isFinite(n) ? n : fallback; }
function clean(v) { return v === undefined || v === null ? '' : String(v).trim(); }
function inferDistrict(address='') {
  const m = String(address).match(/([\u4e00-\u9fa5]{1,3}[區鄉鎮市])/);
  return m ? m[1] : '';
}
function get(row, names) {
  for (const n of names) if (row[n] !== undefined && row[n] !== '') return row[n];
  return '';
}
function distanceM(a, b) {
  const R = 6371000;
  const lat1 = num(a.lat) * Math.PI / 180, lat2 = num(b.lat) * Math.PI / 180;
  const dLat = (num(b.lat) - num(a.lat)) * Math.PI / 180;
  const dLng = (num(b.lng) - num(a.lng)) * Math.PI / 180;
  const s = Math.sin(dLat/2)**2 + Math.cos(lat1)*Math.cos(lat2)*Math.sin(dLng/2)**2;
  return 2 * R * Math.atan2(Math.sqrt(s), Math.sqrt(1-s));
}

function normalizeRows(values) {
  if (!values || values.length < 2) return [];
  const headers = values[0].map(clean);
  return values.slice(1).filter(r => r.some(x => clean(x))).map(r => {
    const obj = {};
    headers.forEach((h, i) => { obj[h] = r[i] ?? ''; });
    return obj;
  });
}

function monitorRowToPoint(r, i) {
  const lat = num(get(r, ['緯度','lat','latitude']), NaN);
  const lng = num(get(r, ['經度','lng','longitude']), NaN);
  if (!Number.isFinite(lat) || !Number.isFinite(lng)) return null;
  const layer = clean(get(r, ['資料圖層'])) || '聲音照相監測點位';
  const vendor = clean(get(r, ['廠商','vendor']));
  const address = clean(get(r, ['地址','地點']));
  return {
    id: `GS_MON_${i+1}`,
    layer: layer.includes('聲音照相') ? layer : `${layer}聲音照相監測點位`,
    subtype: clean(get(r, ['資料類型'])) || 'Google Sheet 匯入監測點',
    year: clean(get(r, ['年份','年度'])), vendor,
    district: clean(get(r, ['行政區'])) || inferDistrict(address),
    road: clean(get(r, ['路段'])), address,
    date: clean(get(r, ['日期'])), lat, lng,
    device_no: clean(get(r, ['設備機號'])), session_no: clean(get(r, ['執行場次'])),
    監測天數: num(get(r, ['監測天數']), 0),
    告發件數: num(get(r, ['告發件數']), 0),
    通知到檢件數: num(get(r, ['通知到檢件數']), 0),
    超標車輛: num(get(r, ['超標車輛']), 0),
    夜間案件: num(get(r, ['夜間案件']), 0),
    geo_source: 'Google Sheet'
  };
}

function complaintRowToPoint(r, i) {
  const lat = num(get(r, ['緯度','lat','latitude']), NaN);
  const lng = num(get(r, ['經度','lng','longitude']), NaN);
  if (!Number.isFinite(lat) || !Number.isFinite(lng)) return null;
  const src = clean(get(r, ['資料來源'])) || 'Google Sheet 陳情案件';
  const address = clean(get(r, ['地址','地點']));
  const central = num(get(r, ['中央檢舉量','檢舉量']), src.includes('中央') ? num(get(r, ['案件量']), 1) : 0);
  const local = num(get(r, ['市政信箱量']), src.includes('1999') || src.includes('市政') ? num(get(r, ['案件量']), 1) : 0);
  const police = num(get(r, ['警察案件量']), src.includes('警察') ? num(get(r, ['案件量']), 1) : 0);
  const hot = num(get(r, ['超標車輛']), police);
  const layer = src.includes('1999') || src.includes('市政') ? '市政信箱1999陳情點' : (src.includes('警察') ? '警察稽查案件' : '噪音檢舉網中央陳情點');
  return {
    id: `GS_CMP_${i+1}`,
    layer, subtype: src, source: 'Google Sheet',
    year: clean(get(r, ['年份','年度'])),
    district: clean(get(r, ['行政區'])) || inferDistrict(address),
    road: clean(get(r, ['路段'])), address,
    date: clean(get(r, ['日期'])), lat, lng,
    案件量: num(get(r, ['案件量']), Math.max(central + local + police, 1)),
    中央檢舉量: central, 市政信箱量: local, 警察案件量: police,
    超標車輛: hot, 夜間案件: num(get(r, ['夜間案件']), 0),
    夜間比例: num(get(r, ['夜間比例']), 0), geo_source: 'Google Sheet'
  };
}

function recalcTop100(points) {
  const monitors = points.filter(p => String(p.layer || '').includes('聲音照相監測點位') && Number.isFinite(num(p.lat, NaN)) && Number.isFinite(num(p.lng, NaN)));
  const complaints = points.filter(p => !String(p.layer || '').includes('聲音照相監測點位') && Number.isFinite(num(p.lat, NaN)) && Number.isFinite(num(p.lng, NaN)));
  const enriched = complaints.map(p => {
    let minD = Infinity, fixed = 0, mobile = 0;
    for (const m of monitors) {
      const d = distanceM(p, m);
      if (d < minD) minD = d;
      if (d <= coverageDistance()) {
        if (String(m.layer).includes('固定')) fixed++;
        if (String(m.layer).includes('移動')) mobile++;
      }
    }
    const gap = minD === Infinity || minD > coverageDistance();
    const central = num(p.中央檢舉量 ?? p.檢舉量, 0);
    const local = num(p.市政信箱量, 0);
    const hot = num(p.超標車輛 ?? p.警察案件量, 0);
    const nightRatio = num(p.夜間比例, 0) || (num(p.夜間案件,0) > 0 ? Math.min(1, num(p.夜間案件,0) / Math.max(num(p.案件量,1), 1)) : 0);
    return { ...p, 檢舉量: central, 市政信箱量: local, 超標車輛: hot, 夜間比例: nightRatio,
      歷年執行次數: fixed + mobile, 最近架設點距離m: minD === Infinity ? '' : Math.round(minD * 10) / 10,
      '500m內固定點': fixed, '500m內移動點': mobile, 布點缺口原始值: gap ? 1 : 0,
      gap_level: gap ? '布點缺口' : '已涵蓋' };
  });
  const max = key => Math.max(1, ...enriched.map(x => num(x[key], 0)));
  const maxCentral = max('檢舉量'), maxLocal = max('市政信箱量'), maxHot = max('超標車輛');
  const w = getWeights();
  return enriched.map(x => {
    const n1 = num(x.檢舉量,0) / maxCentral;
    const n2 = num(x.市政信箱量,0) / maxLocal;
    const n3 = num(x.超標車輛,0) / maxHot;
    const n4 = Math.max(0, Math.min(1, num(x.夜間比例,0)));
    const n5 = x.gap_level === '布點缺口' ? 1 : 0;
    const score = Math.round((n1*w.central + n2*w.local + n3*w.hot + n4*w.night + n5*w.gap) * 100) / 100;
    return { ...x, n1, n2, n3, n4, n5, score };
  }).sort((a,b) => b.score - a.score).slice(0, 100).map((x, i) => ({
    district: x.district || '', road: x.road || '', address: x.address || '', lat: x.lat, lng: x.lng,
    檢舉量: num(x.檢舉量,0), 市政信箱量: num(x.市政信箱量,0), 超標車輛: num(x.超標車輛,0), 夜間比例: num(x.夜間比例,0),
    歷年執行次數: num(x.歷年執行次數,0), 最近架設點距離m: x.最近架設點距離m,
    '500m內固定點': num(x['500m內固定點'],0), '500m內移動點': num(x['500m內移動點'],0),
    score: x.score, gap_level: x.gap_level,
    reason: `中央檢舉${num(x.檢舉量,0)}件、市政信箱1999 ${num(x.市政信箱量,0)}件、熱點/超標${num(x.超標車輛,0)}件；${coverageDistance()}公尺內固定${num(x['500m內固定點'],0)}點、移動${num(x['500m內移動點'],0)}點。`,
    rank: i + 1, grade: i < 10 ? 'S' : i < 30 ? 'A' : i < 60 ? 'B' : 'C'
  }));
}

function authClient() {
  let credentials = null;
  if (process.env.GOOGLE_SERVICE_ACCOUNT_JSON) {
    credentials = JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON);
  } else if (process.env.GOOGLE_CLIENT_EMAIL && process.env.GOOGLE_PRIVATE_KEY) {
    credentials = {
      type: 'service_account',
      project_id: process.env.GOOGLE_PROJECT_ID || undefined,
      client_email: process.env.GOOGLE_CLIENT_EMAIL,
      private_key: process.env.GOOGLE_PRIVATE_KEY.replace(/\\n/g, '\n')
    };
  }
  if (!credentials) throw new Error('未設定 GOOGLE_SERVICE_ACCOUNT_JSON 或 GOOGLE_CLIENT_EMAIL / GOOGLE_PRIVATE_KEY。');
  return new google.auth.GoogleAuth({ credentials, scopes: ['https://www.googleapis.com/auth/spreadsheets', 'https://www.googleapis.com/auth/drive.file'] });
}
async function sheetsApi() { const auth = await authClient().getClient(); return google.sheets({ version: 'v4', auth }); }
async function driveApi() { const auth = await authClient().getClient(); return google.drive({ version: 'v3', auth }); }
async function spreadsheetIdRequired() {
  const id = process.env.GOOGLE_SHEET_ID;
  if (!id) throw new Error('尚未設定 GOOGLE_SHEET_ID。可先按「一鍵建立 Sheet 表單」取得 ID，再填入 Zeabur 環境變數。');
  return id;
}
async function ensureSheetTabs(spreadsheetId) {
  const sheets = await sheetsApi();
  const meta = await sheets.spreadsheets.get({ spreadsheetId });
  const existing = new Set((meta.data.sheets || []).map(s => s.properties.title));
  const requests = Object.values(SHEETS).filter(t => !existing.has(t)).map(title => ({ addSheet: { properties: { title } } }));
  if (requests.length) await sheets.spreadsheets.batchUpdate({ spreadsheetId, requestBody: { requests } });
  await sheets.spreadsheets.values.update({ spreadsheetId, range: `${SHEETS.monitor}!A1:R1`, valueInputOption: 'RAW', requestBody: { values: [HEADERS.monitor] } });
  await sheets.spreadsheets.values.update({ spreadsheetId, range: `${SHEETS.complaint}!A1:P1`, valueInputOption: 'RAW', requestBody: { values: [HEADERS.complaint] } });
  await sheets.spreadsheets.values.update({ spreadsheetId, range: `${SHEETS.ranking}!A1:S1`, valueInputOption: 'RAW', requestBody: { values: [HEADERS.ranking] } });
  await sheets.spreadsheets.values.update({ spreadsheetId, range: `${SHEETS.settings}!A1:C6`, valueInputOption: 'RAW', requestBody: { values: [
    HEADERS.settings,
    ['COVERAGE_DISTANCE_M', String(coverageDistance()), '最近監測點距離大於此值視為布點缺口'],
    ['WEIGHT_CENTRAL', String(getWeights().central), '中央陳情權重'],
    ['WEIGHT_LOCAL', String(getWeights().local), '市政信箱權重'],
    ['WEIGHT_HOT', String(getWeights().hot), '超標/警察熱點權重'],
    ['WEIGHT_GAP', String(getWeights().gap), '布點缺口權重']
  ] } });
}
async function readSheetRows(spreadsheetId, sheetName) {
  const sheets = await sheetsApi();
  const res = await sheets.spreadsheets.values.get({ spreadsheetId, range: `${sheetName}!A:Z` });
  return normalizeRows(res.data.values || []);
}
async function writeRanking(spreadsheetId, ranking) {
  const sheets = await sheetsApi();
  const rows = [HEADERS.ranking, ...ranking.map(r => HEADERS.ranking.map(h => h === 'updated_at' ? nowIso() : (r[h] ?? '')))];
  await sheets.spreadsheets.values.clear({ spreadsheetId, range: `${SHEETS.ranking}!A:S` });
  await sheets.spreadsheets.values.update({ spreadsheetId, range: `${SHEETS.ranking}!A1:S${rows.length}`, valueInputOption: 'RAW', requestBody: { values: rows } });
}
function rankingWorkbookBuffer(ranking) {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(ranking), '百大排行輸出');
  return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
}

app.get('/api/health', (req, res) => res.json({ status: 'ok', version: VERSION, time: nowIso() }));
app.get('/api/data', (req, res) => res.json(cache));

app.get('/api/google/test', async (req, res) => {
  try {
    const sheets = await sheetsApi();
    let spreadsheetId = process.env.GOOGLE_SHEET_ID || '';
    let canRead = false, canWrite = false;
    if (spreadsheetId) {
      await sheets.spreadsheets.get({ spreadsheetId }); canRead = true;
      await sheets.spreadsheets.values.update({ spreadsheetId, range: `${SHEETS.settings}!E1:E1`, valueInputOption: 'RAW', requestBody: { values: [[`test ${nowIso()}`]] } });
      canWrite = true;
    }
    res.json({ ok: true, spreadsheetId, canRead, canWrite });
  } catch (err) { res.status(500).json({ error: err.message }); }
});

app.post('/api/google/setup', async (req, res) => {
  try {
    let spreadsheetId = process.env.GOOGLE_SHEET_ID;
    if (!spreadsheetId) {
      const sheets = await sheetsApi();
      const created = await sheets.spreadsheets.create({ requestBody: { properties: { title: '新北市聲音照相百大建議點位平台_資料表單' } } });
      spreadsheetId = created.data.spreadsheetId;
    }
    await ensureSheetTabs(spreadsheetId);
    res.json({ ok: true, spreadsheetId, url: `https://docs.google.com/spreadsheets/d/${spreadsheetId}/edit` });
  } catch (err) { res.status(500).json({ error: err.message }); }
});

app.post('/api/sync', async (req, res) => {
  try {
    const spreadsheetId = await spreadsheetIdRequired();
    await ensureSheetTabs(spreadsheetId);
    const [monitorRows, complaintRows] = await Promise.all([readSheetRows(spreadsheetId, SHEETS.monitor), readSheetRows(spreadsheetId, SHEETS.complaint)]);
    const base = loadEmbeddedData();
    const sheetPoints = [
      ...monitorRows.map(monitorRowToPoint).filter(Boolean),
      ...complaintRows.map(complaintRowToPoint).filter(Boolean)
    ];
    const points = [...(base.points || []), ...sheetPoints];
    const candidates = recalcTop100(points);
    await writeRanking(spreadsheetId, candidates);
    cache = { data: { summary: { ...(base.summary || {}), sheet_points: sheetPoints.length, updated_at: nowIso() }, points, candidates }, source: 'google_sheet', updatedAt: nowIso(), spreadsheetId };
    res.json(cache);
  } catch (err) { res.status(500).json({ error: err.message }); }
});

app.get('/api/export/ranking.xlsx', (req, res) => {
  const buffer = rankingWorkbookBuffer(cache.data.candidates || []);
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', "attachment; filename*=UTF-8''%E6%96%B0%E5%8C%97%E5%B8%82%E8%81%B2%E9%9F%B3%E7%85%A7%E7%9B%B8%E7%99%BE%E5%A4%A7%E6%8E%92%E8%A1%8C_%E7%B3%BB%E7%B5%B1%E5%8C%AF%E5%87%BA.xlsx");
  res.send(buffer);
});

app.get('*', (req, res) => res.sendFile(path.join(PUBLIC_DIR, 'index.html')));
const port = process.env.PORT || 8080;
app.listen(port, () => console.log(`NTPC noise platform running on port ${port}`));
