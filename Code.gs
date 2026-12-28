/**
 * GOOGLE APPS SCRIPT BACKEND - BAO CAO SAN LUONG ASSY & SO SANH ASSY / AUTO
 * Gan truc tiep vao Google Sheet: <SPREADSHEET_ID_CUA_BAN>
 *
 * CACH TRIEN KHAI (1 phut):
 * 1. Mo Google Sheet -> Tien ich mo rong (Extensions) -> Apps Script.
 * 2. Xoa het code cu trong Code.gs, dan toan bo file nay vao -> Ctrl+S.
 * 3. (Tuy chon) Doi ACCESS_PIN ben duoi neu muon khoa ma PIN khi nhap/sua.
 * 4. Bam "Trien khai" (Deploy) -> "Trien khai moi" (New deployment)
 *    - Loai (Type): "Ung dung web" (Web app)
 *    - Thuc thi duoi quyen (Execute as): "Toi" (Me)
 *    - Ai co quyen truy cap (Who has access): "Bat ky ai" (Anyone)
 *    - Bam "Trien khai" -> Copy URL dang https://script.google.com/macros/s/.../exec
 *
 * TU DONG DONG BO UPH TU NEXT.ERP (DocType: Model UPH):
 * 1. Trong Apps Script -> Project Settings (Banh rang) -> Script Properties -> Add:
 *      ERPNEXT_URL        = https://<ten-mien-erp-cua-ban>
 *      ERPNEXT_API_KEY    = <API Key tu User -> API Access tren next.erp>
 *      ERPNEXT_API_SECRET = <API Secret tu User -> API Access tren next.erp>
 *    (KHONG bao gio dan API Key/Secret vao ma nguon hoac GitHub!)
 * 2. Chon ham "installErpSyncTrigger" tren thanh cong cu -> Bam Run (1 lan duy nhat)
 *    de tu dong keo Model UPH moi 30 phut (chi cap nhat model co uph_100 > 0,
 *    giu nguyen so le neu lam tron trung nhau).
 */

const SPREADSHEET_ID = ''; // De trong '' khi dan truc tiep trong Google Sheet -> Apps Script
const ACCESS_PIN = ''; // De trong '' neu khong dung PIN; VD: '1234'

const SHEETS = {
  ASSY: 'ASSY_History',
  ST: 'ST_AUTO_History',
  UPH: 'UPH_TARGET',
  LINES: 'LINES',
  LEADERS: 'LEADERS',
  LEADER_KPI: 'LEADER_KPI',
  SIGNERS: 'PRINT_SIGNERS',
  PLAN_LINES: 'PLAN_LINES',
};

const LEADER_NAME_MAP = {};
function canonLeaderName(nm) {
  const t = String(nm || '').trim().replace(/\s+/g, ' ');
  return LEADER_NAME_MAP[t.toLowerCase()] || t;
}
function canonLineName(ln) {
  const t = String(ln || '').trim().replace(/\s+/g, ' ');
  const m = t.match(/^line\s*0*(\d+)([a-zA-Z]*)$/i);
  if (!m) return t;
  const num = m[1].length === 1 ? '0' + m[1] : m[1];
  return 'Line ' + num + m[2].toUpperCase();
}
function calcLeaderKpiRaw(hs, oqc) {
  if (hs === null || hs === '' || isNaN(hs) || oqc === null || oqc === '' || isNaN(oqc)) return 0;
  const h = Number(hs), q = Number(oqc);
  if (h > 0.63 && q < 0.05) return 1.2;
  if (h >= 0.55 && q <= 0.06) return 1.0;
  if (h >= 0.50 && q <= 0.09) return 0.8;
  return 0;
}
function buildLeaderKpiSheetRows(rows, idMap) {
  // Group by (date, shift, leader) to enforce the 2-line Block 3 rule
  const grp = {};
  for (const r of rows) {
    const k = `${r.date}|${r.shift}|${r.leader.toLowerCase()}`;
    if (!grp[k]) grp[k] = { b3: 0, nor: 0 };
    grp[k].b3 += Number(r.b3) || 0;
    grp[k].nor += Number(r.nor) || 0;
  }
  return rows.map(r => {
    const g = grp[`${r.date}|${r.shift}|${r.leader.toLowerCase()}`];
    const singleB3 = (g.b3 > 0 && g.b3 < 2 && g.nor === 0);
    const hasHs = (r.hs !== null && r.hs !== '' && !isNaN(r.hs));
    const hasOqc = (r.oqc !== null && r.oqc !== '' && !isNaN(r.oqc));
    const hsVal = hasHs ? Number(r.hs) : '';
    const oqcVal = hasOqc ? Number(r.oqc) : '';
    const resHs = (hasHs && Number(r.hs) >= 0.50) ? 'Pass' : 'Fail';
    const resCl = (hasOqc && Number(r.oqc) <= 0.09 && resHs === 'Pass') ? 'Pass' : 'Fail';
    const rawKpi = calcLeaderKpiRaw(hsVal, oqcVal);
    const effKpi = singleB3 ? 0 : rawKpi;
    const pts = Math.round(((Number(r.b3) || 0) * 1.0 + (Number(r.nor) || 0) * 1.5) * 100) / 100;
    const allow = (singleB3 || effKpi === 0 || resHs === 'Fail' || resCl === 'Fail') ? 0 : Math.round(pts * 50000 * effKpi);
    const wk = 'W' + excelWeekNum(r.date);
    const mo = 'M' + parseInt(r.date.split('-')[1], 10);
    const yr = parseInt(r.date.split('-')[0], 10);
    const empId = idMap[r.leader.toLowerCase()] || '';
    const signVal = String(r.sign || '').trim();
    return [r.date, r.shift, r.leader, r.line, Number(r.b3) || 0, Number(r.nor) || 0, hsVal, oqcVal, effKpi, pts, resHs, resCl, allow, wk, mo, yr, empId, signVal];
  });
}
function readLeaderMaster(shLD) {
  const vals = shLD.getDataRange().getValues();
  const leaders = [];
  const idMap = {};
  for (let i = 1; i < vals.length; i++) {
    const nm = canonLeaderName(vals[i][0]);
    const empId = String(vals[i][1] || '').trim();
    if (!nm) continue;
    leaders.push({ name: nm, empId });
    idMap[nm.toLowerCase()] = empId;
  }
  return { leaders, idMap };
}
const DEFAULT_PRINT_SIGNERS = [
  { role: 'Người Lập', name: '' },
  { role: 'Kiểm Tra', name: '' },
  { role: 'Part Leader Inno', name: '' },
  { role: 'Phê Duyệt', name: '' },
];

function readPrintSigners(ss) {
  const sh = ensureSheet(ss, SHEETS.SIGNERS, ['Role', 'Name']);
  const vals = sh.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    const role = String(vals[i][0] || '').trim();
    if (!role) continue;
    out.push({ role, name: String(vals[i][1] || '').trim() });
  }
  return out.length ? out : DEFAULT_PRINT_SIGNERS.map(x => ({ role: x.role, name: x.name }));
}

function readLeaderData() {
  const ss = getSS();
  const shLD = ensureSheet(ss, SHEETS.LEADERS, ['Name', 'ID']);
  const shLK = ensureSheet(ss, SHEETS.LEADER_KPI, ['Date','Shift','Leader','Line','Block3','Normal','HS','OQC','KPI','Points','ResHS','ResCL','Allowance','Week','Month','Year','EmpID','LeaderSign']);
  const { leaders } = readLeaderMaster(shLD);
  const vals = shLK.getDataRange().getValues();
  const leaderKpi = [];
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    const dt = fmtDateISO(r[0]);
    const ld = canonLeaderName(r[2]);
    if (!dt || !ld) continue;
    leaderKpi.push({
      id: i + 1,
      date: dt,
      shift: normShift(r[1]),
      leader: ld,
      line: canonLineName(r[3]),
      b3: Number(r[4]) || 0,
      nor: Number(r[5]) || 0,
      hs: r[6] === '' || r[6] === null ? null : Number(r[6]),
      oqc: r[7] === '' || r[7] === null ? null : Number(r[7]),
      sign: String(r[17] || '').trim(),
    });
  }
  const signers = readPrintSigners(ss);
  const props = PropertiesService.getScriptProperties();
  const rev = props.getProperty('DATA_REV') || '1';
  const serverTime = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm:ss');
  return { leaders, leaderKpi, signers, rev, serverTime };
}

function getSS() {
  return SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function excelWeekNum(isoDate) {
  if (!isoDate || !/^\d{4}-\d{2}-\d{2}$/.test(isoDate)) return 0;
  const p = isoDate.split('-').map(Number);
  const dt = new Date(Date.UTC(p[0], p[1] - 1, p[2]));
  const jan1 = new Date(Date.UTC(p[0], 0, 1));
  return Math.floor(((dt - jan1) / 86400000 + jan1.getUTCDay()) / 7) + 1;
}

function fmtDateISO(v) {
  if (!v) return '';
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone() || 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd');
  }
  const s = String(v).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  return m ? `${m[3]}-${m[2].padStart(2,'0')}-${m[1].padStart(2,'0')}` : s;
}

function normShift(s) {
  const t = String(s || '').trim();
  if (t.toUpperCase() === 'CA A') return 'Ca A';
  if (t.toUpperCase() === 'CA C') return 'Ca C';
  return t || 'Ca A';
}

function findUphRowIndex(vals, model) {
  const k = String(model || '').trim().toLowerCase();
  if (!k) return -1;
  const toBlock = k.replace(/\s+b3$/i, ' block 3');
  const toB3 = k.replace(/\s+block\s*3$/i, ' b3');
  for (let i = 1; i < vals.length; i++) {
    const cur = String(vals[i][0] || '').trim().toLowerCase();
    if (cur === k) return i;
  }
  for (let i = 1; i < vals.length; i++) {
    const cur = String(vals[i][0] || '').trim().toLowerCase();
    if ((toBlock !== k && cur === toBlock) || (toB3 !== k && cur === toB3)) return i;
  }
  return -1;
}

function lookupUph(uphList, model) {
  const k = String(model || '').trim().toLowerCase();
  if (!k) return null;
  let f = uphList.find(u => String(u.model || '').trim().toLowerCase() === k);
  if (f && f.uph100 > 0) return Number(f.uph100);
  const toBlock = k.replace(/\s+b3$/i, ' block 3');
  if (toBlock !== k) {
    f = uphList.find(u => String(u.model || '').trim().toLowerCase() === toBlock);
    if (f && f.uph100 > 0) return Number(f.uph100);
  }
  const toB3 = k.replace(/\s+block\s*3$/i, ' b3');
  if (toB3 !== k) {
    f = uphList.find(u => String(u.model || '').trim().toLowerCase() === toB3);
    if (f && f.uph100 > 0) return Number(f.uph100);
  }
  return null;
}

function ensureSheet(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#0B2E59').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
  }
  return sh;
}

function readUphList(shU) {
  const uphVals = shU.getDataRange().getValues();
  const uph = [];
  for (let i = 1; i < uphVals.length; i++) {
    const r = uphVals[i];
    if (!String(r[0] || '').trim()) continue;
    const u100 = Number(r[5]) || 0;
    uph.push({
      model: String(r[0]).trim(),
      code: String(r[1] || '').trim(),
      type: String(r[2] || 'Smart').trim(),
      mpTotal: r[3] === '' ? null : Number(r[3]),
      ttStd: r[4] === '' ? null : Number(r[4]),
      uph100: u100,
      uph60: r[6] === '' ? u100 * 0.6 : Number(r[6]),
    });
  }
  return uph;
}

function getErpSyncInfo() {
  const props = PropertiesService.getScriptProperties();
  const url = String(props.getProperty('ERPNEXT_URL') || '').trim();
  const hasKey = !!(props.getProperty('ERPNEXT_API_KEY') && props.getProperty('ERPNEXT_API_SECRET'));
  return {
    configured: !!(url && hasKey),
    url: url,
    intervalMinutes: 30,
    lastSync: props.getProperty('ERP_LAST_SYNC') || '',
    lastResult: props.getProperty('ERP_LAST_RESULT') || '',
    lastOk: props.getProperty('ERP_LAST_OK') === 'true' ? true : (props.getProperty('ERP_LAST_OK') === 'false' ? false : null),
    lastError: props.getProperty('ERP_LAST_ERROR') || '',
    lastLeaderSync: props.getProperty('ERP_LAST_LEADER_SYNC') || '',
    lastLeaderResult: props.getProperty('ERP_LAST_LEADER_RESULT') || '',
    lastLeaderError: props.getProperty('ERP_LAST_LEADER_ERROR') || '',
    lastPlanSync: props.getProperty('ERP_LAST_PLAN_SYNC') || '',
    lastPlanResult: props.getProperty('ERP_LAST_PLAN_RESULT') || '',
    lastPlanError: props.getProperty('ERP_LAST_PLAN_ERROR') || '',
  };
}

/**
 * Dong bo tu dong UPH tu ERPNext (DocType: Model UPH) -> sheet UPH_TARGET.
 * Quy tac:
 * - Chi lay ban ghi co uph_100 > 0
 * - Neu da co model va Math.round(local) === Math.round(erp) -> giu nguyen so le cua Excel
 * - Neu khac -> cap nhat UPH 100%, T/T chuan (s), UPH 60% theo next.erp
 * - Neu chua co -> them dong moi vao UPH_TARGET
 */
function syncUphFromErp() {
  const props = PropertiesService.getScriptProperties();
  const baseUrl = String(props.getProperty('ERPNEXT_URL') || '').trim().replace(/\/+$/, '');
  const apiKey = String(props.getProperty('ERPNEXT_API_KEY') || '').trim();
  const apiSecret = String(props.getProperty('ERPNEXT_API_SECRET') || '').trim();

  if (!baseUrl || !apiKey || !apiSecret) {
    const msg = 'Chưa cấu hình ERPNEXT_URL / ERPNEXT_API_KEY / ERPNEXT_API_SECRET trong Script Properties';
    props.setProperty('ERP_LAST_OK', 'false');
    props.setProperty('ERP_LAST_ERROR', msg);
    return { ok: false, error: msg };
  }

  const fields = encodeURIComponent(JSON.stringify(['model', 'uph_100', 'uph_target', 'uph_kpi', 'modified']));
  const endpoint = `${baseUrl}/api/resource/Model%20UPH?fields=${fields}&limit_page_length=500`;
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm:ss');

  try {
    const resp = UrlFetchApp.fetch(endpoint, {
      method: 'get',
      headers: {
        'Authorization': `token ${apiKey}:${apiSecret}`,
        'Accept': 'application/json',
      },
      muteHttpExceptions: true,
    });
    const code = resp.getResponseCode();
    if (code < 200 || code >= 300) {
      const errMsg = `HTTP ${code} từ next.erp (kiểm tra API Key/Secret và quyền đọc Model UPH)`;
      props.setProperties({ ERP_LAST_SYNC: nowStr, ERP_LAST_OK: 'false', ERP_LAST_ERROR: errMsg });
      return { ok: false, error: errMsg };
    }

    const payload = JSON.parse(resp.getContentText() || '{}');
    const erpRows = payload.data || [];
    const ss = getSS();
    const shU = ensureSheet(ss, SHEETS.UPH, ['Model','Code','Type','MP Total','T/T chuẩn (s)','UPH 100%','UPH 60%']);
    const vals = shU.getDataRange().getValues();

    let updated = 0, added = 0, kept = 0, skippedZero = 0;
    const changes = [];
    const toAppend = [];

    for (const r of erpRows) {
      const model = String(r.model || r.name || '').trim();
      const erpVal = Number(r.uph_100) || 0;
      if (!model || erpVal <= 0) {
        skippedZero++;
        continue;
      }
      const erpInt = Math.round(erpVal);
      const idx = findUphRowIndex(vals, model);
      if (idx >= 1) {
        const curVal = Number(vals[idx][5]) || 0;
        if (curVal > 0 && Math.round(curVal) === erpInt) {
          kept++;
          continue;
        }
        const tt = Math.round((3600 / erpVal) * 10000) / 10000;
        const u60 = Math.round(erpVal * 60) / 100;
        shU.getRange(idx + 1, 5, 1, 3).setValues([[tt, erpVal, u60]]);
        vals[idx][4] = tt;
        vals[idx][5] = erpVal;
        vals[idx][6] = u60;
        updated++;
        changes.push(`${vals[idx][0]}: ${curVal ? Math.round(curVal * 100) / 100 : 0} → ${erpInt}`);
      } else {
        const tt = Math.round((3600 / erpVal) * 10000) / 10000;
        const u60 = Math.round(erpVal * 60) / 100;
        const row = [model, '', 'Smart', '', tt, erpVal, u60];
        toAppend.push(row);
        vals.push(row);
        added++;
        changes.push(`+ ${model}: ${erpInt}`);
      }
    }

    if (toAppend.length) {
      shU.getRange(shU.getLastRow() + 1, 1, toAppend.length, 7).setValues(toAppend);
    }
    if (updated > 0 || added > 0) {
      bumpRev();
    }

    const summary = `+${added} mới, ${updated} cập nhật, ${kept} giữ nguyên, bỏ qua ${skippedZero} (=0)`;
    props.setProperties({
      ERP_LAST_SYNC: nowStr,
      ERP_LAST_OK: 'true',
      ERP_LAST_RESULT: summary,
      ERP_LAST_ERROR: '',
    });
    return { ok: true, serverTime: nowStr, summary, added, updated, kept, skippedZero, changes };
  } catch (err) {
    const errMsg = String(err);
    props.setProperties({ ERP_LAST_SYNC: nowStr, ERP_LAST_OK: 'false', ERP_LAST_ERROR: errMsg });
    return { ok: false, error: errMsg };
  }
}

function fetchErpJson(baseUrl, apiKey, apiSecret, pathWithQuery) {
  const resp = UrlFetchApp.fetch(`${baseUrl}${pathWithQuery}`, {
    method: 'get',
    headers: {
      'Authorization': `token ${apiKey}:${apiSecret}`,
      'Accept': 'application/json',
    },
    muteHttpExceptions: true,
  });
  const code = resp.getResponseCode();
  if (code < 200 || code >= 300) {
    throw new Error(`HTTP ${code} từ next.erp khi gọi ${pathWithQuery.split('?')[0]} (kiểm tra API Key/Secret và quyền đọc)`);
  }
  const payload = JSON.parse(resp.getContentText() || '{}');
  return payload.data || [];
}

function lookupUphForErp(uphList, modelName, apUph) {
  const k = String(modelName || '').trim().toLowerCase();
  const apVal = Number(apUph) || 0;
  const apInt = Math.round(apVal);
  const candidates = [k, k.replace(/\s+b3$/i, ' block 3'), k.replace(/\s+block\s*3$/i, ' b3')];
  for (const ck of candidates) {
    if (!ck) continue;
    const f = uphList.find(u => String(u.model || '').trim().toLowerCase() === ck && Number(u.uph100) > 0);
    if (f) {
      const lv = Number(f.uph100);
      if (apVal <= 0 || Math.round(lv) === apInt) return lv;
    }
  }
  return apVal;
}

function shiftCodeToLabel(sh) {
  const s = String(sh || '').trim().toLowerCase();
  if (s === 'night' || s === 'c' || s === 'ca c') return 'Ca C';
  return 'Ca A';
}

function canonLineErpKey(ln) {
  return canonLineName(ln).toLowerCase();
}

function fetchErpModelMap(baseUrl, apiKey, apiSecret) {
  const fields = encodeURIComponent(JSON.stringify(['name', 'model_name']));
  const rows = fetchErpJson(baseUrl, apiKey, apiSecret, `/api/resource/Model%20Template?fields=${fields}&limit_page_length=500`);
  const map = {};
  for (const r of rows) map[String(r.name)] = String(r.model_name || r.name).trim();
  return map;
}

function fetchErpEmployeeMap(baseUrl, apiKey, apiSecret, empIds) {
  const uniq = Array.from(new Set((empIds || []).map(x => String(x || '').trim()).filter(Boolean)));
  if (!uniq.length) return {};
  const map = {};
  for (let i = 0; i < uniq.length; i += 80) {
    const chunk = uniq.slice(i, i + 80);
    const fields = encodeURIComponent(JSON.stringify(['name', 'employee_name']));
    const filters = encodeURIComponent(JSON.stringify([['name', 'in', chunk]]));
    const rows = fetchErpJson(baseUrl, apiKey, apiSecret, `/api/resource/Employee?fields=${fields}&filters=${filters}&limit_page_length=200`);
    for (const r of rows) map[String(r.name)] = canonLeaderName(r.employee_name || r.name);
  }
  return map;
}

function fetchErpOqcMap(baseUrl, apiKey, apiSecret, dateFrom, dateTo) {
  const fields = encodeURIComponent(JSON.stringify(['shift_date', 'shift', 'routing', 'ng_qty']));
  const filters = encodeURIComponent(JSON.stringify([['shift_date', 'between', [dateFrom, dateTo]]]));
  const rows = fetchErpJson(baseUrl, apiKey, apiSecret, `/api/resource/OQC%20Session%20Summary?fields=${fields}&filters=${filters}&limit_page_length=500`);
  const map = {};
  for (const r of rows) {
    const dt = fmtDateISO(r.shift_date);
    const sh = String(r.shift || '').trim().toUpperCase();
    const ln = canonLineErpKey(r.routing);
    if (!dt || !ln) continue;
    map[`${dt}|${sh}|${ln}`] = Number(r.ng_qty) || 0;
  }
  return map;
}

function fetchErpActualProduction(baseUrl, apiKey, apiSecret, dateFrom, dateTo) {
  const fields = encodeURIComponent(JSON.stringify([
    'plan_date', 'shift', 'line', 'model', 'line_leader',
    'working_time', 'output', 'uph_100', 'oqc_rate'
  ]));
  const filters = encodeURIComponent(JSON.stringify([
    ['is_total', '=', 1],
    ['plan_date', 'between', [dateFrom, dateTo]],
  ]));
  return fetchErpJson(baseUrl, apiKey, apiSecret, `/api/resource/Actual%20Production?fields=${fields}&filters=${filters}&limit_page_length=500&order_by=plan_date%20asc,line%20asc`);
}

function getErpCreds() {
  const props = PropertiesService.getScriptProperties();
  return {
    props,
    baseUrl: String(props.getProperty('ERPNEXT_URL') || '').trim().replace(/\/+$/, ''),
    apiKey: String(props.getProperty('ERPNEXT_API_KEY') || '').trim(),
    apiSecret: String(props.getProperty('ERPNEXT_API_SECRET') || '').trim(),
  };
}

/**
 * Dong bo du lieu chay line cho Danh gia Leader tu next.erp:
 * Actual Production (is_total=1) + Model Template + Employee + OQC Session Summary.
 * Tu dong ap dung rule >=2 line Block 3 va OQC% = ng_qty / (output + ng_qty).
 */
function syncLeaderRunsFromErp(dateFrom, dateTo, opts) {
  opts = opts || {};
  const { props, baseUrl, apiKey, apiSecret } = getErpCreds();
  if (!baseUrl || !apiKey || !apiSecret) {
    return { ok: false, error: 'Chưa cấu hình ERPNEXT_URL / ERPNEXT_API_KEY / ERPNEXT_API_SECRET trong Script Properties' };
  }
  const dFrom = fmtDateISO(dateFrom);
  const dTo = fmtDateISO(dateTo || dateFrom);
  if (!dFrom || !dTo) return { ok: false, error: 'Thiếu khoảng ngày đồng bộ' };
  const shiftFilter = opts.shift ? normShift(opts.shift) : '';
  const shouldSave = opts.save !== false;
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm:ss');

  try {
    const apRows = fetchErpActualProduction(baseUrl, apiKey, apiSecret, dFrom, dTo);
    const filteredAp = shiftFilter ? apRows.filter(a => shiftCodeToLabel(a.shift) === shiftFilter) : apRows;
    const modelMap = fetchErpModelMap(baseUrl, apiKey, apiSecret);
    const empIds = filteredAp.map(a => a.line_leader).filter(Boolean);
    const empMap = fetchErpEmployeeMap(baseUrl, apiKey, apiSecret, empIds);
    const oqcMap = fetchErpOqcMap(baseUrl, apiKey, apiSecret, dFrom, dTo);

    const ss = getSS();
    const shU = ensureSheet(ss, SHEETS.UPH, ['Model','Code','Type','MP Total','T/T chuẩn (s)','UPH 100%','UPH 60%']);
    const uphList = readUphList(shU);

    const built = [];
    const newLeaders = {};
    let skipped = 0;

    for (const a of filteredAp) {
      const dt = fmtDateISO(a.plan_date);
      const shiftLbl = shiftCodeToLabel(a.shift);
      const shCode = shiftLbl === 'Ca A' ? 'A' : 'C';
      const ln = canonLineName(a.line);
      const outQty = Number(a.output) || 0;
      const wtMin = Number(a.working_time) || 0;
      const ng = oqcMap.hasOwnProperty(`${dt}|${shCode}|${ln.toLowerCase()}`) ? oqcMap[`${dt}|${shCode}|${ln.toLowerCase()}`] : null;
      const apOqc = Number(a.oqc_rate) || 0;

      // Bo qua dong rong hoac dong chay thu < 4h khong co OQC
      if (!dt || !ln || outQty <= 0 || (wtMin < 240 && ng === null && apOqc <= 0)) {
        skipped++;
        continue;
      }

      const rawModel = String(a.model || '').trim();
      const modelName = modelMap[rawModel] || rawModel;
      const isB3 = /block\s*3|\bb3\b/i.test(modelName) ? 1 : 0;
      const empId = String(a.line_leader || '').trim();
      const leaderName = canonLeaderName(empMap[empId] || empId);
      if (!leaderName) { skipped++; continue; }

      const uph = lookupUphForErp(uphList, modelName, a.uph_100);
      const wtH = wtMin / 60;
      const hs = (wtH > 0 && uph > 0) ? Math.round((outQty / (wtH * uph)) * 10000) / 10000 : null;
      const oqc = (ng !== null && (outQty + ng) > 0)
        ? Math.round((ng / (outQty + ng)) * 10000) / 10000
        : (apOqc > 0 ? Math.round((apOqc / 100) * 10000) / 10000 : null);

      newLeaders[leaderName.toLowerCase()] = { name: leaderName, empId: empMap[empId] ? empId : '' };
      built.push({ date: dt, shift: shiftLbl, leader: leaderName, line: ln, b3: isB3, nor: isB3 ? 0 : 1, hs, oqc, model: modelName });
    }

    built.sort((a, b) => (a.date + a.shift + a.leader + a.line).localeCompare(b.date + b.shift + b.leader + b.line));

    let addedLeaders = 0;
    let blockedCount = 0;
    if (shouldSave && built.length) {
      const shLD = ensureSheet(ss, SHEETS.LEADERS, ['Name', 'ID']);
      const shLK = ensureSheet(ss, SHEETS.LEADER_KPI, ['Date','Shift','Leader','Line','Block3','Normal','HS','OQC','KPI','Points','ResHS','ResCL','Allowance','Week','Month','Year','EmpID','LeaderSign']);
      const { idMap } = readLeaderMaster(shLD);
      const ldToAdd = [];
      for (const k in newLeaders) {
        if (!idMap.hasOwnProperty(k)) {
          ldToAdd.push([newLeaders[k].name, newLeaders[k].empId]);
          idMap[k] = newLeaders[k].empId;
        }
      }
      if (ldToAdd.length) {
        shLD.getRange(shLD.getLastRow() + 1, 1, ldToAdd.length, 2).setValues(ldToAdd);
        addedLeaders = ldToAdd.length;
      }

      const allVals = shLK.getDataRange().getValues();
      const existingShiftKeys = {};
      for (let i = 1; i < allVals.length; i++) {
        existingShiftKeys[`${fmtDateISO(allVals[i][0])}|${normShift(allVals[i][1])}`] = true;
      }
      const targetBuilt = opts.onlyMissing
        ? built.filter(r => !existingShiftKeys[`${r.date}|${r.shift}`])
        : built;
      const skippedExisting = built.length - targetBuilt.length;
      if (!targetBuilt.length) {
        const skipMsg = `Giữ nguyên ${skippedExisting} dòng đã có (chưa cần ghi đè)`;
        props.setProperties({ ERP_LAST_LEADER_SYNC: nowStr, ERP_LAST_LEADER_OK: 'true', ERP_LAST_LEADER_RESULT: skipMsg, ERP_LAST_LEADER_ERROR: '' });
        return { ok: true, serverTime: nowStr, summary: skipMsg, count: 0, skipped, skippedExisting, addedLeaders, blockedCount: 0, rows: [] };
      }

      const replaceKeys = {};
      for (const r of targetBuilt) replaceKeys[`${r.date}|${r.shift}`] = true;
      const hdrRow = allVals[0].slice(); while (hdrRow.length < 18) hdrRow.push('LeaderSign');
      const keep = [hdrRow];
      for (let i = 1; i < allVals.length; i++) {
        const d = fmtDateISO(allVals[i][0]);
        const s = normShift(allVals[i][1]);
        if (!replaceKeys[`${d}|${s}`]) { const rr = allVals[i].slice(); while (rr.length < keep[0].length) rr.push(''); keep.push(rr.slice(0, keep[0].length)); }
      }

      const computed = buildLeaderKpiSheetRows(targetBuilt, idMap);
      blockedCount = computed.filter(cr => Number(cr[8]) === 0 && (Number(cr[4]) === 1 && Number(cr[5]) === 0)).length;
      for (const cr of computed) keep.push(cr);
      shLK.clearContents();
      if (keep.length > shLK.getMaxRows()) shLK.insertRowsAfter(shLK.getMaxRows(), keep.length - shLK.getMaxRows() + 50);
      shLK.getRange(1, 1, keep.length, keep[0].length).setValues(keep);
      bumpRev();
    }

    const scope = dFrom === dTo ? dFrom : `${dFrom}→${dTo}`;
    const summary = `${built.length} dòng (${scope}${shiftFilter ? ' · ' + shiftFilter : ''}), bỏ qua ${skipped}, +${addedLeaders} Leader mới`;
    props.setProperties({
      ERP_LAST_LEADER_SYNC: nowStr,
      ERP_LAST_LEADER_OK: 'true',
      ERP_LAST_LEADER_RESULT: summary,
      ERP_LAST_LEADER_ERROR: '',
    });
    return { ok: true, serverTime: nowStr, summary, count: built.length, skipped, addedLeaders, blockedCount, rows: built };
  } catch (err) {
    const errMsg = String(err);
    props.setProperties({ ERP_LAST_LEADER_SYNC: nowStr, ERP_LAST_LEADER_OK: 'false', ERP_LAST_LEADER_ERROR: errMsg });
    return { ok: false, error: errMsg };
  }
}

/**
 * Doc xem truoc (KHONG ghi de sheet ASSY_History) san luong ASSY tu Actual Production (is_total=1).
 */
function fetchErpAssyPreview(dateVal, shiftVal) {
  const { baseUrl, apiKey, apiSecret } = getErpCreds();
  if (!baseUrl || !apiKey || !apiSecret) {
    return { ok: false, error: 'Chưa cấu hình ERPNEXT_URL / ERPNEXT_API_KEY / ERPNEXT_API_SECRET trong Script Properties' };
  }
  const dt = fmtDateISO(dateVal);
  const sh = normShift(shiftVal);
  if (!dt) return { ok: false, error: 'Thiếu ngày' };
  try {
    const apRows = fetchErpActualProduction(baseUrl, apiKey, apiSecret, dt, dt);
    const modelMap = fetchErpModelMap(baseUrl, apiKey, apiSecret);
    const rows = [];
    for (const a of apRows) {
      if (shiftCodeToLabel(a.shift) !== sh) continue;
      const outQty = Math.round(Number(a.output) || 0);
      const wtMin = Number(a.working_time) || 0;
      if (outQty <= 0 || wtMin <= 0) continue;
      const rawModel = String(a.model || '').trim();
      rows.push({
        line: canonLineName(a.line),
        model: modelMap[rawModel] || rawModel,
        wt: Math.round((wtMin / 60) * 100) / 100,
        prod: outQty,
      });
    }
    rows.sort((a, b) => a.line.localeCompare(b.line));
    return { ok: true, date: dt, shift: sh, count: rows.length, rows };
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

function syncCompletedLeaderShiftsFromErp() {
  const now = new Date();
  const y = new Date(now.getTime() - 86400000);
  const yStr = Utilities.formatDate(y, 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd');
  const todayStr = Utilities.formatDate(now, 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd');
  const vnHour = parseInt(Utilities.formatDate(now, 'Asia/Ho_Chi_Minh', 'HH'), 10);
  // Luon keo ca 2 ca (Ca A & Ca C) cua ngay hom qua (chi bu ca chua co, khong ghi de chinh tay)
  const rYesterday = syncLeaderRunsFromErp(yStr, yStr, { shift: '', save: true, onlyMissing: true });
  // Sau 20:00 gio VN -> Ca A hom nay da ket thuc, tu dong keo them Ca A hom nay
  let rTodayA = null;
  if (vnHour >= 20) {
    rTodayA = syncLeaderRunsFromErp(todayStr, todayStr, { shift: 'Ca A', save: true, onlyMissing: true });
  }
  return { yesterday: rYesterday, todayCaA: rTodayA };
}

function readPlanLines(shPL) {
  const vals = shPL.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    const dt = fmtDateISO(vals[i][0]);
    const sh = normShift(vals[i][1]);
    const ln = canonLineName(vals[i][2]);
    if (!dt || !ln || /^qc_/i.test(ln)) continue;
    out.push({ date: dt, shift: sh, line: ln, model: String(vals[i][3] || '').trim() });
  }
  return out;
}

/**
 * Dong bo danh sach Line theo Lich san xuat (DocType: Line Production Plan) tu next.erp.
 * - Lay cac ke hoach co status != Cancelled va week_end >= (hom nay - 14 ngay)
 * - Bo qua routing bat dau bang QC_
 * - Cap nhat sheet PLAN_LINES (Date, Shift, Line, Model) va bo sung Line moi vao sheet LINES (khong xoa Line cu)
 */
function syncPlanLinesFromErp(opts) {
  opts = opts || {};
  const { props, baseUrl, apiKey, apiSecret } = getErpCreds();
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm:ss');
  if (!baseUrl || !apiKey || !apiSecret) {
    const msg = 'Chưa cấu hình ERPNEXT_URL / ERPNEXT_API_KEY / ERPNEXT_API_SECRET trong Script Properties';
    props.setProperty('ERP_LAST_PLAN_ERROR', msg);
    return { ok: false, error: msg };
  }
  try {
    const daysBack = Number(opts.daysBack) > 0 ? Number(opts.daysBack) : 14;
    const fromDt = new Date(Date.now() - daysBack * 86400000);
    const fromStr = Utilities.formatDate(fromDt, 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd');
    const fields = encodeURIComponent(JSON.stringify(['name', 'week_start', 'week_end', 'status']));
    const filters = encodeURIComponent(JSON.stringify([
      ['status', '!=', 'Cancelled'],
      ['week_end', '>=', fromStr],
    ]));
    const plans = fetchErpJson(baseUrl, apiKey, apiSecret, `/api/resource/Line%20Production%20Plan?fields=${fields}&filters=${filters}&limit_page_length=20&order_by=week_start%20asc`);
    const slotMap = {};
    const uniqLines = {};
    for (const p of plans) {
      if (!p.name) continue;
      const doc = fetchErpJson(baseUrl, apiKey, apiSecret, `/api/resource/Line%20Production%20Plan/${encodeURIComponent(p.name)}`);
      const items = (doc && doc.items) || [];
      for (const it of items) {
        const dt = fmtDateISO(it.plan_date);
        const rawRt = String(it.routing || '').trim();
        if (!dt || !rawRt || /^qc_/i.test(rawRt)) continue;
        const ln = canonLineName(rawRt);
        const sg = String(it.shift_group || it.shift_type || '').trim();
        const sh = /(đêm|dem|night|\bc\b)/i.test(sg) ? 'Ca C' : 'Ca A';
        let md = String(it.model_snapshot || '').trim();
        if (!md && it.custom_models) md = String(it.custom_models).split(/\r?\n/)[0].trim();
        if (/tất cả model/i.test(md)) md = '';
        const k = `${dt}|${sh}|${ln.toLowerCase()}`;
        if (!slotMap[k]) slotMap[k] = { date: dt, shift: sh, line: ln, models: [] };
        if (md && slotMap[k].models.indexOf(md) < 0) slotMap[k].models.push(md);
        uniqLines[ln.toLowerCase()] = ln;
      }
    }
    const keys = Object.keys(slotMap).sort();
    const outRows = [['PlanDate', 'Shift', 'Line', 'Model']];
    for (const k of keys) {
      const s = slotMap[k];
      outRows.push([s.date, s.shift, s.line, s.models.join(' / ')]);
    }
    const ss = getSS();
    const shPL = ensureSheet(ss, SHEETS.PLAN_LINES, ['PlanDate', 'Shift', 'Line', 'Model']);
    const shL = ensureSheet(ss, SHEETS.LINES, ['Line', 'DefaultGroup']);
    let addedLines = 0;
    if (outRows.length > 1) {
      shPL.clearContents();
      if (outRows.length > shPL.getMaxRows()) shPL.insertRowsAfter(shPL.getMaxRows(), outRows.length - shPL.getMaxRows() + 50);
      shPL.getRange(1, 1, outRows.length, 4).setValues(outRows);
      const lVals = shL.getDataRange().getValues();
      const existL = {};
      for (let i = 1; i < lVals.length; i++) {
        const cn = canonLineName(lVals[i][0]).toLowerCase();
        if (cn) existL[cn] = true;
      }
      const lineKeys = Object.keys(uniqLines).sort();
      const toAdd = [];
      for (const lk of lineKeys) {
        if (!existL[lk]) {
          toAdd.push([uniqLines[lk], 'BOTH']);
          existL[lk] = true;
        }
      }
      if (toAdd.length) {
        shL.getRange(shL.getLastRow() + 1, 1, toAdd.length, 2).setValues(toAdd);
        addedLines = toAdd.length;
      }
      bumpRev();
    }
    const uCount = Object.keys(uniqLines).length;
    const summary = `${uCount} line (${plans.length} lịch tuần, ${outRows.length - 1} lượt ngày/ca, +${addedLines} line mới)`;
    props.setProperties({
      ERP_LAST_PLAN_SYNC: nowStr,
      ERP_LAST_PLAN_OK: 'true',
      ERP_LAST_PLAN_RESULT: summary,
      ERP_LAST_PLAN_ERROR: '',
    });
    return { ok: true, serverTime: nowStr, summary, plansCount: plans.length, uniqueLines: uCount, rowsCount: outRows.length - 1, addedLines };
  } catch (err) {
    const errMsg = String(err);
    props.setProperties({ ERP_LAST_PLAN_SYNC: nowStr, ERP_LAST_PLAN_OK: 'false', ERP_LAST_PLAN_ERROR: errMsg });
    return { ok: false, error: errMsg };
  }
}

function syncAllFromErpAuto() {
  const u = syncUphFromErp();
  const l = syncCompletedLeaderShiftsFromErp();
  const p = syncPlanLinesFromErp();
  return { uph: u, leader: l, planLines: p };
}

/**
 * Chay 1 lan trong Apps Script de cai dat trigger tu dong keo UPH moi 30 phut.
 */
function installErpSyncTrigger() {
  const existing = ScriptApp.getProjectTriggers();
  for (const t of existing) {
    if (t.getHandlerFunction() === 'syncUphFromErp' || t.getHandlerFunction() === 'syncAllFromErpAuto') {
      ScriptApp.deleteTrigger(t);
    }
  }
  ScriptApp.newTrigger('syncAllFromErpAuto').timeBased().everyMinutes(30).create();
  return 'Đã cài đặt tự động đồng bộ UPH & dữ liệu chạy line Leader (Ca A + Ca C đã kết thúc) từ next.erp mỗi 30 phút.';
}

function readAllData() {
  const ss = getSS();
  const shU = ensureSheet(ss, SHEETS.UPH, ['Model','Code','Type','MP Total','T/T chuẩn (s)','UPH 100%','UPH 60%']);
  const shL = ensureSheet(ss, SHEETS.LINES, ['Line','DefaultGroup']);
  const shPL = ensureSheet(ss, SHEETS.PLAN_LINES, ['PlanDate','Shift','Line','Model']);
  const shA = ensureSheet(ss, SHEETS.ASSY, ['Month','Week','Date','Shift','Line','Model','Working time (h)','Prod result (pcs)','UPH Avg','UPH 100%','ST %']);
  const shS = ensureSheet(ss, SHEETS.ST, ['Month','Week','Date','Shift','Line','Group','Model','Working time (h)','Prod result (pcs)','UPH 100%','SL chuẩn (EA)','ST %']);

  const uph = readUphList(shU);

  const lineVals = shL.getDataRange().getValues();
  const lines = [];
  for (let i = 1; i < lineVals.length; i++) {
    const name = String(lineVals[i][0] || '').trim();
    if (!name) continue;
    lines.push({ name: name, defaultGroup: String(lineVals[i][1] || 'BOTH').trim().toUpperCase() });
  }

  const aVals = shA.getDataRange().getValues();
  const assy = [];
  for (let i = 1; i < aVals.length; i++) {
    const r = aVals[i];
    const dt = fmtDateISO(r[2]);
    if (!dt || !r[4] || !r[5]) continue;
    assy.push({
      id: i + 1,
      date: dt,
      shift: normShift(r[3]),
      line: String(r[4]).trim(),
      model: String(r[5]).trim(),
      wt: Number(r[6]) || 0,
      prod: Math.round(Number(r[7]) || 0),
    });
  }

  const sVals = shS.getDataRange().getValues();
  const stAuto = [];
  for (let i = 1; i < sVals.length; i++) {
    const r = sVals[i];
    const dt = fmtDateISO(r[2]);
    if (!dt || !r[4] || !r[6]) continue;
    stAuto.push({
      id: i + 1,
      date: dt,
      shift: normShift(r[3]),
      line: String(r[4]).trim(),
      group: String(r[5] || '').trim().toUpperCase(),
      model: String(r[6]).trim(),
      wt: Number(r[7]) || 0,
      prod: Math.round(Number(r[8]) || 0),
    });
  }

  const props = PropertiesService.getScriptProperties();
  const rev = props.getProperty('DATA_REV') || '1';
  const serverTime = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm:ss');
  const planLines = readPlanLines(shPL);
  return { lines, planLines, uph, assy, stAuto, rev, serverTime, pinRequired: !!ACCESS_PIN, erpSync: getErpSyncInfo() };
}

function bumpRev() {
  PropertiesService.getScriptProperties().setProperty('DATA_REV', String(Date.now()));
}

function ensureLineRow(shL, lineName, defaultGroup) {
  const ln = String(lineName || '').trim();
  if (!ln) return;
  const vals = shL.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0] || '').trim().toLowerCase() === ln.toLowerCase()) return;
  }
  shL.appendRow([ln, defaultGroup || 'BOTH']);
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'data';
  try {
    if (action === 'version') {
      const props = PropertiesService.getScriptProperties();
      const rev = props.getProperty('DATA_REV') || '1';
      return jsonOut({ rev, serverTime: Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'HH:mm:ss') });
    }
    if (action === 'erpStatus') {
      return jsonOut(getErpSyncInfo());
    }
    if (action === 'leader') {
      return jsonOut(readLeaderData());
    }
    if (action === 'data') {
      return jsonOut(readAllData());
    }
    return jsonOut({ ok: true, msg: 'ASSY/AUTO Google Sheets API is running' });
  } catch (err) {
    return jsonOut({ error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (ACCESS_PIN && String(body.pin || '') !== ACCESS_PIN) {
      return jsonOut({ error: 'Sai mã PIN! Vui lòng nhập đúng mã PIN.' });
    }
    const action = body.action;

    if (action === 'syncErpUph') {
      return jsonOut(syncUphFromErp());
    }

    if (action === 'syncErpPlanLines') {
      return jsonOut(syncPlanLinesFromErp({ daysBack: body.daysBack }));
    }

    if (action === 'savePrintSigners') {
      const ssS = getSS();
      const shS = ensureSheet(ssS, SHEETS.SIGNERS, ['Role', 'Name']);
      const list = Array.isArray(body.signers) ? body.signers : [];
      const clean = [['Role', 'Name']];
      for (const s of list) {
        const role = String(s.role || '').trim();
        if (!role) continue;
        clean.push([role, String(s.name || '').trim()]);
      }
      if (clean.length < 2) {
        for (const d of DEFAULT_PRINT_SIGNERS) clean.push([d.role, d.name]);
      }
      shS.clearContents();
      shS.getRange(1, 1, clean.length, 2).setValues(clean);
      bumpRev();
      return jsonOut({ ok: true, signers: readPrintSigners(ssS) });
    }

    if (action === 'syncErpLeader') {
      return jsonOut(syncLeaderRunsFromErp(body.dateFrom || body.date, body.dateTo || body.dateFrom || body.date, { shift: body.shift || '', save: body.save !== false, onlyMissing: body.onlyMissing === true }));
    }

    if (action === 'fetchErpAssy') {
      return jsonOut(fetchErpAssyPreview(body.date, body.shift));
    }

    if (action === 'saveLeaderShift' || action === 'bulkLeader' || action === 'saveLeaderMaster' || action === 'deleteLeaderMaster') {
      const ssL = getSS();
      const shLD = ensureSheet(ssL, SHEETS.LEADERS, ['Name', 'ID']);
      const shLK = ensureSheet(ssL, SHEETS.LEADER_KPI, ['Date','Shift','Leader','Line','Block3','Normal','HS','OQC','KPI','Points','ResHS','ResCL','Allowance','Week','Month','Year','EmpID','LeaderSign']);
      const { idMap } = readLeaderMaster(shLD);

      if (action === 'saveLeaderMaster') {
        const nm = canonLeaderName(body.name);
        const oldNm = canonLeaderName(body.oldName || nm).toLowerCase();
        const empId = String(body.empId || '').trim();
        if (!nm) return jsonOut({ error: 'Thiếu tên Leader' });
        const vals = shLD.getDataRange().getValues();
        for (let i = 1; i < vals.length; i++) {
          const cur = canonLeaderName(vals[i][0]).toLowerCase();
          if (cur === oldNm || cur === nm.toLowerCase()) {
            shLD.getRange(i + 1, 1, 1, 2).setValues([[nm, empId]]);
            bumpRev();
            return jsonOut({ ok: true });
          }
        }
        shLD.appendRow([nm, empId]);
        bumpRev();
        return jsonOut({ ok: true });
      }

      if (action === 'deleteLeaderMaster') {
        const nm = canonLeaderName(body.name).toLowerCase();
        const vals = shLD.getDataRange().getValues();
        for (let i = vals.length - 1; i >= 1; i--) {
          if (canonLeaderName(vals[i][0]).toLowerCase() === nm) shLD.deleteRow(i + 1);
        }
        bumpRev();
        return jsonOut({ ok: true });
      }

      if (action === 'saveLeaderShift') {
        const dateVal = fmtDateISO(body.date);
        const shiftVal = normShift(body.shift);
        const inRows = (body.rows || []).map(r => ({
          date: dateVal,
          shift: shiftVal,
          leader: canonLeaderName(r.leader),
          line: canonLineName(r.line),
          b3: Number(r.b3) || 0,
          nor: Number(r.nor) || 0,
          hs: r.hs === '' || r.hs === null || r.hs === undefined ? null : Number(r.hs),
          oqc: r.oqc === '' || r.oqc === null || r.oqc === undefined ? null : Number(r.oqc),
          sign: String(r.sign || '').trim(),
        })).filter(r => r.leader && r.line);
        if (!dateVal) return jsonOut({ error: 'Thiếu ngày' });
        const allVals = shLK.getDataRange().getValues();
        const hdrRow = allVals[0].slice(); while (hdrRow.length < 18) hdrRow.push('LeaderSign');
      const keep = [hdrRow];
        for (let i = 1; i < allVals.length; i++) {
          const d = fmtDateISO(allVals[i][0]);
          const s = normShift(allVals[i][1]);
          if (!(d === dateVal && s === shiftVal)) { const rr = allVals[i].slice(); while (rr.length < keep[0].length) rr.push(''); keep.push(rr.slice(0, keep[0].length)); }
        }
        const computed = buildLeaderKpiSheetRows(inRows, idMap);
        for (const cr of computed) keep.push(cr);
        shLK.clearContents();
        if (keep.length > shLK.getMaxRows()) shLK.insertRowsAfter(shLK.getMaxRows(), keep.length - shLK.getMaxRows() + 50);
        shLK.getRange(1, 1, keep.length, keep[0].length).setValues(keep);
        bumpRev();
        return jsonOut({ ok: true, saved: computed.length });
      }

      if (action === 'bulkLeader') {
        const inRows = (body.rows || []).map(r => ({
          date: fmtDateISO(r.date),
          shift: normShift(r.shift),
          leader: canonLeaderName(r.leader),
          line: canonLineName(r.line),
          b3: Number(r.b3) || 0,
          nor: Number(r.nor) || 0,
          hs: r.hs === '' || r.hs === null || r.hs === undefined ? null : Number(r.hs),
          oqc: r.oqc === '' || r.oqc === null || r.oqc === undefined ? null : Number(r.oqc),
          sign: String(r.sign || '').trim(),
        })).filter(r => r.date && r.leader && r.line);
        if (inRows.length) {
          const computed = buildLeaderKpiSheetRows(inRows, idMap);
          const startR = shLK.getLastRow() + 1;
          if (startR + computed.length > shLK.getMaxRows()) shLK.insertRowsAfter(shLK.getMaxRows(), startR + computed.length - shLK.getMaxRows() + 50);
          shLK.getRange(startR, 1, computed.length, computed[0].length).setValues(computed);
          bumpRev();
          return jsonOut({ ok: true, added: computed.length });
        }
        return jsonOut({ ok: true, added: 0 });
      }
    }

    const ss = getSS();
    const shU = ensureSheet(ss, SHEETS.UPH, ['Model','Code','Type','MP Total','T/T chuẩn (s)','UPH 100%','UPH 60%']);
    const shL = ensureSheet(ss, SHEETS.LINES, ['Line','DefaultGroup']);
    const shA = ensureSheet(ss, SHEETS.ASSY, ['Month','Week','Date','Shift','Line','Model','Working time (h)','Prod result (pcs)','UPH Avg','UPH 100%','ST %']);
    const shS = ensureSheet(ss, SHEETS.ST, ['Month','Week','Date','Shift','Line','Group','Model','Working time (h)','Prod result (pcs)','UPH 100%','SL chuẩn (EA)','ST %']);

    const uphList = readUphList(shU);

    if (action === 'saveShift') {
      const mode = body.mode;
      const dateVal = fmtDateISO(body.date);
      const shiftVal = normShift(body.shift);
      const rows = body.rows || [];
      if (!dateVal || (mode !== 'assy' && mode !== 'st')) return jsonOut({ error: 'Thiếu ngày hoặc bảng nhập' });

      const sh = mode === 'assy' ? shA : shS;
      const allVals = sh.getDataRange().getValues();
      const keep = [allVals[0]];
      for (let i = 1; i < allVals.length; i++) {
        const d = fmtDateISO(allVals[i][2]);
        const s = normShift(allVals[i][3]);
        if (!(d === dateVal && s === shiftVal)) keep.push(allVals[i]);
      }

      const mStr = 'M' + parseInt(dateVal.split('-')[1], 10);
      const wStr = 'W' + excelWeekNum(dateVal);
      let saved = 0;
      for (const r of rows) {
        const ln = String(r.line || '').trim();
        const md = String(r.model || '').trim();
        const wt = Number(r.wt) || 0;
        const prod = Math.round(Number(r.prod) || 0);
        if (!ln || !md || wt <= 0 || prod < 0) continue;
        const u100 = lookupUph(uphList, md);
        if (mode === 'assy') {
          const uphAvg = Math.round((prod / wt) * 100) / 100;
          const stStr = u100 ? (Math.round((prod / wt) / u100 * 1000) / 10) + '%' : '';
          keep.push([mStr, wStr, dateVal, shiftVal, ln, md, wt, prod, uphAvg, u100 ? Math.round(u100 * 100) / 100 : '', stStr]);
          ensureLineRow(shL, ln, 'ASSY');
        } else {
          const grp = String(r.group || '').trim().toUpperCase() || 'ASSY';
          const stdQ = u100 ? Math.round(wt * u100 * 10) / 10 : '';
          const stStr = u100 ? (Math.round((prod / (wt * u100)) * 1000) / 10) + '%' : '';
          keep.push([mStr, wStr, dateVal, shiftVal, ln, grp, md, wt, prod, u100 ? Math.round(u100 * 100) / 100 : '', stdQ, stStr]);
          ensureLineRow(shL, ln, grp);
        }
        saved++;
      }

      sh.clearContents();
      sh.getRange(1, 1, keep.length, keep[0].length).setValues(keep);
      bumpRev();
      return jsonOut({ ok: true, saved });
    }

    if (action === 'bulk') {
      const mode = body.mode;
      const rows = body.rows || [];
      const sh = mode === 'assy' ? shA : shS;
      const toAdd = [];
      for (const r of rows) {
        const dt = fmtDateISO(r.date);
        const shiftVal = normShift(r.shift);
        const ln = String(r.line || '').trim();
        const md = String(r.model || '').trim();
        const wt = Number(r.wt) || 0;
        const prod = Math.round(Number(r.prod) || 0);
        if (!dt || !ln || !md || wt <= 0 || prod < 0) continue;
        const mStr = 'M' + parseInt(dt.split('-')[1], 10);
        const wStr = 'W' + excelWeekNum(dt);
        const u100 = lookupUph(uphList, md);
        if (mode === 'assy') {
          const uphAvg = Math.round((prod / wt) * 100) / 100;
          const stStr = u100 ? (Math.round((prod / wt) / u100 * 1000) / 10) + '%' : '';
          toAdd.push([mStr, wStr, dt, shiftVal, ln, md, wt, prod, uphAvg, u100 ? Math.round(u100 * 100) / 100 : '', stStr]);
          ensureLineRow(shL, ln, 'ASSY');
        } else {
          const grp = String(r.group || 'ASSY').trim().toUpperCase();
          const stdQ = u100 ? Math.round(wt * u100 * 10) / 10 : '';
          const stStr = u100 ? (Math.round((prod / (wt * u100)) * 1000) / 10) + '%' : '';
          toAdd.push([mStr, wStr, dt, shiftVal, ln, grp, md, wt, prod, u100 ? Math.round(u100 * 100) / 100 : '', stdQ, stStr]);
          ensureLineRow(shL, ln, grp);
        }
      }
      if (toAdd.length) {
        sh.getRange(sh.getLastRow() + 1, 1, toAdd.length, toAdd[0].length).setValues(toAdd);
        bumpRev();
      }
      return jsonOut({ ok: true, added: toAdd.length });
    }

    if (action === 'saveLine') {
      const name = String(body.name || '').trim();
      const dg = String(body.defaultGroup || 'BOTH').trim().toUpperCase();
      if (!name) return jsonOut({ error: 'Thiếu tên Line' });
      const vals = shL.getDataRange().getValues();
      for (let i = 1; i < vals.length; i++) {
        if (String(vals[i][0] || '').trim().toLowerCase() === name.toLowerCase()) {
          shL.getRange(i + 1, 2).setValue(dg);
          bumpRev();
          return jsonOut({ ok: true });
        }
      }
      shL.appendRow([name, dg]);
      bumpRev();
      return jsonOut({ ok: true });
    }

    if (action === 'deleteLine') {
      const name = String(body.name || '').trim().toLowerCase();
      const vals = shL.getDataRange().getValues();
      for (let i = vals.length - 1; i >= 1; i--) {
        if (String(vals[i][0] || '').trim().toLowerCase() === name) {
          shL.deleteRow(i + 1);
        }
      }
      bumpRev();
      return jsonOut({ ok: true });
    }

    if (action === 'saveUph') {
      const model = String(body.model || '').trim();
      const oldModel = String(body.oldModel || model).trim().toLowerCase();
      let u100 = Number(body.uph100) || 0;
      let tt = Number(body.ttStd) || 0;
      if (u100 <= 0 && tt > 0) u100 = Math.round((3600 / tt) * 10000) / 10000;
      if (tt <= 0 && u100 > 0) tt = Math.round((3600 / u100) * 10000) / 10000;
      if (!model || u100 <= 0) return jsonOut({ error: 'Thiếu Model hoặc UPH 100%' });
      const rowData = [model, body.code || '', body.type || 'Smart', body.mpTotal || '', tt || '', u100, Math.round(u100 * 60) / 100];
      const vals = shU.getDataRange().getValues();
      for (let i = 1; i < vals.length; i++) {
        const cur = String(vals[i][0] || '').trim().toLowerCase();
        if (cur === oldModel || cur === model.toLowerCase()) {
          shU.getRange(i + 1, 1, 1, 7).setValues([rowData]);
          bumpRev();
          return jsonOut({ ok: true });
        }
      }
      shU.appendRow(rowData);
      bumpRev();
      return jsonOut({ ok: true });
    }

    if (action === 'deleteUph') {
      const model = String(body.model || '').trim().toLowerCase();
      const vals = shU.getDataRange().getValues();
      for (let i = vals.length - 1; i >= 1; i--) {
        if (String(vals[i][0] || '').trim().toLowerCase() === model) {
          shU.deleteRow(i + 1);
        }
      }
      bumpRev();
      return jsonOut({ ok: true });
    }

    return jsonOut({ error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonOut({ error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
