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
 */

const SPREADSHEET_ID = ''; // De trong '' khi dan truc tiep trong Google Sheet -> Apps Script
const ACCESS_PIN = ''; // De trong '' neu khong dung PIN; VD: '1234'

const SHEETS = {
  ASSY: 'ASSY_History',
  ST: 'ST_AUTO_History',
  UPH: 'UPH_TARGET',
  LINES: 'LINES',
};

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

function readAllData() {
  const ss = getSS();
  const shU = ensureSheet(ss, SHEETS.UPH, ['Model','Code','Type','MP Total','T/T chuẩn (s)','UPH 100%','UPH 60%']);
  const shL = ensureSheet(ss, SHEETS.LINES, ['Line','DefaultGroup']);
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
  return { lines, uph, assy, stAuto, rev, serverTime, pinRequired: !!ACCESS_PIN };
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
      if (u100 <= 0 && tt > 0) u100 = Math.round((3600 / tt) * 100) / 100;
      if (tt <= 0 && u100 > 0) tt = Math.round((3600 / u100) * 100) / 100;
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
