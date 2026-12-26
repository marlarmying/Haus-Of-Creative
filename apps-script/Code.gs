const CONFIG = {
  SPREADSHEET_ID: SpreadsheetApp.getActiveSpreadsheet().getId(),
  SHEETS: {
    ACTIVE: 'Projects_Active',
    ARCHIVE: 'Projects_Archive',
    MASTER: 'Master_Lists',
    HOLIDAYS: 'Holidays',
    DASHBOARD: 'Dashboard',
    AUDIT: 'Audit_Log',
  },
  ACTIVE_STATUSES: ['Work In Progress', 'Waiting List (Queue)', 'Pending Review/Feedback'],
  ARCHIVE_STATUSES: ['Completed', 'Cancelled'],
  PRIORITY_RANK: { Urgent: 0, Normal: 1, Low: 2 },
  STATUS_RANK: { 'Work In Progress': 0, 'Pending Review/Feedback': 1, 'Waiting List (Queue)': 2 },
};

function cleanDesignerName(value) {
  return String(value || '')
    .split('http')[0]
    .split('(')[0]
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function generateIntakeId(ss, brandCode) {
  const prefix = String(brandCode || 'GEN').trim().toUpperCase().replace(/[^A-Z0-9]/g, '') || 'GEN';
  const sheets = [CONFIG.SHEETS.ACTIVE, CONFIG.SHEETS.ARCHIVE];
  let maxNum = 0;
  let padLen = 3;

  sheets.forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return;
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h || '').trim());
    const idCol = headers.indexOf('Intake_ID');
    if (idCol === -1) return;

    const vals = sh.getRange(2, idCol + 1, sh.getLastRow() - 1, 1).getValues().flat();
    vals.forEach(v => {
      const m = String(v || '').trim().toUpperCase().match(new RegExp('^' + prefix + '-(\\d+)$'));
      if (m) {
        const n = Number(m[1]);
        if (n > maxNum) maxNum = n;
        if (m[1].length > padLen) padLen = m[1].length;
      }
    });
  });

  return prefix + '-' + String(maxNum + 1).padStart(padLen, '0');
}

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const role = String(params.role || 'designer').trim().toLowerCase();
    const rawDesigner = String(params.designer || '').trim();
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);

    const activeRows = readSheetObjects(ss, CONFIG.SHEETS.ACTIVE).filter(r => r.Intake_ID);
    const masterData = readMasterLists(ss);

    if (role === 'designer') {
      if (!rawDesigner) return jsonResponse({ ok: false, error: 'Designer name is required' });

      const cleanDesigner = cleanDesignerName(rawDesigner);
      const mine = activeRows.filter(r => {
        const sheetDesigner = String(r.Assigned_Designer || '').trim().toLowerCase();
        const sheetClean = cleanDesignerName(r.Assigned_Designer);
        return sheetDesigner === rawDesigner.toLowerCase() || sheetClean === cleanDesigner;
      });

      const onHold = mine.filter(r => String(r.Status || '').trim() === 'On Hold');
      const mainQueue = mine
        .filter(r =>
          String(r.Lane || '').trim().toLowerCase() === 'main' &&
          String(r.Brief_Status || '').trim().toLowerCase() === 'complete' &&
          CONFIG.ACTIVE_STATUSES.includes(String(r.Status || '').trim())
        )
        .sort((a, b) => (Number(a.Queue_Order) || 999) - (Number(b.Queue_Order) || 999));

      const minorQueue = mine
        .filter(r =>
          String(r.Lane || '').trim().toLowerCase() === 'minor' &&
          String(r.Brief_Status || '').trim().toLowerCase() === 'complete' &&
          CONFIG.ACTIVE_STATUSES.includes(String(r.Status || '').trim())
        )
        .sort((a, b) => (Number(a.Queue_Order) || 999) - (Number(b.Queue_Order) || 999));

      return jsonResponse({
        ok: true,
        role: 'designer',
        designer: rawDesigner.split('http')[0].trim(),
        mainWip: mainQueue[0] || null,
        minorWip: minorQueue[0] || null,
        mainQueue,
        minorQueue,
        onHold,
      });
    }

    const archiveRows = readSheetObjects(ss, CONFIG.SHEETS.ARCHIVE).filter(r => r.Intake_ID);
    const dashSheet = ss.getSheetByName(CONFIG.SHEETS.DASHBOARD);
    const baseDate = dashSheet ? dashSheet.getRange('B4').getValue() : new Date();

    return jsonResponse({
      ok: true,
      role: 'manager',
      baseDate: formatDateISO(baseDate),
      active: activeRows,
      archive: archiveRows,
      master: masterData,
      capacitySummary: buildCapacitySummary(activeRows, masterData.designers),
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.role !== 'manager') {
      return jsonResponse({ ok: false, error: 'Unauthorized: Manager only' });
    }

    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const action = body.action;

    if (action === 'addEntry') {
      const sheet = ss.getSheetByName(CONFIG.SHEETS.ACTIVE);
      const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h || '').trim());
      const p = body.payload || {};

      const brandCode = String(p.Brand_Code || 'GEN').trim().toUpperCase();
      const rawId = String(p.Intake_ID || '').trim();
      const intakeId = (!rawId || rawId.toUpperCase() === 'AUTO')
        ? generateIntakeId(ss, brandCode)
        : rawId;
      p.Intake_ID = intakeId;
      p.Brand_Code = brandCode;

      const isIncomplete = p.Brief_Status === 'Incomplete' || p.Status === 'Pending Official Brief';
      const newRow = headers.map(h => {
        if (h === 'Intake_ID') return intakeId;
        if (h === 'Brand_Code') return brandCode;
        if (h === 'Brief_Status') return isIncomplete ? 'Incomplete' : 'Complete';
        if (h === 'Status') return isIncomplete ? 'Pending Official Brief' : (p.Status || 'Waiting List (Queue)');
        if (h === 'Priority') return p.Priority || 'Normal';
        if (h === 'Request_Date') return p.Request_Date || formatDateISO(new Date());
        return p[h] !== undefined ? p[h] : '';
      });

      const targetRow = findFirstEmptyRow(sheet, 1);
      sheet.getRange(targetRow, 1, 1, headers.length).setValues([newRow]);
      recalculateSchedules(ss);
      appendAudit(ss, body.actor || 'Manager', intakeId, 'ADD_ENTRY', JSON.stringify(p));
      return jsonResponse({ ok: true, row: targetRow, intakeId });
    }

    if (action === 'updateRow') {
      const sheet = ss.getSheetByName(CONFIG.SHEETS.ACTIVE);
      const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h || '').trim());
      const idCol = headers.indexOf('Intake_ID') + 1;
      const lastRow = sheet.getLastRow();
      const ids = sheet.getRange(2, idCol, Math.max(1, lastRow - 1), 1).getValues().flat().map(v => String(v || '').trim());
      const idx = ids.indexOf(String(body.intakeId || '').trim());
      if (idx === -1) return jsonResponse({ ok: false, error: 'Intake_ID not found' });

      const rowNum = idx + 2;
      const allowed = ['Assigned_Designer', 'Priority', 'Status', 'Queue_Order', 'Remarks', 'Brief_Status', 'Project_Title', 'Project_Type', 'Brand_Code'];
      const patch = body.patch || {};

      allowed.forEach(field => {
        if (patch[field] !== undefined) {
          const col = headers.indexOf(field) + 1;
          if (col > 0) sheet.getRange(rowNum, col).setValue(patch[field]);
        }
      });

      const updatedStatus = String(sheet.getRange(rowNum, headers.indexOf('Status') + 1).getValue() || '').trim();
      if (CONFIG.ARCHIVE_STATUSES.includes(updatedStatus)) {
        moveRowToArchive(ss, rowNum);
      }
      recalculateSchedules(ss);
      appendAudit(ss, body.actor || 'Manager', body.intakeId, 'UPDATE_ROW', JSON.stringify(patch));
      return jsonResponse({ ok: true });
    }

    if (action === 'updateMaster') {
      const ssMaster = ss.getSheetByName(CONFIG.SHEETS.MASTER);
      const kind = body.kind;
      const row = body.row || [];
      if (kind === 'designer') {
        const target = findFirstEmptyRow(ssMaster, 1);
        ssMaster.getRange(target, 1, 1, 4).setValues([row]);
      } else if (kind === 'brand') {
        const target = findFirstEmptyRow(ssMaster, 6);
        ssMaster.getRange(target, 6, 1, 4).setValues([row]);
      } else if (kind === 'sla') {
        const target = findFirstEmptyRow(ssMaster, 11);
        ssMaster.getRange(target, 11, 1, 5).setValues([row]);
      }
      appendAudit(ss, body.actor || 'Manager', kind, 'UPDATE_MASTER', JSON.stringify(row));
      return jsonResponse({ ok: true });
    }

    return jsonResponse({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

function recalculateSchedules(ss) {
  const sheet = ss.getSheetByName(CONFIG.SHEETS.ACTIVE);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h || '').trim());
  const idx = Object.fromEntries(headers.map((h, i) => [h, i]));
  const values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();

  const holidays = loadHolidays(ss);
  const dashSheet = ss.getSheetByName(CONFIG.SHEETS.DASHBOARD);
  const baseCell = dashSheet ? dashSheet.getRange('B4').getValue() : new Date();
  const baseDate = baseCell instanceof Date && !isNaN(baseCell) ? stripTime(baseCell) : stripTime(new Date());

  const master = readMasterLists(ss);
  const designers = master.designers
    .filter(d => String(d.Active).trim().toUpperCase() === 'TRUE')
    .map(d => String(d.Designer_Name || '').trim());

  const items = values.map((vals, i) => ({ rowIdx: i, vals }));

  designers.forEach(designer => {
    const designerKey = designer.toLowerCase();
    ['Main', 'Minor'].forEach(lane => {
      const laneKey = lane.toLowerCase();
      const laneItems = items.filter(it =>
        String(it.vals[idx.Assigned_Designer] || '').trim().toLowerCase() === designerKey &&
        String(it.vals[idx.Lane] || '').trim().toLowerCase() === laneKey &&
        String(it.vals[idx.Brief_Status] || '').trim().toLowerCase() === 'complete' &&
        CONFIG.ACTIVE_STATUSES.includes(String(it.vals[idx.Status] || '').trim())
      );

      laneItems.sort((a, b) => {
        const sr = (CONFIG.STATUS_RANK[String(a.vals[idx.Status] || '').trim()] ?? 9) - (CONFIG.STATUS_RANK[String(b.vals[idx.Status] || '').trim()] ?? 9);
        if (sr !== 0) return sr;
        const pr = (CONFIG.PRIORITY_RANK[String(a.vals[idx.Priority] || '').trim()] ?? 9) - (CONFIG.PRIORITY_RANK[String(b.vals[idx.Priority] || '').trim()] ?? 9);
        if (pr !== 0) return pr;
        const qa = Number(a.vals[idx.Queue_Order]) || 999;
        const qb = Number(b.vals[idx.Queue_Order]) || 999;
        if (qa !== qb) return qa - qb;
        return new Date(a.vals[idx.Request_Date] || 0) - new Date(b.vals[idx.Request_Date] || 0);
      });

      let cursor = null;
      laneItems.forEach((it, pos) => {
        const sla = Math.max(1, Number(it.vals[idx.SLA_Days]) || 1);
        const start = pos === 0 ? nextWorkday(baseDate, holidays) : nextWorkday(addWorkdays(cursor, 1, holidays), holidays);
        const end = addWorkdays(start, sla - 1, holidays);
        const prevEnd = it.vals[idx.Est_End] instanceof Date && !isNaN(it.vals[idx.Est_End]) ? stripTime(it.vals[idx.Est_End]) : null;
        const shifted = prevEnd ? end.getTime() > prevEnd.getTime() : false;

        it.vals[idx.Queue_Order] = pos + 1;
        it.vals[idx.Est_Start] = start;
        it.vals[idx.Est_End] = end;
        it.vals[idx.Shifted] = shifted ? 'TRUE' : 'FALSE';
        cursor = end;
      });
    });
  });

  items.forEach(it => {
    const st = String(it.vals[idx.Status] || '').trim();
    const br = String(it.vals[idx.Brief_Status] || '').trim().toLowerCase();
    if (br !== 'complete' || st === 'Pending Official Brief' || st === 'On Hold') {
      it.vals[idx.Queue_Order] = '';
      it.vals[idx.Est_Start] = '';
      it.vals[idx.Est_End] = '';
      it.vals[idx.Shifted] = 'FALSE';
    }
  });

  sheet.getRange(2, 1, values.length, headers.length).setValues(items.map(it => it.vals));
}

function moveRowToArchive(ss, rowNum) {
  const act = ss.getSheetByName(CONFIG.SHEETS.ACTIVE);
  const arc = ss.getSheetByName(CONFIG.SHEETS.ARCHIVE);
  const actHeaders = act.getRange(1, 1, 1, act.getLastColumn()).getValues()[0];
  const arcHeaders = arc.getRange(1, 1, 1, arc.getLastColumn()).getValues()[0];
  const rowVals = act.getRange(rowNum, 1, 1, actHeaders.length).getValues()[0];
  const map = Object.fromEntries(actHeaders.map((h, i) => [h, rowVals[i]]));
  const out = arcHeaders.map(h => map[h] !== undefined ? map[h] : '');
  const dest = findFirstEmptyRow(arc, 1);
  arc.getRange(dest, 1, 1, out.length).setValues([out]);
  act.deleteRow(rowNum);
}

function buildCapacitySummary(activeRows, designers) {
  return designers
    .filter(d => String(d.Active || '').trim().toUpperCase() === 'TRUE')
    .map(d => {
      const name = String(d.Designer_Name || '').trim();
      const nameKey = name.toLowerCase();
      const mine = activeRows.filter(r =>
        String(r.Assigned_Designer || '').trim().toLowerCase() === nameKey &&
        String(r.Brief_Status || '').trim().toLowerCase() === 'complete' &&
        CONFIG.ACTIVE_STATUSES.includes(String(r.Status || '').trim())
      );
      const main = mine
        .filter(r => String(r.Lane || '').trim().toLowerCase() === 'main')
        .sort((a, b) => (Number(a.Queue_Order) || 999) - (Number(b.Queue_Order) || 999));
      const minor = mine
        .filter(r => String(r.Lane || '').trim().toLowerCase() === 'minor')
        .sort((a, b) => (Number(a.Queue_Order) || 999) - (Number(b.Queue_Order) || 999));
      return {
        designer: name,
        mainWip: main[0] || null,
        minorWip: minor[0] || null,
        mainQueued: Math.max(0, main.length - 1),
        minorQueued: Math.max(0, minor.length - 1),
        mainNextFree: main.length ? main[main.length - 1].Est_End : null,
        minorNextFree: minor.length ? minor[minor.length - 1].Est_End : null,
      };
    });
}

function readSheetObjects(ss, sheetName) {
  const sh = ss.getSheetByName(sheetName);
  if (!sh || sh.getLastRow() < 2) return [];
  const data = sh.getDataRange().getValues();
  const headers = data[0].map(h => String(h || '').trim());
  return data.slice(1).map(r => {
    const obj = {};
    headers.forEach((h, i) => {
      const v = r[i];
      obj[h] = v instanceof Date ? formatDateISO(v) : (typeof v === 'string' ? v.trim() : v);
    });
    return obj;
  });
}

function readMasterLists(ss) {
  const sh = ss.getSheetByName(CONFIG.SHEETS.MASTER);
  const data = sh.getDataRange().getValues();
  const takeBlock = (startCol, keys) => {
    const out = [];
    for (let r = 1; r < data.length; r++) {
      if (!data[r][startCol]) continue;
      const obj = {};
      keys.forEach((k, i) => {
        const v = data[r][startCol + i];
        obj[k] = typeof v === 'string' ? v.trim() : v;
      });
      out.push(obj);
    }
    return out;
  };
  return {
    designers: takeBlock(0, ['Designer_Name', 'Active', 'Main_WIP_Limit', 'Minor_WIP_Limit']),
    brands: takeBlock(5, ['Brand_Code', 'Company_BU_Name', 'Client_Type', 'Active']),
    slaTypes: takeBlock(10, ['Project_Type', 'Default_SLA_Tier', 'Lane', 'Default_Lead_Days', 'Active']),
    statuses: takeBlock(21, ['Status', 'Behavior']),
    priorities: takeBlock(24, ['Priority', 'Sort_Rank']),
  };
}

function loadHolidays(ss) {
  const sh = ss.getSheetByName(CONFIG.SHEETS.HOLIDAYS);
  const set = new Set();
  if (!sh || sh.getLastRow() < 2) return set;
  sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().flat().forEach(v => {
    if (v instanceof Date && !isNaN(v)) set.add(formatDateISO(stripTime(v)));
  });
  return set;
}

function stripTime(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
function formatDateISO(d) {
  if (!(d instanceof Date) || isNaN(d)) return '';
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}
function isWorkday(d, holidays) {
  const day = d.getDay();
  if (day === 0 || day === 6) return false;
  return !holidays.has(formatDateISO(d));
}
function nextWorkday(d, holidays) {
  const cur = stripTime(d);
  while (!isWorkday(cur, holidays)) cur.setDate(cur.getDate() + 1);
  return cur;
}
function addWorkdays(start, days, holidays) {
  const cur = nextWorkday(start, holidays);
  let remaining = days;
  while (remaining > 0) {
    cur.setDate(cur.getDate() + 1);
    if (isWorkday(cur, holidays)) remaining--;
  }
  return cur;
}
function findFirstEmptyRow(sheet, col) {
  const last = sheet.getLastRow();
  if (last < 2) return 2;
  const vals = sheet.getRange(2, col, last - 1, 1).getValues().flat();
  for (let i = 0; i < vals.length; i++) if (!vals[i]) return i + 2;
  return last + 1;
}
function appendAudit(ss, actor, id, action, detail) {
  let sh = ss.getSheetByName(CONFIG.SHEETS.AUDIT);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.SHEETS.AUDIT);
    sh.appendRow(['Timestamp', 'Actor', 'Intake_ID', 'Action', 'Detail']);
  }
  sh.appendRow([new Date(), actor, id, action, detail]);
}
function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
