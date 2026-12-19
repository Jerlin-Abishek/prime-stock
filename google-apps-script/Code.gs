/**
 * Prime Stock — Automatic Google Drive Sync & Live Excel (.xlsx) Saver
 * Target Google Drive Folder ID: 1S8Ikg5B4Kbo6ZWA3UluzIfxjbJ3i2Loh
 *
 * ONE-TIME DEPLOY (1 Minute):
 * 1. Create a Google Sheet inside your Drive folder (or anywhere in your Drive).
 * 2. Open Extensions -> Apps Script, replace Code.gs with this file, and Save.
 * 3. Click Deploy -> New deployment -> Web app:
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. Copy the Web App URL (https://script.google.com/macros/s/.../exec)
 *    and paste it into DEFAULT_DRIVE_SCRIPT_URL in js/driveSync.js.
 */

const TARGET_FOLDER_ID = '1S8Ikg5B4Kbo6ZWA3UluzIfxjbJ3i2Loh';
const EXCEL_FILENAME = 'Prime_Stock_Live.xlsx';

const SHEET_STOCK = 'All_Stock';
const SHEET_PARTS = 'Combined_Parts_Inside';
const SHEET_HISTORY = 'Movement_History';
const SHEET_TEAM = 'Team_Members';

function ensureSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const configs = [
    {
      name: SHEET_STOCK,
      headers: [
        'ID', 'Material Name', 'Serial Number', 'Size Level', 'Category',
        'Zone', 'Rack / Bay / Client', 'Quantity', 'Status',
        'Combined Parts Count', 'Combined Parts Summary', 'Last Updated By',
        'Updated At', 'Notes'
      ]
    },
    {
      name: SHEET_PARTS,
      headers: [
        'Part ID', 'Parent Item ID', 'Parent Name', 'Parent Serial',
        'Parent Zone', 'Parent Rack / Client', 'Part Name', 'Part Serial',
        'Part Category', 'Size Level', 'Quantity', 'Installed By',
        'Installed At', 'Source Zone', 'Swap Note'
      ]
    },
    {
      name: SHEET_HISTORY,
      headers: [
        'Log ID', 'Date & Time', 'Action Type', 'Item Name', 'Serial Number',
        'From Zone', 'From Rack', 'To Zone', 'To Rack', 'Quantity',
        'Person Name', 'Notes'
      ]
    },
    {
      name: SHEET_TEAM,
      headers: ['Teammate Gmail', 'Role', 'Added At']
    }
  ];

  configs.forEach(function (cfg) {
    let sh = ss.getSheetByName(cfg.name);
    if (!sh) sh = ss.insertSheet(cfg.name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, cfg.headers.length).setValues([cfg.headers]);
      sh.getRange(1, 1, 1, cfg.headers.length)
        .setFontWeight('bold')
        .setBackground('#0f172a')
        .setFontColor('#ffffff');
      sh.setFrozenRows(1);
    }
  });

  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1 && defaultSheet.getLastRow() === 0) {
    ss.deleteSheet(defaultSheet);
  }

  return ss;
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const ss = ensureSheets_();
    const data = readAllData_(ss);
    return jsonResponse_({
      ok: true,
      syncedAt: new Date().toISOString(),
      data: data
    });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    const ss = ensureSheets_();
    const payload = JSON.parse((e && e.postData && e.postData.contents) ? e.postData.contents : '{}');

    if (payload.data) {
      writeAllData_(ss, payload.data);
      const emails = Array.isArray(payload.data.teamEmails) ? payload.data.teamEmails : [];
      shareWithTeam_(ss.getId(), emails);
      updateLiveExcelInFolder_(ss, emails);
    }

    return jsonResponse_({
      ok: true,
      syncedAt: new Date().toISOString()
    });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  }
}

function readAllData_(ss) {
  const stockSheet = ss.getSheetByName(SHEET_STOCK);
  const partsSheet = ss.getSheetByName(SHEET_PARTS);
  const historySheet = ss.getSheetByName(SHEET_HISTORY);
  const teamSheet = ss.getSheetByName(SHEET_TEAM);

  const partsByParent = {};
  const partRows = partsSheet.getLastRow() > 1
    ? partsSheet.getRange(2, 1, partsSheet.getLastRow() - 1, 15).getValues()
    : [];

  partRows.forEach(function (r) {
    if (!r[0] || !r[1]) return;
    const parentId = String(r[1]);
    if (!partsByParent[parentId]) partsByParent[parentId] = [];
    partsByParent[parentId].push({
      id: String(r[0]),
      name: String(r[6] || ''),
      serialNumber: String(r[7] || ''),
      category: String(r[8] || 'Small Parts / Consumables'),
      sizeLevel: String(r[9] || 'Small Part'),
      quantity: Number(r[10]) || 1,
      installedBy: String(r[11] || ''),
      installedAt: String(r[12] || ''),
      sourceZone: String(r[13] || 'Godown'),
      swapNote: String(r[14] || '')
    });
  });

  const stockRows = stockSheet.getLastRow() > 1
    ? stockSheet.getRange(2, 1, stockSheet.getLastRow() - 1, 14).getValues()
    : [];

  const items = stockRows
    .filter(function (r) { return r[0] && r[1]; })
    .map(function (r) {
      const id = String(r[0]);
      return {
        id: id,
        name: String(r[1] || ''),
        serialNumber: String(r[2] || ''),
        sizeLevel: String(r[3] || 'Medium Component'),
        category: String(r[4] || 'Other'),
        location: String(r[5] || 'Godown'),
        rack: String(r[6] || ''),
        quantity: Number(r[7]) || 0,
        status: String(r[8] || 'Available'),
        lastMovedBy: String(r[11] || ''),
        updatedAt: String(r[12] || ''),
        notes: String(r[13] || ''),
        installedParts: partsByParent[id] || []
      };
    });

  const histRows = historySheet.getLastRow() > 1
    ? historySheet.getRange(2, 1, historySheet.getLastRow() - 1, 12).getValues()
    : [];

  const movements = histRows
    .filter(function (r) { return r[0]; })
    .map(function (r) {
      return {
        id: String(r[0]),
        timestamp: String(r[1] || ''),
        actionType: String(r[2] || 'Move'),
        itemName: String(r[3] || ''),
        serialNumber: String(r[4] || ''),
        fromLocation: String(r[5] || ''),
        fromRack: String(r[6] || ''),
        toLocation: String(r[7] || ''),
        toRack: String(r[8] || ''),
        quantity: Number(r[9]) || 1,
        movedBy: String(r[10] || ''),
        notes: String(r[11] || '')
      };
    });

  const teamRows = teamSheet.getLastRow() > 1
    ? teamSheet.getRange(2, 1, teamSheet.getLastRow() - 1, 3).getValues()
    : [];

  const teamEmails = teamRows
    .map(function (r) { return String(r[0] || '').trim().toLowerCase(); })
    .filter(function (e) { return e.indexOf('@') > 0; });

  return { items: items, movements: movements, teamEmails: teamEmails };
}

function writeAllData_(ss, data) {
  const stockSheet = ss.getSheetByName(SHEET_STOCK);
  const partsSheet = ss.getSheetByName(SHEET_PARTS);
  const historySheet = ss.getSheetByName(SHEET_HISTORY);
  const teamSheet = ss.getSheetByName(SHEET_TEAM);

  const items = Array.isArray(data.items) ? data.items : [];
  const movements = Array.isArray(data.movements) ? data.movements : [];
  const teamEmails = Array.isArray(data.teamEmails) ? data.teamEmails : [];

  clearDataRows_(stockSheet);
  const stockValues = [];
  const partValues = [];

  items.forEach(function (it) {
    const parts = Array.isArray(it.installedParts) ? it.installedParts : [];
    const summary = parts.map(function (p) {
      return p.name + (p.serialNumber ? ' (' + p.serialNumber + ')' : '');
    }).join(' | ');

    stockValues.push([
      it.id || '',
      it.name || '',
      it.serialNumber || '',
      it.sizeLevel || 'Medium Component',
      it.category || 'Other',
      it.location || 'Godown',
      it.rack || '',
      Number(it.quantity) || 0,
      it.status || 'Available',
      parts.length,
      summary,
      it.lastMovedBy || '',
      it.updatedAt || '',
      it.notes || ''
    ]);

    parts.forEach(function (p) {
      partValues.push([
        p.id || '',
        it.id || '',
        it.name || '',
        it.serialNumber || '',
        it.location || '',
        it.rack || '',
        p.name || '',
        p.serialNumber || '',
        p.category || '',
        p.sizeLevel || 'Small Part',
        Number(p.quantity) || 1,
        p.installedBy || '',
        p.installedAt || '',
        p.sourceZone || '',
        p.swapNote || ''
      ]);
    });
  });

  if (stockValues.length > 0) {
    stockSheet.getRange(2, 1, stockValues.length, 14).setValues(stockValues);
  }

  clearDataRows_(partsSheet);
  if (partValues.length > 0) {
    partsSheet.getRange(2, 1, partValues.length, 15).setValues(partValues);
  }

  clearDataRows_(historySheet);
  const histValues = movements.map(function (m) {
    return [
      m.id || '',
      m.timestamp || '',
      m.actionType || 'Move',
      m.itemName || '',
      m.serialNumber || '',
      m.fromLocation || '',
      m.fromRack || '',
      m.toLocation || '',
      m.toRack || '',
      Number(m.quantity) || 1,
      m.movedBy || '',
      m.notes || ''
    ];
  });
  if (histValues.length > 0) {
    historySheet.getRange(2, 1, histValues.length, 12).setValues(histValues);
  }

  clearDataRows_(teamSheet);
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd-MM-yyyy HH:mm');
  const teamValues = teamEmails.map(function (email) {
    return [email, 'Editor', nowStr];
  });
  if (teamValues.length > 0) {
    teamSheet.getRange(2, 1, teamValues.length, 3).setValues(teamValues);
  }

  SpreadsheetApp.flush();
}

function clearDataRows_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, sheet.getMaxColumns()).clearContent();
  }
}

function shareWithTeam_(sheetId, emails) {
  if (!emails || !emails.length) return;
  try {
    const sheetFile = DriveApp.getFileById(sheetId);
    const folder = DriveApp.getFolderById(TARGET_FOLDER_ID);
    const sheetEditors = sheetFile.getEditors().map(function (u) { return u.getEmail().toLowerCase(); });
    const folderEditors = folder.getEditors().map(function (u) { return u.getEmail().toLowerCase(); });

    emails.forEach(function (email) {
      const clean = String(email || '').trim().toLowerCase();
      if (!clean || clean.indexOf('@') < 1) return;
      try {
        if (sheetEditors.indexOf(clean) === -1) sheetFile.addEditor(clean);
      } catch (ignore) {}
      try {
        if (folderEditors.indexOf(clean) === -1) folder.addEditor(clean);
      } catch (ignore) {}
    });
  } catch (ignore) {}
}

function updateLiveExcelInFolder_(ss, emails) {
  try {
    const folder = DriveApp.getFolderById(TARGET_FOLDER_ID);
    const exportUrl = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx';
    const response = UrlFetchApp.fetch(exportUrl, {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }
    });
    const blob = response.getBlob().setName(EXCEL_FILENAME);

    // Replace existing live Excel file in the target Drive folder so no duplicates pile up
    const existing = folder.getFilesByName(EXCEL_FILENAME);
    while (existing.hasNext()) {
      existing.next().setTrashed(true);
    }

    const savedFile = folder.createFile(blob);
    if (emails && emails.length) {
      emails.forEach(function (email) {
        const clean = String(email || '').trim().toLowerCase();
        if (clean && clean.indexOf('@') > 0) {
          try { savedFile.addEditor(clean); } catch (ignore) {}
        }
      });
    }
  } catch (ignore) {}
}
