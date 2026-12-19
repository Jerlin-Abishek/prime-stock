/**
 * Prime Stock — Free Google Drive & Google Sheets Sync Script
 * ===========================================================
 * HOW TO SETUP (3 Minutes):
 * 1. Create a new Google Sheet in your Google Drive (name it: "Prime Stock Inventory").
 * 2. Share that Google Sheet with your teammates' Gmail addresses (Editor access).
 * 3. In the Google Sheet menu, click: Extensions -> Apps Script.
 * 4. Delete any existing code in Code.gs and paste THIS entire file.
 * 5. Click Save (Ctrl+S), then click Deploy -> New deployment.
 * 6. Select Type: "Web app"
 *    - Execute as: "Me"
 *    - Who has access: "Anyone" (or "Anyone with Google account")
 * 7. Click Deploy, Authorize permissions, and copy the Web App URL.
 * 8. Paste that Web App URL inside Prime Stock -> "Team & Google Drive".
 *
 * That's it! All teammates can now sync live and save/download Excel (.xlsx) in Google Drive.
 */

const SHEET_STOCK = 'All_Stock';
const SHEET_PARTS = 'Combined_Parts_Inside';
const SHEET_HISTORY = 'Movement_History';
const SHEET_TEAM = 'Team_Members';
const BACKUP_FOLDER_NAME = 'Prime_Stock_Excel_Backups';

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
    if (!sh) {
      sh = ss.insertSheet(cfg.name);
    }
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, cfg.headers.length).setValues([cfg.headers]);
      sh.getRange(1, 1, 1, cfg.headers.length)
        .setFontWeight('bold')
        .setBackground('#4f46e5')
        .setFontColor('#ffffff');
      sh.setFrozenRows(1);
    }
  });

  // Remove default empty "Sheet1" if other sheets exist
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
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'pull';

    if (action === 'excelUrl') {
      return jsonResponse_({
        ok: true,
        sheetUrl: ss.getUrl(),
        excelDownloadUrl: 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx'
      });
    }

    const data = readAllData_(ss);
    return jsonResponse_({
      ok: true,
      sheetUrl: ss.getUrl(),
      excelDownloadUrl: 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx',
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
    const action = payload.action || 'push';

    if (action === 'push' || action === 'saveExcelBackup') {
      if (payload.data) {
        writeAllData_(ss, payload.data);
        if (Array.isArray(payload.data.teamEmails) && payload.data.teamEmails.length > 0) {
          shareFileWithTeam_(ss.getId(), payload.data.teamEmails);
        }
      }
    }

    if (action === 'saveExcelBackup') {
      const backupInfo = saveExcelSnapshotToDrive_(ss, (payload.data && payload.data.teamEmails) || []);
      return jsonResponse_({
        ok: true,
        action: 'saveExcelBackup',
        sheetUrl: ss.getUrl(),
        excelDownloadUrl: 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx',
        backupFileUrl: backupInfo.url,
        backupFileName: backupInfo.name,
        folderUrl: backupInfo.folderUrl,
        syncedAt: new Date().toISOString()
      });
    }

    return jsonResponse_({
      ok: true,
      action: 'push',
      sheetUrl: ss.getUrl(),
      excelDownloadUrl: 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx',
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

  // 1. Write All_Stock
  clearDataRows_(stockSheet);
  const stockValues = [];
  const partValues = [];

  items.forEach(function (it) {
    const parts = Array.isArray(it.installedParts) ? it.installedParts : [];
    const summary = parts.map(function (p) {
      return p.name + ' (' + p.serialNumber + ')';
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

  // 2. Write Combined_Parts_Inside
  clearDataRows_(partsSheet);
  if (partValues.length > 0) {
    partsSheet.getRange(2, 1, partValues.length, 15).setValues(partValues);
  }

  // 3. Write Movement_History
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

  // 4. Write Team_Members
  clearDataRows_(teamSheet);
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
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

function shareFileWithTeam_(fileId, emails) {
  try {
    const file = DriveApp.getFileById(fileId);
    const existingEditors = file.getEditors().map(function (u) {
      return u.getEmail().toLowerCase();
    });
    emails.forEach(function (email) {
      const clean = String(email || '').trim().toLowerCase();
      if (clean && clean.indexOf('@') > 0 && existingEditors.indexOf(clean) === -1) {
        try {
          file.addEditor(clean);
        } catch (ignore) {}
      }
    });
  } catch (ignore) {}
}

function saveExcelSnapshotToDrive_(ss, teamEmails) {
  const folders = DriveApp.getFoldersByName(BACKUP_FOLDER_NAME);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(BACKUP_FOLDER_NAME);

  // Share backup folder with team Gmails
  if (Array.isArray(teamEmails) && teamEmails.length > 0) {
    teamEmails.forEach(function (email) {
      const clean = String(email || '').trim().toLowerCase();
      if (clean && clean.indexOf('@') > 0) {
        try {
          folder.addEditor(clean);
        } catch (ignore) {}
      }
    });
  }

  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd_HH-mm');
  const fileName = 'Prime_Stock_' + stamp + '.xlsx';
  const exportUrl = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx';
  const response = UrlFetchApp.fetch(exportUrl, {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }
  });
  const blob = response.getBlob().setName(fileName);
  const file = folder.createFile(blob);

  return {
    name: fileName,
    url: file.getUrl(),
    folderUrl: folder.getUrl()
  };
}

