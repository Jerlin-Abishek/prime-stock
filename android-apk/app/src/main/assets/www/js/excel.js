// Prime Stock — Excel (.xlsx) Export & Import (Zero JSON needed!)
import { uid } from './store.js';

export function exportToExcel(state) {
  if (typeof XLSX === 'undefined') {
    throw new Error('Excel engine (SheetJS) is still loading. Check your internet connection and try again.');
  }

  const wb = XLSX.utils.book_new();
  const items = state.items || [];
  const movements = state.movements || [];
  const teamEmails = state.teamEmails || [];

  // 1. All_Stock sheet
  const stockRows = items.map((it) => {
    const parts = it.installedParts || [];
    const partsSummary = parts.map((p) => `${p.name} (${p.serialNumber})`).join(' | ');
    return {
      ID: it.id,
      'Material Name': it.name,
      'Serial Number': it.serialNumber,
      'Size Level': it.sizeLevel || 'Medium Component',
      Category: it.category,
      Zone: it.location,
      'Rack / Bay / Client': it.rack,
      Quantity: it.quantity,
      Status: it.status,
      'Combined Parts Count': parts.length,
      'Combined Parts Summary': partsSummary,
      'Last Updated By': it.lastMovedBy,
      'Updated At': it.updatedAt,
      Notes: it.notes || ''
    };
  });

  const wsStock = XLSX.utils.json_to_sheet(
    stockRows.length
      ? stockRows
      : [
          {
            ID: '',
            'Material Name': '',
            'Serial Number': '',
            'Size Level': '',
            Category: '',
            Zone: '',
            'Rack / Bay / Client': '',
            Quantity: '',
            Status: '',
            'Combined Parts Count': '',
            'Combined Parts Summary': '',
            'Last Updated By': '',
            'Updated At': '',
            Notes: ''
          }
        ]
  );
  wsStock['!cols'] = [
    { wch: 16 }, { wch: 32 }, { wch: 18 }, { wch: 18 }, { wch: 20 },
    { wch: 12 }, { wch: 28 }, { wch: 10 }, { wch: 16 }, { wch: 12 },
    { wch: 42 }, { wch: 16 }, { wch: 18 }, { wch: 36 }
  ];
  XLSX.utils.book_append_sheet(wb, wsStock, 'All_Stock');

  // 2. Combined_Parts_Inside sheet
  const partRows = [];
  items.forEach((it) => {
    (it.installedParts || []).forEach((p) => {
      partRows.push({
        'Part ID': p.id,
        'Parent Item ID': it.id,
        'Parent Name': it.name,
        'Parent Serial': it.serialNumber,
        'Parent Zone': it.location,
        'Parent Rack / Client': it.rack,
        'Part Name': p.name,
        'Part Serial': p.serialNumber,
        'Part Category': p.category,
        'Size Level': p.sizeLevel || 'Small Part',
        Quantity: p.quantity || 1,
        'Installed By': p.installedBy || '',
        'Installed At': p.installedAt || '',
        'Source Zone': p.sourceZone || '',
        'Swap Note': p.swapNote || ''
      });
    });
  });

  const wsParts = XLSX.utils.json_to_sheet(
    partRows.length
      ? partRows
      : [
          {
            'Part ID': '',
            'Parent Item ID': '',
            'Parent Name': 'No combined parts installed yet',
            'Parent Serial': '',
            'Parent Zone': '',
            'Parent Rack / Client': '',
            'Part Name': '',
            'Part Serial': '',
            'Part Category': '',
            'Size Level': '',
            Quantity: '',
            'Installed By': '',
            'Installed At': '',
            'Source Zone': '',
            'Swap Note': ''
          }
        ]
  );
  wsParts['!cols'] = [
    { wch: 14 }, { wch: 16 }, { wch: 30 }, { wch: 18 }, { wch: 12 },
    { wch: 24 }, { wch: 28 }, { wch: 18 }, { wch: 18 }, { wch: 14 },
    { wch: 10 }, { wch: 16 }, { wch: 18 }, { wch: 14 }, { wch: 36 }
  ];
  XLSX.utils.book_append_sheet(wb, wsParts, 'Combined_Parts_Inside');

  // 3. Movement_History sheet
  const histRows = movements.map((m) => ({
    'Log ID': m.id,
    'Date & Time': m.timestamp,
    'Action Type': m.actionType || 'Move',
    'Item Name': m.itemName,
    'Serial Number': m.serialNumber,
    'From Zone': m.fromLocation,
    'From Rack': m.fromRack,
    'To Zone': m.toLocation,
    'To Rack': m.toRack,
    Quantity: m.quantity || 1,
    'Person Name': m.movedBy,
    Notes: m.notes || ''
  }));

  const wsHist = XLSX.utils.json_to_sheet(
    histRows.length
      ? histRows
      : [
          {
            'Log ID': '',
            'Date & Time': '',
            'Action Type': '',
            'Item Name': 'No movements logged yet',
            'Serial Number': '',
            'From Zone': '',
            'From Rack': '',
            'To Zone': '',
            'To Rack': '',
            Quantity: '',
            'Person Name': '',
            Notes: ''
          }
        ]
  );
  wsHist['!cols'] = [
    { wch: 14 }, { wch: 18 }, { wch: 16 }, { wch: 30 }, { wch: 20 },
    { wch: 18 }, { wch: 26 }, { wch: 20 }, { wch: 28 }, { wch: 10 },
    { wch: 16 }, { wch: 44 }
  ];
  XLSX.utils.book_append_sheet(wb, wsHist, 'Movement_History');

  // 4. Summary_Report sheet
  const countZone = (z) => items.filter((i) => i.location === z).length;
  const qtyZone = (z) => items.filter((i) => i.location === z).reduce((s, i) => s + (Number(i.quantity) || 0), 0);
  const readyCount = items.filter((i) => i.status === 'Ready to Ship').length;
  const faultyCount = items.filter((i) => i.status === 'Faulty' || i.status === 'Under Repair').length;
  const combinedTotal = items.reduce((s, i) => s + (i.installedParts ? i.installedParts.length : 0), 0);

  const summaryRows = [
    { Metric: 'Report Generated At', Value: new Date().toLocaleString() },
    { Metric: 'Godown Line Items / Total Qty', Value: `${countZone('Godown')} items (${qtyZone('Godown')} qty)` },
    { Metric: 'Office Line Items / Total Qty', Value: `${countZone('Office')} items (${qtyZone('Office')} qty)` },
    { Metric: 'Ready to Ship Items', Value: `${readyCount} items` },
    { Metric: 'Client Side Line Items / Total Qty', Value: `${countZone('Client')} items (${qtyZone('Client')} qty)` },
    { Metric: 'Faulty / Under Repair Items', Value: `${faultyCount} items` },
    { Metric: 'Combined Parts Installed Inside Units', Value: `${combinedTotal} parts` },
    { Metric: 'Total Movements Logged', Value: `${movements.length} logs` },
    { Metric: 'Shared Team Gmail IDs', Value: teamEmails.join(', ') || 'None added' }
  ];

  const wsSummary = XLSX.utils.json_to_sheet(summaryRows);
  wsSummary['!cols'] = [{ wch: 36 }, { wch: 52 }];
  XLSX.utils.book_append_sheet(wb, wsSummary, 'Summary_Report');

  const today = new Date().toISOString().slice(0, 10);
  const fileName = `Prime_Stock_${today}.xlsx`;

  // If running inside the Prime Stock Android APK, save directly to phone Downloads folder
  if (typeof window !== 'undefined' && window.AndroidBridge && typeof window.AndroidBridge.saveExcelBase64 === 'function') {
    const base64 = XLSX.write(wb, { bookType: 'xlsx', type: 'base64' });
    window.AndroidBridge.saveExcelBase64(base64, fileName);
    return fileName;
  }

  XLSX.writeFile(wb, fileName);
  return fileName;
}

export async function importFromExcel(file) {
  if (typeof XLSX === 'undefined') {
    throw new Error('Excel engine (SheetJS) is not loaded.');
  }

  const buffer = await file.arrayBuffer();
  const wb = XLSX.read(buffer, { type: 'array' });

  const stockSheet = wb.Sheets['All_Stock'] || wb.Sheets[wb.SheetNames[0]];
  if (!stockSheet) {
    throw new Error('Could not find an "All_Stock" sheet in this Excel file.');
  }

  const rawStock = XLSX.utils.sheet_to_json(stockSheet, { defval: '' });
  const rawParts = wb.Sheets['Combined_Parts_Inside']
    ? XLSX.utils.sheet_to_json(wb.Sheets['Combined_Parts_Inside'], { defval: '' })
    : [];
  const rawHist = wb.Sheets['Movement_History']
    ? XLSX.utils.sheet_to_json(wb.Sheets['Movement_History'], { defval: '' })
    : [];
  const rawTeam = wb.Sheets['Team_Members']
    ? XLSX.utils.sheet_to_json(wb.Sheets['Team_Members'], { defval: '' })
    : [];

  // Map combined parts by Parent Item ID or Parent Serial
  const partsByParentId = {};
  const partsByParentSerial = {};
  rawParts.forEach((r) => {
    const partName = String(r['Part Name'] || '').trim();
    const partSerial = String(r['Part Serial'] || '').trim();
    if (!partName || !partSerial) return;
    const partObj = {
      id: String(r['Part ID'] || uid('prt')),
      name: partName,
      serialNumber: partSerial.toUpperCase(),
      category: String(r['Part Category'] || 'Small Parts / Consumables'),
      sizeLevel: String(r['Size Level'] || 'Small Part'),
      quantity: Number(r['Quantity']) || 1,
      installedBy: String(r['Installed By'] || ''),
      installedAt: String(r['Installed At'] || ''),
      sourceZone: String(r['Source Zone'] || 'Godown'),
      swapNote: String(r['Swap Note'] || '')
    };

    const pid = String(r['Parent Item ID'] || '').trim();
    const pser = String(r['Parent Serial'] || '').trim().toUpperCase();
    if (pid) {
      if (!partsByParentId[pid]) partsByParentId[pid] = [];
      partsByParentId[pid].push(partObj);
    } else if (pser) {
      if (!partsByParentSerial[pser]) partsByParentSerial[pser] = [];
      partsByParentSerial[pser].push(partObj);
    }
  });

  const items = rawStock
    .filter((r) => String(r['Material Name'] || '').trim())
    .map((r) => {
      const id = String(r['ID'] || uid('itm')).trim();
      const serial = String(r['Serial Number'] || uid('SN')).trim().toUpperCase();
      return {
        id,
        name: String(r['Material Name'] || '').trim(),
        serialNumber: serial,
        sizeLevel: String(r['Size Level'] || 'Medium Component').trim(),
        category: String(r['Category'] || 'Other').trim(),
        location: String(r['Zone'] || 'Godown').trim(),
        rack: String(r['Rack / Bay / Client'] || 'Main Rack').trim(),
        quantity: Number(r['Quantity']) || 1,
        status: String(r['Status'] || 'Available').trim(),
        lastMovedBy: String(r['Last Updated By'] || 'Imported').trim(),
        updatedAt: String(r['Updated At'] || '').trim(),
        notes: String(r['Notes'] || '').trim(),
        installedParts: partsByParentId[id] || partsByParentSerial[serial] || []
      };
    });

  if (items.length === 0) {
    throw new Error('No valid stock rows found in the Excel file.');
  }

  const movements = rawHist
    .filter((r) => String(r['Item Name'] || '').trim() && String(r['Item Name']) !== 'No movements logged yet')
    .map((r) => ({
      id: String(r['Log ID'] || uid('mov')),
      timestamp: String(r['Date & Time'] || ''),
      actionType: String(r['Action Type'] || 'Move'),
      itemName: String(r['Item Name'] || ''),
      serialNumber: String(r['Serial Number'] || ''),
      fromLocation: String(r['From Zone'] || ''),
      fromRack: String(r['From Rack'] || ''),
      toLocation: String(r['To Zone'] || ''),
      toRack: String(r['To Rack'] || ''),
      quantity: Number(r['Quantity']) || 1,
      movedBy: String(r['Person Name'] || ''),
      notes: String(r['Notes'] || '')
    }));

  const teamEmails = rawTeam
    .map((r) => String(r['Teammate Gmail'] || '').trim().toLowerCase())
    .filter((e) => e.includes('@'));

  return { items, movements, teamEmails: teamEmails.length ? teamEmails : undefined };
}

