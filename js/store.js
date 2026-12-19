// Prime Stock — Core Inventory & Assembly Store
import { getInitialStockState } from './initialStock.js';

export const STORAGE_KEY = 'prime_stock_v2';
export const SYNC_CONFIG_KEY = 'prime_stock_drive_config_v1';

export const ZONES = ['Godown', 'Office', 'Client'];

export const SIZE_LEVELS = [
  'Big Unit',
  'Medium Component',
  'Small Part'
];

export const CATEGORIES = [
  'Projectors',
  'KU / SPG Boards',
  'Lamps',
  'Filters',
  'Lenses',
  'Speakers & Audio',
  'Automation & Servers',
  'Cables & Rigging',
  'Small Parts / Consumables',
  'Other'
];

export const STATUSES = [
  'Available',
  'Ready to Ship',
  'In Use',
  'Under Repair',
  'Faulty',
  'Shipped',
  'Scrapped / Missing'
];

export function uid(prefix = 'id') {
  return `${prefix}-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}`;
}

export function getNowLocalInput() {
  const d = new Date();
  const pad = (n) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}`;
}

export function formatDisplayDateTime(dtVal) {
  if (!dtVal) return '';
  return String(dtVal).replace('T', ' ').slice(0, 16);
}

export function getDefaultState() {
  return getInitialStockState();
}

function normalizeItem(it) {
  return {
    id: it.id || uid('itm'),
    name: String(it.name || '').trim(),
    serialNumber: String(it.serialNumber || '').trim().toUpperCase(),
    sizeLevel: SIZE_LEVELS.includes(it.sizeLevel) ? it.sizeLevel : 'Medium Component',
    category: it.category || 'Other',
    location: ZONES.includes(it.location) ? it.location : 'Godown',
    rack: String(it.rack || '').trim(),
    quantity: Math.max(0, Number(it.quantity) || 0),
    status: STATUSES.includes(it.status) ? it.status : 'Available',
    lastMovedBy: String(it.lastMovedBy || '').trim(),
    updatedAt: String(it.updatedAt || formatDisplayDateTime(getNowLocalInput())),
    notes: String(it.notes || '').trim(),
    installedParts: Array.isArray(it.installedParts)
      ? it.installedParts.map((p) => ({
          id: p.id || uid('prt'),
          name: String(p.name || '').trim(),
          serialNumber: String(p.serialNumber || '').trim().toUpperCase(),
          category: p.category || 'Small Parts / Consumables',
          sizeLevel: p.sizeLevel || 'Small Part',
          quantity: Math.max(1, Number(p.quantity) || 1),
          installedBy: String(p.installedBy || '').trim(),
          installedAt: String(p.installedAt || ''),
          sourceZone: p.sourceZone || 'Godown',
          swapNote: String(p.swapNote || '').trim()
        }))
      : []
  };
}

class InventoryStore {
  constructor() {
    this.state = getDefaultState();
    this.listeners = [];
    this.load();
  }

  subscribe(fn) {
    this.listeners.push(fn);
  }

  notify() {
    this.save();
    this.listeners.forEach((fn) => fn(this.state));
  }

  load() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && Array.isArray(parsed.items)) {
          this.state = {
            items: parsed.items.map(normalizeItem),
            movements: Array.isArray(parsed.movements) ? parsed.movements : [],
            teamEmails: Array.isArray(parsed.teamEmails) ? parsed.teamEmails : []
          };
          return;
        }
      }
    } catch (_) {
      // Fallback to default
    }
    this.state = getDefaultState();
  }

  save() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(this.state));
    } catch (_) {}
  }

  replaceAll(newData) {
    this.state = {
      items: Array.isArray(newData.items) ? newData.items.map(normalizeItem) : [],
      movements: Array.isArray(newData.movements) ? newData.movements : [],
      teamEmails: Array.isArray(newData.teamEmails) ? newData.teamEmails : this.state.teamEmails
    };
    this.notify();
  }

  resetDemo() {
    this.state = getDefaultState();
    this.notify();
  }

  // Check duplicate serial number across standalone items AND combined parts inside units
  findDuplicateSerial(serial, excludeItemId = null) {
    const target = String(serial || '').trim().toLowerCase();
    if (!target) return null;

    for (const item of this.state.items) {
      if (excludeItemId && item.id === excludeItemId) continue;
      if (item.serialNumber && item.serialNumber.trim().toLowerCase() === target) {
        return { name: item.name, location: item.location, rack: item.rack };
      }
      for (const part of item.installedParts || []) {
        if (part.serialNumber && part.serialNumber.trim().toLowerCase() === target) {
          return {
            name: part.name,
            location: `Combined inside ${item.name}`,
            rack: `${item.serialNumber} (${item.location})`
          };
        }
      }
    }
    return null;
  }

  addItem(payload) {
    const dup = this.findDuplicateSerial(payload.serialNumber);
    if (dup) {
      throw new Error(
        `Serial "${payload.serialNumber.toUpperCase()}" already exists on "${dup.name}" (${dup.location} — ${dup.rack}).`
      );
    }

    const now = formatDisplayDateTime(getNowLocalInput());
    const item = normalizeItem({
      ...payload,
      id: uid('itm'),
      updatedAt: now
    });

    this.state.items.unshift(item);
    this.state.movements.unshift({
      id: uid('mov'),
      timestamp: now,
      actionType: 'Stock Added',
      itemName: item.name,
      serialNumber: item.serialNumber,
      fromLocation: 'New Entry',
      fromRack: '-',
      toLocation: item.location,
      toRack: item.rack,
      quantity: item.quantity,
      movedBy: item.lastMovedBy || 'Stock Holder',
      notes: item.notes || `Added as ${item.sizeLevel} (${item.status})`
    });

    this.notify();
    return item;
  }

  updateItem(itemId, updates) {
    const idx = this.state.items.findIndex((i) => i.id === itemId);
    if (idx === -1) throw new Error('Item not found.');

    const dup = this.findDuplicateSerial(updates.serialNumber, itemId);
    if (dup) {
      throw new Error(
        `Serial "${updates.serialNumber.toUpperCase()}" already exists on "${dup.name}" (${dup.location}).`
      );
    }

    const current = this.state.items[idx];
    const now = formatDisplayDateTime(getNowLocalInput());
    this.state.items[idx] = normalizeItem({
      ...current,
      ...updates,
      id: current.id,
      installedParts: current.installedParts,
      updatedAt: now
    });

    this.notify();
    return this.state.items[idx];
  }

  deleteItem(itemId) {
    const item = this.state.items.find((i) => i.id === itemId);
    if (!item) return;
    this.state.items = this.state.items.filter((i) => i.id !== itemId);
    this.state.movements.unshift({
      id: uid('mov'),
      timestamp: formatDisplayDateTime(getNowLocalInput()),
      actionType: 'Deleted',
      itemName: item.name,
      serialNumber: item.serialNumber,
      fromLocation: item.location,
      fromRack: item.rack,
      toLocation: 'Removed',
      toRack: '-',
      quantity: item.quantity,
      movedBy: 'Stock Holder',
      notes: item.installedParts.length
        ? `Removed unit along with ${item.installedParts.length} combined part(s)`
        : 'Removed from inventory'
    });
    this.notify();
  }

  // Move / Shift item between Godown, Office, Client (supports partial qty for bulk items!)
  moveItem({ itemId, toLocation, toRack, toStatus, moveQty, personName, dateTime, notes }) {
    const item = this.state.items.find((i) => i.id === itemId);
    if (!item) throw new Error('Item not found.');

    const qtyToMove = Math.max(1, Math.min(Number(moveQty) || item.quantity, item.quantity));
    const displayTime = formatDisplayDateTime(dateTime || getNowLocalInput());
    const fromLocation = item.location;
    const fromRack = item.rack;
    const nextStatus =
      toStatus ||
      (toLocation === 'Client'
        ? 'Shipped'
        : item.status === 'Shipped'
          ? 'Available'
          : item.status);

    // Partial move for bulk items (e.g., move 2 out of 12 filters from Godown to Office)
    if (qtyToMove < item.quantity && item.installedParts.length === 0) {
      item.quantity -= qtyToMove;
      item.updatedAt = displayTime;

      const splitSerial = `${item.serialNumber}-${Math.random().toString(36).slice(2, 5).toUpperCase()}`;
      const movedCopy = normalizeItem({
        ...item,
        id: uid('itm'),
        serialNumber: splitSerial,
        location: toLocation,
        rack: toRack,
        quantity: qtyToMove,
        status: nextStatus,
        lastMovedBy: personName,
        updatedAt: displayTime,
        notes: notes || item.notes,
        installedParts: []
      });
      this.state.items.unshift(movedCopy);

      this.state.movements.unshift({
        id: uid('mov'),
        timestamp: displayTime,
        actionType: toLocation === 'Client' ? 'Ship to Client' : 'Partial Shift',
        itemName: item.name,
        serialNumber: `${item.serialNumber} -> ${splitSerial}`,
        fromLocation,
        fromRack,
        toLocation,
        toRack,
        quantity: qtyToMove,
        movedBy: personName,
        notes: notes || `Moved ${qtyToMove} of ${qtyToMove + item.quantity} units`
      });
    } else {
      // Full move — if it has installedParts, they automatically move together as ONE combined product!
      item.location = toLocation;
      item.rack = toRack;
      item.status = nextStatus;
      item.lastMovedBy = personName;
      item.updatedAt = displayTime;
      if (notes) item.notes = notes;

      const partsSummary = item.installedParts.length
        ? ` [Includes ${item.installedParts.length} combined part(s): ${item.installedParts
            .map((p) => `${p.name} (${p.serialNumber})`)
            .join(', ')}]`
        : '';

      this.state.movements.unshift({
        id: uid('mov'),
        timestamp: displayTime,
        actionType: toLocation === 'Client' ? 'Ship to Client' : 'Zone Shift',
        itemName: item.name,
        serialNumber: item.serialNumber,
        fromLocation,
        fromRack,
        toLocation,
        toRack,
        quantity: item.quantity,
        movedBy: personName,
        notes: `${notes || 'Moved'}${partsSummary}`.trim()
      });
    }

    this.notify();
  }

  /**
   * Smart Combine / Replace Part inside a Main Unit (e.g., Cinema Projector)
   * Handles BOTH:
   * - faultyMode = 'none': No faulty part present (direct install / missing old part)
   * - faultyMode = 'existing_installed': Remove a currently tracked installed part as Faulty
   * - faultyMode = 'new_factory_faulty': Register an original untracked faulty part taken out of the projector
   */
  combineOrReplacePart({
    parentId,
    spareItemId,
    personName,
    dateTime,
    faultyMode, // 'none' | 'existing_installed' | 'new_factory_faulty'
    existingInstalledPartId,
    oldFaultyName,
    oldFaultySerial,
    oldFaultyCategory,
    oldFaultyZone,
    oldFaultyRack,
    oldFaultyStatus,
    notes
  }) {
    const parent = this.state.items.find((i) => i.id === parentId);
    const spare = this.state.items.find((i) => i.id === spareItemId);
    if (!parent) throw new Error('Parent unit not found.');
    if (!spare) throw new Error('Selected replacement part not found in stock.');
    if (parent.id === spare.id) throw new Error('Cannot combine an item into itself.');

    const displayTime = formatDisplayDateTime(dateTime || getNowLocalInput());
    let swapSummary = 'Direct install (No faulty part returned)';

    // Step 1: Handle Old Faulty Part if present
    if (faultyMode === 'existing_installed' && existingInstalledPartId) {
      const partIdx = parent.installedParts.findIndex((p) => p.id === existingInstalledPartId);
      if (partIdx === -1) throw new Error('Selected installed part to replace was not found.');

      const removedPart = parent.installedParts.splice(partIdx, 1)[0];
      const returnZone = oldFaultyZone || 'Godown';
      const returnRack = oldFaultyRack || `${returnZone} Faulty Rack`;
      const returnStatus = oldFaultyStatus || 'Faulty';

      this.state.items.unshift(
        normalizeItem({
          id: uid('itm'),
          name: removedPart.name,
          serialNumber: removedPart.serialNumber,
          sizeLevel: removedPart.sizeLevel || 'Small Part',
          category: removedPart.category || 'Small Parts / Consumables',
          location: returnZone,
          rack: returnRack,
          quantity: removedPart.quantity || 1,
          status: returnStatus,
          lastMovedBy: personName,
          updatedAt: displayTime,
          notes: `Removed (${returnStatus}) from ${parent.name} (${parent.serialNumber}). ${notes || ''}`.trim(),
          installedParts: []
        })
      );

      this.state.movements.unshift({
        id: uid('mov'),
        timestamp: displayTime,
        actionType: 'Faulty Removed',
        itemName: removedPart.name,
        serialNumber: removedPart.serialNumber,
        fromLocation: `Inside ${parent.location} Unit`,
        fromRack: `${parent.name} (${parent.serialNumber})`,
        toLocation: returnZone,
        toRack: returnRack,
        quantity: removedPart.quantity || 1,
        movedBy: personName,
        notes: `Marked ${returnStatus} & replaced with ${spare.name} (${spare.serialNumber})`
      });

      swapSummary = `Replaced faulty ${removedPart.name} (${removedPart.serialNumber}) -> ${returnZone}`;
    } else if (faultyMode === 'new_factory_faulty') {
      const fName = String(oldFaultyName || '').trim();
      const fSerial = String(oldFaultySerial || '').trim().toUpperCase();
      if (!fName || !fSerial) {
        throw new Error('Please enter the Old Faulty Part Name and Serial Number.');
      }
      const dup = this.findDuplicateSerial(fSerial);
      if (dup) {
        throw new Error(`Faulty part serial "${fSerial}" already exists on "${dup.name}" (${dup.location}).`);
      }

      const returnZone = oldFaultyZone || 'Godown';
      const returnRack = oldFaultyRack || `${returnZone} Faulty Rack`;
      const returnStatus = oldFaultyStatus || 'Faulty';

      this.state.items.unshift(
        normalizeItem({
          id: uid('itm'),
          name: fName,
          serialNumber: fSerial,
          sizeLevel: 'Small Part',
          category: oldFaultyCategory || spare.category,
          location: returnZone,
          rack: returnRack,
          quantity: 1,
          status: returnStatus,
          lastMovedBy: personName,
          updatedAt: displayTime,
          notes: `Original faulty part removed from ${parent.name} (${parent.serialNumber}). ${notes || ''}`.trim(),
          installedParts: []
        })
      );

      this.state.movements.unshift({
        id: uid('mov'),
        timestamp: displayTime,
        actionType: 'Faulty Removed',
        itemName: fName,
        serialNumber: fSerial,
        fromLocation: `Inside ${parent.location} Unit`,
        fromRack: `${parent.name} (${parent.serialNumber})`,
        toLocation: returnZone,
        toRack: returnRack,
        quantity: 1,
        movedBy: personName,
        notes: `Original faulty part logged as ${returnStatus} & replaced by ${spare.name} (${spare.serialNumber})`
      });

      swapSummary = `Replaced original faulty ${fName} (${fSerial}) -> ${returnZone}`;
    } else if (notes) {
      swapSummary = `No faulty part returned — ${notes}`;
    }

    // Step 2: Take 1 unit of the good spare from Godown/Office loose stock and absorb into Parent Unit
    const spareSourceZone = spare.location;
    const spareSourceRack = spare.rack;
    let installedSerial = spare.serialNumber;

    if (spare.quantity > 1) {
      spare.quantity -= 1;
      spare.updatedAt = displayTime;
      installedSerial = `${spare.serialNumber}-U${Date.now().toString().slice(-3)}`;
    } else {
      this.state.items = this.state.items.filter((i) => i.id !== spare.id);
    }

    parent.installedParts.push({
      id: uid('prt'),
      name: spare.name,
      serialNumber: installedSerial,
      category: spare.category,
      sizeLevel: spare.sizeLevel || 'Small Part',
      quantity: 1,
      installedBy: personName,
      installedAt: displayTime,
      sourceZone: spareSourceZone,
      swapNote: swapSummary
    });

    parent.lastMovedBy = personName;
    parent.updatedAt = displayTime;

    const routeNote =
      spareSourceZone !== parent.location
        ? `Moved ${spareSourceZone} -> ${parent.location} and fixed inside unit. ${swapSummary}`
        : `Fixed inside unit in ${parent.location}. ${swapSummary}`;

    this.state.movements.unshift({
      id: uid('mov'),
      timestamp: displayTime,
      actionType: faultyMode === 'none' ? 'Combine Part' : 'Replace / Swap',
      itemName: spare.name,
      serialNumber: installedSerial,
      fromLocation: spareSourceZone,
      fromRack: spareSourceRack,
      toLocation: `Combined in ${parent.location} Unit`,
      toRack: `${parent.name} (${parent.serialNumber})`,
      quantity: 1,
      movedBy: personName,
      notes: routeNote
    });

    this.notify();
  }

  // Detach an installed part back to Godown or Office loose stock
  detachPart({ parentId, partId, toZone, toRack, status, personName, dateTime, notes }) {
    const parent = this.state.items.find((i) => i.id === parentId);
    if (!parent) throw new Error('Parent unit not found.');
    const idx = parent.installedParts.findIndex((p) => p.id === partId);
    if (idx === -1) throw new Error('Part not found inside this unit.');

    const part = parent.installedParts.splice(idx, 1)[0];
    const displayTime = formatDisplayDateTime(dateTime || getNowLocalInput());

    this.state.items.unshift(
      normalizeItem({
        id: uid('itm'),
        name: part.name,
        serialNumber: part.serialNumber,
        sizeLevel: part.sizeLevel || 'Small Part',
        category: part.category || 'Small Parts / Consumables',
        location: toZone,
        rack: toRack,
        quantity: part.quantity || 1,
        status: status || 'Faulty',
        lastMovedBy: personName,
        updatedAt: displayTime,
        notes: notes || `Detached from ${parent.name} (${parent.serialNumber})`,
        installedParts: []
      })
    );

    parent.lastMovedBy = personName;
    parent.updatedAt = displayTime;

    this.state.movements.unshift({
      id: uid('mov'),
      timestamp: displayTime,
      actionType: 'Part Detached',
      itemName: part.name,
      serialNumber: part.serialNumber,
      fromLocation: `Inside ${parent.location} Unit`,
      fromRack: `${parent.name} (${parent.serialNumber})`,
      toLocation: toZone,
      toRack: toRack,
      quantity: part.quantity || 1,
      movedBy: personName,
      notes: `Returned to loose stock as ${status}. ${notes || ''}`.trim()
    });

    this.notify();
  }

  addTeamEmail(email) {
    const clean = String(email || '').trim().toLowerCase();
    if (!clean || !clean.includes('@')) throw new Error('Enter a valid Gmail / email address.');
    if (this.state.teamEmails.includes(clean)) throw new Error('This email is already in the team list.');
    this.state.teamEmails.push(clean);
    this.notify();
  }

  removeTeamEmail(email) {
    this.state.teamEmails = this.state.teamEmails.filter((e) => e !== email);
    this.notify();
  }
}

export const store = new InventoryStore();

