// Prime Stock — Minimal UX Controller, PWA & Drive Sync
import { store, getNowLocalInput } from './store.js';
import { exportToExcel } from './excel.js';
import {
  loadDriveConfig,
  saveDriveConfig,
  pullFromDrive,
  pushToDrive,
  saveExcelBackupToDrive,
  buildTeamShareLink
} from './driveSync.js';

let activeTab = 'All';
let driveConfig = loadDriveConfig();
let autoSyncTimer = null;
let toastTimer = null;
let pendingConfirmFn = null;
let deferredInstallPrompt = null;

function esc(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function showToast(msg, duration = 3000) {
  const banner = document.getElementById('toastBanner');
  document.getElementById('toastText').textContent = msg;
  banner.classList.remove('hidden');
  if (toastTimer) clearTimeout(toastTimer);
  toastTimer = setTimeout(() => banner.classList.add('hidden'), duration);
}

function openConfirm(title, message, onConfirm, okLabel = 'Confirm') {
  document.getElementById('confirmTitle').textContent = title;
  document.getElementById('confirmMessage').textContent = message;
  document.getElementById('confirmOkBtn').textContent = okLabel;
  pendingConfirmFn = onConfirm;
  document.getElementById('confirmModal').classList.remove('hidden');
}

function closeConfirm() {
  document.getElementById('confirmModal').classList.add('hidden');
  pendingConfirmFn = null;
}

function statusDotColor(status) {
  switch (status) {
    case 'Available':
      return 'bg-emerald-500';
    case 'Ready to Ship':
      return 'bg-teal-500';
    case 'Faulty':
      return 'bg-rose-500';
    case 'Under Repair':
      return 'bg-amber-500';
    case 'Shipped':
      return 'bg-indigo-500';
    default:
      return 'bg-slate-400';
  }
}

// ==================== PWA ====================
function initPWA() {
  if ('serviceWorker' in navigator && (location.protocol === 'https:' || location.hostname === 'localhost' || location.hostname === '127.0.0.1')) {
    navigator.serviceWorker.register('./sw.js').catch(() => {});
  }
  const installBtn = document.getElementById('installAppBtn');
  window.addEventListener('beforeinstallprompt', (e) => {
    e.preventDefault();
    deferredInstallPrompt = e;
    installBtn.classList.remove('hidden');
  });
  installBtn.addEventListener('click', async () => {
    if (!deferredInstallPrompt) return;
    deferredInstallPrompt.prompt();
    const { outcome } = await deferredInstallPrompt.userChoice;
    if (outcome === 'accepted') {
      showToast('App installed!');
      installBtn.classList.add('hidden');
    }
    deferredInstallPrompt = null;
  });
}

// ==================== RENDER ====================
function renderStats() {
  const { items } = store.state;
  document.getElementById('statGodown').textContent = items.filter((i) => i.location === 'Godown').length;
  document.getElementById('statOffice').textContent = items.filter((i) => i.location === 'Office').length;
  document.getElementById('statReady').textContent = items.filter((i) => i.status === 'Ready to Ship').length;
  document.getElementById('statClient').textContent = items.filter((i) => i.location === 'Client').length;
}

function updateTabStyles() {
  document.querySelectorAll('#zoneTabs .tab-btn').forEach((btn) => {
    const active = btn.dataset.tab === activeTab;
    btn.classList.toggle('pill-active', active);
    btn.classList.toggle('pill-inactive', !active);
  });

  const isHistory = activeTab === 'History';
  document.getElementById('inventoryContainer').classList.toggle('hidden', isHistory);
  document.getElementById('historyContainer').classList.toggle('hidden', !isHistory);
  document.getElementById('sizeFilter').classList.toggle('hidden', isHistory);

  document.querySelectorAll('.mobile-nav-btn').forEach((b) => {
    const active = (isHistory && b.dataset.mobileNav === 'history') || (!isHistory && b.dataset.mobileNav === 'stock');
    b.classList.toggle('mobile-nav-active', active);
    b.classList.toggle('mobile-nav-inactive', !active);
  });
}

function renderInventory() {
  const container = document.getElementById('inventoryContainer');
  const query = document.getElementById('searchInput').value.trim().toLowerCase();
  const sizeFilter = document.getElementById('sizeFilter').value;

  const filtered = store.state.items.filter((item) => {
    if (activeTab === 'Godown' && item.location !== 'Godown') return false;
    if (activeTab === 'Office' && item.location !== 'Office') return false;
    if (activeTab === 'Client' && item.location !== 'Client') return false;
    if (activeTab === 'ReadyToShip' && item.status !== 'Ready to Ship') return false;
    if (activeTab === 'Faulty' && item.status !== 'Faulty' && item.status !== 'Under Repair') return false;
    if (sizeFilter !== 'All' && item.sizeLevel !== sizeFilter) return false;

    if (query) {
      const partText = (item.installedParts || []).map((p) => `${p.name} ${p.serialNumber}`).join(' ');
      const hay = `${item.name} ${item.serialNumber} ${item.category} ${item.location} ${item.rack} ${item.status} ${item.notes} ${partText}`.toLowerCase();
      if (!hay.includes(query)) return false;
    }
    return true;
  });

  if (filtered.length === 0) {
    container.innerHTML = `<div class="py-14 text-center text-sm text-slate-400">No items found</div>`;
    return;
  }

  container.innerHTML = filtered
    .map((item) => {
      const parts = item.installedParts || [];
      const zoneLabel = item.location === 'Client' ? 'Client' : item.location;

      const combinedLine = parts.length
        ? `<div class="mt-2 flex flex-wrap items-center gap-1.5">
            <span class="text-[11px] font-medium text-indigo-600">Inside (${parts.length}):</span>
            ${parts
              .map(
                (p) =>
                  `<span class="px-2 py-0.5 rounded-md bg-slate-100 text-[11px] text-slate-700">${esc(p.name)} <span class="font-mono text-[10px] text-slate-500">${esc(p.serialNumber)}</span></span>`
              )
              .join('')}
          </div>`
        : '';

      return `
        <div class="px-4 py-3.5 hover:bg-slate-50/70 transition flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div class="min-w-0 flex-1">
            <div class="flex flex-wrap items-center gap-2">
              <span class="w-2 h-2 rounded-full shrink-0 ${statusDotColor(item.status)}" title="${esc(item.status)}"></span>
              <span class="text-sm font-semibold text-slate-900 truncate">${esc(item.name)}</span>
              ${item.serialNumber ? `<span class="font-mono text-[11px] text-slate-500">${esc(item.serialNumber)}</span>` : ''}
              ${item.quantity > 1 ? `<span class="px-1.5 py-0.5 rounded bg-slate-100 text-[11px] font-semibold text-slate-700 tabular-nums">&times;${item.quantity}</span>` : ''}
            </div>
            <div class="mt-1 flex flex-wrap items-center gap-x-2 gap-y-0.5 text-xs text-slate-500 pl-4">
              <span class="font-medium text-slate-700">${esc(zoneLabel)}</span>
              <span>&middot;</span>
              <span>${esc(item.rack)}</span>
              <span>&middot;</span>
              <span>${esc(item.status)}</span>
              ${item.category ? `<span>&middot;</span><span>${esc(item.category)}</span>` : ''}
              <span>&middot;</span>
              <span class="tabular-nums">${esc(item.lastMovedBy || 'Karthik')} (${esc(item.updatedAt || '19-12-2026')})</span>
            </div>
            ${combinedLine ? `<div class="pl-4">${combinedLine}</div>` : ''}
          </div>

          <div class="flex items-center gap-1.5 pl-4 sm:pl-0 shrink-0">
            <button type="button" data-action="combine" data-id="${esc(item.id)}" class="px-2.5 py-1.5 rounded-lg text-xs font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 transition cursor-pointer">
              Combine${parts.length ? ` (${parts.length})` : ''}
            </button>
            <button type="button" data-action="move" data-id="${esc(item.id)}" class="px-2.5 py-1.5 rounded-lg text-xs font-medium text-slate-700 border border-slate-200 hover:bg-slate-50 transition cursor-pointer">
              Move
            </button>
            <button type="button" data-action="edit" data-id="${esc(item.id)}" class="px-2 py-1.5 rounded-lg text-xs font-medium text-slate-400 hover:text-slate-800 hover:bg-slate-100 transition cursor-pointer" title="Edit / Delete">
              Edit
            </button>
          </div>
        </div>`;
    })
    .join('');
}

function renderHistory() {
  const container = document.getElementById('historyContainer');
  const query = document.getElementById('searchInput').value.trim().toLowerCase();

  const list = store.state.movements.filter((m) => {
    if (!query) return true;
    return `${m.timestamp} ${m.actionType} ${m.itemName} ${m.serialNumber} ${m.fromLocation} ${m.toLocation} ${m.toRack} ${m.movedBy} ${m.notes}`
      .toLowerCase()
      .includes(query);
  });

  if (list.length === 0) {
    container.innerHTML = `<div class="py-14 text-center text-sm text-slate-400">No history yet</div>`;
    return;
  }

  container.innerHTML = list
    .map(
      (m) => `
      <div class="px-4 py-3 flex flex-col sm:flex-row sm:items-center justify-between gap-1.5">
        <div class="min-w-0">
          <div class="flex flex-wrap items-center gap-2 text-xs sm:text-sm">
            <span class="font-semibold text-slate-900">${esc(m.itemName)}</span>
            <span class="font-mono text-[11px] text-slate-500">${esc(m.serialNumber)}</span>
            <span class="px-1.5 py-0.5 rounded bg-slate-100 text-[10px] font-medium text-slate-600">${esc(m.actionType)}</span>
          </div>
          <div class="text-xs text-slate-500 mt-0.5">
            ${esc(m.fromLocation)} &rarr; <span class="text-slate-800 font-medium">${esc(m.toLocation)}</span> (${esc(m.toRack)})
            ${m.notes ? ` &middot; ${esc(m.notes)}` : ''}
          </div>
        </div>
        <div class="text-[11px] text-slate-400 shrink-0 tabular-nums sm:text-right">
          ${esc(m.movedBy)} &middot; ${esc(m.timestamp)}
        </div>
      </div>`
    )
    .join('');
}

function renderDriveStatus() {
  const dot = document.getElementById('driveStatusDot');
  const linksBox = document.getElementById('driveLinksBox');
  const sheetLink = document.getElementById('openGoogleSheetLink');
  const excelLink = document.getElementById('directDriveExcelLink');
  const syncedLabel = document.getElementById('lastSyncedLabel');

  if (driveConfig.scriptUrl) {
    dot.className = 'w-2 h-2 rounded-full bg-emerald-500';
    dot.title = 'Google Drive Connected';
  } else {
    dot.className = 'w-2 h-2 rounded-full bg-slate-300';
    dot.title = 'Local Mode';
  }

  if (driveConfig.sheetUrl || driveConfig.excelDownloadUrl) {
    linksBox.classList.remove('hidden');
    sheetLink.href = driveConfig.sheetUrl || '#';
    sheetLink.classList.toggle('hidden', !driveConfig.sheetUrl);
    excelLink.href = driveConfig.excelDownloadUrl || '#';
    excelLink.classList.toggle('hidden', !driveConfig.excelDownloadUrl);
    syncedLabel.textContent = driveConfig.lastSyncedAt ? `Synced ${driveConfig.lastSyncedAt}` : '';
  } else {
    linksBox.classList.add('hidden');
  }
}

function renderTeamEmails() {
  const list = document.getElementById('teamEmailList');
  if (!store.state.teamEmails.length) {
    list.innerHTML = `<span class="text-xs text-slate-400">No teammates added</span>`;
    return;
  }
  list.innerHTML = store.state.teamEmails
    .map(
      (email) => `
      <span class="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full bg-slate-100 text-xs text-slate-700">
        ${esc(email)}
        <button type="button" data-remove-email="${esc(email)}" class="text-slate-400 hover:text-rose-600 cursor-pointer">&times;</button>
      </span>`
    )
    .join('');
}

function renderAll() {
  renderStats();
  updateTabStyles();
  renderInventory();
  renderHistory();
  renderDriveStatus();
  renderTeamEmails();
}

// ==================== AUTO-SYNC ====================
function scheduleAutoSync() {
  if (!driveConfig.scriptUrl || !driveConfig.autoSync) return;
  if (autoSyncTimer) clearTimeout(autoSyncTimer);
  autoSyncTimer = setTimeout(async () => {
    try {
      const res = await pushToDrive(driveConfig.scriptUrl, store.state);
      driveConfig.sheetUrl = res.sheetUrl || driveConfig.sheetUrl;
      driveConfig.excelDownloadUrl = res.excelDownloadUrl || driveConfig.excelDownloadUrl;
      driveConfig.lastSyncedAt = new Date().toLocaleTimeString();
      saveDriveConfig(driveConfig);
      renderDriveStatus();
    } catch (_) {}
  }, 1200);
}

// ==================== MODALS ====================
function openAddModal() {
  document.getElementById('addFormError').classList.add('hidden');
  document.getElementById('addModal').classList.remove('hidden');
  document.getElementById('addName').focus();
}

function openCombineModal(parentId) {
  const parent = store.state.items.find((i) => i.id === parentId);
  if (!parent) return;

  document.getElementById('combineParentId').value = parent.id;
  document.getElementById('combineParentSubtitle').textContent = `${parent.name} (${parent.serialNumber}) · ${parent.location}`;
  document.getElementById('combineError').classList.add('hidden');
  document.getElementById('combineDateTime').value = getNowLocalInput();
  document.getElementById('combineNotes').value = '';
  document.getElementById('oldFaultyName').value = '';
  document.getElementById('oldFaultySerial').value = '';

  const installedEl = document.getElementById('installedPartsContainer');
  const parts = parent.installedParts || [];
  installedEl.innerHTML =
    parts.length === 0
      ? `<div class="text-xs text-slate-400">No parts fixed inside yet.</div>`
      : parts
          .map(
            (p) => `
          <div class="px-3 py-2 rounded-xl bg-slate-50 border border-slate-200/80 flex items-center justify-between gap-2">
            <div class="min-w-0 text-xs">
              <span class="font-semibold text-slate-800">${esc(p.name)}</span>
              <span class="font-mono text-slate-500 ml-1">${esc(p.serialNumber)}</span>
            </div>
            <button type="button" data-detach-parent="${esc(parent.id)}" data-detach-part="${esc(p.id)}" class="text-xs font-medium text-amber-700 hover:underline shrink-0 cursor-pointer">Remove</button>
          </div>`
          )
          .join('');

  const spares = store.state.items.filter(
    (i) =>
      i.id !== parent.id &&
      (i.location === 'Godown' || i.location === 'Office') &&
      i.quantity > 0 &&
      i.status !== 'Faulty' &&
      i.status !== 'Scrapped / Missing'
  );

  const spareSelect = document.getElementById('combineSpareSelect');
  spareSelect.innerHTML =
    spares.length === 0
      ? `<option value="">No available spares in Godown / Office</option>`
      : `<option value="">Select spare part...</option>` +
        spares
          .map(
            (s) => `<option value="${esc(s.id)}">[${esc(s.location)}] ${esc(s.name)} (${esc(s.serialNumber)}) ×${s.quantity}</option>`
          )
          .join('');

  const existingCard = document.getElementById('existingInstalledRadioCard');
  const existingSelect = document.getElementById('faultyExistingPartSelect');
  if (parts.length > 0) {
    existingCard.classList.remove('opacity-40', 'pointer-events-none');
    existingSelect.innerHTML = parts.map((p) => `<option value="${esc(p.id)}">${esc(p.name)} (${esc(p.serialNumber)})</option>`).join('');
  } else {
    existingCard.classList.add('opacity-40', 'pointer-events-none');
    existingSelect.innerHTML = '';
  }

  document.querySelector('input[name="faultyMode"][value="none"]').checked = true;
  updateFaultyPanels();
  document.getElementById('combineModal').classList.remove('hidden');
}

function updateFaultyPanels() {
  const mode = document.querySelector('input[name="faultyMode"]:checked')?.value || 'none';
  document.getElementById('faultyExistingPanel').classList.toggle('hidden', mode !== 'existing_installed');
  document.getElementById('faultyNewPanel').classList.toggle('hidden', mode !== 'new_factory_faulty');
  document.getElementById('faultyDestinationPanel').classList.toggle('hidden', mode === 'none');
}

function openDetachModal(parentId, partId) {
  const parent = store.state.items.find((i) => i.id === parentId);
  const part = parent?.installedParts?.find((p) => p.id === partId);
  if (!parent || !part) return;
  document.getElementById('detachParentId').value = parentId;
  document.getElementById('detachPartId').value = partId;
  document.getElementById('detachPartSubtitle').textContent = `${part.name} (${part.serialNumber}) from ${parent.name}`;
  document.getElementById('detachDateTime').value = getNowLocalInput();
  document.getElementById('detachModal').classList.remove('hidden');
}

function openMoveModal(itemId) {
  const item = store.state.items.find((i) => i.id === itemId);
  if (!item) return;
  document.getElementById('moveItemId').value = item.id;
  document.getElementById('moveSubtitle').textContent = `${item.name} (${item.serialNumber}) · Currently in ${item.location}`;
  const nextZone = item.location === 'Godown' ? 'Office' : item.location === 'Office' ? 'Client' : 'Office';
  document.getElementById('moveToZone').value = nextZone;
  document.getElementById('moveToStatus').value = nextZone === 'Client' ? 'Shipped' : 'Available';
  document.getElementById('moveToRack').value = '';
  document.getElementById('moveQty').value = item.quantity;
  document.getElementById('moveQty').max = item.quantity;
  document.getElementById('moveQtyWrapper').classList.toggle('hidden', item.quantity <= 1 || item.installedParts.length > 0);
  document.getElementById('moveDateTime').value = getNowLocalInput();
  document.getElementById('moveNotes').value = '';

  const notice = document.getElementById('moveCombinedNotice');
  if (item.installedParts.length > 0) {
    notice.classList.remove('hidden');
    notice.textContent = `Moves together with ${item.installedParts.length} installed part(s) as 1 product.`;
  } else {
    notice.classList.add('hidden');
  }
  document.getElementById('moveModal').classList.remove('hidden');
}

function openEditModal(itemId) {
  const item = store.state.items.find((i) => i.id === itemId);
  if (!item) return;
  document.getElementById('editError').classList.add('hidden');
  document.getElementById('editItemId').value = item.id;
  document.getElementById('editName').value = item.name;
  document.getElementById('editSerial').value = item.serialNumber;
  document.getElementById('editSizeLevel').value = item.sizeLevel;
  document.getElementById('editCategory').value = item.category;
  document.getElementById('editStatus').value = item.status;
  document.getElementById('editRack').value = item.rack;
  document.getElementById('editQty').value = item.quantity;
  document.getElementById('editNotes').value = item.notes || '';
  document.getElementById('editModal').classList.remove('hidden');
}

function openDriveModal() {
  document.getElementById('driveScriptUrlInput').value = driveConfig.scriptUrl || '';
  document.getElementById('autoSyncToggle').checked = driveConfig.autoSync !== false;
  renderDriveStatus();
  renderTeamEmails();
  document.getElementById('driveModal').classList.remove('hidden');
}

// ==================== EVENTS ====================
function bindEvents() {
  document.querySelectorAll('#zoneTabs .tab-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      activeTab = btn.dataset.tab;
      renderAll();
    });
  });

  document.querySelectorAll('[data-quick-tab]').forEach((card) => {
    card.addEventListener('click', () => {
      activeTab = card.dataset.quickTab;
      renderAll();
    });
  });

  document.getElementById('searchInput').addEventListener('input', () => {
    renderInventory();
    renderHistory();
  });
  document.getElementById('sizeFilter').addEventListener('change', renderInventory);

  // Add Modal
  document.getElementById('openAddModalBtn').addEventListener('click', openAddModal);
  document.getElementById('closeAddModalBtn').addEventListener('click', () => document.getElementById('addModal').classList.add('hidden'));
  document.getElementById('cancelAddModalBtn').addEventListener('click', () => document.getElementById('addModal').classList.add('hidden'));

  document.getElementById('addItemForm').addEventListener('submit', (e) => {
    e.preventDefault();
    const errEl = document.getElementById('addFormError');
    errEl.classList.add('hidden');
    try {
      store.addItem({
        name: document.getElementById('addName').value,
        serialNumber: document.getElementById('addSerial').value,
        sizeLevel: document.getElementById('addSizeLevel').value,
        category: document.getElementById('addCategory').value,
        location: document.getElementById('addZone').value,
        rack: document.getElementById('addRack').value,
        quantity: Number(document.getElementById('addQty').value) || 1,
        status: document.getElementById('addStatus').value,
        lastMovedBy: document.getElementById('addPerson').value,
        notes: document.getElementById('addNotes').value
      });
      e.target.reset();
      document.getElementById('addQty').value = 1;
      document.getElementById('addModal').classList.add('hidden');
      showToast('Added to stock');
    } catch (err) {
      errEl.textContent = err.message;
      errEl.classList.remove('hidden');
    }
  });

  // Row Actions
  document.getElementById('inventoryContainer').addEventListener('click', (e) => {
    const btn = e.target.closest('button[data-action]');
    if (!btn) return;
    const { action, id } = btn.dataset;
    if (action === 'combine') openCombineModal(id);
    if (action === 'move') openMoveModal(id);
    if (action === 'edit') openEditModal(id);
  });

  // Combine / Replace
  document.getElementById('closeCombineModalBtn').addEventListener('click', () => document.getElementById('combineModal').classList.add('hidden'));
  document.getElementById('cancelCombineBtn').addEventListener('click', () => document.getElementById('combineModal').classList.add('hidden'));
  document.querySelectorAll('input[name="faultyMode"]').forEach((r) => r.addEventListener('change', updateFaultyPanels));
  document.getElementById('oldFaultyZone').addEventListener('change', (e) => {
    document.getElementById('oldFaultyRack').value = `${e.target.value} Faulty Rack`;
  });

  document.getElementById('installedPartsContainer').addEventListener('click', (e) => {
    const btn = e.target.closest('button[data-detach-part]');
    if (btn) openDetachModal(btn.dataset.detachParent, btn.dataset.detachPart);
  });

  document.getElementById('combinePartForm').addEventListener('submit', (e) => {
    e.preventDefault();
    const errEl = document.getElementById('combineError');
    errEl.classList.add('hidden');
    try {
      const parentId = document.getElementById('combineParentId').value;
      const spareItemId = document.getElementById('combineSpareSelect').value;
      if (!spareItemId) throw new Error('Select a spare part first.');
      store.combineOrReplacePart({
        parentId,
        spareItemId,
        personName: document.getElementById('combinePerson').value,
        dateTime: document.getElementById('combineDateTime').value,
        faultyMode: document.querySelector('input[name="faultyMode"]:checked')?.value || 'none',
        existingInstalledPartId: document.getElementById('faultyExistingPartSelect').value,
        oldFaultyName: document.getElementById('oldFaultyName').value,
        oldFaultySerial: document.getElementById('oldFaultySerial').value,
        oldFaultyZone: document.getElementById('oldFaultyZone').value,
        oldFaultyRack: document.getElementById('oldFaultyRack').value,
        oldFaultyStatus: document.getElementById('oldFaultyStatus').value,
        notes: document.getElementById('combineNotes').value
      });
      openCombineModal(parentId);
      showToast('Part combined into unit');
    } catch (err) {
      errEl.textContent = err.message;
      errEl.classList.remove('hidden');
    }
  });

  // Detach
  document.getElementById('cancelDetachBtn').addEventListener('click', () => document.getElementById('detachModal').classList.add('hidden'));
  document.getElementById('detachZone').addEventListener('change', (e) => {
    document.getElementById('detachRack').value = `${e.target.value} Faulty Rack`;
  });
  document.getElementById('detachForm').addEventListener('submit', (e) => {
    e.preventDefault();
    try {
      const parentId = document.getElementById('detachParentId').value;
      store.detachPart({
        parentId,
        partId: document.getElementById('detachPartId').value,
        toZone: document.getElementById('detachZone').value,
        toRack: document.getElementById('detachRack').value,
        status: document.getElementById('detachStatus').value,
        personName: document.getElementById('detachPerson').value,
        dateTime: document.getElementById('detachDateTime').value
      });
      document.getElementById('detachModal').classList.add('hidden');
      openCombineModal(parentId);
      showToast('Part returned to loose stock');
    } catch (err) {
      showToast(err.message);
    }
  });

  // Move
  document.getElementById('closeMoveModalBtn').addEventListener('click', () => document.getElementById('moveModal').classList.add('hidden'));
  document.getElementById('cancelMoveBtn').addEventListener('click', () => document.getElementById('moveModal').classList.add('hidden'));
  document.getElementById('moveToZone').addEventListener('change', (e) => {
    if (e.target.value === 'Client') document.getElementById('moveToStatus').value = 'Shipped';
  });
  document.getElementById('moveForm').addEventListener('submit', (e) => {
    e.preventDefault();
    try {
      store.moveItem({
        itemId: document.getElementById('moveItemId').value,
        toLocation: document.getElementById('moveToZone').value,
        toStatus: document.getElementById('moveToStatus').value,
        toRack: document.getElementById('moveToRack').value,
        moveQty: Number(document.getElementById('moveQty').value) || 1,
        personName: document.getElementById('movePerson').value,
        dateTime: document.getElementById('moveDateTime').value,
        notes: document.getElementById('moveNotes').value
      });
      document.getElementById('moveModal').classList.add('hidden');
      showToast('Item moved');
    } catch (err) {
      showToast(err.message);
    }
  });

  // Edit & Delete
  document.getElementById('closeEditModalBtn').addEventListener('click', () => document.getElementById('editModal').classList.add('hidden'));
  document.getElementById('cancelEditBtn').addEventListener('click', () => document.getElementById('editModal').classList.add('hidden'));
  document.getElementById('editForm').addEventListener('submit', (e) => {
    e.preventDefault();
    const errEl = document.getElementById('editError');
    errEl.classList.add('hidden');
    try {
      store.updateItem(document.getElementById('editItemId').value, {
        name: document.getElementById('editName').value,
        serialNumber: document.getElementById('editSerial').value,
        sizeLevel: document.getElementById('editSizeLevel').value,
        category: document.getElementById('editCategory').value,
        status: document.getElementById('editStatus').value,
        rack: document.getElementById('editRack').value,
        quantity: Number(document.getElementById('editQty').value) || 0,
        notes: document.getElementById('editNotes').value
      });
      document.getElementById('editModal').classList.add('hidden');
      showToast('Saved');
    } catch (err) {
      errEl.textContent = err.message;
      errEl.classList.remove('hidden');
    }
  });

  document.getElementById('deleteFromEditBtn').addEventListener('click', () => {
    const id = document.getElementById('editItemId').value;
    const item = store.state.items.find((i) => i.id === id);
    if (!item) return;
    openConfirm(
      'Delete Item?',
      `Remove "${item.name}" (${item.serialNumber}) from inventory?`,
      () => {
        store.deleteItem(id);
        document.getElementById('editModal').classList.add('hidden');
        showToast('Deleted');
      },
      'Delete'
    );
  });

  // Excel (.xlsx)
  const doExport = () => {
    try {
      const file = exportToExcel(store.state);
      showToast(`Downloaded ${file}`);
    } catch (err) {
      showToast(err.message);
    }
  };
  document.getElementById('exportExcelBtn').addEventListener('click', doExport);
  document.getElementById('modalExportExcelBtn').addEventListener('click', doExport);

  // Drive & Team
  document.getElementById('openDriveModalBtn').addEventListener('click', openDriveModal);
  document.getElementById('closeDriveModalBtn').addEventListener('click', () => document.getElementById('driveModal').classList.add('hidden'));

  document.getElementById('addTeamEmailForm').addEventListener('submit', (e) => {
    e.preventDefault();
    try {
      store.addTeamEmail(document.getElementById('teamEmailInput').value);
      document.getElementById('teamEmailInput').value = '';
      showToast('Gmail added');
    } catch (err) {
      showToast(err.message);
    }
  });

  document.getElementById('teamEmailList').addEventListener('click', (e) => {
    const btn = e.target.closest('button[data-remove-email]');
    if (btn) store.removeTeamEmail(btn.dataset.removeEmail);
  });

  document.getElementById('saveDriveUrlBtn').addEventListener('click', async () => {
    const url = document.getElementById('driveScriptUrlInput').value.trim();
    driveConfig.scriptUrl = url;
    driveConfig.autoSync = document.getElementById('autoSyncToggle').checked;
    saveDriveConfig(driveConfig);
    renderDriveStatus();
    if (!url) return showToast('Disconnected');
    showToast('Connecting...');
    try {
      const res = await pushToDrive(url, store.state);
      driveConfig.sheetUrl = res.sheetUrl || '';
      driveConfig.excelDownloadUrl = res.excelDownloadUrl || '';
      driveConfig.lastSyncedAt = new Date().toLocaleTimeString();
      saveDriveConfig(driveConfig);
      renderDriveStatus();
      showToast('Connected to Google Drive');
    } catch (err) {
      showToast(err.message);
    }
  });

  document.getElementById('autoSyncToggle').addEventListener('change', (e) => {
    driveConfig.autoSync = e.target.checked;
    saveDriveConfig(driveConfig);
  });

  document.getElementById('syncPullBtn').addEventListener('click', async () => {
    if (!driveConfig.scriptUrl) return showToast('Connect Drive URL first');
    try {
      const res = await pullFromDrive(driveConfig.scriptUrl);
      if (res.data?.items?.length) store.replaceAll(res.data);
      driveConfig.sheetUrl = res.sheetUrl || driveConfig.sheetUrl;
      driveConfig.excelDownloadUrl = res.excelDownloadUrl || driveConfig.excelDownloadUrl;
      driveConfig.lastSyncedAt = new Date().toLocaleTimeString();
      saveDriveConfig(driveConfig);
      renderDriveStatus();
      showToast('Pulled latest stock');
    } catch (err) {
      showToast(err.message);
    }
  });

  document.getElementById('syncPushBtn').addEventListener('click', async () => {
    if (!driveConfig.scriptUrl) return showToast('Connect Drive URL first');
    try {
      const res = await pushToDrive(driveConfig.scriptUrl, store.state);
      driveConfig.sheetUrl = res.sheetUrl || driveConfig.sheetUrl;
      driveConfig.excelDownloadUrl = res.excelDownloadUrl || driveConfig.excelDownloadUrl;
      driveConfig.lastSyncedAt = new Date().toLocaleTimeString();
      saveDriveConfig(driveConfig);
      renderDriveStatus();
      showToast('Synced to Google Drive');
    } catch (err) {
      showToast(err.message);
    }
  });

  document.getElementById('saveExcelToDriveBtn').addEventListener('click', async () => {
    if (!driveConfig.scriptUrl) return showToast('Connect Drive URL first');
    showToast('Saving .xlsx to Drive...');
    try {
      const res = await saveExcelBackupToDrive(driveConfig.scriptUrl, store.state);
      driveConfig.lastSyncedAt = new Date().toLocaleTimeString();
      saveDriveConfig(driveConfig);
      renderDriveStatus();
      showToast(`Saved ${res.backupFileName || '.xlsx'} to Drive`);
    } catch (err) {
      showToast(err.message);
    }
  });

  document.getElementById('copyTeamLinkBtn').addEventListener('click', async () => {
    if (!driveConfig.scriptUrl) return showToast('Connect Drive URL first');
    const link = buildTeamShareLink(driveConfig.scriptUrl);
    try {
      await navigator.clipboard.writeText(link);
      showToast('Team link copied');
    } catch (_) {
      prompt('Copy team link:', link);
    }
  });

  // Mobile Nav
  document.querySelectorAll('.mobile-nav-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      const target = btn.dataset.mobileNav;
      if (target === 'stock') {
        if (activeTab === 'History') activeTab = 'All';
        renderAll();
      } else if (target === 'add') {
        openAddModal();
      } else if (target === 'history') {
        activeTab = 'History';
        renderAll();
      } else if (target === 'drive') {
        openDriveModal();
      }
    });
  });

  // Confirm & Reset
  document.getElementById('confirmCancelBtn').addEventListener('click', closeConfirm);
  document.getElementById('confirmOkBtn').addEventListener('click', () => {
    if (pendingConfirmFn) pendingConfirmFn();
    closeConfirm();
  });
  document.getElementById('resetDemoBtn').addEventListener('click', () => {
    openConfirm(
      'Reset Stock List?',
      'Reload your original Workin Spares & Faulty inventory list (19-12-2026)?',
      () => {
        store.resetDemo();
        document.getElementById('driveModal').classList.add('hidden');
        showToast('Original stock list restored');
      },
      'Reset'
    );
  });
}

// ==================== BOOT ====================
store.subscribe(() => {
  renderAll();
  scheduleAutoSync();
});

initPWA();
bindEvents();
renderAll();

if (driveConfig.scriptUrl) {
  pullFromDrive(driveConfig.scriptUrl)
    .then((res) => {
      if (res.data?.items?.length) store.replaceAll(res.data);
      driveConfig.sheetUrl = res.sheetUrl || driveConfig.sheetUrl;
      driveConfig.excelDownloadUrl = res.excelDownloadUrl || driveConfig.excelDownloadUrl;
      driveConfig.lastSyncedAt = new Date().toLocaleTimeString();
      saveDriveConfig(driveConfig);
      renderDriveStatus();
    })
    .catch(() => {});
}
