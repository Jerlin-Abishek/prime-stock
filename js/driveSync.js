// Prime Stock — Google Drive & Google Sheets Live Team Sync
import { SYNC_CONFIG_KEY } from './store.js';

export function loadDriveConfig() {
  try {
    // Also check URL parameter ?driveUrl=... so teammates can connect via a shared link!
    const params = new URLSearchParams(window.location.search);
    const urlFromQuery = params.get('driveUrl');
    const raw = localStorage.getItem(SYNC_CONFIG_KEY);
    const saved = raw ? JSON.parse(raw) : {};

    if (urlFromQuery && urlFromQuery.startsWith('https://script.google.com/')) {
      const merged = {
        scriptUrl: urlFromQuery.trim(),
        autoSync: saved.autoSync !== false,
        sheetUrl: saved.sheetUrl || '',
        excelDownloadUrl: saved.excelDownloadUrl || '',
        lastSyncedAt: saved.lastSyncedAt || ''
      };
      localStorage.setItem(SYNC_CONFIG_KEY, JSON.stringify(merged));
      // Clean URL bar without reloading
      window.history.replaceState({}, document.title, window.location.pathname);
      return merged;
    }

    return {
      scriptUrl: saved.scriptUrl || '',
      autoSync: saved.autoSync !== false,
      sheetUrl: saved.sheetUrl || '',
      excelDownloadUrl: saved.excelDownloadUrl || '',
      lastSyncedAt: saved.lastSyncedAt || ''
    };
  } catch (_) {
    return { scriptUrl: '', autoSync: true, sheetUrl: '', excelDownloadUrl: '', lastSyncedAt: '' };
  }
}

export function saveDriveConfig(config) {
  try {
    localStorage.setItem(SYNC_CONFIG_KEY, JSON.stringify(config));
  } catch (_) {}
}

export async function pullFromDrive(scriptUrl) {
  if (!scriptUrl) throw new Error('Google Drive Apps Script URL is not connected yet.');
  const sep = scriptUrl.includes('?') ? '&' : '?';
  const res = await fetch(`${scriptUrl}${sep}action=pull`, { method: 'GET' });
  const json = await res.json();
  if (!json || !json.ok) {
    throw new Error(json?.error || 'Failed to pull from Google Drive.');
  }
  return json;
}

export async function pushToDrive(scriptUrl, state) {
  if (!scriptUrl) throw new Error('Google Drive Apps Script URL is not connected yet.');
  const res = await fetch(scriptUrl, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify({ action: 'push', data: state })
  });
  const json = await res.json();
  if (!json || !json.ok) {
    throw new Error(json?.error || 'Failed to push to Google Drive.');
  }
  return json;
}

export async function saveExcelBackupToDrive(scriptUrl, state) {
  if (!scriptUrl) throw new Error('Google Drive Apps Script URL is not connected yet.');
  const res = await fetch(scriptUrl, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify({ action: 'saveExcelBackup', data: state })
  });
  const json = await res.json();
  if (!json || !json.ok) {
    throw new Error(json?.error || 'Failed to save Excel (.xlsx) backup to Google Drive.');
  }
  return json;
}

export function buildTeamShareLink(scriptUrl) {
  const base = `${window.location.origin}${window.location.pathname}`;
  return `${base}?driveUrl=${encodeURIComponent(scriptUrl)}`;
}

