// Prime Stock — Silent Automatic Google Drive Sync (Folder: 1S8Ikg5B4Kbo6ZWA3UluzIfxjbJ3i2Loh)
import { SYNC_CONFIG_KEY } from './store.js';

export const TARGET_DRIVE_FOLDER_ID = '1S8Ikg5B4Kbo6ZWA3UluzIfxjbJ3i2Loh';

// Paste your deployed Google Apps Script Web App URL here once (never shown in the app UI):
export const DEFAULT_DRIVE_SCRIPT_URL = '';

export function getSyncEndpoint() {
  if (DEFAULT_DRIVE_SCRIPT_URL && DEFAULT_DRIVE_SCRIPT_URL.startsWith('https://script.google.com/')) {
    return DEFAULT_DRIVE_SCRIPT_URL.trim();
  }
  try {
    const params = new URLSearchParams(window.location.search);
    const fromQuery = params.get('sync') || params.get('driveUrl');
    if (fromQuery && fromQuery.startsWith('https://script.google.com/')) {
      localStorage.setItem(SYNC_CONFIG_KEY, JSON.stringify({ scriptUrl: fromQuery.trim() }));
      window.history.replaceState({}, document.title, window.location.pathname);
      return fromQuery.trim();
    }
    const raw = localStorage.getItem(SYNC_CONFIG_KEY);
    const saved = raw ? JSON.parse(raw) : {};
    return saved.scriptUrl || '';
  } catch (_) {
    return '';
  }
}

export async function pullFromDrive(scriptUrl) {
  if (!scriptUrl) return null;
  const sep = scriptUrl.includes('?') ? '&' : '?';
  const res = await fetch(`${scriptUrl}${sep}action=pull`, { method: 'GET' });
  const json = await res.json();
  if (!json || !json.ok) {
    throw new Error(json?.error || 'Auto-pull failed');
  }
  return json;
}

export async function pushToDrive(scriptUrl, state) {
  if (!scriptUrl) return null;
  const res = await fetch(scriptUrl, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify({
      action: 'push',
      folderId: TARGET_DRIVE_FOLDER_ID,
      data: state
    })
  });
  const json = await res.json();
  if (!json || !json.ok) {
    throw new Error(json?.error || 'Auto-push failed');
  }
  return json;
}
