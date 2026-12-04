/**
 * Browser File System Access API + IndexedDB Handle Persistence.
 * Remembers the user's explicitly authorized local Excel workbook handle across workflows
 * and checks queryPermission() before calling requestPermission() so permission is never asked twice.
 */
import { updateAuthorizedWorkbookBytes } from './api';

const DB_NAME = 'excelflow_fs_handles';
const STORE_NAME = 'workbooks';
const ACTIVE_KEY = 'active_excel_workbook';

export function isFileSystemAccessSupported() {
  return typeof window !== 'undefined' && typeof window.showOpenFilePicker === 'function';
}

function openHandleDb() {
  return new Promise((resolve, reject) => {
    const req = window.indexedDB.open(DB_NAME, 1);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME);
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

export async function saveAuthorizedWorkbookHandle(handle) {
  if (!handle || !window.indexedDB) return;
  const db = await openHandleDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readwrite');
    tx.objectStore(STORE_NAME).put(handle, ACTIVE_KEY);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

export async function getSavedWorkbookHandle() {
  if (typeof window === 'undefined' || !window.indexedDB) return null;
  try {
    const db = await openHandleDb();
    return await new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const req = tx.objectStore(STORE_NAME).get(ACTIVE_KEY);
      req.onsuccess = () => resolve(req.result || null);
      req.onerror = () => reject(req.error);
    });
  } catch {
    return null;
  }
}

export async function clearSavedWorkbookHandle() {
  if (typeof window === 'undefined' || !window.indexedDB) return;
  try {
    const db = await openHandleDb();
    await new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      tx.objectStore(STORE_NAME).delete(ACTIVE_KEY);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
  } catch {}
}

/**
 * Checks existing readwrite grant before requesting permission so users are never prompted repeatedly.
 */
export async function ensureWorkbookWritePermission(handle, interactive = true) {
  if (!handle) return false;
  try {
    const opts = { mode: 'readwrite' };
    if (typeof handle.queryPermission === 'function') {
      const state = await handle.queryPermission(opts);
      if (state === 'granted') return true;
      if (!interactive) return false;
    }
    if (interactive && typeof handle.requestPermission === 'function') {
      const next = await handle.requestPermission(opts);
      return next === 'granted';
    }
  } catch {
    return false;
  }
  return false;
}

export async function pickAndAuthorizeLocalWorkbook() {
  if (!isFileSystemAccessSupported()) {
    throw new Error('Browser File System Access API is unavailable here. Use Desktop COM or Download Excel (.xlsx).');
  }
  const [handle] = await window.showOpenFilePicker({
    multiple: false,
    types: [
      {
        description: 'Microsoft Excel Workbook',
        accept: {
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'],
          'application/vnd.ms-excel.sheet.macroEnabled.12': ['.xlsm'],
        },
      },
    ],
  });
  await ensureWorkbookWritePermission(handle, true);
  await saveAuthorizedWorkbookHandle(handle);
  return handle;
}

export async function readFileFromHandle(handle) {
  const ok = await ensureWorkbookWritePermission(handle, false);
  if (!ok) {
    const granted = await ensureWorkbookWritePermission(handle, true);
    if (!granted) {
      throw new Error('Write permission was not granted for the selected Excel file.');
    }
  }
  return handle.getFile();
}

export async function writeBlobToAuthorizedHandle(handle, blobData) {
  const ok = await ensureWorkbookWritePermission(handle, true);
  if (!ok) {
    throw new Error('Write permission is required to save updates into the selected Excel file.');
  }
  const writable = await handle.createWritable();
  await writable.write(blobData);
  await writable.close();
}

/**
 * Automatically updates a previously authorized Browser File System Access workbook handle
 * with backend-processed rows without prompting repeatedly if permission was already granted.
 */
export async function syncRecordsToSavedHandleIfAuthorized(options = {}, interactive = false) {
  const handle = await getSavedWorkbookHandle();
  if (!handle) {
    return { synced: false, hasHandle: false };
  }
  const granted = await ensureWorkbookWritePermission(handle, interactive);
  if (!granted) {
    return { synced: false, hasHandle: true, permissionRequired: true, handleName: handle.name };
  }
  const fileObj = await handle.getFile();
  const { blob, stats } = await updateAuthorizedWorkbookBytes(fileObj, options);
  await writeBlobToAuthorizedHandle(handle, blob);
  return { synced: true, hasHandle: true, handleName: handle.name, stats };
}
