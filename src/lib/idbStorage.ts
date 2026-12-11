import { DEFAULT_APP_SETTINGS } from './constants';
import { normalizeLoadedProject } from './projectSerializer';
import type { AppSettings, PhotoProject } from '../types/photobooth';

const DB_NAME = 'photobooth-thns52-db';
const DB_VERSION = 1;
const STORE_PROJECTS = 'projects';
const STORE_META = 'meta';
const SETTINGS_LS_KEY = 'photobooth_thns52_settings_v1';
const ACTIVE_DRAFT_KEY = 'active_draft_id';

function openDatabase(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('INDEXEDDB_UNSUPPORTED'));
      return;
    }
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(STORE_PROJECTS)) {
        const store = db.createObjectStore(STORE_PROJECTS, { keyPath: 'id' });
        store.createIndex('updatedAt', 'updatedAt', { unique: false });
      }
      if (!db.objectStoreNames.contains(STORE_META)) {
        db.createObjectStore(STORE_META, { keyPath: 'key' });
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error ?? new Error('INDEXEDDB_OPEN_FAILED'));
  });
}

function mapStorageError(err: unknown): Error {
  if (err instanceof DOMException && err.name === 'QuotaExceededError') {
    return new Error(
      'Bộ nhớ thiết bị đã đầy (QuotaExceededError). Hãy xóa bớt ảnh cũ trong mục Ảnh của tôi rồi thử lại.'
    );
  }
  if (err instanceof Error) return err;
  return new Error('Không thể truy cập bộ nhớ cục bộ trên thiết bị.');
}

export async function listProjects(): Promise<PhotoProject[]> {
  try {
    const db = await openDatabase();
    return await new Promise<PhotoProject[]>((resolve, reject) => {
      const tx = db.transaction(STORE_PROJECTS, 'readonly');
      const store = tx.objectStore(STORE_PROJECTS);
      const req = store.getAll();
      req.onsuccess = () => {
        const items = (req.result as unknown[])
          .map(normalizeLoadedProject)
          .filter((item): item is PhotoProject => item !== null)
          .sort((a, b) => b.updatedAt - a.updatedAt);
        resolve(items);
      };
      req.onerror = () => reject(mapStorageError(req.error));
      tx.oncomplete = () => db.close();
    });
  } catch (err) {
    throw mapStorageError(err);
  }
}

export async function getProjectById(id: string): Promise<PhotoProject | null> {
  const db = await openDatabase();
  return new Promise<PhotoProject | null>((resolve, reject) => {
    const tx = db.transaction(STORE_PROJECTS, 'readonly');
    const req = tx.objectStore(STORE_PROJECTS).get(id);
    req.onsuccess = () => resolve(normalizeLoadedProject(req.result));
    req.onerror = () => reject(mapStorageError(req.error));
    tx.oncomplete = () => db.close();
  });
}

export async function saveProject(project: PhotoProject): Promise<PhotoProject> {
  try {
    const updated: PhotoProject = {
      ...project,
      updatedAt: Date.now(),
    };
    const db = await openDatabase();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction([STORE_PROJECTS, STORE_META], 'readwrite');
      tx.objectStore(STORE_PROJECTS).put(updated);
      tx.objectStore(STORE_META).put({ key: ACTIVE_DRAFT_KEY, value: updated.id });
      tx.oncomplete = () => {
        db.close();
        resolve();
      };
      tx.onerror = () => reject(mapStorageError(tx.error));
      tx.onabort = () => reject(mapStorageError(tx.error));
    });
    return updated;
  } catch (err) {
    throw mapStorageError(err);
  }
}

export async function getActiveDraftProject(): Promise<PhotoProject | null> {
  try {
    const db = await openDatabase();
    const activeId = await new Promise<string | null>((resolve, reject) => {
      const tx = db.transaction(STORE_META, 'readonly');
      const req = tx.objectStore(STORE_META).get(ACTIVE_DRAFT_KEY);
      req.onsuccess = () => resolve((req.result as { value?: string } | undefined)?.value ?? null);
      req.onerror = () => reject(req.error);
      tx.oncomplete = () => db.close();
    });
    if (!activeId) return null;
    return await getProjectById(activeId);
  } catch {
    return null;
  }
}

export async function setActiveDraftId(id: string | null): Promise<void> {
  try {
    const db = await openDatabase();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_META, 'readwrite');
      if (id) {
        tx.objectStore(STORE_META).put({ key: ACTIVE_DRAFT_KEY, value: id });
      } else {
        tx.objectStore(STORE_META).delete(ACTIVE_DRAFT_KEY);
      }
      tx.oncomplete = () => {
        db.close();
        resolve();
      };
      tx.onerror = () => reject(tx.error);
    });
  } catch {
    // non-fatal
  }
}

export async function deleteProject(id: string): Promise<void> {
  const db = await openDatabase();
  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction([STORE_PROJECTS, STORE_META], 'readwrite');
    tx.objectStore(STORE_PROJECTS).delete(id);
    const metaStore = tx.objectStore(STORE_META);
    const metaReq = metaStore.get(ACTIVE_DRAFT_KEY);
    metaReq.onsuccess = () => {
      if ((metaReq.result as { value?: string } | undefined)?.value === id) {
        metaStore.delete(ACTIVE_DRAFT_KEY);
      }
    };
    tx.oncomplete = () => {
      db.close();
      resolve();
    };
    tx.onerror = () => reject(mapStorageError(tx.error));
  });
}

export async function clearAllProjects(): Promise<void> {
  const db = await openDatabase();
  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction([STORE_PROJECTS, STORE_META], 'readwrite');
    tx.objectStore(STORE_PROJECTS).clear();
    tx.objectStore(STORE_META).delete(ACTIVE_DRAFT_KEY);
    tx.oncomplete = () => {
      db.close();
      resolve();
    };
    tx.onerror = () => reject(mapStorageError(tx.error));
  });
}

export async function estimateStorageUsage(): Promise<{
  usedBytes: number;
  quotaBytes: number;
  projectCount: number;
}> {
  const projects = await listProjects();
  let approxProjectBytes = 0;
  for (const p of projects) {
    approxProjectBytes += JSON.stringify(p).length;
  }
  if (typeof navigator !== 'undefined' && navigator.storage?.estimate) {
    try {
      const est = await navigator.storage.estimate();
      return {
        usedBytes: est.usage ?? approxProjectBytes,
        quotaBytes: est.quota ?? 0,
        projectCount: projects.length,
      };
    } catch {
      // fallback below
    }
  }
  return {
    usedBytes: approxProjectBytes,
    quotaBytes: 0,
    projectCount: projects.length,
  };
}

export function loadAppSettings(): AppSettings {
  try {
    const raw = localStorage.getItem(SETTINGS_LS_KEY);
    if (!raw) return structuredClone(DEFAULT_APP_SETTINGS);
    const parsed = JSON.parse(raw) as Partial<AppSettings>;
    return {
      ...DEFAULT_APP_SETTINGS,
      ...parsed,
      calibration: {
        ...DEFAULT_APP_SETTINGS.calibration,
        ...(parsed.calibration ?? {}),
      },
    };
  } catch {
    return structuredClone(DEFAULT_APP_SETTINGS);
  }
}

export function saveAppSettings(settings: AppSettings): void {
  try {
    localStorage.setItem(SETTINGS_LS_KEY, JSON.stringify(settings));
  } catch {
    // ignore storage restriction
  }
}
