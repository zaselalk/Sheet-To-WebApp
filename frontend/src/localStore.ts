/* Browser-local persistence for converted systems (P4 step 1).
   Systems converted in the browser are stored on-device in IndexedDB —
   schema + all rows — and can be reopened, edited and deleted without a
   server. Nothing leaves the device. */

export type LocalColumn = {
  name: string; label: string; type: string; letter?: string;
  dropdown_values?: string[]; is_calculated?: boolean; formula?: string | null;
  formula_base_row?: number | null; formula_status?: string | null;
  is_pk?: boolean; hidden?: boolean;
};

export type LocalRelationship = {
  from_table: string; from_column: string; to_table: string; to_column: string;
  reason?: string; score?: number;
};

export type LocalTable = {
  table_name: string; sheet_name: string; columns: LocalColumn[];
  relationships?: LocalRelationship[];
};

export type LocalApp = {
  id: string; name: string; source_filename: string;
  created_at: string; updated_at: string;
  tables: LocalTable[];
  rows: Record<string, Record<string, unknown>[]>;
};

const DB_NAME = 'sheet-to-webapp-local';
const STORE = 'apps';
const VERSION = 1;

function openDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE)) db.createObjectStore(STORE, { keyPath: 'id' });
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

function promisify<T>(req: IDBRequest<T>): Promise<T> {
  return new Promise((resolve, reject) => {
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

async function tx<T>(mode: IDBTransactionMode, fn: (store: IDBObjectStore) => IDBRequest<T>): Promise<T> {
  const db = await openDb();
  return new Promise<T>((resolve, reject) => {
    const transaction = db.transaction(STORE, mode);
    const store = transaction.objectStore(STORE);
    let request: IDBRequest<T>;
    try {
      request = fn(store);
    } catch (e) {
      reject(e);
      return;
    }
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
    transaction.oncomplete = () => db.close();
    transaction.onerror = () => db.close();
  });
}

export async function listApps(): Promise<LocalApp[]> {
  const apps = await tx('readonly', (s) => s.getAll() as IDBRequest<LocalApp[]>);
  return (apps || []).sort((a, b) => b.created_at.localeCompare(a.created_at));
}

export async function getApp(id: string): Promise<LocalApp | undefined> {
  return tx('readonly', (s) => s.get(id) as IDBRequest<LocalApp | undefined>);
}

export async function saveApp(app: LocalApp): Promise<void> {
  await tx('readwrite', (s) => s.put(app) as IDBRequest<unknown>);
}

export async function deleteApp(id: string): Promise<void> {
  await tx('readwrite', (s) => s.delete(id) as IDBRequest<unknown>);
}

export function newAppId(): string {
  return `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`;
}
