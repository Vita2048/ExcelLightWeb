import type { SearchLook } from '../../application/search-commands';
import { isFontFamily } from '../../core/formats/appearance';
import type { RulerUnitsPreference, SheetViewMode } from '../../core/page-setup';

const databaseName = 'excellight-workspace';
const databaseVersion = 2;
const preferencesKey = 'user';
const recoveryKeyPrefix = 'recovery:';
export const workspaceRecentLimit = 10;
export const defaultRecentWorkbooksLimit = 15;
export type EnterDirection = 'down' | 'right' | 'up' | 'left';
const recoveryLimit = 32;
const leaseDurationMs = 20_000;
const leaseOwnerKey = 'excellight-workspace-lease-owner';
const suspendedLeaseOwnerKey = 'excellight-workspace-lease-suspended-owner';
const leaseChannelName = 'excellight-workspace-leases';

export interface PersistedView {
  readonly zoom: number;
  readonly headings: boolean;
  readonly gridlines: boolean;
  readonly formulaBar: boolean;
  readonly showFormulas: boolean;
}

export interface LocalWorkspacePreferences {
  readonly schemaVersion: 2;
  readonly id: typeof preferencesKey;
  readonly nativeCalculation: 'automatic' | 'automaticNoTable' | 'manual';
  readonly pythonCalculation: 'automatic' | 'manual';
  readonly view: PersistedView;
  readonly searchHistory: { readonly find: readonly string[]; readonly replace: readonly string[] };
  readonly searchLook: SearchLook;
  readonly recentFunctions?: readonly string[];
  readonly userName?: string;
  readonly customSortLists?: readonly (readonly string[])[];
  readonly backgroundErrorChecking?: boolean;
  readonly errorIndicatorColor?: string;
  readonly defaultFontFamily?: string;
  readonly defaultFontSize?: number;
  readonly defaultSheetView?: SheetViewMode;
  readonly defaultSheetCount?: number;
  readonly moveAfterEnter?: boolean;
  readonly enterDirection?: EnterDirection;
  readonly autoDecimalEnabled?: boolean;
  readonly autoDecimalPlaces?: number;
  readonly recentWorkbooksLimit?: number;
  readonly rulerUnits?: RulerUnitsPreference;
  readonly useSystemSeparators?: boolean;
  readonly decimalSeparator?: string;
  readonly thousandsSeparator?: string;
}

export interface WorkspaceFileHandle {
  readonly name: string;
  getFile(): Promise<File>;
  createWritable(options?: { readonly keepExistingData?: boolean }): Promise<WorkspaceWritableFile>;
  queryPermission?(descriptor: { readonly mode: 'readwrite' }): Promise<PermissionState>;
  requestPermission?(descriptor: { readonly mode: 'readwrite' }): Promise<PermissionState>;
}

export interface WorkspaceWritableFile {
  write(data: Blob): Promise<void>;
  close(): Promise<void>;
  abort?(reason?: unknown): Promise<void>;
}

export interface LocalWorkspaceRecord {
  readonly id: string;
  readonly name: string;
  readonly package: Blob;
  readonly createdAt: number;
  readonly updatedAt: number;
  readonly lastUsedAt: number;
  readonly source: 'native' | 'xlsx' | 'csv';
  readonly sourceFileName?: string;
  readonly fileHandle?: WorkspaceFileHandle;
  readonly fileSize?: number;
  readonly fileLastModified?: number;
}

export interface RecoveryRecord {
  readonly id: string;
  readonly workbookId: string;
  readonly name: string;
  readonly package: Blob;
  readonly savedAt: number;
  readonly revision: number;
}

interface WorkspaceLeaseRecord {
  readonly id: string;
  readonly owner: string;
  readonly expiresAt: number;
}

export class LocalWorkspaceError extends Error {
  constructor(message: string, options?: ErrorOptions) {
    super(message, options);
    this.name = 'LocalWorkspaceError';
  }
}

export class WorkspaceConflictError extends LocalWorkspaceError {
  constructor(readonly workbookId: string) {
    super('This workbook is already open in another tab. Your current workbook was kept.');
    this.name = 'WorkspaceConflictError';
  }
}

export const defaultWorkspacePreferences: LocalWorkspacePreferences = Object.freeze({
  schemaVersion: 2,
  id: preferencesKey,
  nativeCalculation: 'automatic',
  pythonCalculation: 'automatic',
  view: Object.freeze({ zoom: 100, headings: true, gridlines: true, formulaBar: true, showFormulas: false }),
  searchHistory: Object.freeze({ find: Object.freeze([]), replace: Object.freeze([]) }),
  searchLook: 'values',
});

function isRecord(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === 'object' && !Array.isArray(value);
}

function validHistory(value: unknown): value is readonly string[] {
  return Array.isArray(value) && value.length <= 15 && value.every(item => typeof item === 'string' &&
    item.length <= 32_767 && !item.includes('\0')) && new Set(value).size === value.length;
}

function validRecentFunctions(value: unknown): boolean {
  return value === undefined || (Array.isArray(value) && value.length <= 10 &&
    value.every(item => typeof item === 'string' && /^[A-Z0-9.]+$/u.test(item)) && new Set(value).size === value.length);
}

function validUserName(value: unknown): boolean {
  return value === undefined || (typeof value === 'string' && value.length <= 200 && !value.includes('\0'));
}

function validCustomSortLists(value: unknown): boolean {
  return value === undefined || (
    Array.isArray(value) &&
    value.length <= 50 &&
    value.every(list =>
      Array.isArray(list) &&
      list.length >= 2 &&
      list.length <= 256 &&
      list.every(entry => typeof entry === 'string' && entry.length > 0 && entry.length <= 256 && !entry.includes('\0')),
    )
  );
}

export function migrateLegacyPreferences(value: unknown): LocalWorkspacePreferences {
  if (value === undefined) return defaultWorkspacePreferences;
  if (!isRecord(value)) throw new LocalWorkspaceError('Local settings are malformed; existing workspace data was kept.');
  if (value.schemaVersion === 2) return validatePreferences(value);

  const nativeCalculation = value.nativeCalculation ?? (value.manual === true ? 'manual' :
    value.manual === false || value.manual === undefined ? 'automatic' : undefined);
  if (nativeCalculation !== 'automatic' && nativeCalculation !== 'automaticNoTable' && nativeCalculation !== 'manual') {
    throw new LocalWorkspaceError('Local calculation preference is invalid; existing workspace data was kept.');
  }
  // Older records stored an explicit consent bit, not a calculation mode. A false consent bit
  // was also the old default, so migrate those records to the new Automatic default.
  const legacyPythonChoice = value.pythonAutomatic;
  if (legacyPythonChoice !== undefined && typeof legacyPythonChoice !== 'boolean') {
    throw new LocalWorkspaceError('Local Python preference is invalid; existing workspace data was kept.');
  }
  if (value.pythonAutomaticConsent !== undefined && typeof value.pythonAutomaticConsent !== 'boolean') {
    throw new LocalWorkspaceError('Local Python preference is invalid; existing workspace data was kept.');
  }
  const pythonCalculation = value.pythonCalculation ?? (legacyPythonChoice === false ? 'manual' :
    legacyPythonChoice === true ? 'automatic' : 'automatic');
  if (pythonCalculation !== 'automatic' && pythonCalculation !== 'manual') {
    throw new LocalWorkspaceError('Local Python preference is invalid; existing workspace data was kept.');
  }
  const oldSearchHistory = isRecord(value.searchHistory) ? value.searchHistory : undefined;
  const find = oldSearchHistory?.find ?? value.findHistory ?? [];
  const replace = oldSearchHistory?.replace ?? value.replacementHistory ?? [];
  if (!validHistory(find) || !validHistory(replace)) {
    throw new LocalWorkspaceError('Local search history is invalid; existing workspace data was kept.');
  }
  return validatePreferences({
    ...defaultWorkspacePreferences,
    nativeCalculation,
    pythonCalculation,
    view: value.view ?? defaultWorkspacePreferences.view,
    searchHistory: { find, replace },
    searchLook: value.searchLook ?? defaultWorkspacePreferences.searchLook,
    ...(value.recentFunctions !== undefined && { recentFunctions: value.recentFunctions }),
    ...(value.userName !== undefined && { userName: value.userName }),
    ...(value.customSortLists !== undefined && { customSortLists: value.customSortLists }),
    ...(value.backgroundErrorChecking !== undefined && { backgroundErrorChecking: value.backgroundErrorChecking }),
    ...(value.errorIndicatorColor !== undefined && { errorIndicatorColor: value.errorIndicatorColor }),
    ...(value.defaultFontFamily !== undefined && { defaultFontFamily: value.defaultFontFamily }),
    ...(value.defaultFontSize !== undefined && { defaultFontSize: value.defaultFontSize }),
    ...(value.defaultSheetView !== undefined && { defaultSheetView: value.defaultSheetView }),
    ...(value.defaultSheetCount !== undefined && { defaultSheetCount: value.defaultSheetCount }),
    ...(value.moveAfterEnter !== undefined && { moveAfterEnter: value.moveAfterEnter }),
    ...(value.enterDirection !== undefined && { enterDirection: value.enterDirection }),
    ...(value.autoDecimalEnabled !== undefined && { autoDecimalEnabled: value.autoDecimalEnabled }),
    ...(value.autoDecimalPlaces !== undefined && { autoDecimalPlaces: value.autoDecimalPlaces }),
    ...(value.recentWorkbooksLimit !== undefined && { recentWorkbooksLimit: value.recentWorkbooksLimit }),
    ...(value.rulerUnits !== undefined && { rulerUnits: value.rulerUnits }),
    ...(value.useSystemSeparators !== undefined && { useSystemSeparators: value.useSystemSeparators }),
    ...(value.decimalSeparator !== undefined && { decimalSeparator: value.decimalSeparator }),
    ...(value.thousandsSeparator !== undefined && { thousandsSeparator: value.thousandsSeparator }),
  });
}

function validDecimalSeparator(value: unknown): value is string | undefined {
  return value === undefined || (
    typeof value === 'string' && value.length === 1 && !/[\d=+\-\0]/u.test(value)
  );
}

function validThousandsSeparator(value: unknown): value is string | undefined {
  return value === undefined || (
    typeof value === 'string' && (value.length === 0 || (value.length === 1 && !/[\d=+\-\0]/u.test(value)))
  );
}

function validErrorIndicatorColor(value: unknown): value is string | undefined {
  return value === undefined || (typeof value === 'string' && /^[0-9A-Fa-f]{6}$/u.test(value));
}

function validatePreferences(value: unknown): LocalWorkspacePreferences {
  if (!isRecord(value) || value.schemaVersion !== 2 || value.id !== preferencesKey ||
      (value.nativeCalculation !== 'automatic' && value.nativeCalculation !== 'automaticNoTable' && value.nativeCalculation !== 'manual') ||
      (value.pythonCalculation !== 'automatic' && value.pythonCalculation !== 'manual') ||
      (value.searchLook !== 'values' && value.searchLook !== 'formulas') || !isRecord(value.view) ||
      !Number.isInteger(value.view.zoom) || (value.view.zoom as number) < 10 || (value.view.zoom as number) > 400 ||
      typeof value.view.headings !== 'boolean' || typeof value.view.gridlines !== 'boolean' ||
      typeof value.view.formulaBar !== 'boolean' || typeof value.view.showFormulas !== 'boolean' ||
      !isRecord(value.searchHistory) || !validHistory(value.searchHistory.find) || !validHistory(value.searchHistory.replace) ||
      !validRecentFunctions(value.recentFunctions) || !validUserName(value.userName) ||
      !validCustomSortLists(value.customSortLists) ||
      (value.backgroundErrorChecking !== undefined && typeof value.backgroundErrorChecking !== 'boolean') ||
      !validErrorIndicatorColor(value.errorIndicatorColor) ||
      (value.defaultFontFamily !== undefined && (typeof value.defaultFontFamily !== 'string' || !isFontFamily(value.defaultFontFamily))) ||
      (value.defaultFontSize !== undefined && (typeof value.defaultFontSize !== 'number' || !Number.isFinite(value.defaultFontSize) || value.defaultFontSize < 6 || value.defaultFontSize > 72)) ||
      (value.defaultSheetView !== undefined && value.defaultSheetView !== 'normal' && value.defaultSheetView !== 'pageBreakPreview' && value.defaultSheetView !== 'pageLayout') ||
      (value.defaultSheetCount !== undefined && (typeof value.defaultSheetCount !== 'number' || !Number.isInteger(value.defaultSheetCount) || value.defaultSheetCount < 1 || value.defaultSheetCount > 255)) ||
      (value.moveAfterEnter !== undefined && typeof value.moveAfterEnter !== 'boolean') ||
      (value.enterDirection !== undefined && value.enterDirection !== 'down' && value.enterDirection !== 'right' && value.enterDirection !== 'up' && value.enterDirection !== 'left') ||
      (value.autoDecimalEnabled !== undefined && typeof value.autoDecimalEnabled !== 'boolean') ||
      (value.autoDecimalPlaces !== undefined && (typeof value.autoDecimalPlaces !== 'number' || !Number.isInteger(value.autoDecimalPlaces) || value.autoDecimalPlaces < -300 || value.autoDecimalPlaces > 300)) ||
      (value.recentWorkbooksLimit !== undefined && (typeof value.recentWorkbooksLimit !== 'number' || !Number.isInteger(value.recentWorkbooksLimit) || value.recentWorkbooksLimit < 0 || value.recentWorkbooksLimit > 50)) ||
      (value.rulerUnits !== undefined && value.rulerUnits !== 'default' && value.rulerUnits !== 'in' && value.rulerUnits !== 'cm' && value.rulerUnits !== 'mm') ||
      (value.useSystemSeparators !== undefined && typeof value.useSystemSeparators !== 'boolean') ||
      !validDecimalSeparator(value.decimalSeparator) ||
      !validThousandsSeparator(value.thousandsSeparator) ||
      (value.decimalSeparator !== undefined && value.thousandsSeparator !== undefined && value.thousandsSeparator !== '' && value.decimalSeparator === value.thousandsSeparator)) {
    throw new LocalWorkspaceError('Local settings are invalid; existing workspace data was kept.');
  }
  return value as unknown as LocalWorkspacePreferences;
}

function requestResult<T>(request: IDBRequest<T>): Promise<T> {
  return new Promise((resolve, reject) => {
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error ?? new LocalWorkspaceError('IndexedDB request failed.'));
  });
}

function transactionDone(transaction: IDBTransaction): Promise<void> {
  return new Promise((resolve, reject) => {
    transaction.oncomplete = () => resolve();
    transaction.onabort = transaction.onerror = () => reject(transaction.error ?? new LocalWorkspaceError('IndexedDB transaction failed.'));
  });
}

function restorePackage(value: unknown): Blob {
  if (value instanceof Blob) return value;
  if (value instanceof ArrayBuffer) return new Blob([value], { type: 'application/x-excellight' });
  throw new LocalWorkspaceError('A locally stored workbook package is invalid.');
}

function restoreWorkspace(value: unknown): LocalWorkspaceRecord {
  if (!isRecord(value)) throw new LocalWorkspaceError('A locally stored workbook record is invalid.');
  return { ...value, package: restorePackage(value.package) } as unknown as LocalWorkspaceRecord;
}

function restoreRecovery(value: unknown): RecoveryRecord {
  if (!isRecord(value)) throw new LocalWorkspaceError('A local recovery record is invalid.');
  return { ...value, package: restorePackage(value.package) } as unknown as RecoveryRecord;
}

function idbAvailable(): IDBFactory {
  if (typeof indexedDB === 'undefined') throw new LocalWorkspaceError('Browser-local storage is unavailable. Use Export to download a backup.');
  return indexedDB;
}

export class LocalWorkspaceStore {
  #database: Promise<IDBDatabase> | undefined;

  #open(): Promise<IDBDatabase> {
    if (this.#database) return this.#database;
    const factory = idbAvailable();
    this.#database = new Promise<IDBDatabase>((resolve, reject) => {
      const request = factory.open(databaseName, databaseVersion);
      let upgradeError: unknown;
      request.onupgradeneeded = event => {
        const db = request.result;
        const transaction = request.transaction!;
        try {
          if (event.oldVersion < 1) {
            db.createObjectStore('workspaces', { keyPath: 'id' });
            db.createObjectStore('settings', { keyPath: 'id' });
            db.createObjectStore('recovery', { keyPath: 'id' });
            db.createObjectStore('locks', { keyPath: 'id' });
          }
          if (event.oldVersion < 2) {
            const workspaces = transaction.objectStore('workspaces');
            if (!workspaces.indexNames.contains('lastUsedAt')) workspaces.createIndex('lastUsedAt', 'lastUsedAt');
            const preferences = db.createObjectStore('preferences', { keyPath: 'id' });
            const settings = transaction.objectStore('settings');
            const legacy = settings.get(preferencesKey);
            legacy.onsuccess = () => {
              try {
                preferences.put(migrateLegacyPreferences(legacy.result));
                db.deleteObjectStore('settings');
              } catch (error) {
                upgradeError = error;
                transaction.abort();
              }
            };
            legacy.onerror = () => {
              upgradeError = legacy.error;
              transaction.abort();
            };
          }
        } catch (error) {
          upgradeError = error;
          transaction.abort();
        }
      };
      request.onsuccess = () => {
        const db = request.result;
        db.onversionchange = () => db.close();
        resolve(db);
      };
      request.onerror = () => reject(upgradeError instanceof Error ? upgradeError :
        request.error ?? new LocalWorkspaceError('Could not open browser-local storage.'));
      request.onblocked = () => reject(new LocalWorkspaceError('Close another ExcelLight tab to finish the local workspace update.'));
    }).catch(error => {
      this.#database = undefined;
      throw error;
    });
    return this.#database;
  }

  async loadPreferences(): Promise<LocalWorkspacePreferences> {
    const db = await this.#open();
    const transaction = db.transaction('preferences', 'readonly');
    const done = transactionDone(transaction);
    const value = await requestResult(transaction.objectStore('preferences').get(preferencesKey));
    await done;
    return migrateLegacyPreferences(value);
  }

  async savePreferences(value: LocalWorkspacePreferences): Promise<void> {
    const preferences = validatePreferences(value);
    const db = await this.#open();
    const transaction = db.transaction('preferences', 'readwrite');
    const done = transactionDone(transaction);
    transaction.objectStore('preferences').put(preferences);
    await done;
  }

  async listRecent(limit = workspaceRecentLimit): Promise<readonly LocalWorkspaceRecord[]> {
    const db = await this.#open();
    const transaction = db.transaction('workspaces', 'readonly');
    const done = transactionDone(transaction);
    const values = await requestResult(transaction.objectStore('workspaces').getAll());
    await done;
    const bounded = Math.max(0, Math.min(50, Math.trunc(limit)));
    if (bounded === 0) return [];
    return values.map(restoreWorkspace).sort((left, right) => right.lastUsedAt - left.lastUsedAt)
      .slice(0, bounded);
  }

  async getWorkspace(id: string): Promise<LocalWorkspaceRecord | undefined> {
    const db = await this.#open();
    const transaction = db.transaction('workspaces', 'readonly');
    const done = transactionDone(transaction);
    const value = await requestResult(transaction.objectStore('workspaces').get(id));
    await done;
    return value === undefined ? undefined : restoreWorkspace(value);
  }

  async removeWorkspace(id: string, now = Date.now()): Promise<void> {
    const db = await this.#open();
    const transaction = db.transaction(['locks', 'workspaces', 'recovery'], 'readwrite');
    const done = transactionDone(transaction);
    const locks = transaction.objectStore('locks');
    const lockRequest = locks.get(id);
    let conflict = false;
    let requestError: DOMException | null = null;
    lockRequest.onerror = () => { requestError = lockRequest.error; };
    lockRequest.onsuccess = () => {
      const lock = lockRequest.result as WorkspaceLeaseRecord | undefined;
      if (lock && lock.expiresAt > now) {
        conflict = true;
        transaction.abort();
        return;
      }
      transaction.objectStore('workspaces').delete(id);
      transaction.objectStore('recovery').delete(recoveryKeyPrefix + id);
      if (lock) locks.delete(id);
    };
    try { await done; }
    catch (error) {
      if (conflict) throw new WorkspaceConflictError(id);
      if (requestError) throw requestError;
      throw error;
    }
  }

  async listRecoveries(): Promise<readonly RecoveryRecord[]> {
    const db = await this.#open();
    const transaction = db.transaction('recovery', 'readonly');
    const done = transactionDone(transaction);
    const values = await requestResult(transaction.objectStore('recovery').getAll());
    await done;
    return values.map(restoreRecovery).sort((left, right) => right.savedAt - left.savedAt).slice(0, recoveryLimit);
  }

  async acquireLease(id: string, owner: string, now = Date.now()): Promise<boolean> {
    const db = await this.#open();
    const transaction = db.transaction('locks', 'readwrite');
    const done = transactionDone(transaction);
    const locks = transaction.objectStore('locks');
    const currentRequest = locks.get(id);
    let acquired = false;
    currentRequest.onsuccess = () => {
      const current = currentRequest.result as WorkspaceLeaseRecord | undefined;
      if (current && current.owner !== owner && current.expiresAt > now) return;
      locks.put({ id, owner, expiresAt: now + leaseDurationMs } satisfies WorkspaceLeaseRecord);
      acquired = true;
    };
    await done;
    return acquired;
  }

  async renewLease(id: string, owner: string, now = Date.now()): Promise<boolean> {
    const db = await this.#open();
    const transaction = db.transaction('locks', 'readwrite');
    const done = transactionDone(transaction);
    const locks = transaction.objectStore('locks');
    const currentRequest = locks.get(id);
    let renewed = false;
    currentRequest.onsuccess = () => {
      const current = currentRequest.result as WorkspaceLeaseRecord | undefined;
      if (!current || current.owner !== owner || current.expiresAt <= now) return;
      locks.put({ id, owner, expiresAt: now + leaseDurationMs } satisfies WorkspaceLeaseRecord);
      renewed = true;
    };
    await done;
    return renewed;
  }

  async releaseLease(id: string, owner: string): Promise<void> {
    const db = await this.#open();
    const transaction = db.transaction('locks', 'readwrite');
    const done = transactionDone(transaction);
    const locks = transaction.objectStore('locks');
    const currentRequest = locks.get(id);
    currentRequest.onsuccess = () => {
      const current = currentRequest.result as WorkspaceLeaseRecord | undefined;
      if (current?.owner === owner) locks.delete(id);
    };
    await done;
  }

  async saveWorkspace(record: LocalWorkspaceRecord, owner: string, now = Date.now()): Promise<LocalWorkspaceRecord> {
    if (!(record.package instanceof Blob) || !record.id || !record.name.trim()) {
      throw new LocalWorkspaceError('A valid workbook snapshot and name are required.');
    }
    // WebKit can reject Blob-backed IndexedDB records. Persist portable bytes instead,
    // then restore a Blob at the adapter boundary for the native package reader.
    const packageBytes = await record.package.arrayBuffer();
    const db = await this.#open();
    const transaction = db.transaction(['locks', 'workspaces'], 'readwrite');
    const done = transactionDone(transaction);
    const locks = transaction.objectStore('locks');
    const workspaces = transaction.objectStore('workspaces');
    const lockRequest = locks.get(record.id);
    let saved: LocalWorkspaceRecord | undefined;
    let conflict = false;
    let requestError: DOMException | null = null;
    lockRequest.onerror = () => { requestError = lockRequest.error; };
    lockRequest.onsuccess = () => {
      const lock = lockRequest.result as WorkspaceLeaseRecord | undefined;
      if (!lock || lock.owner !== owner || lock.expiresAt <= now) {
        conflict = true;
        transaction.abort();
        return;
      }
      const oldRequest = workspaces.get(record.id);
      oldRequest.onerror = () => { requestError = oldRequest.error; };
      oldRequest.onsuccess = () => {
        const old = oldRequest.result as LocalWorkspaceRecord | undefined;
        saved = {
          ...record,
          createdAt: old?.createdAt ?? record.createdAt ?? now,
          updatedAt: now,
          lastUsedAt: now,
        };
        const writeRequest = workspaces.put({ ...saved, package: packageBytes });
        writeRequest.onerror = () => { requestError = writeRequest.error; };
      };
    };
    try {
      await done;
    } catch (error) {
      if (conflict) throw new WorkspaceConflictError(record.id);
      if (requestError) throw requestError;
      throw error;
    }
    if (!saved) throw new LocalWorkspaceError('Workbook could not be saved to this browser.');
    return saved;
  }

  async writeRecovery(record: RecoveryRecord, owner: string, now = Date.now()): Promise<void> {
    if (!(record.package instanceof Blob) || record.id !== recoveryKeyPrefix + record.workbookId) {
      throw new LocalWorkspaceError('Recovery snapshot is invalid.');
    }
    const packageBytes = await record.package.arrayBuffer();
    const db = await this.#open();
    const transaction = db.transaction(['locks', 'recovery'], 'readwrite');
    const done = transactionDone(transaction);
    const locks = transaction.objectStore('locks');
    const recovery = transaction.objectStore('recovery');
    const lockRequest = locks.get(record.workbookId);
    let conflict = false;
    lockRequest.onsuccess = () => {
      const lock = lockRequest.result as WorkspaceLeaseRecord | undefined;
      if (!lock || lock.owner !== owner || lock.expiresAt <= now) {
        conflict = true;
        transaction.abort();
        return;
      }
      recovery.put({ ...record, package: packageBytes });
    };
    try { await done; }
    catch (error) { if (conflict) throw new WorkspaceConflictError(record.workbookId); throw error; }
  }

  async clearRecovery(workbookId: string, owner: string, now = Date.now()): Promise<void> {
    const db = await this.#open();
    const transaction = db.transaction(['locks', 'recovery'], 'readwrite');
    const done = transactionDone(transaction);
    const locks = transaction.objectStore('locks');
    const recovery = transaction.objectStore('recovery');
    const lockRequest = locks.get(workbookId);
    let conflict = false;
    lockRequest.onsuccess = () => {
      const lock = lockRequest.result as WorkspaceLeaseRecord | undefined;
      if (!lock || lock.owner !== owner || lock.expiresAt <= now) {
        conflict = true;
        transaction.abort();
        return;
      }
      recovery.delete(recoveryKeyPrefix + workbookId);
    };
    try { await done; }
    catch (error) { if (conflict) throw new WorkspaceConflictError(workbookId); throw error; }
  }
}

export class WorkspaceLease {
  owner: string;
  #activeId: string | undefined;
  #lastActiveId: string | undefined;
  #heartbeat: ReturnType<typeof setInterval> | undefined;
  #lost = false;
  #suspended = false;
  #suspension: Promise<void> | undefined;
  #ownerChecked = false;
  #channel: BroadcastChannel | undefined;
  #pendingProbe: { readonly nonce: string; readonly found: () => void } | undefined;

  constructor(private readonly store: LocalWorkspaceStore, private readonly onLost: (workbookId: string) => void) {
    let owner: string = crypto.randomUUID();
    let resumedOwner = false;
    try {
      const savedOwner = sessionStorage.getItem(leaseOwnerKey);
      owner = savedOwner || owner;
      resumedOwner = !!savedOwner && sessionStorage.getItem(suspendedLeaseOwnerKey) === savedOwner;
      sessionStorage.removeItem(suspendedLeaseOwnerKey);
      sessionStorage.setItem(leaseOwnerKey, owner);
    } catch { /* Storage may be disabled; retain a per-page owner. */ }
    this.owner = owner;
    this.#ownerChecked = resumedOwner;
    this.#openChannel();
  }

  #openChannel() {
    if (typeof BroadcastChannel !== 'undefined') {
      this.#channel = new BroadcastChannel(leaseChannelName);
      this.#channel.addEventListener('message', event => {
        const message = event.data as { type?: unknown; owner?: unknown; nonce?: unknown };
        if (!message || typeof message !== 'object' || typeof message.owner !== 'string' || typeof message.nonce !== 'string') return;
        if (message.type === 'probe' && message.owner === this.owner && !this.#suspended) {
          this.#channel?.postMessage({ type: 'ack', owner: this.owner, nonce: message.nonce });
        } else if (message.type === 'ack' && message.nonce === this.#pendingProbe?.nonce && message.owner === this.owner) {
          this.#pendingProbe.found();
        }
      });
    }
  }

  get activeId() { return this.#activeId; }
  get isLost() { return this.#lost; }

  async suspend(): Promise<void> {
    if (this.#suspended) {
      await this.#suspension;
      return;
    }
    this.#suspended = true;
    this.#lastActiveId ??= this.#activeId;
    try { sessionStorage.setItem(suspendedLeaseOwnerKey, this.owner); }
    catch { /* Lease release still protects the workbook when session storage is unavailable. */ }
    this.#channel?.close();
    this.#channel = undefined;
    const suspension = this.release();
    this.#suspension = suspension;
    await suspension;
  }

  async resume(): Promise<void> {
    await this.#suspension;
    this.#suspension = undefined;
    try { sessionStorage.removeItem(suspendedLeaseOwnerKey); }
    catch { /* Keep the in-memory lease owner when session storage is unavailable. */ }
    this.#openChannel();
    this.#suspended = false;
    const id = this.#lastActiveId;
    this.#lastActiveId = undefined;
    if (id && !await this.switchTo(id)) this.onLost(id);
  }

  async #checkOwnerIdentity(): Promise<void> {
    if (this.#ownerChecked) return;
    this.#ownerChecked = true;
    const channel = this.#channel;
    if (!channel) return;
    const nonce = crypto.randomUUID();
    let duplicate = false;
    await new Promise<void>(resolve => {
      const timer = setTimeout(() => {
        this.#pendingProbe = undefined;
        resolve();
      }, 100);
      this.#pendingProbe = { nonce, found: () => {
        duplicate = true;
        clearTimeout(timer);
        this.#pendingProbe = undefined;
        resolve();
      } };
      channel.postMessage({ type: 'probe', owner: this.owner, nonce });
    });
    if (duplicate) {
      this.owner = crypto.randomUUID();
      try { sessionStorage.setItem(leaseOwnerKey, this.owner); } catch { /* Lease still uses the unique in-memory owner. */ }
    }
  }

  async switchTo(workbookId: string): Promise<boolean> {
    await this.#checkOwnerIdentity();
    if (this.#activeId === workbookId && !this.#lost) return true;
    const acquired = await this.store.acquireLease(workbookId, this.owner);
    if (!acquired) return false;
    const prior = this.#activeId;
    clearInterval(this.#heartbeat);
    this.#activeId = workbookId;
    this.#lost = false;
    this.#heartbeat = setInterval(() => { void this.#renew(workbookId); }, 5_000);
    if (prior) await this.store.releaseLease(prior, this.owner);
    return true;
  }

  async release(): Promise<void> {
    clearInterval(this.#heartbeat);
    this.#heartbeat = undefined;
    const id = this.#activeId;
    this.#activeId = undefined;
    this.#lost = false;
    if (id) await this.store.releaseLease(id, this.owner);
  }

  async #renew(workbookId: string) {
    if (this.#activeId !== workbookId || this.#lost) return;
    let renewed = false;
    try {
      renewed = await this.store.renewLease(workbookId, this.owner);
    } catch { /* A backgrounded tab can miss its renewal window; try the atomic claim below. */ }
    if (renewed || this.#activeId !== workbookId || this.#lost) return;
    let reclaimed = false;
    try { reclaimed = await this.store.acquireLease(workbookId, this.owner); }
    catch { /* Treat failed reacquisition as a lost lease. */ }
    if (reclaimed) {
      if (this.#activeId === workbookId && !this.#lost) return;
      await this.store.releaseLease(workbookId, this.owner);
      return;
    }
    if (this.#activeId !== workbookId || this.#lost) return;
    this.#lost = true;
    clearInterval(this.#heartbeat);
    this.#heartbeat = undefined;
    this.onLost(workbookId);
  }
}
