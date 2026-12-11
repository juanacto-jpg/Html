import type { WorkbookApp } from '../types/workbook';

const ACTIVE_KEY = 'planilla-app-active-workbook-v1';
const SAVED_KEY = 'planilla-app-saved-workbooks-v1';
const MAX_SAVED_WORKBOOKS = 12;

export function loadActiveWorkbook(): WorkbookApp | null {
  try {
    const raw = localStorage.getItem(ACTIVE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as WorkbookApp;
    if (!parsed || !Array.isArray(parsed.sheets) || parsed.sheets.length === 0) {
      return null;
    }
    return parsed;
  } catch {
    return null;
  }
}

export function saveActiveWorkbook(workbook: WorkbookApp | null): void {
  try {
    if (!workbook) {
      localStorage.removeItem(ACTIVE_KEY);
      return;
    }
    localStorage.setItem(ACTIVE_KEY, JSON.stringify(workbook));
  } catch {
    // Ignore quota errors gracefully
  }
}

export function loadSavedWorkbooks(): WorkbookApp[] {
  try {
    const raw = localStorage.getItem(SAVED_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    return parsed.filter(
      (item): item is WorkbookApp =>
        Boolean(item) && typeof item.id === 'string' && Array.isArray(item.sheets),
    );
  } catch {
    return [];
  }
}

export function upsertSavedWorkbook(workbook: WorkbookApp): WorkbookApp[] {
  const current = loadSavedWorkbooks();
  const updatedRecord: WorkbookApp = {
    ...workbook,
    updatedAt: Date.now(),
  };
  const filtered = current.filter((w) => w.id !== updatedRecord.id);
  const next = [updatedRecord, ...filtered].slice(0, MAX_SAVED_WORKBOOKS);
  try {
    localStorage.setItem(SAVED_KEY, JSON.stringify(next));
  } catch {
    // Ignore quota errors
  }
  return next;
}

export function deleteSavedWorkbook(id: string): WorkbookApp[] {
  const next = loadSavedWorkbooks().filter((w) => w.id !== id);
  try {
    localStorage.setItem(SAVED_KEY, JSON.stringify(next));
  } catch {
    // Ignore quota errors
  }
  return next;
}

export function formatShortDateTime(timestamp: number): string {
  return new Date(timestamp).toLocaleString('es-ES', {
    day: '2-digit',
    month: '2-digit',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
  });
}
