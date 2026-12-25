import type { WorkspaceFileHandle } from './workspace-store';

interface PickerWindow extends Window {
  showSaveFilePicker?: (options?: {
    readonly suggestedName?: string;
    readonly types?: readonly { readonly description: string; readonly accept: Readonly<Record<string, readonly string[]>> }[];
  }) => Promise<WorkspaceFileHandle>;
}

function isAbort(error: unknown): boolean {
  return error instanceof DOMException && error.name === 'AbortError';
}

export function hasCsvSavePicker(): boolean {
  return typeof (window as PickerWindow).showSaveFilePicker === 'function';
}

/** A separate destination picker for CSV/TSV export; never used by the native Save lifecycle. */
export async function pickCsvSaveFile(
  suggestedName: string,
  extension: '.csv' | '.tsv',
): Promise<WorkspaceFileHandle | null> {
  const picker = (window as PickerWindow).showSaveFilePicker;
  if (!picker) return null;
  const type =
    extension === '.tsv'
      ? { description: 'Tab-separated values (TSV)', accept: { 'text/tab-separated-values': ['.tsv'] } }
      : { description: 'Comma-separated values (CSV)', accept: { 'text/csv': ['.csv'] } };
  try {
    return await picker.call(window, { suggestedName, types: [type] });
  } catch (error) {
    if (isAbort(error)) return null;
    throw error;
  }
}

export function downloadCsvFile(blob: Blob, name: string, extension: '.csv' | '.tsv'): void {
  const lower = name.toLowerCase();
  const normalized = lower.endsWith(extension)
    ? name
    : `${name.replace(/\.(?:csv|tsv)$/iu, '')}${extension}`;
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = normalized;
  anchor.hidden = true;
  document.body.append(anchor);
  anchor.click();
  anchor.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 30_000);
}
