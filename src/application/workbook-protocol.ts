import type { CellCache, CellReference, DocumentId, WorkbookDocument } from '../core/workbook';

export const workbookProtocolVersion = 1;

export interface SnapshotBasis {
  readonly sessionId: string;
  readonly revision: number;
  readonly generation: number;
  /** Opaque authored-state identity scoped to a session. */
  readonly sourceFingerprint: string;
}

export interface WorkbookSnapshot extends SnapshotBasis {
  readonly authoredRevision: number;
  readonly document: WorkbookDocument;
  readonly unlockedProtectedRanges?: Readonly<Record<DocumentId, readonly DocumentId[]>>;
}

export function unlockedRangesForSheet(
  basis: WorkbookSnapshot | undefined,
  sheetId: DocumentId,
): ReadonlySet<DocumentId> | undefined {
  const ids = basis?.unlockedProtectedRanges?.[sheetId];
  return ids && ids.length > 0 ? new Set(ids) : undefined;
}

export interface WorkerBasis extends SnapshotBasis {
  readonly protocolVersion: typeof workbookProtocolVersion;
  readonly requestId: string;
  readonly runtimeFingerprint: string;
}

export interface NativeCalculationRequest extends WorkerBasis {
  readonly kind: 'calculate-native';
  readonly document: WorkbookDocument;
}

export interface FormulaSpillResult {
  readonly rows: number;
  readonly columns: number;
  readonly cells: readonly (CellCache | null)[];
}

export interface CacheUpdate {
  readonly target: CellReference;
  /** Omit cache to remove a previously cached result. */
  readonly cache?: CellCache;
  readonly spill?: FormulaSpillResult;
}

export interface NativeCalculationReply extends WorkerBasis {
  readonly kind: 'native-calculated';
  readonly updates: readonly CacheUpdate[];
}

export interface NativeCalculationProgress extends WorkerBasis {
  readonly kind: 'native-calculating';
  readonly calculatingCellIds: readonly string[];
}

export type NativeCalculationScope = 'automatic' | 'observe' | 'workbook' | { readonly sheetId: string } |
  { readonly targets: readonly string[] };

export interface NativeWorkerRequest extends NativeCalculationRequest {
  readonly scope: NativeCalculationScope;
  readonly acceptedRequestId?: string;
  readonly locale: string;
  /** `Automatic Except for Data Tables` calculation mode. */
  readonly skipDataTables?: boolean;
}

export type NativeCalculationResult = NativeCalculationReply & { readonly staleCellIds: readonly string[] };
export type NativeWorkerReply = NativeCalculationResult | NativeCalculationProgress;
