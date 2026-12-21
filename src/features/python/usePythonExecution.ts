import { useCallback, useEffect, useRef, useState } from 'react';
import type { WorkbookSnapshot } from '../../application/workbook-protocol';
import type { WorkbookSession } from '../../application/workbook-session';
import type { PythonAnchorTarget } from './python-editor-model';
import { MixedPythonScheduler } from '../../calculation/mixed-scheduler';
import type { PythonFigure } from '../../core/workbook';

export interface PythonExecutionState {
  readonly key: string;
  readonly currentCellId?: string;
  readonly calculatingCellIds?: readonly string[];
  readonly running: boolean;
  readonly stdout: string;
  readonly stderr: string;
  readonly outputTruncated: boolean;
  readonly message: string;
  readonly error?: string;
}

export function usePythonExecution(session: WorkbookSession, locale: string,
  onSnapshot: (snapshot: WorkbookSnapshot) => void, pauseNative: (paused: boolean) => void) {
  const scheduler = useRef<MixedPythonScheduler | undefined>(undefined);
  const callbacks = useRef({ onSnapshot, pauseNative });
  callbacks.current = { onSnapshot, pauseNative };
  const [state, setState] = useState<PythonExecutionState>();

  useEffect(() => {
    const instance = new MixedPythonScheduler(session, locale, setState,
      snapshot => callbacks.current.onSnapshot(snapshot), paused => callbacks.current.pauseNative(paused));
    scheduler.current = instance;
    const hasPython = session.active.sheets.some(s => s.cells.some(c => c.content.kind === 'python'));
    let preloadTimer: number | undefined;
    let listenersAttached = false;
    const activityEvents = ['keydown', 'pointerdown', 'wheel', 'paste', 'scroll'] as const;
    const removeActivityListeners = () => {
      if (!listenersAttached) return;
      listenersAttached = false;
      for (const name of activityEvents) {
        window.removeEventListener(name, scheduleIdlePreload, { capture: true });
      }
    };
    const scheduleIdlePreload = () => {
      if (preloadTimer !== undefined) window.clearTimeout(preloadTimer);
      preloadTimer = window.setTimeout(() => {
        preloadTimer = undefined;
        removeActivityListeners();
        void instance.preloadRuntime();
      }, 3000);
    };
    if (hasPython) {
      void instance.preloadRuntime();
    } else {
      listenersAttached = true;
      for (const name of activityEvents) {
        window.addEventListener(name, scheduleIdlePreload, { passive: true, capture: true });
      }
      scheduleIdlePreload();
    }
    return () => {
      if (preloadTimer !== undefined) window.clearTimeout(preloadTimer);
      removeActivityListeners();
      instance.dispose();
      if (scheduler.current === instance) scheduler.current = undefined;
    };
  }, [session, locale]);

  const run = useCallback((target: PythonAnchorTarget, _staleFormulaIds: ReadonlySet<string>) => {
    scheduler.current?.run(target.cellId, true);
  }, []);
  const runAll = useCallback(() => scheduler.current?.runAll(), []);
  const stop = useCallback(() => scheduler.current?.stop(), []);
  const changed = useCallback((compound: boolean) => scheduler.current?.changed(compound) ?? false, []);
  const setAutomatic = useCallback((automatic: boolean) => scheduler.current?.setAutomatic(automatic), []);
  const adopted = useCallback(() => scheduler.current?.adopted(), []);
  const historyRestored = useCallback(() => scheduler.current?.historyRestored(), []);
  const redrawFigure = useCallback((figure: PythonFigure, width: number, height: number, dpi: number,
    signal?: AbortSignal): Promise<{ readonly figure?: PythonFigure; readonly error?: string }> =>
    scheduler.current?.redrawFigure(figure, width, height, dpi, signal) ??
      Promise.resolve({ error: 'The Python figure service is not ready.' }), []);

  return { state, run, runAll, stop, changed, setAutomatic, adopted, historyRestored, redrawFigure };
}
