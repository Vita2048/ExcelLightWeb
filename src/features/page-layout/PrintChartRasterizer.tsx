import { useEffect, useMemo, useRef } from 'react';
import { resolveChartData } from '../../charts/chart-data';
import type { ChartDocument } from '../../core/chart';
import type { DocumentId, WorkbookDocument } from '../../core/workbook';
import { ChartCanvas, serializeChartSvg } from '../charts/ChartCanvas';

export interface PrintChartRasterizerProps {
  readonly workbook: WorkbookDocument;
  readonly sheetId?: DocumentId | undefined;
  readonly onChartImages: (images: ReadonlyMap<DocumentId, HTMLImageElement>) => void;
}

/**
 * Renders charts offscreen in light paper mode, serializes their SVGs with computed
 * styles, and delivers rasterized HTMLImageElements for Canvas 2D print & Page Layout.
 */
export function PrintChartRasterizer({
  workbook,
  sheetId,
  onChartImages,
}: PrintChartRasterizerProps) {
  const svgRefs = useRef(new Map<DocumentId, SVGSVGElement | null>());

  const charts = useMemo<readonly ChartDocument[]>(() => {
    const all = workbook.charts ?? [];
    if (all.length === 0) return [];
    if (sheetId !== undefined) {
      return all.filter(c => c.placement.sheetId === sheetId);
    }
    const visibleSheetIds = new Set(workbook.sheets.filter(s => !s.hidden).map(s => s.id));
    return all.filter(c => visibleSheetIds.has(c.placement.sheetId));
  }, [workbook.charts, workbook.sheets, sheetId]);

  const resolvedEntries = useMemo(
    () => charts.map(chart => ({
      chart,
      data: resolveChartData(workbook, chart),
      width: Math.max(1, Math.round(chart.placement.width)),
      height: Math.max(1, Math.round(chart.placement.height)),
      theme: workbook.theme,
    })),
    [workbook, charts],
  );

  useEffect(() => {
    if (resolvedEntries.length === 0) {
      onChartImages(new Map());
      return;
    }

    let cancelled = false;
    const objectUrls: string[] = [];

    const rafId = requestAnimationFrame(() => {
      if (cancelled) return;
      const loaded = new Map<DocumentId, HTMLImageElement>();
      const tasks = resolvedEntries.map(({ chart, width, height }) => new Promise<void>(resolve => {
        const svg = svgRefs.current.get(chart.id);
        if (!svg) {
          resolve();
          return;
        }
        try {
          const serialized = serializeChartSvg(svg, width, height);
          const blob = new Blob([serialized], { type: 'image/svg+xml;charset=utf-8' });
          const url = URL.createObjectURL(blob);
          objectUrls.push(url);
          const img = new Image();
          img.onload = () => {
            loaded.set(chart.id, img);
            URL.revokeObjectURL(url);
            resolve();
          };
          img.onerror = () => {
            URL.revokeObjectURL(url);
            resolve();
          };
          img.src = url;
        } catch {
          resolve();
        }
      }));

      Promise.all(tasks).then(() => {
        if (!cancelled) onChartImages(loaded);
      });
    });

    return () => {
      cancelled = true;
      cancelAnimationFrame(rafId);
      for (const url of objectUrls) {
        URL.revokeObjectURL(url);
      }
    };
  }, [resolvedEntries, onChartImages]);

  if (resolvedEntries.length === 0) return null;

  return (
    <div className="print-chart-stage" aria-hidden="true">
      {resolvedEntries.map(({ chart, data, width, height }) => (
        <div key={chart.id} style={{ width: `${width}px`, height: `${height}px` }}>
          <ChartCanvas
            chart={chart}
            data={data}
            width={width}
            height={height}
            interactive={false}
            printLight
            theme={workbook.theme}
            svgRef={node => {
              if (node) svgRefs.current.set(chart.id, node);
              else svgRefs.current.delete(chart.id);
            }}
          />
        </div>
      ))}
    </div>
  );
}
