export type MiniHorizontal = 'left' | 'center' | 'right';
export type MiniVertical = 'top' | 'middle' | 'bottom';

const horizontalPaths: Record<MiniHorizontal, string> = {
  left: 'M2 3.5 H14 M2 6.5 H10 M2 9.5 H14 M2 12.5 H9',
  center: 'M2 3.5 H14 M4 6.5 H12 M2 9.5 H14 M4.5 12.5 H11.5',
  right: 'M2 3.5 H14 M6 6.5 H14 M2 9.5 H14 M7 12.5 H14',
};

export const horizontalLabels: Record<MiniHorizontal, string> = { left: 'Align Left', center: 'Center', right: 'Align Right' };
export const verticalLabels: Record<MiniVertical, string> = { top: 'Top Align', middle: 'Middle Align', bottom: 'Bottom Align' };

export function HorizontalAlignIcon({ kind }: { readonly kind: MiniHorizontal }) {
  return (
    <svg width="14" height="14" viewBox="0 0 16 16" aria-hidden="true">
      <path d={horizontalPaths[kind]} stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" fill="none" />
    </svg>
  );
}

export function VerticalAlignIcon({ kind }: { readonly kind: MiniVertical }) {
  const edge = kind === 'top' ? 2.5 : kind === 'middle' ? 8 : 13.5;
  const lines = kind === 'top' ? [5.5, 8.5] : kind === 'middle' ? [5, 11] : [7.5, 10.5];
  return (
    <svg width="14" height="14" viewBox="0 0 16 16" aria-hidden="true">
      <line x1="2" y1={edge} x2="14" y2={edge} stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" />
      {lines.map(y => <line key={y} x1="4" y1={y} x2="12" y2={y} stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" />)}
    </svg>
  );
}
