import type { InkEffect, InkTool } from '../../core/ink';

export type DrawToolMode = 'select' | 'lasso' | 'eraser' | 'pen' | 'pencil' | 'highlighter';

export interface DrawPenSlot {
  readonly id: string;
  readonly label: string;
  readonly tool: InkTool;
  readonly colorRgb: string;
  readonly effect?: InkEffect;
  readonly width: number;
  readonly opacity: number;
  readonly variant: 'darkPen' | 'colorPen' | 'galaxyPen' | 'pencil' | 'highlighter';
}

export const defaultDrawPenSlots: readonly DrawPenSlot[] = [
  {
    id: 'pen-primary',
    label: 'Pen',
    tool: 'pen',
    colorRgb: 'F3F5F8',
    width: 2.5,
    opacity: 1,
    variant: 'darkPen',
  },
  {
    id: 'pen-red',
    label: 'Red Pen',
    tool: 'pen',
    colorRgb: 'EF4444',
    width: 2.5,
    opacity: 1,
    variant: 'colorPen',
  },
  {
    id: 'pen-galaxy',
    label: 'Galaxy Pen',
    tool: 'pen',
    colorRgb: '60A5FA',
    effect: 'galaxy',
    width: 3.5,
    opacity: 1,
    variant: 'galaxyPen',
  },
  {
    id: 'pencil',
    label: 'Pencil',
    tool: 'pencil',
    colorRgb: '9CA3AF',
    width: 2,
    opacity: 0.85,
    variant: 'pencil',
  },
  {
    id: 'highlighter',
    label: 'Highlighter',
    tool: 'highlighter',
    colorRgb: '00FF00',
    width: 14,
    opacity: 0.55,
    variant: 'highlighter',
  },
];

export const penThicknessPresets: readonly number[] = [1, 2, 2.5, 4, 6, 10];
export const highlighterThicknessPresets: readonly number[] = [8, 12, 14, 18, 24, 32];

export const drawInkPaletteColors: readonly { readonly hex: string; readonly label: string }[] = [
  { hex: 'F3F5F8', label: 'White' },
  { hex: '111827', label: 'Black' },
  { hex: 'EF4444', label: 'Red' },
  { hex: 'F97316', label: 'Orange' },
  { hex: 'FACC15', label: 'Yellow' },
  { hex: '00FF00', label: 'Bright Green' },
  { hex: '22C55E', label: 'Green' },
  { hex: '14B8A6', label: 'Teal' },
  { hex: '3B82F6', label: 'Blue' },
  { hex: '60A5FA', label: 'Sky Blue' },
  { hex: 'A855F7', label: 'Purple' },
  { hex: 'EC4899', label: 'Pink' },
  { hex: '9CA3AF', label: 'Gray' },
];

export const drawEffectOptions: readonly { readonly id: InkEffect; readonly label: string; readonly background: string }[] = [
  { id: 'solid', label: 'Solid', background: '#4b5563' },
  { id: 'galaxy', label: 'Galaxy', background: 'linear-gradient(135deg, #312e81 0%, #7c3aed 48%, #38bdf8 100%)' },
  { id: 'rainbow', label: 'Rainbow', background: 'linear-gradient(90deg, #ef4444, #f59e0b, #22c55e, #3b82f6, #a855f7)' },
  { id: 'gold', label: 'Gold', background: 'linear-gradient(135deg, #b45309 0%, #fbbf24 52%, #fef08a 100%)' },
  { id: 'silver', label: 'Silver', background: 'linear-gradient(135deg, #6b7280 0%, #e5e7eb 52%, #9ca3af 100%)' },
];

export function inkEffectGradientStops(effect: InkEffect | undefined): readonly { readonly offset: string; readonly color: string }[] {
  switch (effect) {
    case 'galaxy':
      return [
        { offset: '0%', color: '#4338ca' },
        { offset: '45%', color: '#a855f7' },
        { offset: '100%', color: '#38bdf8' },
      ];
    case 'rainbow':
      return [
        { offset: '0%', color: '#ef4444' },
        { offset: '25%', color: '#f59e0b' },
        { offset: '50%', color: '#22c55e' },
        { offset: '75%', color: '#3b82f6' },
        { offset: '100%', color: '#a855f7' },
      ];
    case 'gold':
      return [
        { offset: '0%', color: '#b45309' },
        { offset: '50%', color: '#fbbf24' },
        { offset: '100%', color: '#fef08a' },
      ];
    case 'silver':
      return [
        { offset: '0%', color: '#6b7280' },
        { offset: '50%', color: '#f3f4f6' },
        { offset: '100%', color: '#9ca3af' },
      ];
    default:
      return [];
  }
}
