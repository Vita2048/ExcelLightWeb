import type { DocumentId, WorkbookDocument } from './workbook';

export type SlicerStyleId =
  | 'SlicerStyleLight1'
  | 'SlicerStyleLight2'
  | 'SlicerStyleLight3'
  | 'SlicerStyleLight4'
  | 'SlicerStyleLight5'
  | 'SlicerStyleLight6'
  | 'SlicerStyleDark1'
  | 'SlicerStyleDark2'
  | 'SlicerStyleDark3'
  | 'SlicerStyleDark4'
  | 'SlicerStyleDark5'
  | 'SlicerStyleDark6';

export interface SlicerStyleSpec {
  readonly id: SlicerStyleId;
  readonly category: 'Light' | 'Dark';
  readonly label: string;
  readonly selectedBg: string;
  readonly selectedBorder: string;
  readonly selectedText: string;
  readonly headerBg: string;
  readonly cardBg: string;
  readonly unselectedBg: string;
}

export const slicerStyles: readonly SlicerStyleSpec[] = [
  { id: 'SlicerStyleLight1', category: 'Light', label: 'Light Blue', selectedBg: '#2b579a', selectedBorder: '#5b9bd5', selectedText: '#ffffff', headerBg: '#253244', cardBg: '#1f1f1f', unselectedBg: 'rgba(255, 255, 255, 0.03)' },
  { id: 'SlicerStyleLight2', category: 'Light', label: 'Light Orange', selectedBg: '#8c4318', selectedBorder: '#ed7d31', selectedText: '#ffffff', headerBg: '#3a281d', cardBg: '#1f1f1f', unselectedBg: 'rgba(255, 255, 255, 0.03)' },
  { id: 'SlicerStyleLight3', category: 'Light', label: 'Light Gray', selectedBg: '#595959', selectedBorder: '#a5a5a5', selectedText: '#ffffff', headerBg: '#2e2e2e', cardBg: '#1f1f1f', unselectedBg: 'rgba(255, 255, 255, 0.03)' },
  { id: 'SlicerStyleLight4', category: 'Light', label: 'Light Gold', selectedBg: '#8a6800', selectedBorder: '#ffc000', selectedText: '#ffffff', headerBg: '#382f15', cardBg: '#1f1f1f', unselectedBg: 'rgba(255, 255, 255, 0.03)' },
  { id: 'SlicerStyleLight5', category: 'Light', label: 'Light Teal', selectedBg: '#1c5f7a', selectedBorder: '#4472c4', selectedText: '#ffffff', headerBg: '#1e2f38', cardBg: '#1f1f1f', unselectedBg: 'rgba(255, 255, 255, 0.03)' },
  { id: 'SlicerStyleLight6', category: 'Light', label: 'Light Green', selectedBg: '#3b6a24', selectedBorder: '#70ad47', selectedText: '#ffffff', headerBg: '#24331d', cardBg: '#1f1f1f', unselectedBg: 'rgba(255, 255, 255, 0.03)' },
  { id: 'SlicerStyleDark1', category: 'Dark', label: 'Dark Blue', selectedBg: '#4472c4', selectedBorder: '#8faadc', selectedText: '#ffffff', headerBg: '#1d3666', cardBg: '#141a24', unselectedBg: 'rgba(68, 114, 196, 0.14)' },
  { id: 'SlicerStyleDark2', category: 'Dark', label: 'Dark Orange', selectedBg: '#c55a11', selectedBorder: '#f4b183', selectedText: '#ffffff', headerBg: '#5a2808', cardBg: '#211813', unselectedBg: 'rgba(197, 90, 17, 0.14)' },
  { id: 'SlicerStyleDark3', category: 'Dark', label: 'Dark Gray', selectedBg: '#6e6e6e', selectedBorder: '#bfbfbf', selectedText: '#ffffff', headerBg: '#333333', cardBg: '#181818', unselectedBg: 'rgba(165, 165, 165, 0.12)' },
  { id: 'SlicerStyleDark4', category: 'Dark', label: 'Dark Gold', selectedBg: '#bf9000', selectedBorder: '#ffd966', selectedText: '#ffffff', headerBg: '#543f00', cardBg: '#211c10', unselectedBg: 'rgba(191, 144, 0, 0.14)' },
  { id: 'SlicerStyleDark5', category: 'Dark', label: 'Dark Teal', selectedBg: '#2e75b6', selectedBorder: '#9dc3e6', selectedText: '#ffffff', headerBg: '#163c5e', cardBg: '#121b24', unselectedBg: 'rgba(46, 117, 182, 0.14)' },
  { id: 'SlicerStyleDark6', category: 'Dark', label: 'Dark Green', selectedBg: '#548235', selectedBorder: '#a9d18e', selectedText: '#ffffff', headerBg: '#273e18', cardBg: '#161e13', unselectedBg: 'rgba(84, 130, 53, 0.14)' },
];

const slicerStyleIds = new Set<string>(slicerStyles.map(s => s.id));

export function isValidSlicerStyle(value: string): value is SlicerStyleId {
  return slicerStyleIds.has(value);
}

export function resolveSlicerStyle(styleId: SlicerStyleId): SlicerStyleSpec {
  return slicerStyles.find(s => s.id === styleId) ?? slicerStyles[0]!;
}

export interface SlicerAnchor {
  readonly row: number;
  readonly column: number;
  readonly offsetX?: number;
  readonly offsetY?: number;
  readonly width: number;
  readonly height: number;
}

export interface SlicerDocument {
  readonly id: DocumentId;
  readonly name: string;
  readonly caption: string;
  readonly sheetId: DocumentId;
  readonly fieldName: string;
  readonly pivotIds: readonly DocumentId[];
  readonly anchor: SlicerAnchor;
  readonly columns: number;
  readonly style: SlicerStyleId;
  readonly selectedItems?: readonly string[];
  readonly showHeader?: boolean;
  readonly sortOrder?: 'asc' | 'desc';
  readonly buttonHeight?: number;
}

export function nextSlicerName(document: WorkbookDocument, baseName: string): string {
  const sanitized = baseName.replace(/[^A-Za-z0-9_]/gu, '_') || 'Slicer';
  const used = new Set((document.slicers ?? []).map(s => s.name.toUpperCase()));
  if (!used.has(sanitized.toUpperCase())) return sanitized;
  for (let i = 1; ; i++) {
    const candidate = `${sanitized}_${i}`;
    if (!used.has(candidate.toUpperCase())) return candidate;
  }
}
