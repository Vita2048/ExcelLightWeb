import type {
  ShapeCustomPoint,
  ShapeCustomSubpath,
  ShapeCustomVertex,
} from './drawing';

import { evaluateEcmaPresetGeometry, getEcmaAdjustmentHandles, updateEcmaAdjustmentsFromPoint } from './ecma376-geometry';
export const shapePresets = [
  // Open / Freeform Lines (rendered as shapes)
  'curve',
  'freeformShape',
  'scribble',
  // Rectangles
  'rect',
  'roundRect',
  'snip1Rect',
  'snip2SameRect',
  'snip2DiagRect',
  'snipRoundRect',
  'round1Rect',
  'round2SameRect',
  'round2DiagRect',
  // Basic Shapes
  'textBox',
  'ellipse',
  'triangle',
  'rtTriangle',
  'parallelogram',
  'trapezoid',
  'diamond',
  'pentagon',
  'hexagon',
  'heptagon',
  'octagon',
  'decagon',
  'dodecagon',
  'pie',
  'chord',
  'teardrop',
  'frame',
  'halfFrame',
  'corner',
  'diagStripe',
  'plus',
  'plaque',
  'can',
  'cube',
  'bevel',
  'donut',
  'noSmoking',
  'blockArc',
  'foldedCorner',
  'smileyFace',
  'heart',
  'lightningBolt',
  'sun',
  'moon',
  'cloud',
  'arc',
  'leftBracket',
  'rightBracket',
  'leftBrace',
  'rightBrace',
  'bracketPair',
  'bracePair',
  // Block Arrows
  'rightArrow',
  'leftArrow',
  'upArrow',
  'downArrow',
  'leftRightArrow',
  'upDownArrow',
  'quadArrow',
  'leftRightUpArrow',
  'bentArrow',
  'uturnArrow',
  'leftUpArrow',
  'bentUpArrow',
  'curvedRightArrow',
  'curvedLeftArrow',
  'curvedUpArrow',
  'curvedDownArrow',
  'stripedRightArrow',
  'notchedRightArrow',
  'homePlate',
  'chevron',
  'rightArrowCallout',
  'downArrowCallout',
  'leftArrowCallout',
  'upArrowCallout',
  'leftRightArrowCallout',
  'quadArrowCallout',
  'circularArrow',
  // Equation Shapes
  'mathPlus',
  'mathMinus',
  'mathMultiply',
  'mathDivide',
  'mathEqual',
  'mathNotEqual',
  // Flowchart
  'flowChartProcess',
  'flowChartAlternateProcess',
  'flowChartDecision',
  'flowChartInputOutput',
  'flowChartPredefinedProcess',
  'flowChartInternalStorage',
  'flowChartDocument',
  'flowChartMultidocument',
  'flowChartTerminator',
  'flowChartPreparation',
  'flowChartManualInput',
  'flowChartManualOperation',
  'flowChartConnector',
  'flowChartOffpageConnector',
  'flowChartPunchedCard',
  'flowChartPunchedTape',
  'flowChartSummingJunction',
  'flowChartOr',
  'flowChartCollate',
  'flowChartSort',
  'flowChartExtract',
  'flowChartMerge',
  'flowChartOnlineStorage',
  'flowChartDelay',
  'flowChartMagneticTape',
  'flowChartMagneticDisk',
  'flowChartMagneticDrum',
  'flowChartDisplay',
  // Stars and Banners
  'irregularSeal1',
  'irregularSeal2',
  'star4',
  'star5',
  'star6',
  'star7',
  'star8',
  'star10',
  'star12',
  'star16',
  'star24',
  'star32',
  'ribbon',
  'ribbon2',
  'ellipseRibbon',
  'ellipseRibbon2',
  'verticalScroll',
  'horizontalScroll',
  'wave',
  'doubleWave',
  // Callouts
  'wedgeRectCallout',
  'wedgeRoundRectCallout',
  'wedgeEllipseCallout',
  'cloudCallout',
  'callout1',
  'callout2',
  'callout3',
  'accentCallout1',
  'accentCallout2',
  'accentCallout3',
  'borderCallout1',
  'borderCallout2',
  'borderCallout3',
  'accentBorderCallout1',
  'accentBorderCallout2',
  'accentBorderCallout3',
] as const;

export type ShapePreset = (typeof shapePresets)[number];

export const connectorRoutings = ['straight', 'elbow', 'curved'] as const;
export type ConnectorRouting = (typeof connectorRoutings)[number];

export const connectorArrowHeads = ['none', 'triangle', 'stealth', 'diamond', 'oval', 'open'] as const;
export type ConnectorArrowHead = (typeof connectorArrowHeads)[number];

export type ShapeGalleryCategoryId =
  | 'lines'
  | 'rectangles'
  | 'basic'
  | 'blockArrows'
  | 'equation'
  | 'flowchart'
  | 'starsAndBanners'
  | 'callouts';

export interface ShapeGalleryItem {
  readonly id: string;
  readonly label: string;
  readonly category: ShapeGalleryCategoryId;
  readonly kind: 'shape' | 'connector';
  readonly preset?: ShapePreset;
  readonly routing?: ConnectorRouting;
  readonly startArrow?: ConnectorArrowHead;
  readonly endArrow?: ConnectorArrowHead;
}

export interface ShapeGalleryCategory {
  readonly id: ShapeGalleryCategoryId;
  readonly label: string;
  readonly items: readonly ShapeGalleryItem[];
}

export const shapeGalleryCategories: readonly ShapeGalleryCategory[] = [
  {
    id: 'lines',
    label: 'Lines',
    items: [
      { id: 'line', label: 'Line', category: 'lines', kind: 'connector', routing: 'straight', startArrow: 'none', endArrow: 'none' },
      { id: 'lineArrow', label: 'Line Arrow', category: 'lines', kind: 'connector', routing: 'straight', startArrow: 'none', endArrow: 'triangle' },
      { id: 'lineDoubleArrow', label: 'Line Arrow: Double', category: 'lines', kind: 'connector', routing: 'straight', startArrow: 'triangle', endArrow: 'triangle' },
      { id: 'elbowConnector', label: 'Connector: Elbow', category: 'lines', kind: 'connector', routing: 'elbow', startArrow: 'none', endArrow: 'none' },
      { id: 'elbowArrow', label: 'Connector: Elbow Arrow', category: 'lines', kind: 'connector', routing: 'elbow', startArrow: 'none', endArrow: 'triangle' },
      { id: 'elbowDoubleArrow', label: 'Connector: Elbow Double Arrow', category: 'lines', kind: 'connector', routing: 'elbow', startArrow: 'triangle', endArrow: 'triangle' },
      { id: 'curvedConnector', label: 'Connector: Curved', category: 'lines', kind: 'connector', routing: 'curved', startArrow: 'none', endArrow: 'none' },
      { id: 'curvedArrow', label: 'Connector: Curved Arrow', category: 'lines', kind: 'connector', routing: 'curved', startArrow: 'none', endArrow: 'triangle' },
      { id: 'curvedDoubleArrow', label: 'Connector: Curved Double Arrow', category: 'lines', kind: 'connector', routing: 'curved', startArrow: 'triangle', endArrow: 'triangle' },
      { id: 'curve', label: 'Curve', category: 'lines', kind: 'shape', preset: 'curve' },
      { id: 'freeformShape', label: 'Freeform: Shape', category: 'lines', kind: 'shape', preset: 'freeformShape' },
      { id: 'scribble', label: 'Freeform: Scribble', category: 'lines', kind: 'shape', preset: 'scribble' },
    ],
  },
  {
    id: 'rectangles',
    label: 'Rectangles',
    items: [
      { id: 'rect', label: 'Rectangle', category: 'rectangles', kind: 'shape', preset: 'rect' },
      { id: 'roundRect', label: 'Rectangle: Rounded Corners', category: 'rectangles', kind: 'shape', preset: 'roundRect' },
      { id: 'snip1Rect', label: 'Rectangle: Snip Single Corner', category: 'rectangles', kind: 'shape', preset: 'snip1Rect' },
      { id: 'snip2SameRect', label: 'Rectangle: Snip Same Side Corner', category: 'rectangles', kind: 'shape', preset: 'snip2SameRect' },
      { id: 'snip2DiagRect', label: 'Rectangle: Snip Diagonal Corner', category: 'rectangles', kind: 'shape', preset: 'snip2DiagRect' },
      { id: 'snipRoundRect', label: 'Rectangle: Snip and Round Single Corner', category: 'rectangles', kind: 'shape', preset: 'snipRoundRect' },
      { id: 'round1Rect', label: 'Rectangle: Round Single Corner', category: 'rectangles', kind: 'shape', preset: 'round1Rect' },
      { id: 'round2SameRect', label: 'Rectangle: Round Same Side Corner', category: 'rectangles', kind: 'shape', preset: 'round2SameRect' },
      { id: 'round2DiagRect', label: 'Rectangle: Round Diagonal Corner', category: 'rectangles', kind: 'shape', preset: 'round2DiagRect' },
    ],
  },
  {
    id: 'basic',
    label: 'Basic Shapes',
    items: [
      { id: 'textBox', label: 'Text Box', category: 'basic', kind: 'shape', preset: 'textBox' },
      { id: 'ellipse', label: 'Oval', category: 'basic', kind: 'shape', preset: 'ellipse' },
      { id: 'triangle', label: 'Triangle: Isosceles', category: 'basic', kind: 'shape', preset: 'triangle' },
      { id: 'rtTriangle', label: 'Triangle: Right', category: 'basic', kind: 'shape', preset: 'rtTriangle' },
      { id: 'parallelogram', label: 'Parallelogram', category: 'basic', kind: 'shape', preset: 'parallelogram' },
      { id: 'trapezoid', label: 'Trapezoid', category: 'basic', kind: 'shape', preset: 'trapezoid' },
      { id: 'diamond', label: 'Diamond', category: 'basic', kind: 'shape', preset: 'diamond' },
      { id: 'pentagon', label: 'Pentagon: Regular', category: 'basic', kind: 'shape', preset: 'pentagon' },
      { id: 'hexagon', label: 'Hexagon', category: 'basic', kind: 'shape', preset: 'hexagon' },
      { id: 'heptagon', label: 'Heptagon', category: 'basic', kind: 'shape', preset: 'heptagon' },
      { id: 'octagon', label: 'Octagon', category: 'basic', kind: 'shape', preset: 'octagon' },
      { id: 'decagon', label: 'Decagon', category: 'basic', kind: 'shape', preset: 'decagon' },
      { id: 'dodecagon', label: 'Dodecagon', category: 'basic', kind: 'shape', preset: 'dodecagon' },
      { id: 'pie', label: 'Pie', category: 'basic', kind: 'shape', preset: 'pie' },
      { id: 'chord', label: 'Chord', category: 'basic', kind: 'shape', preset: 'chord' },
      { id: 'teardrop', label: 'Teardrop', category: 'basic', kind: 'shape', preset: 'teardrop' },
      { id: 'frame', label: 'Frame', category: 'basic', kind: 'shape', preset: 'frame' },
      { id: 'halfFrame', label: 'Half Frame', category: 'basic', kind: 'shape', preset: 'halfFrame' },
      { id: 'corner', label: 'L-Shape', category: 'basic', kind: 'shape', preset: 'corner' },
      { id: 'diagStripe', label: 'Diagonal Stripe', category: 'basic', kind: 'shape', preset: 'diagStripe' },
      { id: 'plus', label: 'Cross', category: 'basic', kind: 'shape', preset: 'plus' },
      { id: 'plaque', label: 'Plaque', category: 'basic', kind: 'shape', preset: 'plaque' },
      { id: 'can', label: 'Can', category: 'basic', kind: 'shape', preset: 'can' },
      { id: 'cube', label: 'Cube', category: 'basic', kind: 'shape', preset: 'cube' },
      { id: 'bevel', label: 'Bevel', category: 'basic', kind: 'shape', preset: 'bevel' },
      { id: 'donut', label: 'Donut', category: 'basic', kind: 'shape', preset: 'donut' },
      { id: 'noSmoking', label: '"No" Symbol', category: 'basic', kind: 'shape', preset: 'noSmoking' },
      { id: 'blockArc', label: 'Block Arc', category: 'basic', kind: 'shape', preset: 'blockArc' },
      { id: 'foldedCorner', label: 'Folded Corner', category: 'basic', kind: 'shape', preset: 'foldedCorner' },
      { id: 'smileyFace', label: 'Smiley Face', category: 'basic', kind: 'shape', preset: 'smileyFace' },
      { id: 'heart', label: 'Heart', category: 'basic', kind: 'shape', preset: 'heart' },
      { id: 'lightningBolt', label: 'Lightning Bolt', category: 'basic', kind: 'shape', preset: 'lightningBolt' },
      { id: 'sun', label: 'Sun', category: 'basic', kind: 'shape', preset: 'sun' },
      { id: 'moon', label: 'Moon', category: 'basic', kind: 'shape', preset: 'moon' },
      { id: 'cloud', label: 'Cloud', category: 'basic', kind: 'shape', preset: 'cloud' },
      { id: 'arc', label: 'Arc', category: 'basic', kind: 'shape', preset: 'arc' },
      { id: 'leftBracket', label: 'Left Bracket', category: 'basic', kind: 'shape', preset: 'leftBracket' },
      { id: 'rightBracket', label: 'Right Bracket', category: 'basic', kind: 'shape', preset: 'rightBracket' },
      { id: 'leftBrace', label: 'Left Brace', category: 'basic', kind: 'shape', preset: 'leftBrace' },
      { id: 'rightBrace', label: 'Right Brace', category: 'basic', kind: 'shape', preset: 'rightBrace' },
      { id: 'bracketPair', label: 'Double Bracket', category: 'basic', kind: 'shape', preset: 'bracketPair' },
      { id: 'bracePair', label: 'Double Brace', category: 'basic', kind: 'shape', preset: 'bracePair' },
    ],
  },
  {
    id: 'blockArrows',
    label: 'Block Arrows',
    items: [
      { id: 'rightArrow', label: 'Arrow: Right', category: 'blockArrows', kind: 'shape', preset: 'rightArrow' },
      { id: 'leftArrow', label: 'Arrow: Left', category: 'blockArrows', kind: 'shape', preset: 'leftArrow' },
      { id: 'upArrow', label: 'Arrow: Up', category: 'blockArrows', kind: 'shape', preset: 'upArrow' },
      { id: 'downArrow', label: 'Arrow: Down', category: 'blockArrows', kind: 'shape', preset: 'downArrow' },
      { id: 'leftRightArrow', label: 'Arrow: Left-Right', category: 'blockArrows', kind: 'shape', preset: 'leftRightArrow' },
      { id: 'upDownArrow', label: 'Arrow: Up-Down', category: 'blockArrows', kind: 'shape', preset: 'upDownArrow' },
      { id: 'quadArrow', label: 'Arrow: Quad', category: 'blockArrows', kind: 'shape', preset: 'quadArrow' },
      { id: 'leftRightUpArrow', label: 'Arrow: Left-Right-Up', category: 'blockArrows', kind: 'shape', preset: 'leftRightUpArrow' },
      { id: 'bentArrow', label: 'Arrow: Bent', category: 'blockArrows', kind: 'shape', preset: 'bentArrow' },
      { id: 'uturnArrow', label: 'Arrow: U-Turn', category: 'blockArrows', kind: 'shape', preset: 'uturnArrow' },
      { id: 'leftUpArrow', label: 'Arrow: Left-Up', category: 'blockArrows', kind: 'shape', preset: 'leftUpArrow' },
      { id: 'bentUpArrow', label: 'Arrow: Bent Up', category: 'blockArrows', kind: 'shape', preset: 'bentUpArrow' },
      { id: 'curvedRightArrow', label: 'Arrow: Curved Right', category: 'blockArrows', kind: 'shape', preset: 'curvedRightArrow' },
      { id: 'curvedLeftArrow', label: 'Arrow: Curved Left', category: 'blockArrows', kind: 'shape', preset: 'curvedLeftArrow' },
      { id: 'curvedUpArrow', label: 'Arrow: Curved Up', category: 'blockArrows', kind: 'shape', preset: 'curvedUpArrow' },
      { id: 'curvedDownArrow', label: 'Arrow: Curved Down', category: 'blockArrows', kind: 'shape', preset: 'curvedDownArrow' },
      { id: 'stripedRightArrow', label: 'Arrow: Striped Right', category: 'blockArrows', kind: 'shape', preset: 'stripedRightArrow' },
      { id: 'notchedRightArrow', label: 'Arrow: Notched Right', category: 'blockArrows', kind: 'shape', preset: 'notchedRightArrow' },
      { id: 'homePlate', label: 'Arrow: Pentagon', category: 'blockArrows', kind: 'shape', preset: 'homePlate' },
      { id: 'chevron', label: 'Arrow: Chevron', category: 'blockArrows', kind: 'shape', preset: 'chevron' },
      { id: 'rightArrowCallout', label: 'Callout: Right Arrow', category: 'blockArrows', kind: 'shape', preset: 'rightArrowCallout' },
      { id: 'downArrowCallout', label: 'Callout: Down Arrow', category: 'blockArrows', kind: 'shape', preset: 'downArrowCallout' },
      { id: 'leftArrowCallout', label: 'Callout: Left Arrow', category: 'blockArrows', kind: 'shape', preset: 'leftArrowCallout' },
      { id: 'upArrowCallout', label: 'Callout: Up Arrow', category: 'blockArrows', kind: 'shape', preset: 'upArrowCallout' },
      { id: 'leftRightArrowCallout', label: 'Callout: Left-Right Arrow', category: 'blockArrows', kind: 'shape', preset: 'leftRightArrowCallout' },
      { id: 'quadArrowCallout', label: 'Callout: Quad Arrow', category: 'blockArrows', kind: 'shape', preset: 'quadArrowCallout' },
      { id: 'circularArrow', label: 'Arrow: Circular', category: 'blockArrows', kind: 'shape', preset: 'circularArrow' },
    ],
  },
  {
    id: 'equation',
    label: 'Equation Shapes',
    items: [
      { id: 'mathPlus', label: 'Plus', category: 'equation', kind: 'shape', preset: 'mathPlus' },
      { id: 'mathMinus', label: 'Minus', category: 'equation', kind: 'shape', preset: 'mathMinus' },
      { id: 'mathMultiply', label: 'Multiply', category: 'equation', kind: 'shape', preset: 'mathMultiply' },
      { id: 'mathDivide', label: 'Division', category: 'equation', kind: 'shape', preset: 'mathDivide' },
      { id: 'mathEqual', label: 'Equal', category: 'equation', kind: 'shape', preset: 'mathEqual' },
      { id: 'mathNotEqual', label: 'Not Equal', category: 'equation', kind: 'shape', preset: 'mathNotEqual' },
    ],
  },
  {
    id: 'flowchart',
    label: 'Flowchart',
    items: [
      { id: 'flowChartProcess', label: 'Flowchart: Process', category: 'flowchart', kind: 'shape', preset: 'flowChartProcess' },
      { id: 'flowChartAlternateProcess', label: 'Flowchart: Alternate Process', category: 'flowchart', kind: 'shape', preset: 'flowChartAlternateProcess' },
      { id: 'flowChartDecision', label: 'Flowchart: Decision', category: 'flowchart', kind: 'shape', preset: 'flowChartDecision' },
      { id: 'flowChartInputOutput', label: 'Flowchart: Data', category: 'flowchart', kind: 'shape', preset: 'flowChartInputOutput' },
      { id: 'flowChartPredefinedProcess', label: 'Flowchart: Predefined Process', category: 'flowchart', kind: 'shape', preset: 'flowChartPredefinedProcess' },
      { id: 'flowChartInternalStorage', label: 'Flowchart: Internal Storage', category: 'flowchart', kind: 'shape', preset: 'flowChartInternalStorage' },
      { id: 'flowChartDocument', label: 'Flowchart: Document', category: 'flowchart', kind: 'shape', preset: 'flowChartDocument' },
      { id: 'flowChartMultidocument', label: 'Flowchart: Multidocument', category: 'flowchart', kind: 'shape', preset: 'flowChartMultidocument' },
      { id: 'flowChartTerminator', label: 'Flowchart: Terminator', category: 'flowchart', kind: 'shape', preset: 'flowChartTerminator' },
      { id: 'flowChartPreparation', label: 'Flowchart: Preparation', category: 'flowchart', kind: 'shape', preset: 'flowChartPreparation' },
      { id: 'flowChartManualInput', label: 'Flowchart: Manual Input', category: 'flowchart', kind: 'shape', preset: 'flowChartManualInput' },
      { id: 'flowChartManualOperation', label: 'Flowchart: Manual Operation', category: 'flowchart', kind: 'shape', preset: 'flowChartManualOperation' },
      { id: 'flowChartConnector', label: 'Flowchart: Connector', category: 'flowchart', kind: 'shape', preset: 'flowChartConnector' },
      { id: 'flowChartOffpageConnector', label: 'Flowchart: Off-page Connector', category: 'flowchart', kind: 'shape', preset: 'flowChartOffpageConnector' },
      { id: 'flowChartPunchedCard', label: 'Flowchart: Card', category: 'flowchart', kind: 'shape', preset: 'flowChartPunchedCard' },
      { id: 'flowChartPunchedTape', label: 'Flowchart: Punched Tape', category: 'flowchart', kind: 'shape', preset: 'flowChartPunchedTape' },
      { id: 'flowChartSummingJunction', label: 'Flowchart: Summing Junction', category: 'flowchart', kind: 'shape', preset: 'flowChartSummingJunction' },
      { id: 'flowChartOr', label: 'Flowchart: Or', category: 'flowchart', kind: 'shape', preset: 'flowChartOr' },
      { id: 'flowChartCollate', label: 'Flowchart: Collate', category: 'flowchart', kind: 'shape', preset: 'flowChartCollate' },
      { id: 'flowChartSort', label: 'Flowchart: Sort', category: 'flowchart', kind: 'shape', preset: 'flowChartSort' },
      { id: 'flowChartExtract', label: 'Flowchart: Extract', category: 'flowchart', kind: 'shape', preset: 'flowChartExtract' },
      { id: 'flowChartMerge', label: 'Flowchart: Merge', category: 'flowchart', kind: 'shape', preset: 'flowChartMerge' },
      { id: 'flowChartOnlineStorage', label: 'Flowchart: Stored Data', category: 'flowchart', kind: 'shape', preset: 'flowChartOnlineStorage' },
      { id: 'flowChartDelay', label: 'Flowchart: Delay', category: 'flowchart', kind: 'shape', preset: 'flowChartDelay' },
      { id: 'flowChartMagneticTape', label: 'Flowchart: Sequential Access Storage', category: 'flowchart', kind: 'shape', preset: 'flowChartMagneticTape' },
      { id: 'flowChartMagneticDisk', label: 'Flowchart: Magnetic Disk', category: 'flowchart', kind: 'shape', preset: 'flowChartMagneticDisk' },
      { id: 'flowChartMagneticDrum', label: 'Flowchart: Direct Access Storage', category: 'flowchart', kind: 'shape', preset: 'flowChartMagneticDrum' },
      { id: 'flowChartDisplay', label: 'Flowchart: Display', category: 'flowchart', kind: 'shape', preset: 'flowChartDisplay' },
    ],
  },
  {
    id: 'starsAndBanners',
    label: 'Stars and Banners',
    items: [
      { id: 'irregularSeal1', label: 'Explosion: 8 Points', category: 'starsAndBanners', kind: 'shape', preset: 'irregularSeal1' },
      { id: 'irregularSeal2', label: 'Explosion: 14 Points', category: 'starsAndBanners', kind: 'shape', preset: 'irregularSeal2' },
      { id: 'star4', label: 'Star: 4 Points', category: 'starsAndBanners', kind: 'shape', preset: 'star4' },
      { id: 'star5', label: 'Star: 5 Points', category: 'starsAndBanners', kind: 'shape', preset: 'star5' },
      { id: 'star6', label: 'Star: 6 Points', category: 'starsAndBanners', kind: 'shape', preset: 'star6' },
      { id: 'star7', label: 'Star: 7 Points', category: 'starsAndBanners', kind: 'shape', preset: 'star7' },
      { id: 'star8', label: 'Star: 8 Points', category: 'starsAndBanners', kind: 'shape', preset: 'star8' },
      { id: 'star10', label: 'Star: 10 Points', category: 'starsAndBanners', kind: 'shape', preset: 'star10' },
      { id: 'star12', label: 'Star: 12 Points', category: 'starsAndBanners', kind: 'shape', preset: 'star12' },
      { id: 'star16', label: 'Star: 16 Points', category: 'starsAndBanners', kind: 'shape', preset: 'star16' },
      { id: 'star24', label: 'Star: 24 Points', category: 'starsAndBanners', kind: 'shape', preset: 'star24' },
      { id: 'star32', label: 'Star: 32 Points', category: 'starsAndBanners', kind: 'shape', preset: 'star32' },
      { id: 'ribbon', label: 'Ribbon: Down', category: 'starsAndBanners', kind: 'shape', preset: 'ribbon' },
      { id: 'ribbon2', label: 'Ribbon: Up', category: 'starsAndBanners', kind: 'shape', preset: 'ribbon2' },
      { id: 'ellipseRibbon', label: 'Ribbon: Curved Down', category: 'starsAndBanners', kind: 'shape', preset: 'ellipseRibbon' },
      { id: 'ellipseRibbon2', label: 'Ribbon: Curved Up', category: 'starsAndBanners', kind: 'shape', preset: 'ellipseRibbon2' },
      { id: 'verticalScroll', label: 'Scroll: Vertical', category: 'starsAndBanners', kind: 'shape', preset: 'verticalScroll' },
      { id: 'horizontalScroll', label: 'Scroll: Horizontal', category: 'starsAndBanners', kind: 'shape', preset: 'horizontalScroll' },
      { id: 'wave', label: 'Wave', category: 'starsAndBanners', kind: 'shape', preset: 'wave' },
      { id: 'doubleWave', label: 'Double Wave', category: 'starsAndBanners', kind: 'shape', preset: 'doubleWave' },
    ],
  },
  {
    id: 'callouts',
    label: 'Callouts',
    items: [
      { id: 'wedgeRectCallout', label: 'Callout: Rectangular', category: 'callouts', kind: 'shape', preset: 'wedgeRectCallout' },
      { id: 'wedgeRoundRectCallout', label: 'Callout: Rounded Rectangular', category: 'callouts', kind: 'shape', preset: 'wedgeRoundRectCallout' },
      { id: 'wedgeEllipseCallout', label: 'Callout: Oval', category: 'callouts', kind: 'shape', preset: 'wedgeEllipseCallout' },
      { id: 'cloudCallout', label: 'Callout: Cloud', category: 'callouts', kind: 'shape', preset: 'cloudCallout' },
      { id: 'callout1', label: 'Callout: Line 1 (No Border)', category: 'callouts', kind: 'shape', preset: 'callout1' },
      { id: 'callout2', label: 'Callout: Line 2 (No Border)', category: 'callouts', kind: 'shape', preset: 'callout2' },
      { id: 'callout3', label: 'Callout: Line 3 (No Border)', category: 'callouts', kind: 'shape', preset: 'callout3' },
      { id: 'accentCallout1', label: 'Callout: Line 1 (Accent Bar)', category: 'callouts', kind: 'shape', preset: 'accentCallout1' },
      { id: 'accentCallout2', label: 'Callout: Line 2 (Accent Bar)', category: 'callouts', kind: 'shape', preset: 'accentCallout2' },
      { id: 'accentCallout3', label: 'Callout: Line 3 (Accent Bar)', category: 'callouts', kind: 'shape', preset: 'accentCallout3' },
      { id: 'borderCallout1', label: 'Callout: Line 1', category: 'callouts', kind: 'shape', preset: 'borderCallout1' },
      { id: 'borderCallout2', label: 'Callout: Line 2', category: 'callouts', kind: 'shape', preset: 'borderCallout2' },
      { id: 'borderCallout3', label: 'Callout: Line 3', category: 'callouts', kind: 'shape', preset: 'borderCallout3' },
      { id: 'accentBorderCallout1', label: 'Callout: Line 1 (Border and Accent Bar)', category: 'callouts', kind: 'shape', preset: 'accentBorderCallout1' },
      { id: 'accentBorderCallout2', label: 'Callout: Line 2 (Border and Accent Bar)', category: 'callouts', kind: 'shape', preset: 'accentBorderCallout2' },
      { id: 'accentBorderCallout3', label: 'Callout: Line 3 (Border and Accent Bar)', category: 'callouts', kind: 'shape', preset: 'accentBorderCallout3' },
    ],
  },
];

export const allShapeGalleryItems: readonly ShapeGalleryItem[] = shapeGalleryCategories.flatMap(category => category.items);

export const defaultRecentShapeIds: readonly string[] = [
  'textBox',
  'line',
  'lineArrow',
  'rect',
  'ellipse',
  'roundRect',
  'triangle',
  'elbowConnector',
  'elbowArrow',
  'rightArrow',
  'downArrow',
  'scribble',
  'arc',
  'curve',
  'leftBrace',
  'rightBrace',
  'star5',
];

export function findShapeGalleryItem(id: string): ShapeGalleryItem | undefined {
  return allShapeGalleryItems.find(item => item.id === id);
}

export function isValidShapePreset(value: unknown): value is ShapePreset {
  return typeof value === 'string' && (shapePresets as readonly string[]).includes(value);
}

export function isValidConnectorRouting(value: unknown): value is ConnectorRouting {
  return typeof value === 'string' && (connectorRoutings as readonly string[]).includes(value);
}

export function isValidConnectorArrowHead(value: unknown): value is ConnectorArrowHead {
  return typeof value === 'string' && (connectorArrowHeads as readonly string[]).includes(value);
}

export function shapeDisplayNamePrefix(preset: ShapePreset): string {
  switch (preset) {
    case 'textBox': return 'TextBox';
    case 'ellipse': return 'Oval';
    case 'triangle':
    case 'rtTriangle': return 'Triangle';
    case 'diamond': return 'Diamond';
    case 'rightArrow':
    case 'leftArrow':
    case 'upArrow':
    case 'downArrow':
    case 'leftRightArrow':
    case 'upDownArrow':
    case 'quadArrow':
    case 'leftRightUpArrow':
    case 'bentArrow':
    case 'uturnArrow':
    case 'leftUpArrow':
    case 'bentUpArrow':
    case 'curvedRightArrow':
    case 'curvedLeftArrow':
    case 'curvedUpArrow':
    case 'curvedDownArrow':
    case 'stripedRightArrow':
    case 'notchedRightArrow':
    case 'circularArrow':
      return 'Arrow';
    default:
      return 'Shape';
  }
}

export function connectorDisplayNamePrefix(routing: ConnectorRouting): string {
  switch (routing) {
    case 'straight': return 'Straight Connector';
    case 'elbow': return 'Elbow Connector';
    case 'curved': return 'Curved Connector';
  }
}

export interface ShapeSvgPathSegment {
  readonly d: string;
  readonly fillRule?: 'evenodd' | 'nonzero';
  readonly noFill?: boolean;
  readonly noStroke?: boolean;
  readonly shade?: 'darken' | 'lighten';
}


export interface ShapeSvgGeometry {
  readonly paths: readonly ShapeSvgPathSegment[];
  readonly textInsets?: {
    readonly top: number;
    readonly right: number;
    readonly bottom: number;
    readonly left: number;
  };
}

export interface ShapeAdjustmentHandle {
  readonly key: string;
  readonly label: string;
  readonly x: number;
  readonly y: number;
  readonly mode: 'x' | 'y' | 'xy';
}

function clampVal(value: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, value));
}

function fmt(n: number): string {
  return Number(n.toFixed(2)).toString();
}

export function buildShapeSvgPaths(
  preset: ShapePreset,
  width: number,
  height: number,
  adjustments?: Readonly<Record<string, number>>,
): ShapeSvgGeometry {
  const w = Math.max(1, width);
  const h = Math.max(1, height);
  switch (preset) {
    case 'curve':
      return {
        paths: [{
          d: `M 0 ${fmt(h * 0.85)} C ${fmt(w * 0.15)} ${fmt(h * 0.15)} ${fmt(w * 0.45)} ${fmt(h * 0.95)} ${fmt(w * 0.65)} ${fmt(h * 0.35)} C ${fmt(w * 0.8)} ${fmt(h * 0.05)} ${fmt(w * 0.92)} ${fmt(h * 0.35)} ${fmt(w)} ${fmt(h * 0.72)}`,
          noFill: true,
        }],
      };
    case 'freeformShape':
      return {
        paths: [{
          d: `M ${fmt(w * 0.12)} ${fmt(h * 0.28)} L ${fmt(w * 0.78)} ${fmt(h * 0.08)} C ${fmt(w * 0.98)} ${fmt(h * 0.2)} ${fmt(w * 0.95)} ${fmt(h * 0.78)} ${fmt(w * 0.7)} ${fmt(h * 0.88)} L ${fmt(w * 0.18)} ${fmt(h * 0.92)} C ${fmt(w * 0.02)} ${fmt(h * 0.72)} ${fmt(w * 0.04)} ${fmt(h * 0.42)} ${fmt(w * 0.12)} ${fmt(h * 0.28)} Z`,
        }],
      };
    case 'scribble':
      return {
        paths: [{
          d: `M ${fmt(w * 0.08)} ${fmt(h * 0.78)} C ${fmt(w * 0.22)} ${fmt(h * 0.08)} ${fmt(w * 0.42)} ${fmt(h * 0.12)} ${fmt(w * 0.36)} ${fmt(h * 0.62)} C ${fmt(w * 0.32)} ${fmt(h * 0.9)} ${fmt(w * 0.56)} ${fmt(h * 0.92)} ${fmt(w * 0.68)} ${fmt(h * 0.44)} C ${fmt(w * 0.76)} ${fmt(h * 0.16)} ${fmt(w * 0.96)} ${fmt(h * 0.36)} ${fmt(w * 0.88)} ${fmt(h * 0.72)}`,
          noFill: true,
        }],
      };
    default: {
      const ecma = evaluateEcmaPresetGeometry(preset, w, h, adjustments);
      if (ecma) return ecma;
      return { paths: [{ d: `M 0 0 H ${fmt(w)} V ${fmt(h)} H 0 Z` }] };
    }
  }
}

export function getShapeAdjustmentHandles(
  preset: ShapePreset,
  width: number,
  height: number,
  adjustments?: Readonly<Record<string, number>>,
): readonly ShapeAdjustmentHandle[] {
  return getEcmaAdjustmentHandles(preset, width, height, adjustments) ?? [];
}

export function updateShapeAdjustmentsFromPoint(
  preset: ShapePreset,
  key: string,
  x: number,
  y: number,
  width: number,
  height: number,
  current?: Readonly<Record<string, number>>,
): Record<string, number> {
  return updateEcmaAdjustmentsFromPoint(preset, key, x, y, width, height, current) ?? { ...current };
}

export function getConnectorAdjustmentHandle(
  routing: ConnectorRouting,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  adjustments?: Readonly<Record<string, number>>,
): ShapeAdjustmentHandle | undefined {
  if (routing === 'straight') return undefined;
  const ratio = clampVal(adjustments?.adj1 ?? 0.5, 0.05, 0.95);
  const dx = x2 - x1;
  const dy = y2 - y1;
  if (routing === 'elbow') {
    return {
      key: 'adj1',
      label: 'Adjust elbow bend',
      x: x1 + dx * ratio,
      y: (y1 + y2) / 2,
      mode: 'x',
    };
  }
  if (Math.abs(dx) >= Math.abs(dy)) {
    return {
      key: 'adj1',
      label: 'Adjust curve bend',
      x: x1 + dx * ratio,
      y: (y1 + y2) / 2,
      mode: 'x',
    };
  }
  return {
    key: 'adj1',
    label: 'Adjust curve bend',
    x: (x1 + x2) / 2,
    y: y1 + dy * ratio,
    mode: 'y',
  };
}

export function updateConnectorAdjustmentFromPoint(
  routing: ConnectorRouting,
  x: number,
  y: number,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  current?: Readonly<Record<string, number>>,
): Record<string, number> {
  const dx = x2 - x1;
  const dy = y2 - y1;
  const vertical = routing === 'curved' && Math.abs(dy) > Math.abs(dx);
  const rawRatio = vertical
    ? (Math.abs(dy) < 1 ? 0.5 : (y - y1) / dy)
    : (Math.abs(dx) < 1 ? 0.5 : (x - x1) / dx);
  return {
    ...current,
    adj1: Math.round(clampVal(rawRatio, 0.05, 0.95) * 1000) / 1000,
  };
}

export function buildConnectorSvgPath(
  routing: ConnectorRouting,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  adjustments?: Readonly<Record<string, number>>,
): string {
  if (routing === 'straight') {
    return `M ${fmt(x1)} ${fmt(y1)} L ${fmt(x2)} ${fmt(y2)}`;
  }
  const midRatio = clampVal(adjustments?.adj1 ?? 0.5, 0.05, 0.95);
  if (routing === 'elbow') {
    const midX = x1 + (x2 - x1) * midRatio;
    return `M ${fmt(x1)} ${fmt(y1)} L ${fmt(midX)} ${fmt(y1)} L ${fmt(midX)} ${fmt(y2)} L ${fmt(x2)} ${fmt(y2)}`;
  }
  const dx = x2 - x1;
  const dy = y2 - y1;
  if (Math.abs(dx) >= Math.abs(dy)) {
    const cx1 = x1 + dx * midRatio;
    const cx2 = x2 - dx * (1 - midRatio);
    return `M ${fmt(x1)} ${fmt(y1)} C ${fmt(cx1)} ${fmt(y1)} ${fmt(cx2)} ${fmt(y2)} ${fmt(x2)} ${fmt(y2)}`;
  }
  const cy1 = y1 + dy * midRatio;
  const cy2 = y2 - dy * (1 - midRatio);
  return `M ${fmt(x1)} ${fmt(y1)} C ${fmt(x1)} ${fmt(cy1)} ${fmt(x2)} ${fmt(cy2)} ${fmt(x2)} ${fmt(y2)}`;
}

export function snapConnectorAngle(dx: number, dy: number): { readonly dx: number; readonly dy: number } {
  const len = Math.hypot(dx, dy);
  if (len === 0) return { dx: 0, dy: 0 };
  const step = Math.PI / 4;
  const snappedAngle = Math.round(Math.atan2(dy, dx) / step) * step;
  return {
    dx: Math.cos(snappedAngle) * len,
    dy: Math.sin(snappedAngle) * len,
  };
}

export function normalizeConnectorEndpoints(
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  minSize = 16,
): {
  readonly rect: { readonly x: number; readonly y: number; readonly width: number; readonly height: number };
  readonly startPoint: { readonly x: number; readonly y: number };
  readonly endPoint: { readonly x: number; readonly y: number };
} {
  const rawMinX = Math.min(x1, x2);
  const rawMaxX = Math.max(x1, x2);
  const rawMinY = Math.min(y1, y2);
  const rawMaxY = Math.max(y1, y2);
  const rawW = rawMaxX - rawMinX;
  const rawH = rawMaxY - rawMinY;
  const width = Math.max(minSize, rawW);
  const height = Math.max(minSize, rawH);
  const x = rawW >= minSize ? rawMinX : Math.max(0, (rawMinX + rawMaxX) / 2 - width / 2);
  const y = rawH >= minSize ? rawMinY : Math.max(0, (rawMinY + rawMaxY) / 2 - height / 2);
  const clamp01 = (v: number) => Math.max(0, Math.min(1, Number(v.toFixed(4))));
  return {
    rect: { x, y, width, height },
    startPoint: { x: clamp01((x1 - x) / width), y: clamp01((y1 - y) / height) },
    endPoint: { x: clamp01((x2 - x) / width), y: clamp01((y2 - y) / height) },
  };
}

function roundNorm(v: number): number {
  return Math.round(v * 10_000) / 10_000;
}

function svgArcToCubicSegments(
  x1: number,
  y1: number,
  rxIn: number,
  ryIn: number,
  angleDeg: number,
  largeArc: boolean,
  sweep: boolean,
  x2: number,
  y2: number,
): readonly { cp1: ShapeCustomPoint; cp2: ShapeCustomPoint; end: ShapeCustomPoint }[] {
  if (x1 === x2 && y1 === y2) return [];
  let rx = Math.abs(rxIn);
  let ry = Math.abs(ryIn);
  if (rx === 0 || ry === 0) {
    return [{ cp1: { x: x1, y: y1 }, cp2: { x: x2, y: y2 }, end: { x: x2, y: y2 } }];
  }
  const phi = (angleDeg * Math.PI) / 180;
  const cosPhi = Math.cos(phi);
  const sinPhi = Math.sin(phi);
  const dx2 = (x1 - x2) / 2;
  const dy2 = (y1 - y2) / 2;
  const x1p = cosPhi * dx2 + sinPhi * dy2;
  const y1p = -sinPhi * dx2 + cosPhi * dy2;

  const lambda = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry);
  if (lambda > 1) {
    const scale = Math.sqrt(lambda);
    rx *= scale;
    ry *= scale;
  }

  const rx2 = rx * rx;
  const ry2 = ry * ry;
  const x1p2 = x1p * x1p;
  const y1p2 = y1p * y1p;
  const num = Math.max(0, rx2 * ry2 - rx2 * y1p2 - ry2 * x1p2);
  const den = rx2 * y1p2 + ry2 * x1p2;
  const factor = den === 0 ? 0 : Math.sqrt(num / den) * (largeArc === sweep ? -1 : 1);
  const cxp = factor * ((rx * y1p) / ry);
  const cyp = factor * (-(ry * x1p) / rx);

  const cx = cosPhi * cxp - sinPhi * cyp + (x1 + x2) / 2;
  const cy = sinPhi * cxp + cosPhi * cyp + (y1 + y2) / 2;

  const vectorAngle = (ux: number, uy: number, vx: number, vy: number) => {
    const sign = ux * vy - uy * vx < 0 ? -1 : 1;
    const dot = ux * vx + uy * vy;
    const len = Math.hypot(ux, uy) * Math.hypot(vx, vy);
    const ratio = len === 0 ? 1 : clampVal(dot / len, -1, 1);
    return sign * Math.acos(ratio);
  };

  const ux = (x1p - cxp) / rx;
  const uy = (y1p - cyp) / ry;
  const vx = (-x1p - cxp) / rx;
  const vy = (-y1p - cyp) / ry;
  const theta1 = vectorAngle(1, 0, ux, uy);
  let dTheta = vectorAngle(ux, uy, vx, vy);
  if (!sweep && dTheta > 0) dTheta -= 2 * Math.PI;
  if (sweep && dTheta < 0) dTheta += 2 * Math.PI;

  const segCount = Math.max(1, Math.ceil(Math.abs(dTheta) / (Math.PI / 2)));
  const delta = dTheta / segCount;
  const alpha = (4 / 3) * Math.tan(delta / 4);

  const mapPt = (px: number, py: number): ShapeCustomPoint => ({
    x: cosPhi * rx * px - sinPhi * ry * py + cx,
    y: sinPhi * rx * px + cosPhi * ry * py + cy,
  });

  const segments: { cp1: ShapeCustomPoint; cp2: ShapeCustomPoint; end: ShapeCustomPoint }[] = [];
  for (let i = 0; i < segCount; i++) {
    const t1 = theta1 + i * delta;
    const t2 = theta1 + (i + 1) * delta;
    const cos1 = Math.cos(t1);
    const sin1 = Math.sin(t1);
    const cos2 = Math.cos(t2);
    const sin2 = Math.sin(t2);
    segments.push({
      cp1: mapPt(cos1 - alpha * sin1, sin1 + alpha * cos1),
      cp2: mapPt(cos2 + alpha * sin2, sin2 - alpha * cos2),
      end: mapPt(cos2, sin2),
    });
  }
  return segments;
}

export function extractCustomPathsFromPreset(
  preset: ShapePreset,
  adjustments?: Readonly<Record<string, number>>,
): readonly ShapeCustomSubpath[] {
  const geom = buildShapeSvgPaths(preset, 100, 100, adjustments);
  const subpaths: ShapeCustomSubpath[] = [];

  for (const seg of geom.paths) {
    const tokens = seg.d.match(/[MmLlHhVvCcQqAaZz]|[-+]?(?:\d*\.\d+|\d+)(?:[eE][-+]?\d+)?/g) ?? [];
    let idx = 0;
    let cmd = '';
    let curX = 0;
    let curY = 0;
    let startX = 0;
    let startY = 0;
    let currentPts: ShapeCustomVertex[] = [];

    const flushSubpath = (closed: boolean) => {
      if (currentPts.length === 0) return;
      const pts = [...currentPts];
      if (closed && pts.length > 2) {
        const first = pts[0]!;
        const last = pts[pts.length - 1]!;
        if (Math.hypot(last.x - first.x, last.y - first.y) < 0.004 && last.kind !== 'cubic') {
          pts.pop();
        }
      }
      subpaths.push({
        points: pts,
        closed,
        ...(seg.fillRule && { fillRule: seg.fillRule }),
        ...(seg.noFill && { noFill: true }),
        ...(seg.noStroke && { noStroke: true }),
      });
      currentPts = [];
    };

    const nextNum = () => Number(tokens[idx++]);
    const isNum = () => idx < tokens.length && !/^[A-Za-z]$/u.test(tokens[idx]!);

    while (idx < tokens.length) {
      const tok = tokens[idx]!;
      if (/^[A-Za-z]$/u.test(tok)) {
        cmd = tok;
        idx++;
        if (cmd === 'Z' || cmd === 'z') {
          flushSubpath(true);
          curX = startX;
          curY = startY;
          continue;
        }
      }
      if (!isNum()) continue;

      if (cmd === 'M' || cmd === 'm') {
        const rel = cmd === 'm';
        const nx = (rel ? curX : 0) + nextNum();
        const ny = (rel ? curY : 0) + nextNum();
        flushSubpath(false);
        curX = nx;
        curY = ny;
        startX = nx;
        startY = ny;
        currentPts.push({ x: roundNorm(nx / 100), y: roundNorm(ny / 100), kind: 'line' });
        cmd = rel ? 'l' : 'L';
      } else if (cmd === 'L' || cmd === 'l') {
        const rel = cmd === 'l';
        curX = (rel ? curX : 0) + nextNum();
        curY = (rel ? curY : 0) + nextNum();
        currentPts.push({ x: roundNorm(curX / 100), y: roundNorm(curY / 100), kind: 'line' });
      } else if (cmd === 'H' || cmd === 'h') {
        const rel = cmd === 'h';
        curX = (rel ? curX : 0) + nextNum();
        currentPts.push({ x: roundNorm(curX / 100), y: roundNorm(curY / 100), kind: 'line' });
      } else if (cmd === 'V' || cmd === 'v') {
        const rel = cmd === 'v';
        curY = (rel ? curY : 0) + nextNum();
        currentPts.push({ x: roundNorm(curX / 100), y: roundNorm(curY / 100), kind: 'line' });
      } else if (cmd === 'C' || cmd === 'c') {
        const rel = cmd === 'c';
        const ox = rel ? curX : 0;
        const oy = rel ? curY : 0;
        const c1x = ox + nextNum();
        const c1y = oy + nextNum();
        const c2x = ox + nextNum();
        const c2y = oy + nextNum();
        const nx = ox + nextNum();
        const ny = oy + nextNum();
        curX = nx;
        curY = ny;
        currentPts.push({
          x: roundNorm(nx / 100),
          y: roundNorm(ny / 100),
          kind: 'cubic',
          cp1: { x: roundNorm(c1x / 100), y: roundNorm(c1y / 100) },
          cp2: { x: roundNorm(c2x / 100), y: roundNorm(c2y / 100) },
        });
      } else if (cmd === 'Q' || cmd === 'q') {
        const rel = cmd === 'q';
        const ox = rel ? curX : 0;
        const oy = rel ? curY : 0;
        const qx = ox + nextNum();
        const qy = oy + nextNum();
        const nx = ox + nextNum();
        const ny = oy + nextNum();
        const c1x = curX + (2 / 3) * (qx - curX);
        const c1y = curY + (2 / 3) * (qy - curY);
        const c2x = nx + (2 / 3) * (qx - nx);
        const c2y = ny + (2 / 3) * (qy - ny);
        curX = nx;
        curY = ny;
        currentPts.push({
          x: roundNorm(nx / 100),
          y: roundNorm(ny / 100),
          kind: 'cubic',
          cp1: { x: roundNorm(c1x / 100), y: roundNorm(c1y / 100) },
          cp2: { x: roundNorm(c2x / 100), y: roundNorm(c2y / 100) },
        });
      } else if (cmd === 'A' || cmd === 'a') {
        const rel = cmd === 'a';
        const rx = nextNum();
        const ry = nextNum();
        const xRot = nextNum();
        const largeArc = nextNum() !== 0;
        const sweep = nextNum() !== 0;
        const nx = (rel ? curX : 0) + nextNum();
        const ny = (rel ? curY : 0) + nextNum();
        const arcSegs = svgArcToCubicSegments(curX, curY, rx, ry, xRot, largeArc, sweep, nx, ny);
        for (const arcSeg of arcSegs) {
          currentPts.push({
            x: roundNorm(arcSeg.end.x / 100),
            y: roundNorm(arcSeg.end.y / 100),
            kind: 'cubic',
            cp1: { x: roundNorm(arcSeg.cp1.x / 100), y: roundNorm(arcSeg.cp1.y / 100) },
            cp2: { x: roundNorm(arcSeg.cp2.x / 100), y: roundNorm(arcSeg.cp2.y / 100) },
          });
        }
        curX = nx;
        curY = ny;
      } else {
        idx++;
      }
    }
    flushSubpath(false);
  }

  return subpaths;
}

export function buildSvgPathsFromCustomPaths(
  customPaths: readonly ShapeCustomSubpath[],
  width: number,
  height: number,
): readonly ShapeSvgPathSegment[] {
  const buildSubpathD = (sub: ShapeCustomSubpath): string => {
    if (sub.points.length === 0) return '';
    const cmds: string[] = [];
    const p0 = sub.points[0]!;
    cmds.push(`M ${fmt(p0.x * width)} ${fmt(p0.y * height)}`);
    for (let i = 1; i < sub.points.length; i++) {
      const pt = sub.points[i]!;
      if (pt.kind === 'cubic' && pt.cp1 && pt.cp2) {
        cmds.push(
          `C ${fmt(pt.cp1.x * width)} ${fmt(pt.cp1.y * height)} ` +
          `${fmt(pt.cp2.x * width)} ${fmt(pt.cp2.y * height)} ` +
          `${fmt(pt.x * width)} ${fmt(pt.y * height)}`,
        );
      } else {
        cmds.push(`L ${fmt(pt.x * width)} ${fmt(pt.y * height)}`);
      }
    }
    if (sub.closed) cmds.push('Z');
    return cmds.join(' ');
  };

  const segments: ShapeSvgPathSegment[] = [];
  let i = 0;
  while (i < customPaths.length) {
    const sub = customPaths[i]!;
    if (sub.fillRule === 'evenodd') {
      const parts = [buildSubpathD(sub)];
      let j = i + 1;
      while (
        j < customPaths.length &&
        customPaths[j]!.fillRule === 'evenodd' &&
        Boolean(customPaths[j]!.noFill) === Boolean(sub.noFill) &&
        Boolean(customPaths[j]!.noStroke) === Boolean(sub.noStroke)
      ) {
        parts.push(buildSubpathD(customPaths[j]!));
        j++;
      }
      segments.push({
        d: parts.filter(Boolean).join(' '),
        fillRule: 'evenodd',
        ...(sub.noFill && { noFill: true }),
        ...(sub.noStroke && { noStroke: true }),
      });
      i = j;
      continue;
    }
    const d = buildSubpathD(sub);
    if (d) {
      segments.push({
        d,
        ...(sub.fillRule && { fillRule: sub.fillRule }),
        ...(sub.noFill && { noFill: true }),
        ...(sub.noStroke && { noStroke: true }),
      });
    }
    i++;
  }
  return segments;
}

export function moveCustomPathVertex(
  customPaths: readonly ShapeCustomSubpath[],
  subIndex: number,
  pointIndex: number,
  rawX: number,
  rawY: number,
): ShapeCustomSubpath[] {
  const nextX = roundNorm(clampVal(rawX, -1, 2));
  const nextY = roundNorm(clampVal(rawY, -1, 2));
  return customPaths.map((sub, sIdx) => {
    if (sIdx !== subIndex || pointIndex < 0 || pointIndex >= sub.points.length) return sub;
    const prevPt = sub.points[pointIndex]!;
    const dx = nextX - prevPt.x;
    const dy = nextY - prevPt.y;
    const nextOutgoingIdx = pointIndex + 1 < sub.points.length
      ? pointIndex + 1
      : (sub.closed ? 0 : -1);

    const updatedPts = sub.points.map((pt, pIdx) => {
      let nextPt = pt;
      if (pIdx === pointIndex) {
        nextPt = {
          ...nextPt,
          x: nextX,
          y: nextY,
          ...(nextPt.cp2 && {
            cp2: { x: roundNorm(nextPt.cp2.x + dx), y: roundNorm(nextPt.cp2.y + dy) },
          }),
        };
      }
      if (pIdx === nextOutgoingIdx && nextPt.cp1) {
        nextPt = {
          ...nextPt,
          cp1: { x: roundNorm(nextPt.cp1.x + dx), y: roundNorm(nextPt.cp1.y + dy) },
        };
      }
      return nextPt;
    });

    return {
      ...sub,
      points: updatedPts,
    };
  });
}

export type ResizeHandleEdge =
  | 'top-left'
  | 'top'
  | 'top-right'
  | 'right'
  | 'bottom-right'
  | 'bottom'
  | 'bottom-left'
  | 'left';

export type ResizeCursor = 'ns-resize' | 'nesw-resize' | 'ew-resize' | 'nwse-resize';

const resizeEdgeBaseAngle: Readonly<Record<ResizeHandleEdge, number>> = {
  top: 0,
  'top-right': 45,
  right: 90,
  'bottom-right': 135,
  bottom: 180,
  'bottom-left': 225,
  left: 270,
  'top-left': 315,
};

const resizeCursorBySector: readonly ResizeCursor[] = [
  'ns-resize',
  'nesw-resize',
  'ew-resize',
  'nwse-resize',
];

/** Returns the CSS resize cursor for a handle edge rotated clockwise by `rotationDeg` degrees. */
export function rotatedResizeCursor(edge: ResizeHandleEdge, rotationDeg: number): ResizeCursor {
  const base = resizeEdgeBaseAngle[edge];
  const angle = (((base + rotationDeg) % 180) + 180) % 180;
  const sector = Math.round(angle / 45) % 4;
  return resizeCursorBySector[sector]!;
}

/** Projects a screen/world delta `(dx, dy)` into an object's local frame rotated clockwise by `rotationDeg`. */
export function rotateDeltaToLocal(
  dx: number,
  dy: number,
  rotationDeg: number,
): { readonly dx: number; readonly dy: number } {
  const rad = (rotationDeg * Math.PI) / 180;
  const cos = Math.cos(rad);
  const sin = Math.sin(rad);
  return {
    dx: dx * cos + dy * sin,
    dy: -dx * sin + dy * cos,
  };
}

/** Projects a local-frame delta `(dx, dy)` back into screen/world space rotated clockwise by `rotationDeg`. */
export function rotateDeltaToWorld(
  dx: number,
  dy: number,
  rotationDeg: number,
): { readonly dx: number; readonly dy: number } {
  const rad = (rotationDeg * Math.PI) / 180;
  const cos = Math.cos(rad);
  const sin = Math.sin(rad);
  return {
    dx: dx * cos - dy * sin,
    dy: dx * sin + dy * cos,
  };
}
