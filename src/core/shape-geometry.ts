import type {
  ShapeCustomPoint,
  ShapeCustomSubpath,
  ShapeCustomVertex,
} from './drawing';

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
  readonly shade?: 'darken';
}

function buildExcelCloudPaths(w: number, h: number, topY = 0, bottomY = h): ShapeSvgPathSegment[] {
  const ch = bottomY - topY;
  const x = (fx: number) => fmt(w * fx);
  const y = (fy: number) => fmt(topY + ch * fy);
  return [
    {
      d: [
        `M ${x(0.11)} ${y(0.36)}`,
        `C ${x(0.06)} ${y(0.16)} ${x(0.24)} ${y(0.04)} ${x(0.37)} ${y(0.14)}`,
        `C ${x(0.42)} ${y(0.03)} ${x(0.56)} ${y(0.01)} ${x(0.62)} ${y(0.11)}`,
        `C ${x(0.69)} ${y(-0.02)} ${x(0.89)} ${y(0.02)} ${x(0.91)} ${y(0.24)}`,
        `C ${x(1.01)} ${y(0.28)} ${x(1.02)} ${y(0.49)} ${x(0.94)} ${y(0.57)}`,
        `C ${x(0.95)} ${y(0.75)} ${x(0.81)} ${y(0.88)} ${x(0.69)} ${y(0.82)}`,
        `C ${x(0.62)} ${y(0.98)} ${x(0.45)} ${y(1.0)} ${x(0.36)} ${y(0.88)}`,
        `C ${x(0.24)} ${y(0.96)} ${x(0.06)} ${y(0.88)} ${x(0.08)} ${y(0.70)}`,
        `C ${x(-0.01)} ${y(0.62)} ${x(-0.01)} ${y(0.41)} ${x(0.11)} ${y(0.36)}`,
        'Z',
      ].join(' '),
    },
    { d: `M ${x(0.11)} ${y(0.36)} Q ${x(0.15)} ${y(0.37)} ${x(0.18)} ${y(0.40)}`, noFill: true },
    { d: `M ${x(0.08)} ${y(0.70)} Q ${x(0.12)} ${y(0.70)} ${x(0.16)} ${y(0.68)}`, noFill: true },
    { d: `M ${x(0.36)} ${y(0.88)} Q ${x(0.39)} ${y(0.84)} ${x(0.41)} ${y(0.79)}`, noFill: true },
    { d: `M ${x(0.69)} ${y(0.82)} Q ${x(0.69)} ${y(0.76)} ${x(0.67)} ${y(0.72)}`, noFill: true },
    { d: `M ${x(0.94)} ${y(0.57)} Q ${x(0.89)} ${y(0.54)} ${x(0.83)} ${y(0.56)}`, noFill: true },
    { d: `M ${x(0.91)} ${y(0.24)} Q ${x(0.87)} ${y(0.28)} ${x(0.82)} ${y(0.29)}`, noFill: true },
  ];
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
  readonly key: 'adj1' | 'adj2';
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

function polygonPoints(
  cx: number,
  cy: number,
  rx: number,
  ry: number,
  sides: number,
  startAngleRad = -Math.PI / 2,
): string {
  const pts: string[] = [];
  for (let i = 0; i < sides; i++) {
    const a = startAngleRad + (i * 2 * Math.PI) / sides;
    pts.push(`${i === 0 ? 'M' : 'L'} ${fmt(cx + rx * Math.cos(a))} ${fmt(cy + ry * Math.sin(a))}`);
  }
  return `${pts.join(' ')} Z`;
}

function starPath(
  cx: number,
  cy: number,
  outerRx: number,
  outerRy: number,
  points: number,
  innerRatio = 0.42,
): string {
  const cmds: string[] = [];
  const total = points * 2;
  for (let i = 0; i < total; i++) {
    const rFactor = i % 2 === 0 ? 1 : innerRatio;
    const angle = -Math.PI / 2 + (i * Math.PI) / points;
    const x = cx + outerRx * rFactor * Math.cos(angle);
    const y = cy + outerRy * rFactor * Math.sin(angle);
    cmds.push(`${i === 0 ? 'M' : 'L'} ${fmt(x)} ${fmt(y)}`);
  }
  return `${cmds.join(' ')} Z`;
}

function roundedCornerRectPath(
  w: number,
  h: number,
  tl: { type: 'none' | 'round' | 'snip'; r: number },
  tr: { type: 'none' | 'round' | 'snip'; r: number },
  br: { type: 'none' | 'round' | 'snip'; r: number },
  bl: { type: 'none' | 'round' | 'snip'; r: number },
): string {
  const parts: string[] = [];
  parts.push(tl.type !== 'none' ? `M ${fmt(tl.r)} 0` : 'M 0 0');

  if (tr.type === 'round') {
    parts.push(`L ${fmt(w - tr.r)} 0 A ${fmt(tr.r)} ${fmt(tr.r)} 0 0 1 ${fmt(w)} ${fmt(tr.r)}`);
  } else if (tr.type === 'snip') {
    parts.push(`L ${fmt(w - tr.r)} 0 L ${fmt(w)} ${fmt(tr.r)}`);
  } else {
    parts.push(`L ${fmt(w)} 0`);
  }

  if (br.type === 'round') {
    parts.push(`L ${fmt(w)} ${fmt(h - br.r)} A ${fmt(br.r)} ${fmt(br.r)} 0 0 1 ${fmt(w - br.r)} ${fmt(h)}`);
  } else if (br.type === 'snip') {
    parts.push(`L ${fmt(w)} ${fmt(h - br.r)} L ${fmt(w - br.r)} ${fmt(h)}`);
  } else {
    parts.push(`L ${fmt(w)} ${fmt(h)}`);
  }

  if (bl.type === 'round') {
    parts.push(`L ${fmt(bl.r)} ${fmt(h)} A ${fmt(bl.r)} ${fmt(bl.r)} 0 0 1 0 ${fmt(h - bl.r)}`);
  } else if (bl.type === 'snip') {
    parts.push(`L ${fmt(bl.r)} ${fmt(h)} L 0 ${fmt(h - bl.r)}`);
  } else {
    parts.push(`L 0 ${fmt(h)}`);
  }

  if (tl.type === 'round') {
    parts.push(`L 0 ${fmt(tl.r)} A ${fmt(tl.r)} ${fmt(tl.r)} 0 0 1 ${fmt(tl.r)} 0`);
  } else if (tl.type === 'snip') {
    parts.push(`L 0 ${fmt(tl.r)} L ${fmt(tl.r)} 0`);
  } else {
    parts.push('L 0 0');
  }

  return `${parts.join(' ')} Z`;
}

function ellipseArcPath(cx: number, cy: number, rx: number, ry: number): string {
  return `M ${fmt(cx - rx)} ${fmt(cy)} A ${fmt(rx)} ${fmt(ry)} 0 1 0 ${fmt(cx + rx)} ${fmt(cy)} A ${fmt(rx)} ${fmt(ry)} 0 1 0 ${fmt(cx - rx)} ${fmt(cy)} Z`;
}

function defaultStarInnerRatio(preset: ShapePreset): number {
  switch (preset) {
    case 'irregularSeal1': return 0.52;
    case 'irregularSeal2': return 0.56;
    case 'star4': return 0.28;
    case 'star5': return 0.38;
    case 'star6': return 0.5;
    case 'star7': return 0.48;
    case 'star8': return 0.5;
    case 'star10': return 0.55;
    case 'star12': return 0.6;
    case 'star16': return 0.65;
    case 'star24': return 0.7;
    case 'star32': return 0.74;
    default: return 0.45;
  }
}

function starPointCount(preset: ShapePreset): number | undefined {
  switch (preset) {
    case 'irregularSeal1': return 8;
    case 'irregularSeal2': return 14;
    case 'star4': return 4;
    case 'star5': return 5;
    case 'star6': return 6;
    case 'star7': return 7;
    case 'star8': return 8;
    case 'star10': return 10;
    case 'star12': return 12;
    case 'star16': return 16;
    case 'star24': return 24;
    case 'star32': return 32;
    default: return undefined;
  }
}

function lineCalloutSegments(
  w: number,
  h: number,
  tipX: number,
  tipY: number,
  variant: 1 | 2 | 3,
  hasBorder: boolean,
  hasAccent: boolean,
): ShapeSvgPathSegment[] {
  const bx = w * 0.28;
  const bw = w - bx;
  const bh = h * 0.7;
  const boxMidY = bh * 0.5;
  const segments: ShapeSvgPathSegment[] = [
    { d: `M ${fmt(bx)} 0 H ${fmt(w)} V ${fmt(bh)} H ${fmt(bx)} Z`, noStroke: !hasBorder },
  ];
  if (hasAccent) {
    segments.push({ d: `M ${fmt(bx)} 0 V ${fmt(bh)}`, noFill: true });
  }
  if (variant === 1) {
    segments.push({ d: `M ${fmt(bx)} ${fmt(boxMidY)} L ${fmt(tipX)} ${fmt(tipY)}`, noFill: true });
  } else if (variant === 2) {
    const elbowX = bx * 0.45;
    segments.push({ d: `M ${fmt(bx)} ${fmt(boxMidY)} L ${fmt(elbowX)} ${fmt(boxMidY)} L ${fmt(tipX)} ${fmt(tipY)}`, noFill: true });
  } else {
    const elbow1X = bx * 0.52;
    const elbow2X = bx * 0.52;
    const elbow2Y = bh * 0.85;
    segments.push({
      d: `M ${fmt(bx)} ${fmt(boxMidY)} L ${fmt(elbow1X)} ${fmt(boxMidY)} L ${fmt(elbow2X)} ${fmt(elbow2Y)} L ${fmt(tipX)} ${fmt(tipY)}`,
      noFill: true,
    });
  }
  void bw;
  return segments;
}

export function buildShapeSvgPaths(
  preset: ShapePreset,
  width: number,
  height: number,
  adjustments?: Readonly<Record<string, number>>,
): ShapeSvgGeometry {
  const w = Math.max(1, width);
  const h = Math.max(1, height);
  const m = Math.min(w, h);
  const adj1 = adjustments?.adj1 ?? adjustments?.adj;
  const adj2 = adjustments?.adj2;
  const r = clampVal(adj1 ?? 0.16, 0, 0.48) * m;
  const snip = clampVal(adj1 ?? 0.2, 0, 0.48) * m;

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
    case 'rect':
    case 'textBox':
    case 'flowChartProcess':
      return { paths: [{ d: `M 0 0 H ${fmt(w)} V ${fmt(h)} H 0 Z` }] };
    case 'roundRect':
    case 'flowChartAlternateProcess':
      return {
        paths: [{
          d: roundedCornerRectPath(
            w, h,
            { type: 'round', r }, { type: 'round', r }, { type: 'round', r }, { type: 'round', r },
          ),
        }],
      };
    case 'snip1Rect':
      return {
        paths: [{
          d: roundedCornerRectPath(
            w, h,
            { type: 'none', r: 0 }, { type: 'snip', r: snip }, { type: 'none', r: 0 }, { type: 'none', r: 0 },
          ),
        }],
      };
    case 'snip2SameRect':
      return {
        paths: [{
          d: roundedCornerRectPath(
            w, h,
            { type: 'snip', r: snip }, { type: 'snip', r: snip }, { type: 'none', r: 0 }, { type: 'none', r: 0 },
          ),
        }],
      };
    case 'snip2DiagRect':
      return {
        paths: [{
          d: roundedCornerRectPath(
            w, h,
            { type: 'snip', r: snip }, { type: 'none', r: 0 }, { type: 'snip', r: snip }, { type: 'none', r: 0 },
          ),
        }],
      };
    case 'snipRoundRect':
      return {
        paths: [{
          d: roundedCornerRectPath(
            w, h,
            { type: 'round', r }, { type: 'snip', r: snip }, { type: 'none', r: 0 }, { type: 'none', r: 0 },
          ),
        }],
      };
    case 'round1Rect':
      return {
        paths: [{
          d: roundedCornerRectPath(
            w, h,
            { type: 'none', r: 0 }, { type: 'round', r }, { type: 'none', r: 0 }, { type: 'none', r: 0 },
          ),
        }],
      };
    case 'round2SameRect':
      return {
        paths: [{
          d: roundedCornerRectPath(
            w, h,
            { type: 'round', r }, { type: 'round', r }, { type: 'none', r: 0 }, { type: 'none', r: 0 },
          ),
        }],
      };
    case 'round2DiagRect':
      return {
        paths: [{
          d: roundedCornerRectPath(
            w, h,
            { type: 'round', r }, { type: 'none', r: 0 }, { type: 'round', r }, { type: 'none', r: 0 },
          ),
        }],
      };
    case 'ellipse':
    case 'flowChartConnector':
      return { paths: [{ d: ellipseArcPath(w / 2, h / 2, w / 2, h / 2) }] };
    case 'triangle': {
      const apex = clampVal(adj1 ?? 0.5, 0.05, 0.95);
      return {
        paths: [{ d: `M ${fmt(w * apex)} 0 L ${fmt(w)} ${fmt(h)} L 0 ${fmt(h)} Z` }],
        textInsets: { top: h * 0.35, right: w * 0.2, bottom: h * 0.1, left: w * 0.2 },
      };
    }
    case 'rtTriangle':
      return {
        paths: [{ d: `M 0 0 L ${fmt(w)} ${fmt(h)} L 0 ${fmt(h)} Z` }],
        textInsets: { top: h * 0.4, right: w * 0.25, bottom: h * 0.1, left: w * 0.08 },
      };
    case 'parallelogram':
    case 'flowChartInputOutput': {
      const skew = clampVal(adj1 ?? 0.22, 0.02, 0.45) * w;
      return {
        paths: [{ d: `M ${fmt(skew)} 0 L ${fmt(w)} 0 L ${fmt(w - skew)} ${fmt(h)} L 0 ${fmt(h)} Z` }],
        textInsets: { top: h * 0.1, right: skew * 0.65, bottom: h * 0.1, left: skew * 0.65 },
      };
    }
    case 'trapezoid': {
      const inset = clampVal(adj1 ?? 0.22, 0.02, 0.45) * w;
      return {
        paths: [{ d: `M ${fmt(inset)} 0 L ${fmt(w - inset)} 0 L ${fmt(w)} ${fmt(h)} L 0 ${fmt(h)} Z` }],
        textInsets: { top: h * 0.1, right: inset * 0.65, bottom: h * 0.1, left: inset * 0.65 },
      };
    }
    case 'diamond':
    case 'flowChartDecision':
      return {
        paths: [{ d: `M ${fmt(w * 0.5)} 0 L ${fmt(w)} ${fmt(h * 0.5)} L ${fmt(w * 0.5)} ${fmt(h)} L 0 ${fmt(h * 0.5)} Z` }],
        textInsets: { top: h * 0.22, right: w * 0.22, bottom: h * 0.22, left: w * 0.22 },
      };
    case 'pentagon':
      return { paths: [{ d: polygonPoints(w / 2, h / 2, w / 2, h / 2, 5) }] };
    case 'hexagon':
    case 'flowChartPreparation': {
      const dx = clampVal(adj1 ?? 0.2, 0.04, 0.45) * w;
      return { paths: [{ d: `M ${fmt(dx)} 0 H ${fmt(w - dx)} L ${fmt(w)} ${fmt(h * 0.5)} L ${fmt(w - dx)} ${fmt(h)} H ${fmt(dx)} L 0 ${fmt(h * 0.5)} Z` }] };
    }
    case 'heptagon':
      return { paths: [{ d: polygonPoints(w / 2, h / 2, w / 2, h / 2, 7) }] };
    case 'octagon': {
      const cut = clampVal(adj1 ?? 0.29, 0.04, 0.45) * m;
      return {
        paths: [{
          d: `M ${fmt(cut)} 0 H ${fmt(w - cut)} L ${fmt(w)} ${fmt(cut)} V ${fmt(h - cut)} L ${fmt(w - cut)} ${fmt(h)} H ${fmt(cut)} L 0 ${fmt(h - cut)} V ${fmt(cut)} Z`,
        }],
      };
    }
    case 'decagon':
      return { paths: [{ d: polygonPoints(w / 2, h / 2, w / 2, h / 2, 10) }] };
    case 'dodecagon':
      return { paths: [{ d: polygonPoints(w / 2, h / 2, w / 2, h / 2, 12) }] };
    case 'pie': {
      const cx = w / 2;
      const cy = h / 2;
      const rx = w / 2;
      const ry = h / 2;
      return {
        paths: [{
          d: `M ${fmt(cx)} ${fmt(cy)} L ${fmt(cx)} 0 A ${fmt(rx)} ${fmt(ry)} 0 1 1 0 ${fmt(cy)} Z`,
        }],
      };
    }
    case 'chord': {
      const cx = w / 2;
      const cy = h / 2;
      const rx = w / 2;
      const ry = h / 2;
      return {
        paths: [{
          d: `M ${fmt(cx + rx * Math.cos(-Math.PI * 0.78))} ${fmt(cy + ry * Math.sin(-Math.PI * 0.78))} A ${fmt(rx)} ${fmt(ry)} 0 1 1 ${fmt(cx + rx * Math.cos(Math.PI * 0.12))} ${fmt(cy + ry * Math.sin(Math.PI * 0.12))} Z`,
        }],
      };
    }
    case 'teardrop':
      return {
        paths: [{
          d: `M ${fmt(w * 0.5)} ${fmt(h)} A ${fmt(w * 0.5)} ${fmt(h * 0.5)} 0 1 1 ${fmt(w)} ${fmt(h * 0.5)} V 0 H ${fmt(w * 0.5)} A ${fmt(w * 0.5)} ${fmt(h * 0.5)} 0 0 0 ${fmt(w * 0.5)} ${fmt(h)} Z`,
        }],
      };
    case 'frame': {
      const t = clampVal(adj1 ?? 0.18, 0.04, 0.44) * m;
      const outer = `M 0 0 H ${fmt(w)} V ${fmt(h)} H 0 Z`;
      const inner = `M ${fmt(t)} ${fmt(t)} H ${fmt(w - t)} V ${fmt(h - t)} H ${fmt(t)} Z`;
      return { paths: [{ d: `${outer} ${inner}`, fillRule: 'evenodd' }] };
    }
    case 'halfFrame': {
      const t = clampVal(adj1 ?? 0.25, 0.06, 0.45) * m;
      return {
        paths: [{ d: `M 0 0 H ${fmt(w)} L ${fmt(w - t)} ${fmt(t)} H ${fmt(t)} V ${fmt(h - t)} L 0 ${fmt(h)} Z` }],
      };
    }
    case 'corner': {
      const t = clampVal(adj1 ?? 0.35, 0.08, 0.85) * m;
      return {
        paths: [{ d: `M 0 0 H ${fmt(t)} V ${fmt(h - t)} H ${fmt(w)} V ${fmt(h)} H 0 Z` }],
      };
    }
    case 'diagStripe':
      return {
        paths: [{ d: `M ${fmt(w * 0.55)} 0 H ${fmt(w)} L 0 ${fmt(h)} V ${fmt(h * 0.55)} Z` }],
      };
    case 'plus': {
      const inset = clampVal(adj1 ?? 0.32, 0.05, 0.46);
      const x1 = w * inset;
      const x2 = w * (1 - inset);
      const y1 = h * inset;
      const y2 = h * (1 - inset);
      return {
        paths: [{
          d: `M ${fmt(x1)} 0 H ${fmt(x2)} V ${fmt(y1)} H ${fmt(w)} V ${fmt(y2)} H ${fmt(x2)} V ${fmt(h)} H ${fmt(x1)} V ${fmt(y2)} H 0 V ${fmt(y1)} H ${fmt(x1)} Z`,
        }],
      };
    }
    case 'plaque': {
      const cr = clampVal(adj1 ?? 0.22, 0.05, 0.45) * m;
      return {
        paths: [{
          d: `M ${fmt(cr)} 0 H ${fmt(w - cr)} A ${fmt(cr)} ${fmt(cr)} 0 0 0 ${fmt(w)} ${fmt(cr)} V ${fmt(h - cr)} A ${fmt(cr)} ${fmt(cr)} 0 0 0 ${fmt(w - cr)} ${fmt(h)} H ${fmt(cr)} A ${fmt(cr)} ${fmt(cr)} 0 0 0 0 ${fmt(h - cr)} V ${fmt(cr)} A ${fmt(cr)} ${fmt(cr)} 0 0 0 ${fmt(cr)} 0 Z`,
        }],
      };
    }
    case 'bevel': {
      const t = clampVal(adj1 ?? 0.18, 0.04, 0.44) * m;
      return {
        paths: [
          { d: `M 0 0 H ${fmt(w)} V ${fmt(h)} H 0 Z` },
          {
            d: `M ${fmt(t)} ${fmt(t)} H ${fmt(w - t)} V ${fmt(h - t)} H ${fmt(t)} Z M 0 0 L ${fmt(t)} ${fmt(t)} M ${fmt(w)} 0 L ${fmt(w - t)} ${fmt(t)} M ${fmt(w)} ${fmt(h)} L ${fmt(w - t)} ${fmt(h - t)} M 0 ${fmt(h)} L ${fmt(t)} ${fmt(h - t)}`,
            noFill: true,
          },
        ],
      };
    }
    case 'heart':
      return {
        paths: [{
          d: `M ${fmt(w * 0.5)} ${fmt(h * 0.94)} C ${fmt(w * 0.14)} ${fmt(h * 0.68)} 0 ${fmt(h * 0.42)} 0 ${fmt(h * 0.26)} C 0 ${fmt(h * 0.1)} ${fmt(w * 0.14)} 0 ${fmt(w * 0.28)} 0 C ${fmt(w * 0.39)} 0 ${fmt(w * 0.47)} ${fmt(h * 0.08)} ${fmt(w * 0.5)} ${fmt(h * 0.18)} C ${fmt(w * 0.53)} ${fmt(h * 0.08)} ${fmt(w * 0.61)} 0 ${fmt(w * 0.72)} 0 C ${fmt(w * 0.86)} 0 ${fmt(w)} ${fmt(h * 0.1)} ${fmt(w)} ${fmt(h * 0.26)} C ${fmt(w)} ${fmt(h * 0.42)} ${fmt(w * 0.86)} ${fmt(h * 0.68)} ${fmt(w * 0.5)} ${fmt(h * 0.94)} Z`,
        }],
      };
    case 'lightningBolt':
      return {
        paths: [{
          d: `M ${fmt(w * 0.4)} 0 L ${fmt(w * 0.78)} 0 L ${fmt(w * 0.56)} ${fmt(h * 0.38)} L ${fmt(w * 0.9)} ${fmt(h * 0.38)} L ${fmt(w * 0.3)} ${fmt(h)} L ${fmt(w * 0.48)} ${fmt(h * 0.54)} L ${fmt(w * 0.18)} ${fmt(h * 0.54)} Z`,
        }],
      };
    case 'sun': {
      const cx = w / 2;
      const cy = h / 2;
      const cmds: string[] = [];
      for (let i = 0; i < 16; i++) {
        const a = (i * Math.PI) / 8;
        const factor = i % 2 === 0 ? 1 : 0.68;
        cmds.push(`${i === 0 ? 'M' : 'L'} ${fmt(cx + (w / 2) * factor * Math.cos(a))} ${fmt(cy + (h / 2) * factor * Math.sin(a))}`);
      }
      return {
        paths: [
          { d: `${cmds.join(' ')} Z` },
          { d: ellipseArcPath(cx, cy, w * 0.25, h * 0.25), noFill: true },
        ],
      };
    }
    case 'moon':
      return {
        paths: [{
          d: `M ${fmt(w * 0.78)} ${fmt(h * 0.05)} A ${fmt(w * 0.48)} ${fmt(h * 0.48)} 0 1 0 ${fmt(w * 0.78)} ${fmt(h * 0.95)} A ${fmt(w * 0.34)} ${fmt(h * 0.44)} 0 1 1 ${fmt(w * 0.78)} ${fmt(h * 0.05)} Z`,
        }],
      };
    case 'cloud':
      return {
        paths: buildExcelCloudPaths(w, h, 0, h),
        textInsets: { top: h * 0.16, right: w * 0.14, bottom: h * 0.18, left: w * 0.14 },
      };
    case 'arc':
      return {
        paths: [{
          d: `M ${fmt(w * 0.5)} 0 A ${fmt(w * 0.5)} ${fmt(h * 0.5)} 0 0 1 ${fmt(w)} ${fmt(h * 0.5)}`,
          noFill: true,
        }],
      };
    case 'blockArc': {
      const innerFrac = clampVal(adj1 ?? 0.55, 0.2, 0.85);
      const rx1 = w * 0.5;
      const ry1 = h * 0.5;
      const rx2 = rx1 * innerFrac;
      const ry2 = ry1 * innerFrac;
      const cy = h * 0.78;
      return {
        paths: [{
          d: `M 0 ${fmt(cy)} A ${fmt(rx1)} ${fmt(ry1)} 0 0 1 ${fmt(w)} ${fmt(cy)} L ${fmt(w * 0.5 + rx2)} ${fmt(cy)} A ${fmt(rx2)} ${fmt(ry2)} 0 0 0 ${fmt(w * 0.5 - rx2)} ${fmt(cy)} Z`,
        }],
      };
    }
    case 'donut': {
      const thick = clampVal(adj1 ?? 0.26, 0.06, 0.45);
      const outer = ellipseArcPath(w / 2, h / 2, w / 2, h / 2);
      const inner = ellipseArcPath(w / 2, h / 2, w * (0.5 - thick), h * (0.5 - thick));
      return { paths: [{ d: `${outer} ${inner}`, fillRule: 'evenodd' }] };
    }
    case 'noSmoking': {
      const thick = clampVal(adj1 ?? 0.16, 0.05, 0.42);
      const outer = ellipseArcPath(w / 2, h / 2, w / 2, h / 2);
      const inner = ellipseArcPath(w / 2, h / 2, w * (0.5 - thick), h * (0.5 - thick));
      return {
        paths: [
          { d: `${outer} ${inner}`, fillRule: 'evenodd' },
          { d: `M ${fmt(w * 0.24)} ${fmt(h * 0.24)} L ${fmt(w * 0.76)} ${fmt(h * 0.76)}`, noFill: true },
        ],
      };
    }
    case 'cube': {
      const d = clampVal(adj1 ?? 0.24, 0.06, 0.45) * m;
      return {
        paths: [
          { d: `M 0 ${fmt(d)} L ${fmt(d)} 0 H ${fmt(w)} V ${fmt(h - d)} L ${fmt(w - d)} ${fmt(h)} H 0 Z` },
          { d: `M 0 ${fmt(d)} H ${fmt(w - d)} V ${fmt(h)} M ${fmt(w - d)} ${fmt(d)} L ${fmt(w)} 0`, noFill: true },
        ],
      };
    }
    case 'can': {
      const ry = clampVal(adj1 ?? 0.18, 0.05, 0.38) * h;
      return {
        paths: [
          {
            d: `M 0 ${fmt(ry)} A ${fmt(w / 2)} ${fmt(ry)} 0 0 1 ${fmt(w)} ${fmt(ry)} V ${fmt(h - ry)} A ${fmt(w / 2)} ${fmt(ry)} 0 0 1 0 ${fmt(h - ry)} Z`,
          },
          { d: `M 0 ${fmt(ry)} A ${fmt(w / 2)} ${fmt(ry)} 0 0 0 ${fmt(w)} ${fmt(ry)}`, noFill: true },
        ],
      };
    }
    case 'foldedCorner': {
      const fold = clampVal(adj1 ?? 0.24, 0.06, 0.45) * m;
      return {
        paths: [
          { d: `M 0 0 H ${fmt(w)} V ${fmt(h - fold)} L ${fmt(w - fold)} ${fmt(h)} H 0 Z` },
          { d: `M ${fmt(w - fold)} ${fmt(h)} V ${fmt(h - fold)} H ${fmt(w)}`, noFill: true },
        ],
      };
    }
    case 'smileyFace':
      return {
        paths: [
          { d: ellipseArcPath(w / 2, h / 2, w / 2, h / 2) },
          {
            d: `M ${fmt(w * 0.34)} ${fmt(h * 0.38)} a 1 1 0 1 0 0.01 0 M ${fmt(w * 0.66)} ${fmt(h * 0.38)} a 1 1 0 1 0 0.01 0 M ${fmt(w * 0.3)} ${fmt(h * 0.62)} Q ${fmt(w * 0.5)} ${fmt(h * 0.8)} ${fmt(w * 0.7)} ${fmt(h * 0.62)}`,
            noFill: true,
          },
        ],
      };
    case 'leftBracket':
      return { paths: [{ d: `M ${fmt(w * 0.78)} ${fmt(h * 0.05)} H ${fmt(w * 0.32)} V ${fmt(h * 0.95)} H ${fmt(w * 0.78)}`, noFill: true }] };
    case 'rightBracket':
      return { paths: [{ d: `M ${fmt(w * 0.22)} ${fmt(h * 0.05)} H ${fmt(w * 0.68)} V ${fmt(h * 0.95)} H ${fmt(w * 0.22)}`, noFill: true }] };
    case 'bracketPair':
      return {
        paths: [{
          d: `M ${fmt(w * 0.3)} ${fmt(h * 0.05)} H ${fmt(w * 0.12)} V ${fmt(h * 0.95)} H ${fmt(w * 0.3)} M ${fmt(w * 0.7)} ${fmt(h * 0.05)} H ${fmt(w * 0.88)} V ${fmt(h * 0.95)} H ${fmt(w * 0.7)}`,
          noFill: true,
        }],
      };
    case 'leftBrace':
      return {
        paths: [{
          d: `M ${fmt(w * 0.78)} ${fmt(h * 0.04)} C ${fmt(w * 0.42)} ${fmt(h * 0.04)} ${fmt(w * 0.46)} ${fmt(h * 0.44)} ${fmt(w * 0.2)} ${fmt(h * 0.5)} C ${fmt(w * 0.46)} ${fmt(h * 0.56)} ${fmt(w * 0.42)} ${fmt(h * 0.96)} ${fmt(w * 0.78)} ${fmt(h * 0.96)}`,
          noFill: true,
        }],
      };
    case 'rightBrace':
      return {
        paths: [{
          d: `M ${fmt(w * 0.22)} ${fmt(h * 0.04)} C ${fmt(w * 0.58)} ${fmt(h * 0.04)} ${fmt(w * 0.54)} ${fmt(h * 0.44)} ${fmt(w * 0.8)} ${fmt(h * 0.5)} C ${fmt(w * 0.54)} ${fmt(h * 0.56)} ${fmt(w * 0.58)} ${fmt(h * 0.96)} ${fmt(w * 0.22)} ${fmt(h * 0.96)}`,
          noFill: true,
        }],
      };
    case 'bracePair':
      return {
        paths: [{
          d: `M ${fmt(w * 0.3)} ${fmt(h * 0.04)} C ${fmt(w * 0.14)} ${fmt(h * 0.04)} ${fmt(w * 0.18)} ${fmt(h * 0.44)} ${fmt(w * 0.04)} ${fmt(h * 0.5)} C ${fmt(w * 0.18)} ${fmt(h * 0.56)} ${fmt(w * 0.14)} ${fmt(h * 0.96)} ${fmt(w * 0.3)} ${fmt(h * 0.96)} M ${fmt(w * 0.7)} ${fmt(h * 0.04)} C ${fmt(w * 0.86)} ${fmt(h * 0.04)} ${fmt(w * 0.82)} ${fmt(h * 0.44)} ${fmt(w * 0.96)} ${fmt(h * 0.5)} C ${fmt(w * 0.82)} ${fmt(h * 0.56)} ${fmt(w * 0.86)} ${fmt(h * 0.96)} ${fmt(w * 0.7)} ${fmt(h * 0.96)}`,
          noFill: true,
        }],
      };
    case 'rightArrow': {
      const yInset = clampVal(adj1 ?? 0.25, 0.04, 0.46);
      const headX = clampVal(adj2 ?? 0.58, 0.1, 0.95) * w;
      const y1 = h * yInset;
      const y2 = h * (1 - yInset);
      return { paths: [{ d: `M 0 ${fmt(y1)} H ${fmt(headX)} V 0 L ${fmt(w)} ${fmt(h * 0.5)} L ${fmt(headX)} ${fmt(h)} V ${fmt(y2)} H 0 Z` }] };
    }
    case 'leftArrow': {
      const yInset = clampVal(adj1 ?? 0.25, 0.04, 0.46);
      const headX = clampVal(adj2 ?? 0.42, 0.05, 0.9) * w;
      const y1 = h * yInset;
      const y2 = h * (1 - yInset);
      return { paths: [{ d: `M ${fmt(w)} ${fmt(y1)} H ${fmt(headX)} V 0 L 0 ${fmt(h * 0.5)} L ${fmt(headX)} ${fmt(h)} V ${fmt(y2)} H ${fmt(w)} Z` }] };
    }
    case 'upArrow': {
      const xInset = clampVal(adj1 ?? 0.25, 0.04, 0.46);
      const headY = clampVal(adj2 ?? 0.42, 0.05, 0.9) * h;
      const x1 = w * xInset;
      const x2 = w * (1 - xInset);
      return { paths: [{ d: `M ${fmt(x1)} ${fmt(h)} V ${fmt(headY)} H 0 L ${fmt(w * 0.5)} 0 L ${fmt(w)} ${fmt(headY)} H ${fmt(x2)} V ${fmt(h)} Z` }] };
    }
    case 'downArrow': {
      const xInset = clampVal(adj1 ?? 0.25, 0.04, 0.46);
      const headY = clampVal(adj2 ?? 0.58, 0.1, 0.95) * h;
      const x1 = w * xInset;
      const x2 = w * (1 - xInset);
      return { paths: [{ d: `M ${fmt(x1)} 0 V ${fmt(headY)} H 0 L ${fmt(w * 0.5)} ${fmt(h)} L ${fmt(w)} ${fmt(headY)} H ${fmt(x2)} V 0 Z` }] };
    }
    case 'leftRightArrow': {
      const yInset = clampVal(adj1 ?? 0.26, 0.04, 0.46);
      const head = clampVal(adj2 ?? 0.28, 0.06, 0.46) * w;
      const y1 = h * yInset;
      const y2 = h * (1 - yInset);
      return { paths: [{ d: `M 0 ${fmt(h * 0.5)} L ${fmt(head)} 0 V ${fmt(y1)} H ${fmt(w - head)} V 0 L ${fmt(w)} ${fmt(h * 0.5)} L ${fmt(w - head)} ${fmt(h)} V ${fmt(y2)} H ${fmt(head)} V ${fmt(h)} Z` }] };
    }
    case 'upDownArrow': {
      const xInset = clampVal(adj1 ?? 0.26, 0.04, 0.46);
      const head = clampVal(adj2 ?? 0.28, 0.06, 0.46) * h;
      const x1 = w * xInset;
      const x2 = w * (1 - xInset);
      return { paths: [{ d: `M ${fmt(w * 0.5)} 0 L ${fmt(w)} ${fmt(head)} H ${fmt(x2)} V ${fmt(h - head)} H ${fmt(w)} L ${fmt(w * 0.5)} ${fmt(h)} L 0 ${fmt(h - head)} H ${fmt(x1)} V ${fmt(head)} H 0 Z` }] };
    }
    case 'quadArrow': {
      const hd = m * 0.22;
      const sw = m * 0.14;
      const cx = w / 2;
      const cy = h / 2;
      return {
        paths: [{
          d: `M ${fmt(cx)} 0 L ${fmt(cx + hd)} ${fmt(hd)} H ${fmt(cx + sw)} V ${fmt(cy - sw)} H ${fmt(w - hd)} V ${fmt(cy - hd)} L ${fmt(w)} ${fmt(cy)} L ${fmt(w - hd)} ${fmt(cy + hd)} V ${fmt(cy + sw)} H ${fmt(cx + sw)} V ${fmt(h - hd)} H ${fmt(cx + hd)} L ${fmt(cx)} ${fmt(h)} L ${fmt(cx - hd)} ${fmt(h - hd)} H ${fmt(cx - sw)} V ${fmt(cy + sw)} H ${fmt(hd)} V ${fmt(cy + hd)} L 0 ${fmt(cy)} L ${fmt(hd)} ${fmt(cy - hd)} V ${fmt(cy - sw)} H ${fmt(cx - sw)} V ${fmt(hd)} H ${fmt(cx - hd)} Z`,
        }],
      };
    }
    case 'leftRightUpArrow': {
      const hd = m * 0.24;
      const sw = m * 0.14;
      const cx = w / 2;
      const yStem = h * 0.68;
      return {
        paths: [{
          d: `M ${fmt(cx)} 0 L ${fmt(cx + hd)} ${fmt(hd)} H ${fmt(cx + sw)} V ${fmt(yStem - sw)} H ${fmt(w - hd)} V ${fmt(yStem - hd)} L ${fmt(w)} ${fmt(yStem)} L ${fmt(w - hd)} ${fmt(yStem + hd)} V ${fmt(yStem + sw)} H ${fmt(hd)} V ${fmt(yStem + hd)} L 0 ${fmt(yStem)} L ${fmt(hd)} ${fmt(yStem - hd)} V ${fmt(yStem - sw)} H ${fmt(cx - sw)} V ${fmt(hd)} H ${fmt(cx - hd)} Z`,
        }],
      };
    }
    case 'bentArrow':
      return {
        paths: [{
          d: `M 0 ${fmt(h)} V ${fmt(h * 0.35)} Q 0 ${fmt(h * 0.15)} ${fmt(w * 0.22)} ${fmt(h * 0.15)} H ${fmt(w * 0.68)} V 0 L ${fmt(w)} ${fmt(h * 0.28)} L ${fmt(w * 0.68)} ${fmt(h * 0.56)} V ${fmt(h * 0.41)} H ${fmt(w * 0.26)} V ${fmt(h)} Z`,
        }],
      };
    case 'uturnArrow':
      return {
        paths: [{
          d: `M ${fmt(w * 0.12)} ${fmt(h)} V ${fmt(h * 0.35)} A ${fmt(w * 0.3)} ${fmt(h * 0.35)} 0 0 1 ${fmt(w * 0.78)} ${fmt(h * 0.35)} V ${fmt(h * 0.55)} H ${fmt(w)} L ${fmt(w * 0.68)} ${fmt(h * 0.9)} L ${fmt(w * 0.36)} ${fmt(h * 0.55)} H ${fmt(w * 0.55)} V ${fmt(h * 0.35)} A ${fmt(w * 0.12)} ${fmt(h * 0.16)} 0 0 0 ${fmt(w * 0.32)} ${fmt(h * 0.35)} V ${fmt(h)} Z`,
        }],
      };
    case 'leftUpArrow': {
      const hd = m * 0.24;
      const sw = m * 0.28;
      return {
        paths: [{
          d: `M ${fmt(w * 0.7)} 0 L ${fmt(w)} ${fmt(hd)} H ${fmt(w * 0.7 + sw / 2)} V ${fmt(h)} H ${fmt(hd)} V ${fmt(h)} L 0 ${fmt(h * 0.75)} L ${fmt(hd)} ${fmt(h * 0.5)} V ${fmt(h * 0.64)} H ${fmt(w * 0.7 - sw / 2)} V ${fmt(hd)} H ${fmt(w * 0.4)} Z`,
        }],
      };
    }
    case 'bentUpArrow':
      return {
        paths: [{
          d: `M 0 ${fmt(h * 0.68)} H ${fmt(w * 0.56)} V ${fmt(h * 0.3)} H ${fmt(w * 0.4)} L ${fmt(w * 0.7)} 0 L ${fmt(w)} ${fmt(h * 0.3)} H ${fmt(w * 0.84)} V ${fmt(h * 0.94)} H 0 Z`,
        }],
      };
    case 'curvedRightArrow':
      return {
        paths: [{
          d: `M 0 ${fmt(h * 0.12)} C 0 ${fmt(h * 0.62)} ${fmt(w * 0.25)} ${fmt(h * 0.72)} ${fmt(w * 0.66)} ${fmt(h * 0.72)} V ${fmt(h * 0.9)} L ${fmt(w)} ${fmt(h * 0.56)} L ${fmt(w * 0.66)} ${fmt(h * 0.22)} V ${fmt(h * 0.4)} C ${fmt(w * 0.36)} ${fmt(h * 0.4)} ${fmt(w * 0.22)} ${fmt(h * 0.3)} ${fmt(w * 0.22)} ${fmt(h * 0.12)} Z`,
        }],
      };
    case 'curvedLeftArrow':
      return {
        paths: [{
          d: `M ${fmt(w)} ${fmt(h * 0.12)} C ${fmt(w)} ${fmt(h * 0.62)} ${fmt(w * 0.75)} ${fmt(h * 0.72)} ${fmt(w * 0.34)} ${fmt(h * 0.72)} V ${fmt(h * 0.9)} L 0 ${fmt(h * 0.56)} L ${fmt(w * 0.34)} ${fmt(h * 0.22)} V ${fmt(h * 0.4)} C ${fmt(w * 0.64)} ${fmt(h * 0.4)} ${fmt(w * 0.78)} ${fmt(h * 0.3)} ${fmt(w * 0.78)} ${fmt(h * 0.12)} Z`,
        }],
      };
    case 'curvedUpArrow':
      return {
        paths: [{
          d: `M ${fmt(w * 0.12)} ${fmt(h)} C ${fmt(w * 0.62)} ${fmt(h)} ${fmt(w * 0.72)} ${fmt(h * 0.75)} ${fmt(w * 0.72)} ${fmt(h * 0.34)} H ${fmt(w * 0.9)} L ${fmt(w * 0.56)} 0 L ${fmt(w * 0.22)} ${fmt(h * 0.34)} H ${fmt(w * 0.4)} C ${fmt(w * 0.4)} ${fmt(h * 0.64)} ${fmt(w * 0.3)} ${fmt(h * 0.78)} ${fmt(w * 0.12)} ${fmt(h * 0.78)} Z`,
        }],
      };
    case 'curvedDownArrow':
      return {
        paths: [{
          d: `M ${fmt(w * 0.12)} 0 C ${fmt(w * 0.62)} 0 ${fmt(w * 0.72)} ${fmt(h * 0.25)} ${fmt(w * 0.72)} ${fmt(h * 0.66)} H ${fmt(w * 0.9)} L ${fmt(w * 0.56)} ${fmt(h)} L ${fmt(w * 0.22)} ${fmt(h * 0.66)} H ${fmt(w * 0.4)} C ${fmt(w * 0.4)} ${fmt(h * 0.36)} ${fmt(w * 0.3)} ${fmt(h * 0.22)} ${fmt(w * 0.12)} ${fmt(h * 0.22)} Z`,
        }],
      };
    case 'stripedRightArrow': {
      const yInset = clampVal(adj1 ?? 0.25, 0.04, 0.46);
      const headX = clampVal(adj2 ?? 0.64, 0.42, 0.95) * w;
      const y1 = h * yInset;
      const y2 = h * (1 - yInset);
      return {
        paths: [{
          d: `M 0 ${fmt(y1)} H ${fmt(w * 0.08)} V ${fmt(y2)} H 0 Z M ${fmt(w * 0.16)} ${fmt(y1)} H ${fmt(w * 0.28)} V ${fmt(y2)} H ${fmt(w * 0.16)} Z M ${fmt(w * 0.36)} ${fmt(y1)} H ${fmt(headX)} V 0 L ${fmt(w)} ${fmt(h * 0.5)} L ${fmt(headX)} ${fmt(h)} V ${fmt(y2)} H ${fmt(w * 0.36)} Z`,
        }],
      };
    }
    case 'notchedRightArrow': {
      const yInset = clampVal(adj1 ?? 0.25, 0.04, 0.46);
      const headX = clampVal(adj2 ?? 0.62, 0.22, 0.95) * w;
      const y1 = h * yInset;
      const y2 = h * (1 - yInset);
      return {
        paths: [{
          d: `M 0 ${fmt(y1)} H ${fmt(headX)} V 0 L ${fmt(w)} ${fmt(h * 0.5)} L ${fmt(headX)} ${fmt(h)} V ${fmt(y2)} H 0 L ${fmt(w * 0.16)} ${fmt(h * 0.5)} Z`,
        }],
      };
    }
    case 'homePlate': {
      const tip = clampVal(adj1 ?? 0.28, 0.04, 0.48) * w;
      return { paths: [{ d: `M 0 0 H ${fmt(w - tip)} L ${fmt(w)} ${fmt(h * 0.5)} L ${fmt(w - tip)} ${fmt(h)} H 0 Z` }] };
    }
    case 'chevron': {
      const tip = clampVal(adj1 ?? 0.28, 0.04, 0.48) * w;
      return { paths: [{ d: `M 0 0 H ${fmt(w - tip)} L ${fmt(w)} ${fmt(h * 0.5)} L ${fmt(w - tip)} ${fmt(h)} H 0 L ${fmt(tip)} ${fmt(h * 0.5)} Z` }] };
    }
    case 'rightArrowCallout': {
      const bx = w * 0.62;
      return {
        paths: [{
          d: `M 0 0 H ${fmt(bx)} V ${fmt(h * 0.32)} H ${fmt(w * 0.78)} V ${fmt(h * 0.16)} L ${fmt(w)} ${fmt(h * 0.5)} L ${fmt(w * 0.78)} ${fmt(h * 0.84)} V ${fmt(h * 0.68)} H ${fmt(bx)} V ${fmt(h)} H 0 Z`,
        }],
        textInsets: { top: 4, right: w * 0.4, bottom: 4, left: 6 },
      };
    }
    case 'leftArrowCallout': {
      const bx = w * 0.38;
      return {
        paths: [{
          d: `M ${fmt(bx)} 0 H ${fmt(w)} V ${fmt(h)} H ${fmt(bx)} V ${fmt(h * 0.68)} H ${fmt(w * 0.22)} V ${fmt(h * 0.84)} L 0 ${fmt(h * 0.5)} L ${fmt(w * 0.22)} ${fmt(h * 0.16)} V ${fmt(h * 0.32)} H ${fmt(bx)} Z`,
        }],
        textInsets: { top: 4, right: 6, bottom: 4, left: w * 0.4 },
      };
    }
    case 'downArrowCallout': {
      const by = h * 0.62;
      return {
        paths: [{
          d: `M 0 0 H ${fmt(w)} V ${fmt(by)} H ${fmt(w * 0.68)} V ${fmt(h * 0.78)} H ${fmt(w * 0.84)} L ${fmt(w * 0.5)} ${fmt(h)} L ${fmt(w * 0.16)} ${fmt(h * 0.78)} H ${fmt(w * 0.32)} V ${fmt(by)} H 0 Z`,
        }],
        textInsets: { top: 4, right: 6, bottom: h * 0.4, left: 6 },
      };
    }
    case 'upArrowCallout': {
      const by = h * 0.38;
      return {
        paths: [{
          d: `M 0 ${fmt(by)} H ${fmt(w * 0.32)} V ${fmt(h * 0.22)} H ${fmt(w * 0.16)} L ${fmt(w * 0.5)} 0 L ${fmt(w * 0.84)} ${fmt(h * 0.22)} H ${fmt(w * 0.68)} V ${fmt(by)} H ${fmt(w)} V ${fmt(h)} H 0 Z`,
        }],
        textInsets: { top: h * 0.4, right: 6, bottom: 4, left: 6 },
      };
    }
    case 'leftRightArrowCallout':
      return {
        paths: [{
          d: `M ${fmt(w * 0.26)} 0 H ${fmt(w * 0.74)} V ${fmt(h * 0.34)} H ${fmt(w * 0.84)} V ${fmt(h * 0.2)} L ${fmt(w)} ${fmt(h * 0.5)} L ${fmt(w * 0.84)} ${fmt(h * 0.8)} V ${fmt(h * 0.66)} H ${fmt(w * 0.74)} V ${fmt(h)} H ${fmt(w * 0.26)} V ${fmt(h * 0.66)} H ${fmt(w * 0.16)} V ${fmt(h * 0.8)} L 0 ${fmt(h * 0.5)} L ${fmt(w * 0.16)} ${fmt(h * 0.2)} V ${fmt(h * 0.34)} H ${fmt(w * 0.26)} Z`,
        }],
        textInsets: { top: 4, right: w * 0.28, bottom: 4, left: w * 0.28 },
      };
    case 'quadArrowCallout':
      return {
        paths: [{
          d: `M ${fmt(w * 0.22)} ${fmt(h * 0.22)} H ${fmt(w * 0.42)} V ${fmt(h * 0.12)} H ${fmt(w * 0.34)} L ${fmt(w * 0.5)} 0 L ${fmt(w * 0.66)} ${fmt(h * 0.12)} H ${fmt(w * 0.58)} V ${fmt(h * 0.22)} H ${fmt(w * 0.78)} V ${fmt(h * 0.42)} H ${fmt(w * 0.88)} V ${fmt(h * 0.34)} L ${fmt(w)} ${fmt(h * 0.5)} L ${fmt(w * 0.88)} ${fmt(h * 0.66)} V ${fmt(h * 0.58)} H ${fmt(w * 0.78)} V ${fmt(h * 0.78)} H ${fmt(w * 0.58)} V ${fmt(h * 0.88)} H ${fmt(w * 0.66)} L ${fmt(w * 0.5)} ${fmt(h)} L ${fmt(w * 0.34)} ${fmt(h * 0.88)} H ${fmt(w * 0.42)} V ${fmt(h * 0.78)} H ${fmt(w * 0.22)} V ${fmt(h * 0.58)} H ${fmt(w * 0.12)} V ${fmt(h * 0.66)} L 0 ${fmt(h * 0.5)} L ${fmt(w * 0.12)} ${fmt(h * 0.34)} V ${fmt(h * 0.42)} H ${fmt(w * 0.22)} Z`,
        }],
        textInsets: { top: h * 0.24, right: w * 0.24, bottom: h * 0.24, left: w * 0.24 },
      };
    case 'circularArrow':
      return {
        paths: [{
          d: `M ${fmt(w * 0.88)} ${fmt(h * 0.5)} A ${fmt(w * 0.38)} ${fmt(h * 0.38)} 0 1 1 ${fmt(w * 0.5)} ${fmt(h * 0.12)} V 0 L ${fmt(w * 0.76)} ${fmt(h * 0.22)} L ${fmt(w * 0.5)} ${fmt(h * 0.42)} V ${fmt(h * 0.3)} A ${fmt(w * 0.2)} ${fmt(h * 0.2)} 0 1 0 ${fmt(w * 0.7)} ${fmt(h * 0.5)} Z`,
        }],
      };
    case 'mathPlus': {
      const arm = clampVal(adj1 ?? 0.24, 0.08, 0.45) * m;
      const x1 = (w - arm) / 2;
      const x2 = (w + arm) / 2;
      const y1 = (h - arm) / 2;
      const y2 = (h + arm) / 2;
      return {
        paths: [{
          d: `M ${fmt(x1)} ${fmt(h * 0.1)} H ${fmt(x2)} V ${fmt(y1)} H ${fmt(w * 0.9)} V ${fmt(y2)} H ${fmt(x2)} V ${fmt(h * 0.9)} H ${fmt(x1)} V ${fmt(y2)} H ${fmt(w * 0.1)} V ${fmt(y1)} H ${fmt(x1)} Z`,
        }],
      };
    }
    case 'mathMinus':
      return { paths: [{ d: `M ${fmt(w * 0.1)} ${fmt(h * 0.38)} H ${fmt(w * 0.9)} V ${fmt(h * 0.62)} H ${fmt(w * 0.1)} Z` }] };
    case 'mathMultiply':
      return {
        paths: [{
          d: `M ${fmt(w * 0.2)} ${fmt(h * 0.08)} L ${fmt(w * 0.5)} ${fmt(h * 0.38)} L ${fmt(w * 0.8)} ${fmt(h * 0.08)} L ${fmt(w * 0.92)} ${fmt(h * 0.2)} L ${fmt(w * 0.62)} ${fmt(h * 0.5)} L ${fmt(w * 0.92)} ${fmt(h * 0.8)} L ${fmt(w * 0.8)} ${fmt(h * 0.92)} L ${fmt(w * 0.5)} ${fmt(h * 0.62)} L ${fmt(w * 0.2)} ${fmt(h * 0.92)} L ${fmt(w * 0.08)} ${fmt(h * 0.8)} L ${fmt(w * 0.38)} ${fmt(h * 0.5)} L ${fmt(w * 0.08)} ${fmt(h * 0.2)} Z`,
        }],
      };
    case 'mathDivide':
      return {
        paths: [{
          d: `M ${fmt(w * 0.1)} ${fmt(h * 0.4)} H ${fmt(w * 0.9)} V ${fmt(h * 0.6)} H ${fmt(w * 0.1)} Z ${ellipseArcPath(w * 0.5, h * 0.2, m * 0.11, m * 0.11)} ${ellipseArcPath(w * 0.5, h * 0.8, m * 0.11, m * 0.11)}`,
        }],
      };
    case 'mathEqual':
      return {
        paths: [{
          d: `M ${fmt(w * 0.1)} ${fmt(h * 0.26)} H ${fmt(w * 0.9)} V ${fmt(h * 0.44)} H ${fmt(w * 0.1)} Z M ${fmt(w * 0.1)} ${fmt(h * 0.56)} H ${fmt(w * 0.9)} V ${fmt(h * 0.74)} H ${fmt(w * 0.1)} Z`,
        }],
      };
    case 'mathNotEqual':
      return {
        paths: [{
          d: `M ${fmt(w * 0.1)} ${fmt(h * 0.26)} H ${fmt(w * 0.9)} V ${fmt(h * 0.44)} H ${fmt(w * 0.1)} Z M ${fmt(w * 0.1)} ${fmt(h * 0.56)} H ${fmt(w * 0.9)} V ${fmt(h * 0.74)} H ${fmt(w * 0.1)} Z M ${fmt(w * 0.24)} ${fmt(h * 0.92)} L ${fmt(w * 0.66)} ${fmt(h * 0.08)} L ${fmt(w * 0.78)} ${fmt(h * 0.14)} L ${fmt(w * 0.36)} ${fmt(h * 0.96)} Z`,
        }],
      };
    case 'flowChartPredefinedProcess':
      return {
        paths: [
          { d: `M 0 0 H ${fmt(w)} V ${fmt(h)} H 0 Z` },
          { d: `M ${fmt(w * 0.14)} 0 V ${fmt(h)} M ${fmt(w * 0.86)} 0 V ${fmt(h)}`, noFill: true },
        ],
      };
    case 'flowChartInternalStorage':
      return {
        paths: [
          { d: `M 0 0 H ${fmt(w)} V ${fmt(h)} H 0 Z` },
          { d: `M ${fmt(w * 0.16)} 0 V ${fmt(h)} M 0 ${fmt(h * 0.18)} H ${fmt(w)}`, noFill: true },
        ],
      };
    case 'flowChartDocument':
      return {
        paths: [{
          d: `M 0 0 H ${fmt(w)} V ${fmt(h * 0.82)} C ${fmt(w * 0.7)} ${fmt(h * 0.68)} ${fmt(w * 0.3)} ${fmt(h * 1.04)} 0 ${fmt(h * 0.88)} Z`,
        }],
      };
    case 'flowChartMultidocument':
      return {
        paths: [
          { d: `M ${fmt(w * 0.16)} 0 H ${fmt(w)} V ${fmt(h * 0.68)}`, noFill: true },
          { d: `M ${fmt(w * 0.08)} ${fmt(h * 0.1)} H ${fmt(w * 0.92)} V ${fmt(h * 0.76)}`, noFill: true },
          {
            d: `M 0 ${fmt(h * 0.2)} H ${fmt(w * 0.84)} V ${fmt(h * 0.84)} C ${fmt(w * 0.58)} ${fmt(h * 0.72)} ${fmt(w * 0.26)} ${fmt(h * 1.04)} 0 ${fmt(h * 0.9)} Z`,
          },
        ],
      };
    case 'flowChartTerminator': {
      const rx = Math.min(w * 0.5, h * 0.5);
      return {
        paths: [{
          d: `M ${fmt(rx)} 0 H ${fmt(w - rx)} A ${fmt(rx)} ${fmt(h / 2)} 0 0 1 ${fmt(w - rx)} ${fmt(h)} H ${fmt(rx)} A ${fmt(rx)} ${fmt(h / 2)} 0 0 1 ${fmt(rx)} 0 Z`,
        }],
      };
    }
    case 'flowChartManualInput':
      return { paths: [{ d: `M 0 ${fmt(h * 0.22)} L ${fmt(w)} 0 V ${fmt(h)} H 0 Z` }] };
    case 'flowChartManualOperation':
      return { paths: [{ d: `M 0 0 H ${fmt(w)} L ${fmt(w * 0.82)} ${fmt(h)} H ${fmt(w * 0.18)} Z` }] };
    case 'flowChartOffpageConnector':
      return { paths: [{ d: `M 0 0 H ${fmt(w)} V ${fmt(h * 0.68)} L ${fmt(w * 0.5)} ${fmt(h)} L 0 ${fmt(h * 0.68)} Z` }] };
    case 'flowChartPunchedCard':
      return { paths: [{ d: `M ${fmt(w * 0.22)} 0 H ${fmt(w)} V ${fmt(h)} H 0 V ${fmt(h * 0.24)} Z` }] };
    case 'flowChartPunchedTape':
      return {
        paths: [{
          d: `M 0 ${fmt(h * 0.14)} C ${fmt(w * 0.28)} ${fmt(h * 0.34)} ${fmt(w * 0.72)} ${fmt(-h * 0.06)} ${fmt(w)} ${fmt(h * 0.14)} V ${fmt(h * 0.86)} C ${fmt(w * 0.72)} ${fmt(h * 0.66)} ${fmt(w * 0.28)} ${fmt(h * 1.06)} 0 ${fmt(h * 0.86)} Z`,
        }],
      };
    case 'flowChartSummingJunction':
      return {
        paths: [
          { d: ellipseArcPath(w / 2, h / 2, w / 2, h / 2) },
          { d: `M ${fmt(w * 0.15)} ${fmt(h * 0.15)} L ${fmt(w * 0.85)} ${fmt(h * 0.85)} M ${fmt(w * 0.85)} ${fmt(h * 0.15)} L ${fmt(w * 0.15)} ${fmt(h * 0.85)}`, noFill: true },
        ],
      };
    case 'flowChartOr':
      return {
        paths: [
          { d: ellipseArcPath(w / 2, h / 2, w / 2, h / 2) },
          { d: `M ${fmt(w * 0.5)} 0 V ${fmt(h)} M 0 ${fmt(h * 0.5)} H ${fmt(w)}`, noFill: true },
        ],
      };
    case 'flowChartCollate':
      return { paths: [{ d: `M 0 0 H ${fmt(w)} L 0 ${fmt(h)} H ${fmt(w)} Z` }] };
    case 'flowChartSort':
      return {
        paths: [
          { d: `M ${fmt(w * 0.5)} 0 L ${fmt(w)} ${fmt(h * 0.5)} L ${fmt(w * 0.5)} ${fmt(h)} L 0 ${fmt(h * 0.5)} Z` },
          { d: `M 0 ${fmt(h * 0.5)} H ${fmt(w)}`, noFill: true },
        ],
      };
    case 'flowChartExtract':
      return { paths: [{ d: `M ${fmt(w * 0.5)} 0 L ${fmt(w)} ${fmt(h)} H 0 Z` }] };
    case 'flowChartMerge':
      return { paths: [{ d: `M 0 0 H ${fmt(w)} L ${fmt(w * 0.5)} ${fmt(h)} Z` }] };
    case 'flowChartOnlineStorage': {
      const rx = w * 0.22;
      return {
        paths: [{
          d: `M ${fmt(rx)} 0 H ${fmt(w)} A ${fmt(rx)} ${fmt(h / 2)} 0 0 0 ${fmt(w)} ${fmt(h)} H ${fmt(rx)} A ${fmt(rx)} ${fmt(h / 2)} 0 0 1 ${fmt(rx)} 0 Z`,
        }],
      };
    }
    case 'flowChartDelay':
      return { paths: [{ d: `M 0 0 H ${fmt(w * 0.65)} A ${fmt(w * 0.35)} ${fmt(h / 2)} 0 0 1 ${fmt(w * 0.65)} ${fmt(h)} H 0 Z` }] };
    case 'flowChartMagneticTape': {
      const cx = w / 2;
      const cy = h / 2;
      return {
        paths: [
          { d: ellipseArcPath(cx, cy, w / 2, h / 2) },
          { d: `M ${fmt(cx)} ${fmt(h)} H ${fmt(w)}`, noFill: true },
        ],
      };
    }
    case 'flowChartMagneticDisk': {
      const ry = Math.min(h * 0.22, w * 0.18);
      return {
        paths: [
          { d: `M 0 ${fmt(ry)} A ${fmt(w / 2)} ${fmt(ry)} 0 0 1 ${fmt(w)} ${fmt(ry)} V ${fmt(h - ry)} A ${fmt(w / 2)} ${fmt(ry)} 0 0 1 0 ${fmt(h - ry)} Z` },
          { d: `M 0 ${fmt(ry)} A ${fmt(w / 2)} ${fmt(ry)} 0 0 0 ${fmt(w)} ${fmt(ry)}`, noFill: true },
        ],
      };
    }
    case 'flowChartMagneticDrum': {
      const rx = Math.min(w * 0.2, h * 0.3);
      return {
        paths: [
          { d: `M ${fmt(rx)} 0 H ${fmt(w - rx)} A ${fmt(rx)} ${fmt(h / 2)} 0 0 1 ${fmt(w - rx)} ${fmt(h)} H ${fmt(rx)} A ${fmt(rx)} ${fmt(h / 2)} 0 0 1 ${fmt(rx)} 0 Z` },
          { d: `M ${fmt(w - rx)} 0 A ${fmt(rx)} ${fmt(h / 2)} 0 0 0 ${fmt(w - rx)} ${fmt(h)}`, noFill: true },
        ],
      };
    }
    case 'flowChartDisplay':
      return {
        paths: [{
          d: `M ${fmt(w * 0.2)} 0 H ${fmt(w * 0.72)} A ${fmt(w * 0.28)} ${fmt(h / 2)} 0 0 1 ${fmt(w * 0.72)} ${fmt(h)} H ${fmt(w * 0.2)} L 0 ${fmt(h * 0.5)} Z`,
        }],
      };
    case 'irregularSeal1':
    case 'irregularSeal2':
    case 'star4':
    case 'star5':
    case 'star6':
    case 'star7':
    case 'star8':
    case 'star10':
    case 'star12':
    case 'star16':
    case 'star24':
    case 'star32': {
      const pts = starPointCount(preset)!;
      const ratio = clampVal(adj1 ?? defaultStarInnerRatio(preset), 0.1, 0.9);
      return { paths: [{ d: starPath(w / 2, h / 2, w / 2, h / 2, pts, ratio) }] };
    }
    case 'ribbon':
      return {
        paths: [{
          d: `M 0 ${fmt(h * 0.2)} H ${fmt(w * 0.16)} V ${fmt(h * 0.05)} H ${fmt(w * 0.84)} V ${fmt(h * 0.2)} H ${fmt(w)} L ${fmt(w * 0.9)} ${fmt(h * 0.52)} L ${fmt(w)} ${fmt(h * 0.85)} H ${fmt(w * 0.78)} V ${fmt(h * 0.7)} H ${fmt(w * 0.22)} V ${fmt(h * 0.85)} H 0 L ${fmt(w * 0.1)} ${fmt(h * 0.52)} Z`,
        }],
      };
    case 'ribbon2':
      return {
        paths: [{
          d: `M 0 ${fmt(h * 0.15)} H ${fmt(w * 0.22)} V ${fmt(h * 0.3)} H ${fmt(w * 0.78)} V ${fmt(h * 0.15)} H ${fmt(w)} L ${fmt(w * 0.9)} ${fmt(h * 0.48)} L ${fmt(w)} ${fmt(h * 0.8)} H ${fmt(w * 0.84)} V ${fmt(h * 0.95)} H ${fmt(w * 0.16)} V ${fmt(h * 0.8)} H 0 L ${fmt(w * 0.1)} ${fmt(h * 0.48)} Z`,
        }],
      };
    case 'ellipseRibbon':
      return {
        paths: [{
          d: `M 0 ${fmt(h * 0.28)} Q ${fmt(w * 0.5)} ${fmt(h * 0.56)} ${fmt(w)} ${fmt(h * 0.28)} L ${fmt(w * 0.88)} ${fmt(h * 0.68)} Q ${fmt(w * 0.5)} ${fmt(h * 0.96)} ${fmt(w * 0.12)} ${fmt(h * 0.68)} Z`,
        }],
      };
    case 'ellipseRibbon2':
      return {
        paths: [{
          d: `M ${fmt(w * 0.12)} ${fmt(h * 0.28)} Q ${fmt(w * 0.5)} 0 ${fmt(w * 0.88)} ${fmt(h * 0.28)} L ${fmt(w)} ${fmt(h * 0.72)} Q ${fmt(w * 0.5)} ${fmt(h * 0.44)} 0 ${fmt(h * 0.72)} Z`,
        }],
      };
    case 'wave':
      return {
        paths: [{
          d: `M 0 ${fmt(h * 0.2)} C ${fmt(w * 0.25)} ${fmt(-h * 0.08)} ${fmt(w * 0.75)} ${fmt(h * 0.48)} ${fmt(w)} ${fmt(h * 0.18)} V ${fmt(h * 0.8)} C ${fmt(w * 0.75)} ${fmt(h * 1.08)} ${fmt(w * 0.25)} ${fmt(h * 0.52)} 0 ${fmt(h * 0.82)} Z`,
        }],
      };
    case 'doubleWave':
      return {
        paths: [{
          d: `M 0 ${fmt(h * 0.2)} Q ${fmt(w * 0.18)} 0 ${fmt(w * 0.36)} ${fmt(h * 0.2)} T ${fmt(w * 0.72)} ${fmt(h * 0.2)} T ${fmt(w)} ${fmt(h * 0.2)} V ${fmt(h * 0.8)} Q ${fmt(w * 0.82)} ${fmt(h)} ${fmt(w * 0.64)} ${fmt(h * 0.8)} T ${fmt(w * 0.28)} ${fmt(h * 0.8)} T 0 ${fmt(h * 0.8)} Z`,
        }],
      };
    case 'verticalScroll': {
      const r = clampVal(Math.min(w * 0.085, h * 0.068), 2, Math.min(w * 0.2, h * 0.16));
      const d2 = 2 * r;
      const bodyLeft = d2;
      const bodyRight = w - d2;
      return {
        paths: [
          // Main paper body + outer rolled cylinders
          {
            d: [
              `M ${fmt(bodyLeft + r)} 0`,
              `H ${fmt(w - r)}`,
              `A ${fmt(r)} ${fmt(r)} 0 0 1 ${fmt(w - r)} ${fmt(d2)}`,
              `H ${fmt(bodyRight)}`,
              `V ${fmt(h - d2)}`,
              `A ${fmt(d2)} ${fmt(d2)} 0 0 1 ${fmt(bodyRight - d2)} ${fmt(h)}`,
              `H ${fmt(r)}`,
              `A ${fmt(r)} ${fmt(r)} 0 0 1 ${fmt(r)} ${fmt(h - d2)}`,
              `H ${fmt(bodyLeft)}`,
              `V ${fmt(r)}`,
              `A ${fmt(r)} ${fmt(r)} 0 0 1 ${fmt(bodyLeft + r)} 0`,
              'Z',
            ].join(' '),
          },
          // Top-left inner spiral curl pocket (shaded)
          {
            d: `M ${fmt(bodyLeft)} ${fmt(r)} A ${fmt(r)} ${fmt(r)} 0 0 0 ${fmt(bodyLeft + d2)} ${fmt(r)} Z`,
            shade: 'darken',
          },
          // Bottom-left inner spiral curl pocket (shaded)
          {
            d: `M 0 ${fmt(h - r)} A ${fmt(r)} ${fmt(r)} 0 0 1 ${fmt(d2)} ${fmt(h - r)} Z`,
            shade: 'darken',
          },
          // Fold crease lines
          {
            d: `M ${fmt(bodyLeft)} ${fmt(d2)} H ${fmt(bodyRight)} M ${fmt(bodyLeft)} ${fmt(h - d2)} H ${fmt(d2)}`,
            noFill: true,
          },
        ],
        textInsets: { top: d2 + 4, right: d2 + 4, bottom: d2 + 4, left: d2 + 4 },
      };
    }
    case 'horizontalScroll': {
      const r = clampVal(Math.min(w * 0.055, h * 0.085), 2, Math.min(w * 0.16, h * 0.2));
      const d2 = 2 * r;
      const bodyTop = d2;
      const bodyBottom = h - d2;
      return {
        paths: [
          // Main horizontal scroll + rolled left and right vertical cylinders
          {
            d: [
              `M ${fmt(r)} ${fmt(bodyTop)}`,
              `H ${fmt(w - d2)}`,
              `V ${fmt(r)}`,
              `A ${fmt(r)} ${fmt(r)} 0 0 1 ${fmt(w)} ${fmt(r)}`,
              `V ${fmt(bodyBottom - d2)}`,
              `A ${fmt(d2)} ${fmt(d2)} 0 0 1 ${fmt(w - d2)} ${fmt(bodyBottom)}`,
              `H ${fmt(d2)}`,
              `V ${fmt(h - r)}`,
              `A ${fmt(r)} ${fmt(r)} 0 0 1 0 ${fmt(h - r)}`,
              `V ${fmt(bodyTop + r)}`,
              `A ${fmt(r)} ${fmt(r)} 0 0 1 ${fmt(r)} ${fmt(bodyTop)}`,
              'Z',
            ].join(' '),
          },
          // Left top spiral curl pocket (shaded)
          {
            d: `M ${fmt(r)} ${fmt(bodyTop)} A ${fmt(r)} ${fmt(r)} 0 0 1 ${fmt(r)} ${fmt(bodyTop + d2)} Z`,
            shade: 'darken',
          },
          // Top-right inner spiral curl pocket (shaded)
          {
            d: `M ${fmt(w - r)} 0 A ${fmt(r)} ${fmt(r)} 0 0 0 ${fmt(w - r)} ${fmt(d2)} Z`,
            shade: 'darken',
          },
          // Fold crease lines
          {
            d: `M ${fmt(d2)} ${fmt(bodyTop)} V ${fmt(bodyBottom)} M ${fmt(w - d2)} ${fmt(r)} V ${fmt(bodyTop)}`,
            noFill: true,
          },
        ],
        textInsets: { top: bodyTop + 4, right: d2 + 4, bottom: d2 + 4, left: d2 + 4 },
      };
    }
    case 'wedgeRectCallout': {
      const tipX = clampVal(adj1 ?? 0.22, -0.4, 1.4) * w;
      const tipY = clampVal(adj2 ?? 1.0, -0.4, 1.4) * h;
      const bodyH = h * 0.72;
      return {
        paths: [{
          d: `M 0 0 H ${fmt(w)} V ${fmt(bodyH)} H ${fmt(w * 0.44)} L ${fmt(tipX)} ${fmt(tipY)} L ${fmt(w * 0.28)} ${fmt(bodyH)} H 0 Z`,
        }],
        textInsets: { top: 4, right: 6, bottom: h * 0.3, left: 6 },
      };
    }
    case 'wedgeRoundRectCallout': {
      const tipX = clampVal(adj1 ?? 0.22, -0.4, 1.4) * w;
      const tipY = clampVal(adj2 ?? 1.0, -0.4, 1.4) * h;
      const cr = Math.min(w, h) * 0.14;
      const bodyH = h * 0.72;
      return {
        paths: [{
          d: `M ${fmt(cr)} 0 H ${fmt(w - cr)} A ${fmt(cr)} ${fmt(cr)} 0 0 1 ${fmt(w)} ${fmt(cr)} V ${fmt(bodyH - cr)} A ${fmt(cr)} ${fmt(cr)} 0 0 1 ${fmt(w - cr)} ${fmt(bodyH)} H ${fmt(w * 0.44)} L ${fmt(tipX)} ${fmt(tipY)} L ${fmt(w * 0.28)} ${fmt(bodyH)} H ${fmt(cr)} A ${fmt(cr)} ${fmt(cr)} 0 0 1 0 ${fmt(bodyH - cr)} V ${fmt(cr)} A ${fmt(cr)} ${fmt(cr)} 0 0 1 ${fmt(cr)} 0 Z`,
        }],
        textInsets: { top: 4, right: 6, bottom: h * 0.3, left: 6 },
      };
    }
    case 'wedgeEllipseCallout': {
      const tipX = clampVal(adj1 ?? 0.18, -0.4, 1.4) * w;
      const tipY = clampVal(adj2 ?? 1.0, -0.4, 1.4) * h;
      const cy = h * 0.38;
      const rx = w * 0.48;
      const ry = h * 0.36;
      return {
        paths: [{
          d: `M ${fmt(w * 0.5)} ${fmt(cy - ry)} A ${fmt(rx)} ${fmt(ry)} 0 1 1 ${fmt(w * 0.3)} ${fmt(cy + ry * 0.92)} L ${fmt(tipX)} ${fmt(tipY)} L ${fmt(w * 0.42)} ${fmt(cy + ry * 0.98)} A ${fmt(rx)} ${fmt(ry)} 0 0 1 ${fmt(w * 0.5)} ${fmt(cy - ry)} Z`,
        }],
        textInsets: { top: h * 0.12, right: w * 0.16, bottom: h * 0.36, left: w * 0.16 },
      };
    }
    case 'cloudCallout': {
      const tipX = clampVal(adj1 ?? 0.08, -0.4, 1.4) * w;
      const tipY = clampVal(adj2 ?? 0.96, -0.4, 1.4) * h;
      const ax = w * 0.28;
      const ay = h * 0.64;
      const b1x = ax + (tipX - ax) * 0.30;
      const b1y = ay + (tipY - ay) * 0.30;
      const b2x = ax + (tipX - ax) * 0.64;
      const b2y = ay + (tipY - ay) * 0.64;
      const b3x = ax + (tipX - ax) * 0.92;
      const b3y = ay + (tipY - ay) * 0.92;
      return {
        paths: [
          ...buildExcelCloudPaths(w, h, 0, h * 0.72),
          { d: ellipseArcPath(b1x, b1y, m * 0.056, m * 0.056) },
          { d: ellipseArcPath(b2x, b2y, m * 0.038, m * 0.038) },
          { d: ellipseArcPath(b3x, b3y, m * 0.022, m * 0.022) },
        ],
        textInsets: { top: h * 0.12, right: w * 0.14, bottom: h * 0.40, left: w * 0.14 },
      };
    }
    case 'callout1':
    case 'callout2':
    case 'callout3':
    case 'accentCallout1':
    case 'accentCallout2':
    case 'accentCallout3':
    case 'borderCallout1':
    case 'borderCallout2':
    case 'borderCallout3':
    case 'accentBorderCallout1':
    case 'accentBorderCallout2':
    case 'accentBorderCallout3': {
      const tipX = clampVal(adj1 ?? 0, -0.4, 1.4) * w;
      const tipY = clampVal(adj2 ?? 1, -0.4, 1.4) * h;
      const variant = preset.endsWith('1') ? 1 : preset.endsWith('2') ? 2 : 3;
      const hasBorder = preset.startsWith('border') || preset.startsWith('accentBorder');
      const hasAccent = preset.startsWith('accent');
      return {
        paths: lineCalloutSegments(w, h, tipX, tipY, variant, hasBorder, hasAccent),
        textInsets: { top: 4, right: 6, bottom: h * 0.32, left: w * 0.3 },
      };
    }
  }
}

export function getShapeAdjustmentHandles(
  preset: ShapePreset,
  width: number,
  height: number,
  adjustments?: Readonly<Record<string, number>>,
): readonly ShapeAdjustmentHandle[] {
  const w = Math.max(1, width);
  const h = Math.max(1, height);
  const m = Math.min(w, h);
  const adj1 = adjustments?.adj1 ?? adjustments?.adj;
  const adj2 = adjustments?.adj2;

  switch (preset) {
    case 'roundRect':
    case 'flowChartAlternateProcess':
    case 'round2SameRect':
    case 'round2DiagRect':
      return [{ key: 'adj1', label: 'Adjust corner radius', x: clampVal(adj1 ?? 0.16, 0, 0.48) * m, y: 0, mode: 'x' }];
    case 'round1Rect':
      return [{ key: 'adj1', label: 'Adjust corner radius', x: w - clampVal(adj1 ?? 0.16, 0, 0.48) * m, y: 0, mode: 'x' }];
    case 'snip2SameRect':
    case 'snip2DiagRect':
      return [{ key: 'adj1', label: 'Adjust corner snip', x: clampVal(adj1 ?? 0.2, 0, 0.48) * m, y: 0, mode: 'x' }];
    case 'snip1Rect':
    case 'snipRoundRect':
      return [{ key: 'adj1', label: 'Adjust corner snip', x: w - clampVal(adj1 ?? 0.2, 0, 0.48) * m, y: 0, mode: 'x' }];
    case 'triangle':
      return [{ key: 'adj1', label: 'Adjust apex', x: clampVal(adj1 ?? 0.5, 0.05, 0.95) * w, y: 0, mode: 'x' }];
    case 'parallelogram':
    case 'flowChartInputOutput':
    case 'trapezoid':
      return [{ key: 'adj1', label: 'Adjust angle', x: clampVal(adj1 ?? 0.22, 0.02, 0.45) * w, y: 0, mode: 'x' }];
    case 'hexagon':
    case 'flowChartPreparation':
      return [{ key: 'adj1', label: 'Adjust side inset', x: clampVal(adj1 ?? 0.2, 0.04, 0.45) * w, y: 0, mode: 'x' }];
    case 'octagon':
      return [{ key: 'adj1', label: 'Adjust bevel', x: clampVal(adj1 ?? 0.29, 0.04, 0.45) * m, y: 0, mode: 'x' }];
    case 'homePlate':
    case 'chevron':
      return [{ key: 'adj1', label: 'Adjust point depth', x: w - clampVal(adj1 ?? 0.28, 0.04, 0.48) * w, y: 0, mode: 'x' }];
    case 'plus':
      return [{ key: 'adj1', label: 'Adjust cross thickness', x: clampVal(adj1 ?? 0.32, 0.05, 0.46) * w, y: 0, mode: 'x' }];
    case 'mathPlus':
      return [{ key: 'adj1', label: 'Adjust arm thickness', x: (w - clampVal(adj1 ?? 0.24, 0.08, 0.45) * m) / 2, y: 0, mode: 'x' }];
    case 'frame':
    case 'bevel':
    case 'halfFrame':
    case 'donut':
    case 'noSmoking':
    case 'plaque':
    case 'foldedCorner':
    case 'cube': {
      const def = preset === 'halfFrame' ? 0.25 : preset === 'donut' ? 0.26 : preset === 'noSmoking' ? 0.16 : preset === 'plaque' ? 0.22 : preset === 'foldedCorner' || preset === 'cube' ? 0.24 : 0.18;
      return [{ key: 'adj1', label: 'Adjust thickness', x: clampVal(adj1 ?? def, 0.04, 0.45) * m, y: 0, mode: 'x' }];
    }
    case 'can':
      return [{ key: 'adj1', label: 'Adjust top depth', x: w / 2, y: clampVal(adj1 ?? 0.18, 0.05, 0.38) * h * 2, mode: 'y' }];
    case 'blockArc':
      return [{ key: 'adj1', label: 'Adjust arc thickness', x: w * (0.5 + 0.5 * clampVal(adj1 ?? 0.55, 0.2, 0.85)), y: h * 0.78, mode: 'x' }];
    case 'rightArrow':
      return [
        { key: 'adj1', label: 'Adjust arrow shaft width', x: 0, y: clampVal(adj1 ?? 0.25, 0.04, 0.46) * h, mode: 'y' },
        { key: 'adj2', label: 'Adjust arrow head length', x: clampVal(adj2 ?? 0.58, 0.1, 0.95) * w, y: 0, mode: 'x' },
      ];
    case 'stripedRightArrow':
    case 'notchedRightArrow':
      return [
        { key: 'adj1', label: 'Adjust arrow shaft width', x: 0, y: clampVal(adj1 ?? 0.25, 0.04, 0.46) * h, mode: 'y' },
        { key: 'adj2', label: 'Adjust arrow head length', x: clampVal(adj2 ?? (preset === 'stripedRightArrow' ? 0.64 : 0.62), 0.38, 0.95) * w, y: 0, mode: 'x' },
      ];
    case 'leftArrow':
      return [
        { key: 'adj1', label: 'Adjust arrow shaft width', x: w, y: clampVal(adj1 ?? 0.25, 0.04, 0.46) * h, mode: 'y' },
        { key: 'adj2', label: 'Adjust arrow head length', x: clampVal(adj2 ?? 0.42, 0.05, 0.9) * w, y: 0, mode: 'x' },
      ];
    case 'upArrow':
      return [
        { key: 'adj1', label: 'Adjust arrow shaft width', x: clampVal(adj1 ?? 0.25, 0.04, 0.46) * w, y: h, mode: 'x' },
        { key: 'adj2', label: 'Adjust arrow head length', x: 0, y: clampVal(adj2 ?? 0.42, 0.05, 0.9) * h, mode: 'y' },
      ];
    case 'downArrow':
      return [
        { key: 'adj1', label: 'Adjust arrow shaft width', x: clampVal(adj1 ?? 0.25, 0.04, 0.46) * w, y: 0, mode: 'x' },
        { key: 'adj2', label: 'Adjust arrow head length', x: 0, y: clampVal(adj2 ?? 0.58, 0.1, 0.95) * h, mode: 'y' },
      ];
    case 'leftRightArrow':
      return [
        { key: 'adj1', label: 'Adjust arrow shaft width', x: w * 0.5, y: clampVal(adj1 ?? 0.26, 0.04, 0.46) * h, mode: 'y' },
        { key: 'adj2', label: 'Adjust arrow head length', x: clampVal(adj2 ?? 0.28, 0.06, 0.46) * w, y: 0, mode: 'x' },
      ];
    case 'upDownArrow':
      return [
        { key: 'adj1', label: 'Adjust arrow shaft width', x: clampVal(adj1 ?? 0.26, 0.04, 0.46) * w, y: h * 0.5, mode: 'x' },
        { key: 'adj2', label: 'Adjust arrow head length', x: 0, y: clampVal(adj2 ?? 0.28, 0.06, 0.46) * h, mode: 'y' },
      ];
    case 'irregularSeal1':
    case 'irregularSeal2':
    case 'star4':
    case 'star5':
    case 'star6':
    case 'star7':
    case 'star8':
    case 'star10':
    case 'star12':
    case 'star16':
    case 'star24':
    case 'star32': {
      const pts = starPointCount(preset)!;
      const ratio = clampVal(adj1 ?? defaultStarInnerRatio(preset), 0.1, 0.9);
      const angle = -Math.PI / 2 + Math.PI / pts;
      return [{
        key: 'adj1',
        label: 'Adjust star inner radius',
        x: w / 2 + (w / 2) * ratio * Math.cos(angle),
        y: h / 2 + (h / 2) * ratio * Math.sin(angle),
        mode: 'xy',
      }];
    }
    case 'wedgeRectCallout':
    case 'wedgeRoundRectCallout':
    case 'wedgeEllipseCallout':
    case 'cloudCallout':
    case 'callout1':
    case 'callout2':
    case 'callout3':
    case 'accentCallout1':
    case 'accentCallout2':
    case 'accentCallout3':
    case 'borderCallout1':
    case 'borderCallout2':
    case 'borderCallout3':
    case 'accentBorderCallout1':
    case 'accentBorderCallout2':
    case 'accentBorderCallout3': {
      const defX = preset === 'cloudCallout' ? 0.12 : preset === 'wedgeEllipseCallout' ? 0.18 : preset.includes('wedge') ? 0.22 : 0;
      const defY = preset === 'cloudCallout' ? 0.93 : 1;
      return [{
        key: 'adj1',
        label: 'Adjust callout pointer',
        x: clampVal(adj1 ?? defX, -0.4, 1.4) * w,
        y: clampVal(adj2 ?? defY, -0.4, 1.4) * h,
        mode: 'xy',
      }];
    }
    default:
      return [];
  }
}

export function updateShapeAdjustmentsFromPoint(
  preset: ShapePreset,
  key: 'adj1' | 'adj2',
  x: number,
  y: number,
  width: number,
  height: number,
  current?: Readonly<Record<string, number>>,
): Record<string, number> {
  const w = Math.max(1, width);
  const h = Math.max(1, height);
  const m = Math.min(w, h);
  const round3 = (n: number) => Math.round(n * 1000) / 1000;
  const next: Record<string, number> = { ...current };

  if (
    preset === 'wedgeRectCallout' || preset === 'wedgeRoundRectCallout' || preset === 'wedgeEllipseCallout' ||
    preset === 'cloudCallout' || preset.startsWith('callout') || preset.startsWith('accentCallout') ||
    preset.startsWith('borderCallout') || preset.startsWith('accentBorderCallout')
  ) {
    next.adj1 = round3(clampVal(x / w, -0.4, 1.4));
    next.adj2 = round3(clampVal(y / h, -0.4, 1.4));
    return next;
  }

  const starPts = starPointCount(preset);
  if (starPts !== undefined) {
    const dx = x - w / 2;
    const dy = y - h / 2;
    const normDist = Math.hypot(dx / (w / 2), dy / (h / 2));
    next.adj1 = round3(clampVal(normDist, 0.1, 0.9));
    return next;
  }

  switch (preset) {
    case 'roundRect':
    case 'flowChartAlternateProcess':
    case 'round2SameRect':
    case 'round2DiagRect':
    case 'snip2SameRect':
    case 'snip2DiagRect':
    case 'octagon':
    case 'frame':
    case 'bevel':
    case 'halfFrame':
    case 'donut':
    case 'noSmoking':
    case 'plaque':
    case 'foldedCorner':
    case 'cube':
      next.adj1 = round3(clampVal(x / m, 0.04, 0.46));
      break;
    case 'round1Rect':
    case 'snip1Rect':
    case 'snipRoundRect':
      next.adj1 = round3(clampVal((w - x) / m, 0.02, 0.46));
      break;
    case 'triangle':
      next.adj1 = round3(clampVal(x / w, 0.05, 0.95));
      break;
    case 'parallelogram':
    case 'flowChartInputOutput':
    case 'trapezoid':
    case 'hexagon':
    case 'flowChartPreparation':
      next.adj1 = round3(clampVal(x / w, 0.04, 0.45));
      break;
    case 'homePlate':
    case 'chevron':
      next.adj1 = round3(clampVal((w - x) / w, 0.04, 0.48));
      break;
    case 'plus':
      next.adj1 = round3(clampVal(x / w, 0.05, 0.46));
      break;
    case 'mathPlus':
      next.adj1 = round3(clampVal((w - 2 * x) / m, 0.08, 0.45));
      break;
    case 'can':
      next.adj1 = round3(clampVal(y / (2 * h), 0.05, 0.38));
      break;
    case 'blockArc':
      next.adj1 = round3(clampVal((x / w - 0.5) * 2, 0.2, 0.85));
      break;
    case 'rightArrow':
    case 'leftArrow':
    case 'stripedRightArrow':
    case 'notchedRightArrow':
      if (key === 'adj1') {
        next.adj1 = round3(clampVal(y / h, 0.04, 0.46));
      } else {
        const minX = preset === 'rightArrow' ? 0.1 : preset === 'leftArrow' ? 0.05 : 0.38;
        const maxX = preset === 'leftArrow' ? 0.9 : 0.95;
        next.adj2 = round3(clampVal(x / w, minX, maxX));
      }
      break;
    case 'upArrow':
    case 'downArrow':
      if (key === 'adj1') {
        next.adj1 = round3(clampVal(x / w, 0.04, 0.46));
      } else {
        const minY = preset === 'upArrow' ? 0.05 : 0.1;
        const maxY = preset === 'upArrow' ? 0.9 : 0.95;
        next.adj2 = round3(clampVal(y / h, minY, maxY));
      }
      break;
    case 'leftRightArrow':
      if (key === 'adj1') next.adj1 = round3(clampVal(y / h, 0.04, 0.46));
      else next.adj2 = round3(clampVal(x / w, 0.06, 0.46));
      break;
    case 'upDownArrow':
      if (key === 'adj1') next.adj1 = round3(clampVal(x / w, 0.04, 0.46));
      else next.adj2 = round3(clampVal(y / h, 0.06, 0.46));
      break;
    default:
      break;
  }
  return next;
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
