// Generates src/core/ecma376-presets.ts from ECMA-376 presetShapeDefinitions.xml.
// Usage: node scripts/generate-ecma376-presets.mjs [path-to-presetShapeDefinitions.xml]
import { readFile, writeFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { DOMParser } from '@xmldom/xmldom';

const DEFAULT_URL =
  'https://raw.githubusercontent.com/apache/poi/REL_5_5_1/poi/src/main/resources/org/apache/poi/sl/draw/geom/presetShapeDefinitions.xml';

const EXCLUDED_PRESETS = new Set(['curve', 'freeformShape', 'scribble', 'textBox']);

function childElements(parent, localName) {
  const out = [];
  if (!parent) return out;
  for (let i = 0; i < parent.childNodes.length; i++) {
    const node = parent.childNodes[i];
    if (node.nodeType === 1 && (!localName || node.localName === localName || node.nodeName === localName)) {
      out.push(node);
    }
  }
  return out;
}

function firstChild(parent, localName) {
  return childElements(parent, localName)[0];
}

function attr(el, name) {
  if (!el) return undefined;
  const v = el.getAttribute(name);
  return v === '' || v === null ? undefined : v;
}

async function readShapePresetsFromSource() {
  const src = await readFile(resolve('src/core/shape-geometry.ts'), 'utf8');
  const match = /export const shapePresets = \[([\s\S]*?)\] as const;/.exec(src);
  if (!match) throw new Error('Could not locate shapePresets array in src/core/shape-geometry.ts');
  const names = [];
  const itemRe = /'([^']+)'/g;
  let m;
  while ((m = itemRe.exec(match[1])) !== null) {
    if (!EXCLUDED_PRESETS.has(m[1])) names.push(m[1]);
  }
  return names;
}

async function loadXml() {
  const localPath = process.argv[2];
  if (localPath) return readFile(resolve(localPath), 'utf8');
  const res = await fetch(DEFAULT_URL);
  if (!res.ok) throw new Error(`Failed to fetch presetShapeDefinitions.xml: HTTP ${res.status}`);
  return res.text();
}

function extractGuides(el) {
  if (!el) return [];
  return childElements(el, 'gd').map(gd => [attr(gd, 'name') ?? '', attr(gd, 'fmla') ?? '']);
}

function extractHandles(ahLst) {
  if (!ahLst) return [];
  const handles = [];
  for (const el of childElements(ahLst)) {
    const tag = el.localName ?? el.nodeName;
    const pos = firstChild(el, 'pos');
    const x = attr(pos, 'x') ?? '0';
    const y = attr(pos, 'y') ?? '0';
    if (tag === 'ahXY') {
      const h = { kind: 'xy', x, y };
      for (const k of ['gdRefX', 'minX', 'maxX', 'gdRefY', 'minY', 'maxY']) {
        const v = attr(el, k);
        if (v !== undefined) h[k] = v;
      }
      handles.push(h);
    } else if (tag === 'ahPolar') {
      const h = { kind: 'polar', x, y };
      for (const k of ['gdRefR', 'minR', 'maxR', 'gdRefAng', 'minAng', 'maxAng']) {
        const v = attr(el, k);
        if (v !== undefined) h[k] = v;
      }
      handles.push(h);
    }
  }
  return handles;
}

function extractPaths(pathLst) {
  if (!pathLst) return [];
  const paths = [];
  for (const pathEl of childElements(pathLst, 'path')) {
    const p = { cmds: [] };
    const w = attr(pathEl, 'w');
    const h = attr(pathEl, 'h');
    const fill = attr(pathEl, 'fill');
    const stroke = attr(pathEl, 'stroke');
    if (w !== undefined) p.w = Number(w);
    if (h !== undefined) p.h = Number(h);
    if (fill !== undefined && fill !== 'norm') p.fill = fill;
    if (stroke === 'false' || stroke === '0') p.stroke = false;
    for (const cmd of childElements(pathEl)) {
      const tag = cmd.localName ?? cmd.nodeName;
      if (tag === 'moveTo') {
        const pt = firstChild(cmd, 'pt');
        p.cmds.push(['M', attr(pt, 'x') ?? '0', attr(pt, 'y') ?? '0']);
      } else if (tag === 'lnTo') {
        const pt = firstChild(cmd, 'pt');
        p.cmds.push(['L', attr(pt, 'x') ?? '0', attr(pt, 'y') ?? '0']);
      } else if (tag === 'arcTo') {
        p.cmds.push([
          'A',
          attr(cmd, 'wR') ?? '0',
          attr(cmd, 'hR') ?? '0',
          attr(cmd, 'stAng') ?? '0',
          attr(cmd, 'swAng') ?? '0',
        ]);
      } else if (tag === 'quadBezTo') {
        const pts = childElements(cmd, 'pt');
        if (pts.length >= 2) {
          p.cmds.push([
            'Q',
            attr(pts[0], 'x') ?? '0',
            attr(pts[0], 'y') ?? '0',
            attr(pts[1], 'x') ?? '0',
            attr(pts[1], 'y') ?? '0',
          ]);
        }
      } else if (tag === 'cubicBezTo') {
        const pts = childElements(cmd, 'pt');
        if (pts.length >= 3) {
          p.cmds.push([
            'C',
            attr(pts[0], 'x') ?? '0',
            attr(pts[0], 'y') ?? '0',
            attr(pts[1], 'x') ?? '0',
            attr(pts[1], 'y') ?? '0',
            attr(pts[2], 'x') ?? '0',
            attr(pts[2], 'y') ?? '0',
          ]);
        }
      } else if (tag === 'close') {
        p.cmds.push(['Z']);
      }
    }
    paths.push(p);
  }
  return paths;
}

const needed = await readShapePresetsFromSource();
const xmlText = await loadXml();
const doc = new DOMParser().parseFromString(xmlText, 'application/xml');
const root = doc.documentElement;
const byName = new Map();
for (const shapeEl of childElements(root)) {
  const name = shapeEl.localName ?? shapeEl.nodeName;
  byName.set(name, shapeEl);
}

const missing = [];
const defs = {};
for (const name of needed) {
  const el = byName.get(name);
  if (!el) {
    missing.push(name);
    continue;
  }
  const av = extractGuides(firstChild(el, 'avLst'));
  const gd = extractGuides(firstChild(el, 'gdLst'));
  const ah = extractHandles(firstChild(el, 'ahLst'));
  const rectEl = firstChild(el, 'rect');
  const rect = rectEl
    ? {
      l: attr(rectEl, 'l') ?? 'l',
      t: attr(rectEl, 't') ?? 't',
      r: attr(rectEl, 'r') ?? 'r',
      b: attr(rectEl, 'b') ?? 'b',
    }
    : undefined;
  const paths = extractPaths(firstChild(el, 'pathLst'));
  const entry = {};
  if (av.length > 0) entry.av = av;
  if (gd.length > 0) entry.gd = gd;
  if (ah.length > 0) entry.ah = ah;
  if (rect) entry.rect = rect;
  entry.paths = paths;
  defs[name] = entry;
}

if (missing.length > 0) {
  console.error('Missing ECMA-376 presets:', missing);
  process.exit(1);
}

const header = `// Auto-generated by scripts/generate-ecma376-presets.mjs from ECMA-376 presetShapeDefinitions.xml.
// Do not edit by hand.

export type EcmaPathFill = 'none' | 'norm' | 'lighten' | 'lightenLess' | 'darken' | 'darkenLess';

export type EcmaPathCmd =
  | readonly ['M', string, string]
  | readonly ['L', string, string]
  | readonly ['A', string, string, string, string]
  | readonly ['Q', string, string, string, string]
  | readonly ['C', string, string, string, string, string, string]
  | readonly ['Z'];

export interface EcmaPath {
  readonly w?: number;
  readonly h?: number;
  readonly fill?: EcmaPathFill;
  readonly stroke?: boolean;
  readonly cmds: readonly EcmaPathCmd[];
}

export interface EcmaHandle {
  readonly kind: 'xy' | 'polar';
  readonly x: string;
  readonly y: string;
  readonly gdRefX?: string;
  readonly minX?: string;
  readonly maxX?: string;
  readonly gdRefY?: string;
  readonly minY?: string;
  readonly maxY?: string;
  readonly gdRefR?: string;
  readonly minR?: string;
  readonly maxR?: string;
  readonly gdRefAng?: string;
  readonly minAng?: string;
  readonly maxAng?: string;
}

export interface EcmaRect {
  readonly l: string;
  readonly t: string;
  readonly r: string;
  readonly b: string;
}

export interface EcmaPresetDef {
  readonly av?: readonly (readonly [string, string])[];
  readonly gd?: readonly (readonly [string, string])[];
  readonly ah?: readonly EcmaHandle[];
  readonly rect?: EcmaRect;
  readonly paths: readonly EcmaPath[];
}

export const ecma376Presets: Readonly<Record<string, EcmaPresetDef>> = ${JSON.stringify(defs)};
`;

const outPath = resolve('src/core/ecma376-presets.ts');
await writeFile(outPath, header, 'utf8');
console.log(`Generated ${Object.keys(defs).length} ECMA-376 presets -> ${outPath} (${header.length} bytes)`);
