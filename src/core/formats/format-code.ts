import { documentLimits } from '../workbook';

type TokenKind = 'digit' | 'symbol' | 'literal' | 'directive' | 'pad' | 'fill' | 'date' | 'elapsed' | 'period' | 'exponent' | 'general';
export interface FormatToken { readonly kind: TokenKind; readonly text: string; readonly raw: string }
export interface FormatSection {
  readonly tokens: readonly FormatToken[];
  readonly date: boolean;
  readonly time: boolean;
  readonly condition?: (value: number) => boolean;
  readonly color?: string;
}

const colors: Readonly<Record<string, string>> = {
  black: '000000', blue: '0000FF', cyan: '00FFFF', green: '008000', magenta: 'FF00FF', red: 'FF0000', white: 'FFFFFF', yellow: 'FFFF00',
};
const indexedColors: readonly string[] = [
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080',
  '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
  '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF',
  '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
  '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696',
  '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333',
];
const conditionDirective = /^(<>|<=|>=|[<>=])([+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?)$/iu;
const lexical = /"[^"]*"|\\.|[_*].|\[[^\]]*\]|general|am\/pm|a\/p|e[+-]|[a-z]+|[0#?]|[1-9]\d*|[-+ /:!^&'~{}<>=(),.%$@;]|[^"\\_*[\];\x00-\x1f]/iyu;
const cache = new Map<string, readonly FormatSection[] | null>();

function directiveColor(text: string): string | undefined {
  const named = colors[text.toLowerCase()];
  if (named) return named;
  const indexed = /^color\s*([1-9]|[1-4]\d|5[0-6])$/iu.exec(text);
  return indexed ? indexedColors[Number(indexed[1]) - 1] : undefined;
}

function parseFormat(code: string): readonly FormatSection[] | null {
  if (!code || code.length > documentLimits.numberFormatLength || /[\x00-\x1f]/u.test(code)) return null;
  const sections: FormatToken[][] = [[]];
  while (lexical.lastIndex < code.length) {
    const raw = lexical.exec(code)?.[0];
    if (!raw) return null;
    if (raw === ';') {
      if (sections.length === 4) return null;
      sections.push([]);
      continue;
    }
    const add = (kind: TokenKind, text = raw) => sections.at(-1)!.push({ kind, text, raw });
    const first = raw[0]!;
    const lower = raw.toLowerCase();
    if (first === '"' || first === '\\') add('literal', raw.slice(1, first === '"' ? -1 : undefined));
    else if (first === '_') add('pad', raw.slice(1));
    else if (first === '*') add('fill', raw.slice(1));
    else if (first === '[') {
      const body = raw.slice(1, -1);
      if (!body) return null;
      if (/^[hms]+$/iu.test(body)) add('elapsed', body.toLowerCase());
      else {
        if (/^[<>=]/u.test(body) && !conditionDirective.test(body)) return null;
        add('directive', body);
      }
    } else if (/^[0#?]$/u.test(raw)) add('digit');
    else if (lower === 'general') add('general');
    else if (lower === 'am/pm' || lower === 'a/p') add('period');
    else if (/^e[+-]$/u.test(lower)) add('exponent');
    else if (/^[a-z]+$/u.test(lower)) {
      if (/^[ymdhsg]+$/u.test(lower)) {
        for (const run of lower.match(/y+|m+|d+|h+|s+|g+/gu)!) {
          sections.at(-1)!.push({ kind: 'date', text: run, raw: run });
        }
      } else {
        add('literal', raw);
      }
    } else if (/^(?:[1-9]\d*|[-+ /:!^&'~{}<>=(),.%$@])$/u.test(raw)) add('symbol');
    else add('literal', raw);
  }
  const parsed = sections.map(tokens => {
    const dateTokens = tokens.filter(token => token.kind === 'date' || token.kind === 'elapsed').map(token => token.text[0]);
    const time = tokens.some(token => token.kind === 'elapsed' || token.kind === 'period') ||
      dateTokens.includes('h') || dateTokens.includes('s');
    const date = dateTokens.includes('y') || dateTokens.includes('d') || !time && dateTokens.includes('m');
    const directives = tokens.filter(token => token.kind === 'directive');
    const color = directives.map(token => directiveColor(token.text)).find(Boolean);
    const match = directives.map(token => conditionDirective.exec(token.text)).find(Boolean);
    let condition: FormatSection['condition'];
    if (match) {
      const [, operator, operand] = match;
      const limit = Number(operand);
      switch (operator) {
        case '<': condition = value => value < limit; break;
        case '<=': condition = value => value <= limit; break;
        case '>': condition = value => value > limit; break;
        case '>=': condition = value => value >= limit; break;
        case '=': condition = value => value === limit; break;
        case '<>': condition = value => value !== limit; break;
      }
    }
    return { tokens, date, time, ...(condition && { condition }), ...(color && { color }) };
  });
  if (parsed.some(({ tokens, date, time }) => !date && !time &&
    tokens.some(token => token.kind === 'digit') && tokens.some(token => token.kind === 'symbol' && token.text === ':'))) return null;
  return parsed;
}

export function formatSections(code: string): readonly FormatSection[] | null {
  if (!cache.has(code)) {
    lexical.lastIndex = 0;
    if (cache.size >= 512) cache.delete(cache.keys().next().value!);
    cache.set(code, parseFormat(code));
  }
  return cache.get(code)!;
}
export function isNumberFormat(code: string): boolean { return formatSections(code) !== null; }

const localeDirective = /^\$-([0-9a-f]+)$/iu;

export function localeId(code: string | undefined): number | undefined {
  for (const section of formatSections(code ?? '') ?? []) {
    for (const token of section.tokens) {
      const id = token.kind === 'directive' && localeDirective.exec(token.text)?.[1];
      if (id) return Number.parseInt(id, 16);
    }
  }
}

export function withoutLocale(code: string): string {
  const sections = formatSections(code);
  return sections ? sections.map(section => section.tokens.filter(token =>
    token.kind !== 'directive' || !localeDirective.test(token.text)).map(token => token.raw).join('')).join(';') : code;
}

export function temporalParts(code: string | undefined) {
  const sections = formatSections(code ?? '') ?? [];
  return { date: sections.some(section => section.date), time: sections.some(section => section.time) };
}
