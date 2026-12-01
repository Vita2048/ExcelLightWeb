import { useEffect, useId, useLayoutEffect, useRef, useState, type FormEvent, type KeyboardEvent } from 'react';
import type { ConditionalFormatRuleInput } from '../../application/conditional-format-commands';
import {
  defaultIconSetThresholds,
  iconSetCount,
  normalizeDxfStyle,
  type CellIsOperator,
  type CfvoThreshold,
  type CfvoType,
  type ColorScaleStop,
  type ConditionalFormatRule,
  type DataBarAxisPosition,
  type DataBarDirection,
  type DataBarFillType,
  type DateTimePeriod,
  type IconSetName,
  type IconSetThreshold,
} from '../../core/conditional-format';
import { cellBorders } from '../../core/formats/borders';
import type { CellExtent, CellStyle } from '../../core/workbook';
import { DialogActions } from '../dialogs/DialogActions';
import { DialogTitleBar } from '../dialogs/DialogTitleBar';
import { ColorControl } from './ColorControl';
import { ConditionalIconSvg, IconSetStrip } from './ConditionalIconSvg';
import { iconSetPresets } from './conditional-format-presets';

export type EditRuleInitialPreset =
  | 'colorScale'
  | 'dataBar'
  | 'iconSet'
  | 'cellIs'
  | 'topBottom'
  | 'aboveAverage'
  | 'duplicateUnique'
  | 'formula';

type RuleCategory = 'values' | 'contain' | 'topBottom' | 'aboveAverage' | 'duplicateUnique' | 'formula';
type ValuesStyleMode = '2color' | '3color' | 'dataBar' | 'iconSet';
type ContainKind = 'cellValue' | 'specificText' | 'dateOccurring' | 'blanks' | 'noBlanks' | 'errors' | 'noErrors';
type TextContainOp = 'containsText' | 'notContainsText' | 'beginsWith' | 'endsWith';
type AverageModeKey =
  | 'above'
  | 'below'
  | 'equalOrAbove'
  | 'equalOrBelow'
  | 'std1Above'
  | 'std1Below'
  | 'std2Above'
  | 'std2Below'
  | 'std3Above'
  | 'std3Below';

const ruleTypeChoices: readonly { readonly id: RuleCategory; readonly label: string }[] = [
  { id: 'values', label: 'Format all cells based on their values' },
  { id: 'contain', label: 'Format only cells that contain' },
  { id: 'topBottom', label: 'Format only top or bottom ranked values' },
  { id: 'aboveAverage', label: 'Format only values that are above or below average' },
  { id: 'duplicateUnique', label: 'Format only unique or duplicate values' },
  { id: 'formula', label: 'Use a formula to determine which cells to format' },
];

const scaleCfvoChoices: readonly { readonly value: CfvoType; readonly label: string }[] = [
  { value: 'min', label: 'Lowest Value' },
  { value: 'max', label: 'Highest Value' },
  { value: 'num', label: 'Number' },
  { value: 'percent', label: 'Percent' },
  { value: 'formula', label: 'Formula' },
  { value: 'percentile', label: 'Percentile' },
];

const dataBarMinChoices: readonly { readonly value: CfvoType; readonly label: string }[] = [
  { value: 'autoMin', label: 'Automatic' },
  { value: 'min', label: 'Lowest Value' },
  { value: 'num', label: 'Number' },
  { value: 'percent', label: 'Percent' },
  { value: 'formula', label: 'Formula' },
  { value: 'percentile', label: 'Percentile' },
];

const dataBarMaxChoices: readonly { readonly value: CfvoType; readonly label: string }[] = [
  { value: 'autoMax', label: 'Automatic' },
  { value: 'max', label: 'Highest Value' },
  { value: 'num', label: 'Number' },
  { value: 'percent', label: 'Percent' },
  { value: 'formula', label: 'Formula' },
  { value: 'percentile', label: 'Percentile' },
];

const iconThresholdTypes: readonly { readonly value: IconSetThreshold['type']; readonly label: string }[] = [
  { value: 'percent', label: 'Percent' },
  { value: 'num', label: 'Number' },
  { value: 'formula', label: 'Formula' },
  { value: 'percentile', label: 'Percentile' },
];

const cellIsOpLabels: readonly { readonly value: CellIsOperator; readonly label: string }[] = [
  { value: 'between', label: 'between' },
  { value: 'notBetween', label: 'not between' },
  { value: 'equal', label: 'equal to' },
  { value: 'notEqual', label: 'not equal to' },
  { value: 'greaterThan', label: 'greater than' },
  { value: 'lessThan', label: 'less than' },
  { value: 'greaterThanOrEqual', label: 'greater than or equal to' },
  { value: 'lessThanOrEqual', label: 'less than or equal to' },
];

const datePeriodLabels: readonly { readonly value: DateTimePeriod; readonly label: string }[] = [
  { value: 'yesterday', label: 'Yesterday' },
  { value: 'today', label: 'Today' },
  { value: 'tomorrow', label: 'Tomorrow' },
  { value: 'last7Days', label: 'In the last 7 days' },
  { value: 'lastWeek', label: 'Last week' },
  { value: 'thisWeek', label: 'This week' },
  { value: 'nextWeek', label: 'Next week' },
  { value: 'lastMonth', label: 'Last month' },
  { value: 'thisMonth', label: 'This month' },
  { value: 'nextMonth', label: 'Next month' },
];

const averageOptions: readonly {
  readonly key: AverageModeKey;
  readonly label: string;
  readonly above: boolean;
  readonly equalAverage?: boolean;
  readonly stdDev?: number;
}[] = [
  { key: 'above', label: 'above', above: true },
  { key: 'below', label: 'below', above: false },
  { key: 'equalOrAbove', label: 'equal or above', above: true, equalAverage: true },
  { key: 'equalOrBelow', label: 'equal or below', above: false, equalAverage: true },
  { key: 'std1Above', label: '1 std dev above', above: true, stdDev: 1 },
  { key: 'std1Below', label: '1 std dev below', above: false, stdDev: 1 },
  { key: 'std2Above', label: '2 std dev above', above: true, stdDev: 2 },
  { key: 'std2Below', label: '2 std dev below', above: false, stdDev: 2 },
  { key: 'std3Above', label: '3 std dev above', above: true, stdDev: 3 },
  { key: 'std3Below', label: '3 std dev below', above: false, stdDev: 3 },
];

const defaultTwoStops: readonly [ColorScaleStop, ColorScaleStop] = [
  { type: 'min', color: 'F8696B' },
  { type: 'max', color: 'FFEB84' },
];

const defaultThreeStops: readonly [ColorScaleStop, ColorScaleStop, ColorScaleStop] = [
  { type: 'min', color: 'F8696B' },
  { type: 'percentile', value: '50', color: 'FFEB84' },
  { type: 'max', color: '63BE7B' },
];

function initialCategoryFromRule(rule?: ConditionalFormatRule, preset?: EditRuleInitialPreset): RuleCategory {
  if (rule) {
    switch (rule.kind) {
      case 'colorScale':
      case 'dataBar':
      case 'iconSet':
        return 'values';
      case 'cellIs':
      case 'text':
      case 'dateOccurring':
        return 'contain';
      case 'topBottom':
        return 'topBottom';
      case 'aboveAverage':
        return 'aboveAverage';
      case 'duplicateUnique':
        return 'duplicateUnique';
      case 'formula':
        return 'formula';
    }
  }
  switch (preset) {
    case 'cellIs':
      return 'contain';
    case 'topBottom':
      return 'topBottom';
    case 'aboveAverage':
      return 'aboveAverage';
    case 'duplicateUnique':
      return 'duplicateUnique';
    case 'formula':
      return 'formula';
    case 'colorScale':
    case 'dataBar':
    case 'iconSet':
    default:
      return 'values';
  }
}

function initialValuesStyle(rule?: ConditionalFormatRule, preset?: EditRuleInitialPreset): ValuesStyleMode {
  if (rule?.kind === 'colorScale') return rule.stops.length === 3 ? '3color' : '2color';
  if (rule?.kind === 'dataBar') return 'dataBar';
  if (rule?.kind === 'iconSet') return 'iconSet';
  if (preset === 'dataBar') return 'dataBar';
  if (preset === 'iconSet') return 'iconSet';
  return '2color';
}

function initialAverageKey(rule?: ConditionalFormatRule): AverageModeKey {
  if (rule?.kind !== 'aboveAverage') return 'above';
  if (rule.stdDev === 1) return rule.above ? 'std1Above' : 'std1Below';
  if (rule.stdDev === 2) return rule.above ? 'std2Above' : 'std2Below';
  if (rule.stdDev === 3) return rule.above ? 'std3Above' : 'std3Below';
  if (rule.equalAverage) return rule.above ? 'equalOrAbove' : 'equalOrBelow';
  return rule.above ? 'above' : 'below';
}

function defaultThresholdValue(type: CfvoType): string {
  switch (type) {
    case 'min':
    case 'max':
    case 'autoMin':
    case 'autoMax':
      return '';
    case 'num':
      return '0';
    case 'percent':
    case 'percentile':
      return '50';
    case 'formula':
      return '=$A$1';
  }
}

function isFixedCfvoType(type: CfvoType): boolean {
  return type === 'min' || type === 'max' || type === 'autoMin' || type === 'autoMax';
}

function validateCfvo(threshold: CfvoThreshold, label: string): string | undefined {
  if (isFixedCfvoType(threshold.type)) return undefined;
  const raw = (threshold.value ?? '').trim();
  if (!raw) return `Enter a value or formula for ${label}.`;
  if (threshold.type === 'formula') return undefined;
  const parsed = Number(raw);
  if (!Number.isFinite(parsed)) return `${label} must be a valid number.`;
  if ((threshold.type === 'percent' || threshold.type === 'percentile') && (parsed < 0 || parsed > 100)) {
    return `${label} percentage/percentile must be between 0 and 100.`;
  }
  return undefined;
}

function dxfPreviewCss(dxf: CellStyle): Record<string, string | undefined> {
  const borders = cellBorders(dxf);
  const borderCss = (edge: keyof typeof borders) => {
    const pen = borders[edge];
    if (!pen) return undefined;
    const width = pen.style === 'thick' ? '3px' : pen.style === 'medium' ? '2px' : '1px';
    const style = pen.style === 'dashed' || pen.style === 'mediumDashed' ? 'dashed' :
      pen.style === 'dotted' ? 'dotted' : pen.style === 'double' ? 'double' : 'solid';
    return `${width} ${style} #${pen.rgb ?? 'E6EDF3'}`;
  };
  return {
    backgroundColor: dxf.fillRgb ? `#${dxf.fillRgb}` : undefined,
    color: dxf.textRgb ? `#${dxf.textRgb}` : undefined,
    fontWeight: dxf.bold ? '700' : undefined,
    fontStyle: dxf.italic ? 'italic' : undefined,
    textDecoration: [dxf.underline ? 'underline' : '', dxf.strikethrough ? 'line-through' : ''].filter(Boolean).join(' ') || undefined,
    borderTop: borderCss('top'),
    borderRight: borderCss('right'),
    borderBottom: borderCss('bottom'),
    borderLeft: borderCss('left'),
  };
}

export function EditRuleDialog({
  mode,
  initialRule,
  initialPreset,
  areas,
  suspended = false,
  onPickRange,
  onOpenFormatCells,
  onSubmit,
  onCancel,
}: {
  readonly mode: 'new' | 'edit';
  readonly initialRule?: ConditionalFormatRule;
  readonly initialPreset?: EditRuleInitialPreset;
  readonly areas: readonly CellExtent[];
  readonly suspended?: boolean;
  readonly onPickRange: (currentValue: string, onPicked: (expr: string) => void) => void;
  readonly onOpenFormatCells: (currentDxf: CellStyle | undefined, onApplied: (dxf: CellStyle) => void) => void;
  readonly onSubmit: (input: ConditionalFormatRuleInput) => void;
  readonly onCancel: () => void;
}) {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const titleId = useId();
  const title = mode === 'edit' ? 'Edit Formatting Rule' : 'New Formatting Rule';
  const appliesTo = initialRule?.appliesTo ?? areas;

  const [category, setCategory] = useState<RuleCategory>(() => initialCategoryFromRule(initialRule, initialPreset));
  const [valuesStyle, setValuesStyle] = useState<ValuesStyleMode>(() => initialValuesStyle(initialRule, initialPreset));

  // Color scales state
  const [twoStops, setTwoStops] = useState<readonly [ColorScaleStop, ColorScaleStop]>(() =>
    initialRule?.kind === 'colorScale' && initialRule.stops.length === 2 ? initialRule.stops : defaultTwoStops,
  );
  const [threeStops, setThreeStops] = useState<readonly [ColorScaleStop, ColorScaleStop, ColorScaleStop]>(() =>
    initialRule?.kind === 'colorScale' && initialRule.stops.length === 3 ? initialRule.stops : defaultThreeStops,
  );

  // Data Bar state
  const [barMin, setBarMin] = useState<CfvoThreshold>(() =>
    initialRule?.kind === 'dataBar' ? initialRule.min : { type: 'autoMin' },
  );
  const [barMax, setBarMax] = useState<CfvoThreshold>(() =>
    initialRule?.kind === 'dataBar' ? initialRule.max : { type: 'autoMax' },
  );
  const [barColor, setBarColor] = useState<string>(() =>
    initialRule?.kind === 'dataBar' ? initialRule.color : '638EC6',
  );
  const [barFillType, setBarFillType] = useState<DataBarFillType>(() =>
    initialRule?.kind === 'dataBar' ? (initialRule.fillType ?? 'gradient') : 'gradient',
  );
  const [barBorderEnabled, setBarBorderEnabled] = useState<boolean>(() =>
    initialRule?.kind === 'dataBar' ? Boolean(initialRule.borderColor) : true,
  );
  const [barBorderColor, setBarBorderColor] = useState<string>(() =>
    initialRule?.kind === 'dataBar' ? (initialRule.borderColor ?? initialRule.color) : '638EC6',
  );
  const [barNegColor, setBarNegColor] = useState<string>(() =>
    initialRule?.kind === 'dataBar' ? (initialRule.negativeColor ?? 'FF0000') : 'FF0000',
  );
  const [barNegFillMode, setBarNegFillMode] = useState<'custom' | 'same'>(() =>
    initialRule?.kind === 'dataBar' && initialRule.negativeColor === initialRule.color ? 'same' : 'custom',
  );
  const [barNegBorderMode, setBarNegBorderMode] = useState<'custom' | 'same'>(() =>
    initialRule?.kind === 'dataBar' && initialRule.negativeBorderColor ? 'custom' : 'same',
  );
  const [barNegBorderColor, setBarNegBorderColor] = useState<string>(() =>
    initialRule?.kind === 'dataBar' ? (initialRule.negativeBorderColor ?? initialRule.borderColor ?? '000000') : '000000',
  );
  const [barAxisPos, setBarAxisPos] = useState<DataBarAxisPosition>(() =>
    initialRule?.kind === 'dataBar' ? (initialRule.axisPosition ?? 'automatic') : 'automatic',
  );
  const [barAxisColor, setBarAxisColor] = useState<string>(() =>
    initialRule?.kind === 'dataBar' ? (initialRule.axisColor ?? '000000') : '000000',
  );
  const [barDirection, setBarDirection] = useState<DataBarDirection>(() =>
    initialRule?.kind === 'dataBar' ? (initialRule.direction ?? 'context') : 'context',
  );
  const [barShowOnly, setBarShowOnly] = useState<boolean>(() =>
    initialRule?.kind === 'dataBar' ? initialRule.showValue === false : false,
  );

  // Icon Set state
  const [iconSetName, setIconSetName] = useState<IconSetName>(() =>
    initialRule?.kind === 'iconSet' ? initialRule.iconSet : '3TrafficLights1',
  );
  const [iconThresholds, setIconThresholds] = useState<readonly IconSetThreshold[]>(() =>
    initialRule?.kind === 'iconSet' ? initialRule.thresholds : defaultIconSetThresholds('3TrafficLights1'),
  );
  const [iconReverse, setIconReverse] = useState<boolean>(() =>
    initialRule?.kind === 'iconSet' ? Boolean(initialRule.reverse) : false,
  );
  const [iconShowOnly, setIconShowOnly] = useState<boolean>(() =>
    initialRule?.kind === 'iconSet' ? Boolean(initialRule.showIconOnly) : false,
  );
  const [iconStyleOpen, setIconStyleOpen] = useState(false);
  const [iconPopupPos, setIconPopupPos] = useState<{ readonly top: number; readonly left: number; readonly minWidth: number }>({
    top: 0,
    left: 0,
    minWidth: 160,
  });
  const iconStyleBtnRef = useRef<HTMLButtonElement>(null);
  const iconMenuRef = useRef<HTMLDivElement>(null);

  useLayoutEffect(() => {
    if (!iconStyleOpen || !iconStyleBtnRef.current) return;
    const rect = iconStyleBtnRef.current.getBoundingClientRect();
    setIconPopupPos({
      top: Math.min(window.innerHeight - 240, rect.bottom + 2),
      left: rect.left,
      minWidth: Math.max(rect.width, 168),
    });
  }, [iconStyleOpen]);

  useEffect(() => {
    if (!iconStyleOpen) return;
    function onPointerDown(event: PointerEvent) {
      const target = event.target as Node;
      if (!iconMenuRef.current?.contains(target) && !iconStyleBtnRef.current?.contains(target)) {
        setIconStyleOpen(false);
      }
    }
    document.addEventListener('pointerdown', onPointerDown, true);
    return () => document.removeEventListener('pointerdown', onPointerDown, true);
  }, [iconStyleOpen]);

  // Contain state
  const [containKind, setContainKind] = useState<ContainKind>(() => {
    if (initialRule?.kind === 'text') {
      if (initialRule.operator === 'containsBlanks') return 'blanks';
      if (initialRule.operator === 'notContainsBlanks') return 'noBlanks';
      if (initialRule.operator === 'containsErrors') return 'errors';
      if (initialRule.operator === 'notContainsErrors') return 'noErrors';
      return 'specificText';
    }
    if (initialRule?.kind === 'dateOccurring') return 'dateOccurring';
    return 'cellValue';
  });
  const [cellIsOp, setCellIsOp] = useState<CellIsOperator>(() =>
    initialRule?.kind === 'cellIs' ? initialRule.operator : 'between',
  );
  const [cellVal1, setCellVal1] = useState<string>(() =>
    initialRule?.kind === 'cellIs' ? initialRule.formula1 : '',
  );
  const [cellVal2, setCellVal2] = useState<string>(() =>
    initialRule?.kind === 'cellIs' ? (initialRule.formula2 ?? '') : '',
  );
  const [textOp, setTextOp] = useState<TextContainOp>(() =>
    initialRule?.kind === 'text' && (
      initialRule.operator === 'containsText' ||
      initialRule.operator === 'notContainsText' ||
      initialRule.operator === 'beginsWith' ||
      initialRule.operator === 'endsWith'
    ) ? initialRule.operator : 'containsText',
  );
  const [textQuery, setTextQuery] = useState<string>(() =>
    initialRule?.kind === 'text' ? (initialRule.text ?? '') : '',
  );
  const [datePeriod, setDatePeriod] = useState<DateTimePeriod>(() =>
    initialRule?.kind === 'dateOccurring' ? initialRule.timePeriod : 'yesterday',
  );

  // Top/Bottom, AboveAverage, Duplicate/Unique, Formula states
  const [topBottomSide, setTopBottomSide] = useState<'top' | 'bottom'>(() =>
    initialRule?.kind === 'topBottom' && ruleIsBottom(initialRule) ? 'bottom' : 'top',
  );
  const [topBottomRank, setTopBottomRank] = useState<string>(() =>
    initialRule?.kind === 'topBottom' ? String(initialRule.rank) : '10',
  );
  const [topBottomPercent, setTopBottomPercent] = useState<boolean>(() =>
    initialRule?.kind === 'topBottom' ? initialRule.percent : false,
  );
  const [averageKey, setAverageKey] = useState<AverageModeKey>(() => initialAverageKey(initialRule));
  const [dupUniqueMode, setDupUniqueMode] = useState<'duplicate' | 'unique'>(() =>
    initialRule?.kind === 'duplicateUnique' ? initialRule.mode : 'duplicate',
  );
  const [formulaText, setFormulaText] = useState<string>(() =>
    initialRule?.kind === 'formula' ? initialRule.formula : '=',
  );

  // Custom DXF for rules that format with a style
  const [dxf, setDxf] = useState<CellStyle>(() =>
    initialRule && 'dxf' in initialRule ? normalizeDxfStyle(initialRule.dxf) : {},
  );
  const [error, setError] = useState('');

  useLayoutEffect(() => {
    const dialog = dialogRef.current!;
    if (suspended) {
      if (dialog.open) dialog.close();
      return;
    }
    if (!dialog.open) dialog.showModal();
  }, [suspended]);

  function handleRuleTypeKeyDown(event: KeyboardEvent<HTMLDivElement>) {
    const idx = ruleTypeChoices.findIndex(item => item.id === category);
    if (event.key === 'ArrowDown') {
      event.preventDefault();
      const next = ruleTypeChoices[(idx + 1) % ruleTypeChoices.length]!;
      setCategory(next.id);
      setError('');
    } else if (event.key === 'ArrowUp') {
      event.preventDefault();
      const next = ruleTypeChoices[(idx - 1 + ruleTypeChoices.length) % ruleTypeChoices.length]!;
      setCategory(next.id);
      setError('');
    } else if (event.key === 'Home') {
      event.preventDefault();
      setCategory(ruleTypeChoices[0]!.id);
      setError('');
    } else if (event.key === 'End') {
      event.preventDefault();
      setCategory(ruleTypeChoices[ruleTypeChoices.length - 1]!.id);
      setError('');
    }
  }

  function updateScaleStop(
    isThree: boolean,
    index: number,
    patch: Partial<ColorScaleStop>,
  ) {
    if (isThree) {
      const copy = [...threeStops] as [ColorScaleStop, ColorScaleStop, ColorScaleStop];
      const current = copy[index]!;
      const nextType = patch.type ?? current.type;
      const nextVal = patch.type && patch.type !== current.type
        ? (isFixedCfvoType(nextType) ? undefined : defaultThresholdValue(nextType))
        : (patch.value !== undefined ? patch.value : current.value);
      copy[index] = {
        type: nextType,
        ...(nextVal !== undefined ? { value: nextVal } : {}),
        color: patch.color ?? current.color,
      };
      setThreeStops(copy);
    } else {
      const copy = [...twoStops] as [ColorScaleStop, ColorScaleStop];
      const current = copy[index]!;
      const nextType = patch.type ?? current.type;
      const nextVal = patch.type && patch.type !== current.type
        ? (isFixedCfvoType(nextType) ? undefined : defaultThresholdValue(nextType))
        : (patch.value !== undefined ? patch.value : current.value);
      copy[index] = {
        type: nextType,
        ...(nextVal !== undefined ? { value: nextVal } : {}),
        color: patch.color ?? current.color,
      };
      setTwoStops(copy);
    }
  }

  function handleIconSetChange(nextName: IconSetName) {
    const prevCount = iconSetCount(iconSetName);
    const nextCount = iconSetCount(nextName);
    setIconSetName(nextName);
    if (prevCount !== nextCount) {
      setIconThresholds(defaultIconSetThresholds(nextName));
    }
  }

  function handleSubmit(event: FormEvent) {
    event.preventDefault();
    setError('');
    const priorityProp = initialRule ? { priority: initialRule.priority } : {};
    const stopProp = initialRule?.stopIfTrue ? { stopIfTrue: true } : {};

    if (category === 'values') {
      if (valuesStyle === '2color' || valuesStyle === '3color') {
        const stops = valuesStyle === '2color' ? twoStops : threeStops;
        const labels = valuesStyle === '2color' ? ['Minimum', 'Maximum'] : ['Minimum', 'Midpoint', 'Maximum'];
        for (let i = 0; i < stops.length; i++) {
          const msg = validateCfvo(stops[i]!, labels[i]!);
          if (msg) { setError(msg); return; }
        }
        const cleaned = stops.map(stop => ({
          type: stop.type,
          ...(isFixedCfvoType(stop.type) ? {} : { value: (stop.value ?? '').trim() }),
          color: stop.color,
        }));
        onSubmit({
          kind: 'colorScale',
          appliesTo,
          stops: cleaned as unknown as typeof twoStops | typeof threeStops,
          ...priorityProp,
        });
        return;
      }

      if (valuesStyle === 'dataBar') {
        const errMin = validateCfvo(barMin, 'Minimum');
        if (errMin) { setError(errMin); return; }
        const errMax = validateCfvo(barMax, 'Maximum');
        if (errMax) { setError(errMax); return; }
        onSubmit({
          kind: 'dataBar',
          appliesTo,
          min: { type: barMin.type, ...(isFixedCfvoType(barMin.type) ? {} : { value: (barMin.value ?? '').trim() }) },
          max: { type: barMax.type, ...(isFixedCfvoType(barMax.type) ? {} : { value: (barMax.value ?? '').trim() }) },
          color: barColor,
          fillType: barFillType,
          ...(barBorderEnabled ? { borderColor: barBorderColor } : {}),
          negativeColor: barNegFillMode === 'same' ? barColor : barNegColor,
          ...(barBorderEnabled && barNegBorderMode === 'custom' ? { negativeBorderColor: barNegBorderColor } : {}),
          axisPosition: barAxisPos,
          ...(barAxisPos !== 'none' ? { axisColor: barAxisColor } : {}),
          direction: barDirection,
          ...(barShowOnly ? { showValue: false } : {}),
          ...priorityProp,
        });
        return;
      }

      // iconSet
      for (let i = 0; i < iconThresholds.length; i++) {
        const t = iconThresholds[i]!;
        const msg = validateCfvo({ type: t.type, value: t.value }, `Threshold ${i + 1}`);
        if (msg) { setError(msg); return; }
      }
      onSubmit({
        kind: 'iconSet',
        appliesTo,
        iconSet: iconSetName,
        thresholds: iconThresholds.map(t => ({ ...t, value: t.value.trim() })),
        ...(iconReverse ? { reverse: true } : {}),
        ...(iconShowOnly ? { showIconOnly: true } : {}),
        ...priorityProp,
      });
      return;
    }

    const normalizedDxf = normalizeDxfStyle(dxf);

    if (category === 'contain') {
      if (containKind === 'cellValue') {
        const f1 = cellVal1.trim();
        if (!f1) { setError('Enter a value or cell reference.'); return; }
        if (cellIsOp === 'between' || cellIsOp === 'notBetween') {
          const f2 = cellVal2.trim();
          if (!f2) { setError('Enter both minimum and maximum values.'); return; }
          onSubmit({ kind: 'cellIs', operator: cellIsOp, formula1: f1, formula2: f2, appliesTo, dxf: normalizedDxf, ...priorityProp, ...stopProp });
          return;
        }
        onSubmit({ kind: 'cellIs', operator: cellIsOp, formula1: f1, appliesTo, dxf: normalizedDxf, ...priorityProp, ...stopProp });
        return;
      }
      if (containKind === 'specificText') {
        if (!textQuery) { setError('Enter the text to match.'); return; }
        onSubmit({ kind: 'text', operator: textOp, text: textQuery, appliesTo, dxf: normalizedDxf, ...priorityProp, ...stopProp });
        return;
      }
      if (containKind === 'dateOccurring') {
        onSubmit({ kind: 'dateOccurring', timePeriod: datePeriod, appliesTo, dxf: normalizedDxf, ...priorityProp, ...stopProp });
        return;
      }
      const textOpMap = {
        blanks: 'containsBlanks',
        noBlanks: 'notContainsBlanks',
        errors: 'containsErrors',
        noErrors: 'notContainsErrors',
      } as const;
      onSubmit({ kind: 'text', operator: textOpMap[containKind], appliesTo, dxf: normalizedDxf, ...priorityProp, ...stopProp });
      return;
    }

    if (category === 'topBottom') {
      const rank = Number.parseInt(topBottomRank.trim(), 10);
      const maxRank = topBottomPercent ? 100 : 1000;
      if (!Number.isFinite(rank) || rank < 1 || rank > maxRank || String(rank) !== topBottomRank.trim()) {
        setError(`Enter a whole number rank between 1 and ${maxRank}.`);
        return;
      }
      onSubmit({
        kind: 'topBottom',
        rank,
        bottom: topBottomSide === 'bottom',
        percent: topBottomPercent,
        appliesTo,
        dxf: normalizedDxf,
        ...priorityProp,
        ...stopProp,
      });
      return;
    }

    if (category === 'aboveAverage') {
      const spec = averageOptions.find(opt => opt.key === averageKey) ?? averageOptions[0]!;
      onSubmit({
        kind: 'aboveAverage',
        above: spec.above,
        ...(spec.equalAverage ? { equalAverage: true } : {}),
        ...(spec.stdDev ? { stdDev: spec.stdDev } : {}),
        appliesTo,
        dxf: normalizedDxf,
        ...priorityProp,
        ...stopProp,
      });
      return;
    }

    if (category === 'duplicateUnique') {
      onSubmit({
        kind: 'duplicateUnique',
        mode: dupUniqueMode,
        appliesTo,
        dxf: normalizedDxf,
        ...priorityProp,
        ...stopProp,
      });
      return;
    }

    // formula
    const rawFormula = formulaText.trim();
    if (!rawFormula || rawFormula === '=') {
      setError('Enter a formula condition (for example =$A1>100).');
      return;
    }
    const normalizedFormula = rawFormula.startsWith('=') ? rawFormula : `=${rawFormula}`;
    onSubmit({
      kind: 'formula',
      formula: normalizedFormula,
      appliesTo,
      dxf: normalizedDxf,
      ...priorityProp,
      ...stopProp,
    });
  }

  const normalizedDxf = normalizeDxfStyle(dxf);
  const hasDxf = Object.keys(normalizedDxf).length > 0;
  const activeStops = valuesStyle === '3color' ? threeStops : twoStops;
  const gradientPreview = valuesStyle === '2color'
    ? `linear-gradient(90deg, #${twoStops[0].color}, #${twoStops[1].color})`
    : `linear-gradient(90deg, #${threeStops[0].color}, #${threeStops[1].color} 50%, #${threeStops[2].color})`;

  return (
    <dialog
      ref={dialogRef}
      className="paste-dialog cf-edit-rule-dialog"
      aria-labelledby={titleId}
      onCancel={event => {
        event.preventDefault();
        if (iconStyleOpen) {
          setIconStyleOpen(false);
          iconStyleBtnRef.current?.focus();
          return;
        }
        if (!suspended) onCancel();
      }}
    >
      <form onSubmit={handleSubmit}>
        <DialogTitleBar>
          <h2 id={titleId}>{title}</h2>
          <button type="button" className="format-dialog-close" aria-label={'Close ' + title} onClick={onCancel}>×</button>
        </DialogTitleBar>

        <div className="cf-edit-rule-body">
          <div className="cf-edit-section-label" id={titleId + '-types'}>Select a Rule Type:</div>
          <div
            role="listbox"
            tabIndex={0}
            aria-labelledby={titleId + '-types'}
            className="cf-rule-type-list"
            onKeyDown={handleRuleTypeKeyDown}
          >
            {ruleTypeChoices.map(item => (
              <div
                key={item.id}
                role="option"
                aria-selected={category === item.id}
                className={'cf-rule-type-option' + (category === item.id ? ' selected' : '')}
                onClick={() => { setCategory(item.id); setError(''); }}
              >
                {item.label}
              </div>
            ))}
          </div>

          <fieldset className="cf-rule-description">
            <legend>Edit the Rule Description:</legend>

            {category === 'values' && (
              <div className="cf-desc-stack">
                <div className="cf-values-header-row">
                  <label className="cf-desc-inline-field">
                    <span>Format Style:</span>
                    <select
                      aria-label="Format Style"
                      value={valuesStyle}
                      onChange={e => { setValuesStyle(e.target.value as ValuesStyleMode); setIconStyleOpen(false); setError(''); }}
                    >
                      <option value="2color">2-Color Scale</option>
                      <option value="3color">3-Color Scale</option>
                      <option value="dataBar">Data Bar</option>
                      <option value="iconSet">Icon Sets</option>
                    </select>
                  </label>
                  {valuesStyle === 'dataBar' && (
                    <label className="cf-checkbox-line">
                      <input type="checkbox" checked={barShowOnly} onChange={e => setBarShowOnly(e.target.checked)} />
                      Show Bar Only
                    </label>
                  )}
                  {valuesStyle === 'iconSet' && (
                    <button
                      type="button"
                      className="cf-reverse-btn"
                      aria-pressed={iconReverse}
                      onClick={() => setIconReverse(prev => !prev)}
                    >
                      Reverse Icon Order
                    </button>
                  )}
                </div>

                {(valuesStyle === '2color' || valuesStyle === '3color') && (
                  <>
                    <div className={'cf-scale-columns cols-' + activeStops.length}>
                      {activeStops.map((stop, idx) => {
                        const colLabel = valuesStyle === '2color'
                          ? (idx === 0 ? 'Minimum' : 'Maximum')
                          : (idx === 0 ? 'Minimum' : idx === 1 ? 'Midpoint' : 'Maximum');
                        const isFixed = isFixedCfvoType(stop.type);
                        const allowedTypes = idx === 0
                          ? scaleCfvoChoices.filter(c => c.value !== 'max')
                          : idx === activeStops.length - 1
                            ? scaleCfvoChoices.filter(c => c.value !== 'min')
                            : scaleCfvoChoices.filter(c => c.value !== 'min' && c.value !== 'max');
                        return (
                          <div key={colLabel} className="cf-scale-col">
                            <strong>{colLabel}</strong>
                            <label className="cf-col-field">
                              <span>Type:</span>
                              <select
                                aria-label={`${colLabel} Type`}
                                value={stop.type}
                                onChange={e => updateScaleStop(valuesStyle === '3color', idx, { type: e.target.value as CfvoType })}
                              >
                                {allowedTypes.map(t => (
                                  <option key={t.value} value={t.value}>{t.label}</option>
                                ))}
                              </select>
                            </label>
                            <div className="cf-col-field">
                              <span>Value:</span>
                              <div className="range-input-row">
                                <input
                                  type="text"
                                  aria-label={`${colLabel} Value`}
                                  disabled={isFixed}
                                  placeholder={isFixed ? `(${colLabel.toLowerCase()} value)` : ''}
                                  value={isFixed ? '' : (stop.value ?? '')}
                                  onChange={e => updateScaleStop(valuesStyle === '3color', idx, { value: e.target.value })}
                                />
                                <button
                                  type="button"
                                  className="range-pick-btn"
                                  disabled={isFixed}
                                  aria-label={`Select range for ${colLabel}`}
                                  onClick={() => onPickRange(stop.value ?? '', expr =>
                                    updateScaleStop(valuesStyle === '3color', idx, { type: 'formula', value: expr }),
                                  )}
                                >
                                  ...
                                </button>
                              </div>
                            </div>
                            <div className="cf-col-field">
                              <span>Color:</span>
                              <ColorControl
                                label={`${colLabel} Color`}
                                display="bar"
                                value={stop.color}
                                onChange={nextColor => {
                                  if (nextColor) updateScaleStop(valuesStyle === '3color', idx, { color: nextColor });
                                }}
                              />
                            </div>
                          </div>
                        );
                      })}
                    </div>
                    <div className="cf-scale-preview-row">
                      <span>Preview:</span>
                      <div className="cf-scale-preview-bar" role="img" style={{ background: gradientPreview }} aria-label="Color scale preview" />
                    </div>
                  </>
                )}

                {valuesStyle === 'dataBar' && (
                  <>
                    <div className="cf-scale-columns cols-2">
                      {([
                        { title: 'Minimum', val: barMin, set: setBarMin, choices: dataBarMinChoices },
                        { title: 'Maximum', val: barMax, set: setBarMax, choices: dataBarMaxChoices },
                      ] as const).map(side => {
                        const fixed = isFixedCfvoType(side.val.type);
                        return (
                          <div key={side.title} className="cf-scale-col">
                            <strong>{side.title}</strong>
                            <label className="cf-col-field">
                              <span>Type:</span>
                              <select
                                aria-label={`${side.title} Type`}
                                value={side.val.type}
                                onChange={e => {
                                  const nextType = e.target.value as CfvoType;
                                  side.set({
                                    type: nextType,
                                    ...(isFixedCfvoType(nextType) ? {} : { value: defaultThresholdValue(nextType) }),
                                  });
                                }}
                              >
                                {side.choices.map(c => (
                                  <option key={c.value} value={c.value}>{c.label}</option>
                                ))}
                              </select>
                            </label>
                            <div className="cf-col-field">
                              <span>Value:</span>
                              <div className="range-input-row">
                                <input
                                  type="text"
                                  aria-label={`${side.title} Value`}
                                  disabled={fixed}
                                  placeholder={fixed ? `(${side.val.type === 'autoMin' || side.val.type === 'autoMax' ? 'automatic' : side.title.toLowerCase()})` : ''}
                                  value={fixed ? '' : (side.val.value ?? '')}
                                  onChange={e => side.set({ ...side.val, value: e.target.value })}
                                />
                                <button
                                  type="button"
                                  className="range-pick-btn"
                                  disabled={fixed}
                                  aria-label={`Select range for ${side.title}`}
                                  onClick={() => onPickRange(side.val.value ?? '', expr =>
                                    side.set({ type: 'formula', value: expr }),
                                  )}
                                >
                                  ...
                                </button>
                              </div>
                            </div>
                          </div>
                        );
                      })}
                    </div>

                    <div className="cf-section-subhead">Bar Appearance:</div>
                    <div className="cf-databar-appearance-row">
                      <label className="cf-col-field">
                        <span>Fill</span>
                        <select aria-label="Bar Fill" value={barFillType} onChange={e => setBarFillType(e.target.value as DataBarFillType)}>
                          <option value="gradient">Gradient Fill</option>
                          <option value="solid">Solid Fill</option>
                        </select>
                      </label>
                      <div className="cf-col-field">
                        <span>Color</span>
                        <ColorControl label="Positive Bar Color" display="bar" value={barColor} onChange={c => { if (c) setBarColor(c); }} />
                      </div>
                      <label className="cf-col-field">
                        <span>Border</span>
                        <select
                          aria-label="Bar Border"
                          value={barBorderEnabled ? 'solid' : 'none'}
                          onChange={e => setBarBorderEnabled(e.target.value === 'solid')}
                        >
                          <option value="solid">Solid Border</option>
                          <option value="none">No Border</option>
                        </select>
                      </label>
                      <div className="cf-col-field">
                        <span>Color</span>
                        <ColorControl
                          label="Bar Border Color"
                          display="bar"
                          value={barBorderColor}
                          disabled={!barBorderEnabled}
                          onChange={c => { if (c) setBarBorderColor(c); }}
                        />
                      </div>
                    </div>

                    <div className="cf-databar-direction-row">
                      <label className="cf-desc-inline-field">
                        <span>Bar Direction:</span>
                        <select aria-label="Bar Direction" value={barDirection} onChange={e => setBarDirection(e.target.value as DataBarDirection)}>
                          <option value="context">Context</option>
                          <option value="leftToRight">Left-to-Right</option>
                          <option value="rightToLeft">Right-to-Left</option>
                        </select>
                      </label>
                    </div>

                    <div className="cf-databar-neg-axis">
                      <div className="cf-neg-axis-col">
                        <div className="cf-neg-group">
                          <span className="cf-neg-heading">Negative bar fill color</span>
                          <div className="cf-radio-with-color">
                            <label className="cf-checkbox-line">
                              <input
                                type="radio"
                                name="negFillMode"
                                checked={barNegFillMode === 'custom'}
                                onChange={() => setBarNegFillMode('custom')}
                              />
                              Fill color:
                            </label>
                            <ColorControl
                              label="Negative Bar Color"
                              display="bar"
                              value={barNegColor}
                              disabled={barNegFillMode !== 'custom'}
                              onChange={c => { if (c) setBarNegColor(c); }}
                            />
                          </div>
                          <label className="cf-checkbox-line">
                            <input
                              type="radio"
                              name="negFillMode"
                              checked={barNegFillMode === 'same'}
                              onChange={() => setBarNegFillMode('same')}
                            />
                            Apply same fill color as positive bar
                          </label>
                        </div>

                        <div className="cf-neg-group">
                          <span className="cf-neg-heading">Negative bar border color</span>
                          <div className="cf-radio-with-color">
                            <label className="cf-checkbox-line">
                              <input
                                type="radio"
                                name="negBorderMode"
                                disabled={!barBorderEnabled}
                                checked={barNegBorderMode === 'custom'}
                                onChange={() => setBarNegBorderMode('custom')}
                              />
                              Border color:
                            </label>
                            <ColorControl
                              label="Negative Bar Border Color"
                              display="bar"
                              value={barNegBorderColor}
                              disabled={!barBorderEnabled || barNegBorderMode !== 'custom'}
                              onChange={c => { if (c) setBarNegBorderColor(c); }}
                            />
                          </div>
                          <label className="cf-checkbox-line">
                            <input
                              type="radio"
                              name="negBorderMode"
                              disabled={!barBorderEnabled}
                              checked={barNegBorderMode === 'same'}
                              onChange={() => setBarNegBorderMode('same')}
                            />
                            Apply same border color as positive bar
                          </label>
                        </div>
                      </div>

                      <div className="cf-neg-axis-col">
                        <span className="cf-neg-heading">Axis settings</span>
                        <label className="cf-checkbox-line">
                          <input
                            type="radio"
                            name="barAxisPos"
                            checked={barAxisPos === 'automatic'}
                            onChange={() => setBarAxisPos('automatic')}
                          />
                          Automatic (variable based on negative values)
                        </label>
                        <label className="cf-checkbox-line">
                          <input
                            type="radio"
                            name="barAxisPos"
                            checked={barAxisPos === 'midpoint'}
                            onChange={() => setBarAxisPos('midpoint')}
                          />
                          Cell midpoint
                        </label>
                        <label className="cf-checkbox-line">
                          <input
                            type="radio"
                            name="barAxisPos"
                            checked={barAxisPos === 'none'}
                            onChange={() => setBarAxisPos('none')}
                          />
                          None (show negative bars in same direction)
                        </label>
                        <div className="cf-radio-with-color">
                          <span>Axis color:</span>
                          <ColorControl
                            label="Axis Color"
                            display="bar"
                            value={barAxisColor}
                            disabled={barAxisPos === 'none'}
                            onChange={c => { if (c) setBarAxisColor(c); }}
                          />
                        </div>
                      </div>
                    </div>

                    <div className="cf-scale-preview-row">
                      <span>Preview:</span>
                      <div className="cf-databar-preview-frame" role="img" aria-label="Data bar preview">
                        <div
                          className="cf-databar-preview-fill"
                          style={{
                            background: barFillType === 'gradient'
                              ? `linear-gradient(90deg, #${barColor}, rgba(255,255,255,0.12))`
                              : `#${barColor}`,
                            border: barBorderEnabled ? `1px solid #${barBorderColor}` : undefined,
                          }}
                        />
                      </div>
                    </div>
                  </>
                )}

                {valuesStyle === 'iconSet' && (
                  <>
                    <div className="cf-iconset-header">
                      <div className="cf-desc-inline-field">
                        <span>Icon Style:</span>
                        <button
                          ref={iconStyleBtnRef}
                          type="button"
                          className="cf-icon-style-btn"
                          aria-label="Icon Style"
                          aria-haspopup="listbox"
                          aria-expanded={iconStyleOpen}
                          onClick={() => setIconStyleOpen(open => !open)}
                        >
                          <IconSetStrip iconSet={iconSetName} reverse={iconReverse} lowToHigh />
                          <span className="ribbon-chevron" aria-hidden="true" />
                        </button>
                      </div>
                      <label className="cf-checkbox-line">
                        <input type="checkbox" checked={iconShowOnly} onChange={e => setIconShowOnly(e.target.checked)} />
                        Show Icon Only
                      </label>
                    </div>

                    {iconStyleOpen && (
                      <div
                        ref={iconMenuRef}
                        role="listbox"
                        aria-label="Icon Style options"
                        className="cf-icon-style-popup"
                        style={{ top: iconPopupPos.top, left: iconPopupPos.left, minWidth: iconPopupPos.minWidth }}
                      >
                        {iconSetPresets.map(preset => (
                          <button
                            key={preset.iconSet}
                            type="button"
                            role="option"
                            aria-label={preset.label}
                            aria-selected={preset.iconSet === iconSetName}
                            className={'cf-icon-style-option' + (preset.iconSet === iconSetName ? ' selected' : '')}
                            onClick={() => {
                              handleIconSetChange(preset.iconSet);
                              setIconStyleOpen(false);
                              iconStyleBtnRef.current?.focus();
                            }}
                          >
                            <IconSetStrip iconSet={preset.iconSet} reverse={iconReverse} lowToHigh />
                          </button>
                        ))}
                      </div>
                    )}

                    <div className="cf-section-subhead">Display each icon according to these rules:</div>
                    <div className="cf-icon-rules-grid">
                      <span className="cf-icon-grid-head">Icon</span>
                      <span className="cf-icon-grid-head" />
                      <span className="cf-icon-grid-head" />
                      <span className="cf-icon-grid-head">Value</span>
                      <span className="cf-icon-grid-head">Type</span>

                      {(() => {
                        const count = iconSetCount(iconSetName);
                        return Array.from({ length: count }, (_, rowIdx) => {
                          const iconIdx = iconReverse ? rowIdx : count - 1 - rowIdx;
                          const isBottom = rowIdx === count - 1;
                          if (isBottom) {
                            const lowest = iconThresholds[0]!;
                            return (
                              <div key={rowIdx} className="cf-icon-grid-row">
                                <span className="cf-icon-cell-badge" aria-hidden="true">
                                  <ConditionalIconSvg iconSet={iconSetName} index={iconIdx} size={18} />
                                </span>
                                <span className="cf-icon-when-label">
                                  when {lowest.gte === false ? '<=' : '<'} {lowest.value || '0'}
                                </span>
                              </div>
                            );
                          }
                          const tIdx = count - 2 - rowIdx;
                          const thresh = iconThresholds[tIdx]!;
                          const aboveThresh = rowIdx > 0 ? iconThresholds[tIdx + 1]! : undefined;
                          const whenLabel = rowIdx === 0
                            ? 'when value is'
                            : `when ${aboveThresh?.gte === false ? '<=' : '<'} ${aboveThresh?.value || '0'} and`;
                          return (
                            <div key={rowIdx} className="cf-icon-grid-row">
                              <span className="cf-icon-cell-badge" aria-hidden="true">
                                <ConditionalIconSvg iconSet={iconSetName} index={iconIdx} size={18} />
                              </span>
                              <span className="cf-icon-when-label">{whenLabel}</span>
                              <select
                                aria-label={`Threshold ${rowIdx + 1} comparison`}
                                value={thresh.gte === false ? 'gt' : 'gte'}
                                onChange={e => {
                                  const next = [...iconThresholds];
                                  next[tIdx] = { ...thresh, gte: e.target.value !== 'gt' };
                                  setIconThresholds(next);
                                }}
                              >
                                <option value="gte">&gt;=</option>
                                <option value="gt">&gt;</option>
                              </select>
                              <div className="range-input-row">
                                <input
                                  type="text"
                                  aria-label={`Threshold ${rowIdx + 1} Value`}
                                  value={thresh.value}
                                  onChange={e => {
                                    const next = [...iconThresholds];
                                    next[tIdx] = { ...thresh, value: e.target.value };
                                    setIconThresholds(next);
                                  }}
                                />
                                <button
                                  type="button"
                                  className="range-pick-btn"
                                  aria-label={`Select range for threshold ${rowIdx + 1}`}
                                  onClick={() => onPickRange(thresh.value, expr => {
                                    const next = [...iconThresholds];
                                    next[tIdx] = { ...thresh, type: 'formula', value: expr };
                                    setIconThresholds(next);
                                  })}
                                >
                                  ...
                                </button>
                              </div>
                              <select
                                aria-label={`Threshold ${rowIdx + 1} Type`}
                                value={thresh.type}
                                onChange={e => {
                                  const nextType = e.target.value as IconSetThreshold['type'];
                                  const next = [...iconThresholds];
                                  next[tIdx] = { ...thresh, type: nextType, value: defaultThresholdValue(nextType) };
                                  setIconThresholds(next);
                                }}
                              >
                                {iconThresholdTypes.map(t => (
                                  <option key={t.value} value={t.value}>{t.label}</option>
                                ))}
                              </select>
                            </div>
                          );
                        });
                      })()}
                    </div>
                  </>
                )}
              </div>
            )}

            {category === 'contain' && (
              <div className="cf-desc-stack">
                <div className="cf-contain-row">
                  <label className="cf-desc-inline-field">
                    <span>Format only cells with:</span>
                    <select
                      aria-label="Format only cells with"
                      value={containKind}
                      onChange={e => { setContainKind(e.target.value as ContainKind); setError(''); }}
                    >
                      <option value="cellValue">Cell Value</option>
                      <option value="specificText">Specific Text</option>
                      <option value="dateOccurring">Dates Occurring</option>
                      <option value="blanks">Blanks</option>
                      <option value="noBlanks">No Blanks</option>
                      <option value="errors">Errors</option>
                      <option value="noErrors">No Errors</option>
                    </select>
                  </label>

                  {containKind === 'cellValue' && (
                    <select
                      aria-label="Cell value operator"
                      value={cellIsOp}
                      onChange={e => { setCellIsOp(e.target.value as CellIsOperator); setError(''); }}
                    >
                      {cellIsOpLabels.map(op => (
                        <option key={op.value} value={op.value}>{op.label}</option>
                      ))}
                    </select>
                  )}

                  {containKind === 'specificText' && (
                    <select
                      aria-label="Specific text operator"
                      value={textOp}
                      onChange={e => { setTextOp(e.target.value as TextContainOp); setError(''); }}
                    >
                      <option value="containsText">containing</option>
                      <option value="notContainsText">not containing</option>
                      <option value="beginsWith">beginning with</option>
                      <option value="endsWith">ending with</option>
                    </select>
                  )}

                  {containKind === 'dateOccurring' && (
                    <select
                      aria-label="Date occurring period"
                      value={datePeriod}
                      onChange={e => setDatePeriod(e.target.value as DateTimePeriod)}
                    >
                      {datePeriodLabels.map(p => (
                        <option key={p.value} value={p.value}>{p.label}</option>
                      ))}
                    </select>
                  )}
                </div>

                {containKind === 'cellValue' && (
                  <div className={cellIsOp === 'between' || cellIsOp === 'notBetween' ? 'cf-quick-between-grid' : 'cf-single-value-row'}>
                    <div className="range-input-row">
                      <input
                        type="text"
                        aria-label={cellIsOp === 'between' || cellIsOp === 'notBetween' ? 'Minimum value' : 'Threshold value'}
                        value={cellVal1}
                        onChange={e => { setCellVal1(e.target.value); setError(''); }}
                      />
                      <button
                        type="button"
                        className="range-pick-btn"
                        aria-label="Select range for first value"
                        onClick={() => onPickRange(cellVal1, expr => setCellVal1(expr))}
                      >
                        ...
                      </button>
                    </div>
                    {(cellIsOp === 'between' || cellIsOp === 'notBetween') && (
                      <>
                        <span className="cf-quick-connector">and</span>
                        <div className="range-input-row">
                          <input
                            type="text"
                            aria-label="Maximum value"
                            value={cellVal2}
                            onChange={e => { setCellVal2(e.target.value); setError(''); }}
                          />
                          <button
                            type="button"
                            className="range-pick-btn"
                            aria-label="Select range for second value"
                            onClick={() => onPickRange(cellVal2, expr => setCellVal2(expr))}
                          >
                            ...
                          </button>
                        </div>
                      </>
                    )}
                  </div>
                )}

                {containKind === 'specificText' && (
                  <div className="range-input-row">
                    <input
                      type="text"
                      aria-label="Text to match"
                      value={textQuery}
                      onChange={e => { setTextQuery(e.target.value); setError(''); }}
                    />
                  </div>
                )}
              </div>
            )}

            {category === 'topBottom' && (
              <div className="cf-inline-criteria-row">
                <span>Format values that rank in the:</span>
                <select
                  aria-label="Top or Bottom"
                  value={topBottomSide}
                  onChange={e => setTopBottomSide(e.target.value as 'top' | 'bottom')}
                >
                  <option value="top">Top</option>
                  <option value="bottom">Bottom</option>
                </select>
                <input
                  type="number"
                  aria-label="Rank"
                  className="cf-rank-input"
                  min={1}
                  max={topBottomPercent ? 100 : 1000}
                  step={1}
                  value={topBottomRank}
                  onChange={e => { setTopBottomRank(e.target.value); setError(''); }}
                />
                <label className="cf-checkbox-line">
                  <input type="checkbox" checked={topBottomPercent} onChange={e => setTopBottomPercent(e.target.checked)} />
                  % of the selected range
                </label>
              </div>
            )}

            {category === 'aboveAverage' && (
              <div className="cf-inline-criteria-row">
                <label className="cf-desc-inline-field">
                  <span>Format values that are:</span>
                  <select
                    aria-label="Average comparison"
                    value={averageKey}
                    onChange={e => setAverageKey(e.target.value as AverageModeKey)}
                  >
                    {averageOptions.map(opt => (
                      <option key={opt.key} value={opt.key}>{opt.label}</option>
                    ))}
                  </select>
                </label>
                <span>the average for the selected range</span>
              </div>
            )}

            {category === 'duplicateUnique' && (
              <div className="cf-inline-criteria-row">
                <label className="cf-desc-inline-field">
                  <span>Format all:</span>
                  <select
                    aria-label="Duplicate or Unique"
                    value={dupUniqueMode}
                    onChange={e => setDupUniqueMode(e.target.value as 'duplicate' | 'unique')}
                  >
                    <option value="duplicate">duplicate</option>
                    <option value="unique">unique</option>
                  </select>
                </label>
                <span>values in the selected range</span>
              </div>
            )}

            {category === 'formula' && (
              <div className="cf-desc-stack">
                <span className="cf-formula-prompt">Format values where this formula is true:</span>
                <div className="range-input-row">
                  <input
                    type="text"
                    aria-label="Formula condition"
                    value={formulaText}
                    onChange={e => { setFormulaText(e.target.value); setError(''); }}
                  />
                  <button
                    type="button"
                    className="range-pick-btn"
                    aria-label="Select range for formula"
                    onClick={() => onPickRange(formulaText, expr => setFormulaText(expr))}
                  >
                    ...
                  </button>
                </div>
              </div>
            )}

            {category !== 'values' && (
              <div className="cf-format-preview-row">
                <span>Preview:</span>
                <div
                  className={'cf-dxf-preview-box' + (hasDxf ? '' : ' empty')}
                  role="region"
                  style={hasDxf ? dxfPreviewCss(normalizedDxf) : undefined}
                  aria-label="Rule format preview"
                >
                  {hasDxf ? 'AaBbCcYyZz' : 'No Format Set'}
                </div>
                <button
                  type="button"
                  className="cf-format-btn"
                  onClick={() => onOpenFormatCells(dxf, next => setDxf(normalizeDxfStyle(next)))}
                >
                  Format...
                </button>
              </div>
            )}
          </fieldset>

          {error && <p className="dialog-error" role="alert">{error}</p>}
        </div>

        <DialogActions confirmLabel="OK" onCancel={onCancel} />
      </form>
    </dialog>
  );
}

function ruleIsBottom(rule: Extract<ConditionalFormatRule, { kind: 'topBottom' }>): boolean {
  return rule.bottom;
}
