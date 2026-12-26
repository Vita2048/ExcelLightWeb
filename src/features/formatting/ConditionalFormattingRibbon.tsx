import {
  useId, useLayoutEffect, useRef, useState, type KeyboardEvent, type ReactNode,
} from 'react';
import { createPortal } from 'react-dom';
import type { ConditionalFormatRuleInput } from '../../application/conditional-format-commands';
import { type IconSetName } from '../../core/conditional-format';
import type { CellExtent } from '../../core/workbook';
import { positionRibbonPopup } from '../shell/RibbonFlyout';
import { IconSetStrip } from './ConditionalIconSvg';
import {
  buildColorScaleRuleInput,
  buildDataBarRuleInput,
  buildIconSetRuleInput,
  colorScalePresets,
  dataBarPresets,
  iconSetPresets,
  type QuickConditionalFormatKind,
} from './conditional-format-presets';
import type { EditRuleInitialPreset } from './EditRuleDialog';

export interface ConditionalFormattingRibbonProps {
  readonly areas?: readonly CellExtent[];
  readonly getAreas?: (() => readonly CellExtent[]) | undefined;
  readonly inTable: boolean;
  readonly inPivot: boolean;
  readonly onOpenQuickDialog: (kind: QuickConditionalFormatKind) => void;
  readonly onOpenNewRule: (preset?: EditRuleInitialPreset) => void;
  readonly onOpenManageRules: () => void;
  readonly onApplyRule: (input: ConditionalFormatRuleInput) => void;
  readonly onPreviewRule: (input: ConditionalFormatRuleInput | undefined) => void;
  readonly onClearRules: (scope: 'selection' | 'sheet' | 'table' | 'pivot') => void;
  readonly disabled?: boolean;
  readonly children?: ReactNode;
}

type SubmenuId =
  | 'highlight'
  | 'topBottom'
  | 'dataBars'
  | 'colorScales'
  | 'iconSets'
  | 'clear';

interface TextMenuItem {
  readonly label: string;
  readonly icon?: ReactNode;
  readonly divider?: boolean;
  readonly disabled?: boolean;
  readonly submenu?: SubmenuId;
  readonly select?: () => void;
}

function CfMainGlyph() {
  return (
    <svg className="ribbon-glyph" width={30} height={30} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="3" y="4" width="18" height="16" fill="#23272e" stroke="#9aa2ad" strokeWidth="1.2" />
      <rect x="4" y="5" width="7" height="4" fill="#e05252" />
      <rect x="13" y="10" width="7" height="4" fill="#e05252" />
      <rect x="4" y="15" width="10" height="4" fill="#e05252" />
      <rect x="8" y="10" width="4" height="4" fill="#4ea1ff" />
      <path d="M12 4 V20 M3 9.5 H21 M3 14.5 H21" stroke="#6e7681" strokeWidth="1" />
    </svg>
  );
}

function GridBadgeIcon({
  highlight = 'center',
  badge,
  arrow,
}: {
  readonly highlight?: 'center' | 'split' | 'dup';
  readonly badge?: string;
  readonly arrow?: 'up' | 'down';
}) {
  return (
    <svg className="ribbon-glyph" width={22} height={22} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="2.5" y="3" width="16" height="14" fill="#23272e" stroke="#9aa2ad" strokeWidth="1.1" />
      {highlight === 'split' ? (
        <>
          <rect x="3.5" y="4" width="4.5" height="4" fill="#4ea1ff" />
          <rect x="13" y="4" width="4.5" height="4" fill="#4ea1ff" />
          <rect x="8" y="8" width="5" height="4" fill="#f0b429" />
        </>
      ) : highlight === 'dup' ? (
        <>
          <rect x="3.5" y="4" width="6.5" height="4" fill="#f0b429" />
          <rect x="3.5" y="12" width="6.5" height="4" fill="#f0b429" />
        </>
      ) : (
        <rect x="7" y="7" width="7" height="5" fill="#f0b429" />
      )}
      <path d="M8 3 V17 M13.5 3 V17 M2.5 7.5 H18.5 M2.5 12.2 H18.5" stroke="#6e7681" strokeWidth="0.9" />
      {arrow === 'up' && (
        <path d="M10.5 4.2 L13.2 7.5 H11.5 V11.2 H9.5 V7.5 H7.8 Z" fill="#ffffff" stroke="#23272e" strokeWidth="0.5" />
      )}
      {arrow === 'down' && (
        <path d="M10.5 11.2 L13.2 7.9 H11.5 V4.2 H9.5 V7.9 H7.8 Z" fill="#ffffff" stroke="#23272e" strokeWidth="0.5" />
      )}
      {badge && (
        <>
          <rect x="11" y="11" width="11" height="10" rx="1.2" fill="#181b20" stroke="#9aa2ad" strokeWidth="1" />
          <text x="16.5" y="18.2" textAnchor="middle" fill="#e6edf3" fontSize={badge.length > 1 ? '6.5' : '8'} fontWeight="700" fontFamily="sans-serif">
            {badge}
          </text>
        </>
      )}
    </svg>
  );
}

function DateBadgeIcon() {
  return (
    <svg className="ribbon-glyph" width={22} height={22} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="2.5" y="3" width="16" height="14" fill="#23272e" stroke="#9aa2ad" strokeWidth="1.1" />
      <rect x="7" y="7" width="7" height="5" fill="#f0b429" />
      <path d="M8 3 V17 M13.5 3 V17 M2.5 7.5 H18.5 M2.5 12.2 H18.5" stroke="#6e7681" strokeWidth="0.9" />
      <rect x="11.5" y="10.5" width="10" height="10.5" rx="1" fill="#181b20" stroke="#9aa2ad" strokeWidth="1" />
      <path d="M11.5 13.5 H21.5 M14 9 V11.5 M19 9 V11.5" stroke="#e6edf3" strokeWidth="1" />
    </svg>
  );
}

function DataBarsMenuIcon() {
  return (
    <svg className="ribbon-glyph" width={22} height={22} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="3" y="4" width="18" height="16" fill="#23272e" stroke="#9aa2ad" strokeWidth="1.1" />
      <rect x="4" y="5" width="7" height="3.5" fill="#4ea1ff" />
      <rect x="4" y="10.2" width="4" height="3.5" fill="#4ea1ff" />
      <rect x="4" y="15.4" width="6" height="3.5" fill="#4ea1ff" />
      <path d="M12 4 V20 M3 9.3 H21 M3 14.7 H21" stroke="#6e7681" strokeWidth="0.9" />
    </svg>
  );
}

function ColorScalesMenuIcon() {
  return (
    <svg className="ribbon-glyph" width={22} height={22} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="3" y="4" width="18" height="16" fill="#23272e" stroke="#9aa2ad" strokeWidth="1.1" />
      <rect x="4" y="5" width="16" height="4" fill="#4ea1ff" />
      <rect x="4" y="10" width="16" height="4" fill="#f0b429" />
      <rect x="4" y="15" width="16" height="4" fill="#e05252" />
    </svg>
  );
}

function IconSetsMenuIcon() {
  return (
    <svg className="ribbon-glyph" width={22} height={22} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="3" y="4" width="18" height="16" fill="#23272e" stroke="#9aa2ad" strokeWidth="1.1" />
      <circle cx="6.5" cy="7" r="1.5" fill="#4ea1ff" />
      <circle cx="6.5" cy="12" r="1.5" fill="#e05252" />
      <circle cx="6.5" cy="17" r="1.5" fill="#63be7b" />
      <path d="M10 7 H19 M10 12 H19 M10 17 H19" stroke="#9aa2ad" strokeWidth="1.4" />
    </svg>
  );
}

function NewRuleIcon() {
  return (
    <svg className="ribbon-glyph" width={22} height={22} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="4" y="4" width="16" height="16" fill="#23272e" stroke="#9aa2ad" strokeWidth="1.2" />
      <rect x="9" y="9" width="6" height="6" fill="#f0b429" />
      <path d="M9 4 V20 M15 4 V20 M4 9 H20 M4 15 H20" stroke="#6e7681" strokeWidth="1" />
    </svg>
  );
}

function ClearRulesIcon() {
  return (
    <svg className="ribbon-glyph" width={22} height={22} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="3" y="4" width="15" height="14" fill="#23272e" stroke="#9aa2ad" strokeWidth="1.1" />
      <rect x="7" y="8" width="6" height="5" fill="#f0b429" />
      <path d="M8 4 V18 M13 4 V18 M3 8.5 H18 M3 13.5 H18" stroke="#6e7681" strokeWidth="0.9" />
      <path d="M12 18 L17.5 12.5 L21 16 L15.5 21.5 Z" fill="#d97ee8" stroke="#181b20" strokeWidth="0.9" />
    </svg>
  );
}

function ManageRulesIcon() {
  return (
    <svg className="ribbon-glyph" width={22} height={22} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="3" y="3" width="14" height="14" fill="#23272e" stroke="#9aa2ad" strokeWidth="1" />
      <rect x="6" y="6" width="15" height="15" fill="#23272e" stroke="#9aa2ad" strokeWidth="1.1" />
      <rect x="11" y="11" width="5" height="5" fill="#f0b429" />
      <path d="M11 6 V21 M16 6 V21 M6 11 H21 M6 16 H21" stroke="#6e7681" strokeWidth="0.9" />
    </svg>
  );
}

function DataBarThumb({ color, fillType }: { readonly color: string; readonly fillType: 'solid' | 'gradient' }) {
  const gradId = useId();
  return (
    <svg width={36} height={28} viewBox="0 0 36 28" aria-hidden="true">
      {fillType === 'gradient' && (
        <defs>
          <linearGradient id={gradId} x1="0" y1="0" x2="1" y2="0">
            <stop offset="0%" stopColor={'#' + color} />
            <stop offset="100%" stopColor={'#' + color} stopOpacity="0.22" />
          </linearGradient>
        </defs>
      )}
      <rect x="0.5" y="0.5" width="35" height="27" fill="#1e2229" stroke="#57606a" />
      <path d="M18 1 V27 M1 9.5 H35 M1 18.5 H35" stroke="#454c57" strokeWidth="1" />
      <rect x="2" y="2" width="13" height="6" fill={fillType === 'gradient' ? `url(#${gradId})` : '#' + color} />
      <rect x="2" y="11" width="29" height="6" fill={fillType === 'gradient' ? `url(#${gradId})` : '#' + color} />
      <rect x="2" y="20" width="21" height="6" fill={fillType === 'gradient' ? `url(#${gradId})` : '#' + color} />
    </svg>
  );
}

function ColorScaleThumb({ colors }: { readonly colors: readonly string[] }) {
  const top = colors.at(-1)!;
  const mid = colors.length === 3 ? colors[1]! : interpolateHexPreview(colors[0]!, colors[1]!);
  const bot = colors[0]!;
  return (
    <svg width={32} height={28} viewBox="0 0 32 28" aria-hidden="true">
      <rect x="0.5" y="0.5" width="31" height="27" fill="#1e2229" stroke="#57606a" />
      <rect x="2" y="2" width="28" height="7" fill={'#' + top} />
      <rect x="2" y="10.5" width="28" height="7" fill={'#' + mid} />
      <rect x="2" y="19" width="28" height="7" fill={'#' + bot} />
      <path d="M16 1 V27" stroke="#1e2229" strokeOpacity="0.45" strokeWidth="1" />
    </svg>
  );
}

function interpolateHexPreview(a: string, b: string): string {
  const p = (h: string, i: number) => Number.parseInt(h.slice(i, i + 2), 16);
  const toH = (n: number) => Math.round(n).toString(16).padStart(2, '0');
  return toH((p(a, 0) + p(b, 0)) / 2) + toH((p(a, 2) + p(b, 2)) / 2) + toH((p(a, 4) + p(b, 4)) / 2);
}

const submenuTitles: Record<SubmenuId, string> = {
  highlight: 'Highlight Cells Rules',
  topBottom: 'Top/Bottom Rules',
  dataBars: 'Data Bars',
  colorScales: 'Color Scales',
  iconSets: 'Icon Sets',
  clear: 'Clear Rules',
};

export function ConditionalFormattingRibbon(props: ConditionalFormattingRibbonProps) {
  const id = useId();
  const [open, setOpen] = useState(false);
  const [submenu, setSubmenu] = useState<{ id: SubmenuId; anchor: HTMLButtonElement }>();
  const triggerRef = useRef<HTMLButtonElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);
  const subRef = useRef<HTMLDivElement>(null);
  const onPreviewRef = useRef(props.onPreviewRule);
  onPreviewRef.current = props.onPreviewRule;

  const areas = open ? (props.getAreas ? props.getAreas() : props.areas ?? []) : [];

  const mainItems: readonly TextMenuItem[] = [
    { label: 'Highlight Cells Rules', icon: <GridBadgeIcon badge="≤" />, submenu: 'highlight' },
    { label: 'Top/Bottom Rules', icon: <GridBadgeIcon arrow="up" badge="10" />, submenu: 'topBottom' },
    { label: 'Data Bars', icon: <DataBarsMenuIcon />, submenu: 'dataBars', divider: true },
    { label: 'Color Scales', icon: <ColorScalesMenuIcon />, submenu: 'colorScales' },
    { label: 'Icon Sets', icon: <IconSetsMenuIcon />, submenu: 'iconSets' },
    { label: 'New Rule...', icon: <NewRuleIcon />, divider: true, select: () => props.onOpenNewRule() },
    { label: 'Clear Rules', icon: <ClearRulesIcon />, submenu: 'clear' },
    { label: 'Manage Rules...', icon: <ManageRulesIcon />, select: props.onOpenManageRules },
  ];

  const highlightItems: readonly TextMenuItem[] = [
    { label: 'Greater Than...', icon: <GridBadgeIcon badge=">" />, select: () => props.onOpenQuickDialog('greaterThan') },
    { label: 'Less Than...', icon: <GridBadgeIcon badge="<" />, select: () => props.onOpenQuickDialog('lessThan') },
    { label: 'Between...', icon: <GridBadgeIcon highlight="split" />, select: () => props.onOpenQuickDialog('between') },
    { label: 'Equal To...', icon: <GridBadgeIcon badge="=" />, select: () => props.onOpenQuickDialog('equalTo') },
    { label: 'Text that Contains...', icon: <GridBadgeIcon badge="a" />, select: () => props.onOpenQuickDialog('textContains') },
    { label: 'A Date Occurring...', icon: <DateBadgeIcon />, select: () => props.onOpenQuickDialog('dateOccurring') },
    { label: 'Duplicate Values...', icon: <GridBadgeIcon highlight="dup" />, select: () => props.onOpenQuickDialog('duplicateValues') },
    { label: 'More Rules...', divider: true, select: () => props.onOpenNewRule('cellIs') },
  ];

  const topBottomItems: readonly TextMenuItem[] = [
    { label: 'Top 10 Items...', icon: <GridBadgeIcon arrow="up" badge="10" />, select: () => props.onOpenQuickDialog('top10Items') },
    { label: 'Top 10 %...', icon: <GridBadgeIcon arrow="up" badge="%" />, select: () => props.onOpenQuickDialog('top10Percent') },
    { label: 'Bottom 10 Items...', icon: <GridBadgeIcon arrow="down" badge="10" />, select: () => props.onOpenQuickDialog('bottom10Items') },
    { label: 'Bottom 10 %...', icon: <GridBadgeIcon arrow="down" badge="%" />, select: () => props.onOpenQuickDialog('bottom10Percent') },
    { label: 'Above Average...', icon: <GridBadgeIcon arrow="up" badge="x̄" />, select: () => props.onOpenQuickDialog('aboveAverage') },
    { label: 'Below Average...', icon: <GridBadgeIcon arrow="down" badge="x̄" />, select: () => props.onOpenQuickDialog('belowAverage') },
    { label: 'More Rules...', divider: true, select: () => props.onOpenNewRule('topBottom') },
  ];

  const clearItems: readonly TextMenuItem[] = [
    { label: 'Clear Rules from Selected Cells', select: () => props.onClearRules('selection') },
    { label: 'Clear Rules from Entire Sheet', select: () => props.onClearRules('sheet') },
    { label: 'Clear Rules from This Table', disabled: !props.inTable, select: () => props.onClearRules('table') },
    { label: 'Clear Rules from This PivotTable', disabled: !props.inPivot, select: () => props.onClearRules('pivot') },
  ];

  useLayoutEffect(() => {
    if (!open) return;
    const button = triggerRef.current!;
    const panel = menuRef.current!;
    const position = () => positionRibbonPopup(button, panel);
    function dismiss(event: PointerEvent | FocusEvent) {
      const target = event.target as Node;
      if (!panel.contains(target) && !subRef.current?.contains(target) && !button.contains(target)) {
        onPreviewRef.current(undefined);
        setOpen(false);
        setSubmenu(undefined);
      }
    }
    function onScroll(event: Event) {
      if (event.target instanceof Node && (panel.contains(event.target) || subRef.current?.contains(event.target))) return;
      position();
    }
    position();
    panel.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus({ preventScroll: true });
    window.addEventListener('resize', position);
    document.addEventListener('scroll', onScroll, true);
    document.addEventListener('pointerdown', dismiss);
    document.addEventListener('focusin', dismiss);
    return () => {
      window.removeEventListener('resize', position);
      document.removeEventListener('scroll', onScroll, true);
      document.removeEventListener('pointerdown', dismiss);
      document.removeEventListener('focusin', dismiss);
    };
  }, [open]);

  useLayoutEffect(() => {
    if (!submenu) return;
    const panel = subRef.current!;
    const position = () => positionRibbonPopup(submenu.anchor, panel, true);
    function onScroll(event: Event) {
      if (event.target instanceof Node && panel.contains(event.target)) return;
      position();
    }
    position();
    panel.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus({ preventScroll: true });
    window.addEventListener('resize', position);
    document.addEventListener('scroll', onScroll, true);
    return () => {
      window.removeEventListener('resize', position);
      document.removeEventListener('scroll', onScroll, true);
    };
  }, [submenu]);

  function close() {
    props.onPreviewRule(undefined);
    setOpen(false);
    setSubmenu(undefined);
    triggerRef.current?.focus();
  }

  function handleMenuKey(event: KeyboardEvent<HTMLDivElement>, isChild: boolean) {
    if (isChild && submenu && (event.key === 'ArrowLeft' || event.key === 'Escape')) {
      event.preventDefault();
      props.onPreviewRule(undefined);
      submenu.anchor.focus();
      setSubmenu(undefined);
      return;
    }
    if (event.key === 'Escape') {
      event.preventDefault();
      close();
      return;
    }
    if (event.key === 'Tab') {
      close();
      return;
    }
    const buttons = [...event.currentTarget.querySelectorAll<HTMLButtonElement>('button:not(:disabled)')];
    if (buttons.length === 0) return;
    const current = buttons.indexOf(document.activeElement as HTMLButtonElement);
    if (!isChild && event.key === 'ArrowRight' && current >= 0) {
      const subId = buttons[current]?.dataset.submenu as SubmenuId | undefined;
      if (subId) {
        event.preventDefault();
        setSubmenu({ id: subId, anchor: buttons[current]! });
        return;
      }
    }
    const next = event.key === 'Home' ? 0
      : event.key === 'End' ? buttons.length - 1
      : event.key === 'ArrowDown' ? (current + 1) % buttons.length
      : event.key === 'ArrowUp' ? (current + buttons.length - 1) % buttons.length
      : undefined;
    if (next !== undefined) {
      event.preventDefault();
      buttons[next]?.focus();
    }
  }

  function renderTextMenu(items: readonly TextMenuItem[], isParent: boolean) {
    return items.map((item, idx) => (
      <div key={item.label} role="none" className={idx > 0 && item.divider ? 'ribbon-flyout-divider' : undefined}>
        <button
          type="button"
          role="menuitem"
          disabled={item.disabled}
          data-submenu={item.submenu}
          aria-haspopup={item.submenu ? 'menu' : undefined}
          aria-expanded={item.submenu ? submenu?.id === item.submenu : undefined}
          onMouseEnter={event => {
            if (isParent && submenu && item.submenu && submenu.id !== item.submenu) {
              props.onPreviewRule(undefined);
              setSubmenu({ id: item.submenu, anchor: event.currentTarget });
            }
          }}
          onClick={event => {
            if (item.submenu) {
              setSubmenu({ id: item.submenu, anchor: event.currentTarget });
            } else {
              close();
              item.select?.();
            }
          }}
        >
          <span className="ribbon-flyout-glyph" aria-hidden="true">{item.icon}</span>
          <span className="ribbon-flyout-label">{item.label}</span>
          {item.submenu && <span className="ribbon-submenu-chevron" aria-hidden="true" />}
        </button>
      </div>
    ));
  }

  function renderSubmenuContent(subId: SubmenuId) {
    if (subId === 'highlight') return renderTextMenu(highlightItems, false);
    if (subId === 'topBottom') return renderTextMenu(topBottomItems, false);
    if (subId === 'clear') return renderTextMenu(clearItems, false);

    if (subId === 'dataBars') {
      const gradient = dataBarPresets.filter(p => p.fillType === 'gradient');
      const solid = dataBarPresets.filter(p => p.fillType === 'solid');
      const renderGroup = (heading: string, list: typeof dataBarPresets) => (
        <div role="none" className="cf-gallery-section">
          <div className="ribbon-flyout-heading" aria-hidden="true">{heading}</div>
          <div className="cf-gallery-grid cf-gallery-grid-3" role="none">
            {list.map(preset => {
              const ruleInput = buildDataBarRuleInput(preset, areas);
              return (
                <button
                  key={preset.id}
                  type="button"
                  role="menuitem"
                  className="cf-gallery-tile"
                  aria-label={preset.label}
                  title={preset.label}
                  onMouseEnter={() => props.onPreviewRule(ruleInput)}
                  onFocus={() => props.onPreviewRule(ruleInput)}
                  onMouseLeave={() => props.onPreviewRule(undefined)}
                  onClick={() => {
                    close();
                    props.onApplyRule(ruleInput);
                  }}
                >
                  <DataBarThumb color={preset.color} fillType={preset.fillType} />
                </button>
              );
            })}
          </div>
        </div>
      );
      return (
        <>
          {renderGroup('Gradient Fill', gradient)}
          <div className="ribbon-flyout-divider" role="none">
            {renderGroup('Solid Fill', solid)}
          </div>
          <div className="ribbon-flyout-divider" role="none">
            <button type="button" role="menuitem" onClick={() => { close(); props.onOpenNewRule('dataBar'); }}>
              <span className="ribbon-flyout-glyph" aria-hidden="true" />
              <span className="ribbon-flyout-label">More Rules...</span>
            </button>
          </div>
        </>
      );
    }

    if (subId === 'colorScales') {
      return (
        <>
          <div className="cf-gallery-grid cf-gallery-grid-4" role="none">
            {colorScalePresets.map(preset => {
              const ruleInput = buildColorScaleRuleInput(preset, areas);
              return (
                <button
                  key={preset.id}
                  type="button"
                  role="menuitem"
                  className="cf-gallery-tile"
                  aria-label={preset.label}
                  title={preset.label}
                  onMouseEnter={() => props.onPreviewRule(ruleInput)}
                  onFocus={() => props.onPreviewRule(ruleInput)}
                  onMouseLeave={() => props.onPreviewRule(undefined)}
                  onClick={() => {
                    close();
                    props.onApplyRule(ruleInput);
                  }}
                >
                  <ColorScaleThumb colors={preset.stops.map(s => s.color)} />
                </button>
              );
            })}
          </div>
          <div className="ribbon-flyout-divider" role="none">
            <button type="button" role="menuitem" onClick={() => { close(); props.onOpenNewRule('colorScale'); }}>
              <span className="ribbon-flyout-glyph" aria-hidden="true" />
              <span className="ribbon-flyout-label">More Rules...</span>
            </button>
          </div>
        </>
      );
    }

    const groups = ['Directional', 'Shapes', 'Indicators', 'Ratings'] as const;
    return (
      <>
        {groups.map((group, gIdx) => {
          const list = iconSetPresets.filter(p => p.group === group);
          return (
            <div key={group} role="none" className={gIdx > 0 ? 'ribbon-flyout-divider cf-gallery-section' : 'cf-gallery-section'}>
              <div className="ribbon-flyout-heading" aria-hidden="true">{group}</div>
              <div className="cf-gallery-grid cf-gallery-grid-2" role="none">
                {list.map(preset => {
                  const ruleInput = buildIconSetRuleInput(preset.iconSet, areas);
                  return (
                    <button
                      key={preset.iconSet}
                      type="button"
                      role="menuitem"
                      className="cf-gallery-tile cf-icon-tile"
                      aria-label={preset.label}
                      title={preset.label}
                      onMouseEnter={() => props.onPreviewRule(ruleInput)}
                      onFocus={() => props.onPreviewRule(ruleInput)}
                      onMouseLeave={() => props.onPreviewRule(undefined)}
                      onClick={() => {
                        close();
                        props.onApplyRule(ruleInput);
                      }}
                    >
                      <IconSetStrip iconSet={preset.iconSet} />
                    </button>
                  );
                })}
              </div>
            </div>
          );
        })}
        <div className="ribbon-flyout-divider" role="none">
          <button type="button" role="menuitem" onClick={() => { close(); props.onOpenNewRule('iconSet'); }}>
            <span className="ribbon-flyout-glyph" aria-hidden="true" />
            <span className="ribbon-flyout-label">More Rules...</span>
          </button>
        </div>
      </>
    );
  }

  const isGallery = submenu?.id === 'dataBars' || submenu?.id === 'colorScales' || submenu?.id === 'iconSets';

  return (
    <fieldset disabled={props.disabled}>
      <legend>Styles</legend>
      <button
        type="button"
        ref={triggerRef}
        className="ribbon-command ribbon-large"
        aria-label="Conditional Formatting"
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={open ? id : undefined}
        title="Conditional Formatting"
        onClick={() => { if (open) close(); else setOpen(true); }}
        onKeyDown={event => {
          if (event.key === 'ArrowDown') { event.preventDefault(); setOpen(true); }
          if (event.key === 'Escape' && open) { event.preventDefault(); close(); }
        }}
      >
        <CfMainGlyph />
        <span className="ribbon-caption-two-line">
          <span>Conditional</span>{' '}
          <span className="ribbon-caption-last-line">
            Formatting
            <span className="ribbon-chevron" aria-hidden="true" />
          </span>
        </span>
      </button>
      {open && createPortal(
        <>
          <div
            ref={menuRef}
            id={id}
            role="menu"
            aria-label="Conditional Formatting"
            className="ribbon-flyout"
            onKeyDown={event => handleMenuKey(event, false)}
          >
            {renderTextMenu(mainItems, true)}
          </div>
          {submenu && (
            <div
              ref={subRef}
              role="menu"
              aria-label={submenuTitles[submenu.id]}
              className={'ribbon-flyout' + (isGallery ? ' cf-gallery-flyout' : '')}
              onKeyDown={event => handleMenuKey(event, true)}
            >
              {renderSubmenuContent(submenu.id)}
            </div>
          )}
        </>,
        document.body,
      )}
      {props.children}
    </fieldset>
  );
}
