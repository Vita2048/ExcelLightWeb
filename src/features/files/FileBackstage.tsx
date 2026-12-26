import { useEffect, useId, useState, type ReactNode } from 'react';
import type { LocalWorkspaceRecord } from '../../persistence/local';
import { FilePrintPane, type FilePrintPaneProps } from '../page-layout/FilePrintPane';

export type FileAction = 'new' | 'example' | 'exampleSales' | 'exampleHelios' | 'open' | 'save' | 'saveAs' | 'print' | 'exportXlsx' | 'exportExlt' | 'exportCsv' | 'close' | 'options';
export type FileBackstagePage = 'home' | 'print' | 'export' | 'account';

export function FileBackstage({ open, initialPage = 'home', busy, recent, activeWorkspaceId, storageError,
  userName, onUserNameChange, onAction, onBack, onRecent, onRemoveRecent, printProps, offlineSlot }: {
  readonly open: boolean;
  readonly initialPage?: FileBackstagePage;
  readonly busy: boolean;
  readonly recent: readonly LocalWorkspaceRecord[];
  readonly activeWorkspaceId: string;
  readonly storageError?: string;
  readonly userName: string;
  readonly onUserNameChange: (name: string) => void;
  readonly onAction: (action: FileAction) => void;
  readonly onBack: () => void;
  readonly onRecent: (record: LocalWorkspaceRecord) => void;
  readonly onRemoveRecent: (record: LocalWorkspaceRecord) => void;
  readonly printProps?: FilePrintPaneProps;
  readonly offlineSlot?: ReactNode;
}) {
  const [page, setPage] = useState<FileBackstagePage>(initialPage);
  const userNameId = useId();
  useEffect(() => {
    if (open) setPage(initialPage);
  }, [open, initialPage]);
  useEffect(() => {
    if (!open) return;
    function onKeyDown(event: KeyboardEvent) {
      if (event.key === 'Escape' && !document.querySelector('dialog[open]')) {
        event.preventDefault();
        onBack();
      }
    }
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, onBack]);
  if (!open) return null;
  const commands: readonly [FileAction | 'export', string][] = [
    ['new', 'New'], ['open', 'Open'], ['save', 'Save'], ['saveAs', 'Save As'],
    ['print', 'Print'], ['export', 'Export'], ['close', 'Close'],
  ];
  return <div className="file-backstage" role="dialog" aria-modal="true" aria-label={page === 'print' ? 'Print' : 'File Home'}>
    <nav className="file-backstage-nav" aria-label="File commands">
      <button type="button" className="file-back" autoFocus onClick={onBack}>‹ <span>Back</span></button>
      <button type="button" className={page === 'home' ? 'file-home-nav' : undefined}
        {...(page === 'home' && { 'aria-current': 'page' as const })}
        onClick={() => setPage('home')}>Home</button>
      <div className="file-command-list">
        {commands.map(([action, label]) => {
          const isActivePage = (action === 'print' && page === 'print') || (action === 'export' && page === 'export');
          return <button key={action} type="button" disabled={busy}
            className={isActivePage ? 'file-home-nav' : undefined}
            {...(isActivePage && { 'aria-current': 'page' as const })}
            onClick={() => {
              if (action === 'print' && printProps) {
                setPage('print');
              } else if (action === 'export') {
                setPage('export');
              } else {
                onAction(action as FileAction);
              }
            }}>{label}</button>;
        })}
      </div>
      <button type="button" className={'file-account-nav' + (page === 'account' ? ' file-home-nav' : '')}
        {...(page === 'account' && { 'aria-current': 'page' as const })}
        disabled={busy} onClick={() => setPage('account')}>Account</button>
      <button type="button" className="file-options" disabled={busy} onClick={() => onAction('options')}>Options</button>
      {offlineSlot}
    </nav>
    {page === 'print' && printProps ? (
      <FilePrintPane {...printProps} />
    ) : page === 'export' ? (
      <section className="file-home-page file-export-page" aria-label="Export">
        <h1>Export</h1>
        <div className="file-export-cards">
          <button
            type="button"
            className="file-export-card"
            disabled={busy}
            onClick={() => onAction('exportXlsx')}
          >
            <span className="file-export-card-title">Excel Workbook (.xlsx)</span>
            <span className="file-export-card-desc">
              Exports cells, formulas, styles, Tables, defined names, 2D charts, PivotTables, comments, and drawings for Microsoft Excel. Opens a loss report review before saving.
            </span>
          </button>
          <button
            type="button"
            className="file-export-card"
            disabled={busy}
            onClick={() => onAction('exportExlt')}
          >
            <span className="file-export-card-title">ExcelLight Package (.exlt)</span>
            <span className="file-export-card-desc">
              Saves a lossless portable backup including Python code, bindings, figures, and all native workbook features.
            </span>
          </button>
          <button
            type="button"
            className="file-export-card"
            disabled={busy}
            onClick={() => onAction('exportCsv')}
          >
            <span className="file-export-card-title">CSV / TSV Text (.csv, .tsv)</span>
            <span className="file-export-card-desc">
              Exports the active sheet as delimited plain text (CSV or TSV) with configurable delimiter, encoding, and formatting. Formulas, styles, and other sheets are not saved.
            </span>
          </button>
        </div>
      </section>
    ) : page === 'account' ? (
      <section className="file-home-page file-account-page" aria-label="Account">
        <h1>Account</h1>
        <div className="file-account-section">
          <h2>User Information</h2>
          <label className="file-account-label" htmlFor={userNameId}>User name</label>
          <input
            id={userNameId}
            className="file-account-input"
            type="text"
            placeholder="Your name"
            maxLength={200}
            value={userName}
            onChange={event => onUserNameChange(event.target.value)}
          />
          <p className="file-account-hint">
            Used for comments, notes and the author of new workbooks. Stored in this browser only.
          </p>
        </div>
      </section>
    ) : (
      <section className="file-home-page" aria-label="Home">
      <h1>Home</h1>
      <h2>New</h2>
      <div className="file-new-gallery">
        <button type="button" className="file-new-card" aria-label="Blank workbook" disabled={busy} onClick={() => onAction('new')}>
          <span className="file-template-preview blank-workbook-preview" aria-hidden="true">
            <BlankWorkbookPreview />
          </span>
          <span className="file-new-card-label">Blank workbook</span>
        </button>
        <button type="button" className="file-new-card" aria-label="Example: Support SLA Dashboard" disabled={busy}
          onClick={() => onAction('example')}>
          <span className="file-template-preview sla-dashboard-preview" aria-hidden="true">
            <SupportSlaDashboardPreview />
          </span>
          <span className="file-new-card-label">Example: Support SLA Dashboard</span>
        </button>
        <button type="button" className="file-new-card" aria-label="Example: Sales Dashboard" disabled={busy}
          onClick={() => onAction('exampleSales')}>
          <span className="file-template-preview sales-dashboard-preview" aria-hidden="true">
            <SalesDashboardPreview />
          </span>
          <span className="file-new-card-label">Example: Sales Dashboard</span>
        </button>
        <button type="button" className="file-new-card" aria-label="Example: Helios Grid Command Center" disabled={busy}
          onClick={() => onAction('exampleHelios')}>
          <span className="file-template-preview helios-grid-preview" aria-hidden="true">
            <HeliosGridPreview />
          </span>
          <span className="file-new-card-label">Example: Helios Grid Command Center</span>
        </button>
      </div>
      <h2 className="recent-heading">Recent</h2>
      {storageError && <p className="file-storage-warning" role="status">{storageError}</p>}
      {recent.length === 0 ? <p className="file-empty-recent">No recent workbooks</p> :
        <ul className="file-recent-list">
          {recent.map(record => <li key={record.id}>
            <div className="file-recent-entry">
              <button type="button" className="file-recent-open" disabled={busy} aria-label={'Open recent ' + record.name}
                onClick={() => onRecent(record)}>
                <span className="file-recent-name">{record.name}</span>
                <span className="file-recent-location">{record.fileHandle ? `Linked file · ${record.fileHandle.name}` : 'Saved in this browser'}</span>
              </button>
              <button type="button" className="file-recent-remove" disabled={busy || record.id === activeWorkspaceId}
                aria-label={'Remove ' + record.name + ' from this browser'}
                title={record.id === activeWorkspaceId ? 'Close this workbook before removing its browser copy' : 'Remove only the browser-local copy'}
                onClick={() => onRemoveRecent(record)}>Remove</button>
            </div>
          </li>)}
        </ul>}
      </section>
    )}
  </div>;
}

function BlankWorkbookPreview() {
  return <svg viewBox="0 0 560 320" role="presentation" focusable="false">
    <rect width="560" height="320" fill="#f1f1f1" />
    <rect width="560" height="38" fill="#d8d8d8" />
    <rect y="38" width="46" height="282" fill="#e6e6e6" />
    <path d="M46 0v320 M148 0v320 M251 0v320 M354 0v320 M457 0v320 M0 38h560 M0 73h560 M0 108h560 M0 143h560 M0 178h560 M0 213h560 M0 248h560 M0 283h560 M0 318h560"
      fill="none" stroke="#aaa" strokeWidth="1" />
    <g fill="#333" fontFamily="Arial, sans-serif" fontSize="14" textAnchor="middle">
      <text x="97" y="25">A</text><text x="200" y="25">B</text><text x="303" y="25">C</text><text x="406" y="25">D</text>
    </g>
    <g fill="#555" fontFamily="Arial, sans-serif" fontSize="12" textAnchor="middle">
      <text x="23" y="61">1</text><text x="23" y="96">2</text><text x="23" y="131">3</text><text x="23" y="166">4</text>
      <text x="23" y="201">5</text><text x="23" y="236">6</text><text x="23" y="271">7</text><text x="23" y="306">8</text>
    </g>
  </svg>;
}

function SupportSlaDashboardPreview() {
  return <svg viewBox="0 0 560 320" role="presentation" focusable="false">
    <rect width="560" height="320" fill="#f3f7fa" />
    <rect x="12" y="12" width="372" height="68" rx="3" fill="#142d46" />
    <rect x="396" y="12" width="152" height="68" rx="3" fill="#142d46" />
    <g fontFamily="Arial, sans-serif">
      <text x="24" y="31" fill="#85d8cb" fontSize="10" fontWeight="700">SERVICE OPERATIONS / 01</text>
      <text x="24" y="55" fill="#fff" fontSize="21" fontWeight="700">Support ticket SLA</text>
      <text x="24" y="70" fill="#ccdfef" fontSize="8">JAN–JUN 2026 · FIRST-RESPONSE PERFORMANCE</text>
      <text x="408" y="31" fill="#85d8cb" fontSize="9" fontWeight="700">SCENARIO INPUTS / 02</text>
      <text x="408" y="53" fill="#fff" fontSize="13" fontWeight="700">Response targets</text>
    </g>
    <g>
      <rect x="12" y="92" width="84" height="84" rx="3" fill="#fff" />
      <rect x="104" y="92" width="84" height="84" rx="3" fill="#fff" />
      <rect x="196" y="92" width="84" height="84" rx="3" fill="#fff" />
      <rect x="288" y="92" width="96" height="84" rx="3" fill="#fff" />
      <rect x="408" y="92" width="140" height="142" rx="3" fill="#fff" />
    </g>
    <g fontFamily="Arial, sans-serif">
      <g fill="#425c73" fontSize="8" fontWeight="700">
        <text x="20" y="110">TICKETS OPENED</text><text x="112" y="110">BREACH RATE</text>
        <text x="204" y="110">OPEN AT SNAPSHOT</text><text x="296" y="110">P90 RESOLUTION</text>
      </g>
      <g fontSize="21" fontWeight="700">
        <text x="20" y="143" fill="#142d46">610</text><text x="112" y="143" fill="#087f81">24.8%</text>
        <text x="204" y="143" fill="#142d46">8</text><text x="296" y="143" fill="#142d46">77 h</text>
      </g>
      <g fill="#647b8f" fontSize="8">
        <text x="20" y="160">In six-month cohort</text><text x="112" y="160">Of assessed tickets</text>
        <text x="204" y="160">Awaiting resolution</text><text x="296" y="160">Resolved tickets</text>
      </g>
      <rect x="408" y="92" width="140" height="23" rx="3" fill="#142d46" />
      <g fill="#fff" fontSize="8" fontWeight="700">
        <text x="416" y="107">PRIORITY</text><text x="458" y="107">TARGET HRS</text><text x="505" y="107">EXAMPLE</text>
      </g>
      <g fontSize="8">
        <rect x="408" y="115" width="140" height="28" fill="#fff" />
        <rect x="408" y="143" width="140" height="28" fill="#eaf1f7" />
        <rect x="408" y="171" width="140" height="28" fill="#fff" />
        <rect x="408" y="199" width="140" height="28" fill="#eaf1f7" />
        <g fill="#142d46" fontWeight="700">
          <text x="416" y="133">P1</text><text x="416" y="161">P2</text><text x="416" y="189">P3</text><text x="416" y="217">P4</text>
        </g>
        <g fill="#087f81" fontWeight="700">
          <text x="463" y="133">1</text><text x="463" y="161">4</text><text x="463" y="189">12</text><text x="463" y="217">24</text>
        </g>
        <g fill="#425c73">
          <text x="486" y="133">Outage</text><text x="486" y="161">Blocked</text><text x="486" y="189">Degraded</text><text x="486" y="217">Question</text>
        </g>
      </g>
      <rect x="12" y="192" width="372" height="104" rx="3" fill="#fff" />
      <text x="24" y="216" fill="#142d46" fontSize="11" fontWeight="700">How the SLA is scored</text>
      <text x="24" y="238" fill="#425c73" fontSize="9">Breach · First reply exceeds its target or passes the deadline.</text>
      <text x="24" y="257" fill="#425c73" fontSize="9">Pending tickets with time remaining are excluded from the rate.</text>
      <text x="24" y="276" fill="#425c73" fontSize="9">P90 resolution includes tickets resolved by the snapshot.</text>
    </g>
  </svg>;
}

function SalesDashboardPreview() {
  return <svg viewBox="0 0 560 320" role="presentation" focusable="false">
    <rect width="560" height="320" fill="#0b0e12" />
    <g fontFamily="Arial, sans-serif">
      <text x="16" y="32" fill="#60cdff" fontSize="18" fontWeight="700">EU Sales Dashboard</text>
      <text x="16" y="48" fill="#9fb2c7" fontSize="9">150 orders · YTD regional &amp; product performance</text>
    </g>
    <g>
      <rect x="16" y="64" width="124" height="58" rx="3" fill="#12151a" stroke="#243040" />
      <rect x="150" y="64" width="124" height="58" rx="3" fill="#12151a" stroke="#243040" />
      <rect x="284" y="64" width="124" height="58" rx="3" fill="#12151a" stroke="#243040" />
      <rect x="418" y="64" width="126" height="58" rx="3" fill="#12151a" stroke="#243040" />
    </g>
    <g fontFamily="Arial, sans-serif">
      <g fill="#9fb2c7" fontSize="8" fontWeight="700">
        <text x="26" y="81">TOTAL REVENUE</text><text x="160" y="81">ORDERS</text>
        <text x="294" y="81">AVERAGE ORDER</text><text x="428" y="81">BEST REGION</text>
      </g>
      <g fontSize="18" fontWeight="700">
        <text x="26" y="108" fill="#ffffff">$244,010</text><text x="160" y="108" fill="#60cdff">150</text>
        <text x="294" y="108" fill="#ffffff">$1,627</text><text x="428" y="108" fill="#93dc83">Germany</text>
      </g>
    </g>
    <g fontFamily="Arial, sans-serif">
      <text x="16" y="144" fill="#60cdff" fontSize="10" fontWeight="700">Revenue by region</text>
      <rect x="16" y="152" width="232" height="22" rx="2" fill="#156082" />
      <g fill="#ffffff" fontSize="8" fontWeight="700">
        <text x="24" y="166">Region</text><text x="116" y="166">Revenue</text><text x="184" y="166">Share</text>
      </g>
      <rect x="16" y="174" width="232" height="22" fill="#0d1014" />
      <rect x="16" y="196" width="232" height="22" fill="#12151a" />
      <rect x="16" y="218" width="232" height="22" fill="#0d1014" />
      <rect x="16" y="240" width="232" height="22" fill="#12151a" />
      <rect x="16" y="262" width="232" height="22" fill="#111820" />
      <g fill="#e0e8f0" fontSize="8">
        <text x="24" y="188">Germany</text><text x="116" y="188">$71,420</text><text x="184" y="188">29.3%</text>
        <text x="24" y="210">France</text><text x="116" y="210">$58,910</text><text x="184" y="210">24.1%</text>
        <text x="24" y="232">Netherlands</text><text x="116" y="232">$44,380</text><text x="184" y="232">18.2%</text>
        <text x="24" y="254">Spain</text><text x="116" y="254">$36,890</text><text x="184" y="254">15.1%</text>
      </g>
      <g fill="#60cdff" fontSize="8" fontWeight="700">
        <text x="24" y="276">Total</text><text x="116" y="276">$244,010</text><text x="184" y="276">100%</text>
      </g>
    </g>
    <rect x="268" y="152" width="276" height="148" rx="3" fill="#12151a" stroke="#243040" />
    <text x="282" y="172" fill="#e0e8f0" fontFamily="Arial, sans-serif" fontSize="10" fontWeight="700">Revenue by Region</text>
    <g fill="#156082">
      <rect x="292" y="192" width="32" height="84" rx="2" />
      <rect x="338" y="206" width="32" height="70" rx="2" />
      <rect x="384" y="224" width="32" height="52" rx="2" />
      <rect x="430" y="236" width="32" height="40" rx="2" />
      <rect x="476" y="244" width="32" height="32" rx="2" />
    </g>
    <rect x="292" y="192" width="32" height="84" rx="2" fill="#60cdff" opacity="0.85" />
    <path d="M282 276 H526" stroke="#354659" strokeWidth="1" />
  </svg>;
}

function HeliosGridPreview() {
  return <svg viewBox="0 0 560 320" role="presentation" focusable="false">
    <defs>
      <linearGradient id="hgBg" x1="0" y1="0" x2="1" y2="1">
        <stop offset="0%" stopColor="#070d19" />
        <stop offset="100%" stopColor="#0f2544" />
      </linearGradient>
      <linearGradient id="hgHeat" x1="0" y1="0" x2="1" y2="0">
        <stop offset="0%" stopColor="#0f2544" />
        <stop offset="50%" stopColor="#0ea5e9" />
        <stop offset="100%" stopColor="#f59e0b" />
      </linearGradient>
    </defs>
    <rect width="560" height="320" fill="#0b111e" />
    <rect x="14" y="12" width="356" height="62" rx="6" fill="url(#hgBg)" stroke="#0ea5e9" strokeWidth="1.5" />
    <g fontFamily="Arial, sans-serif">
      <text x="28" y="42" fill="#ffffff" fontSize="22" fontWeight="700">HELIOS GRID</text>
      <text x="28" y="60" fill="#7dd3fc" fontSize="8" fontWeight="700">RENEWABLE ENERGY &amp; CARBON COMMAND CENTER · FY 2026</text>
    </g>
    <rect x="380" y="12" width="166" height="62" rx="6" fill="#0e203a" stroke="#38bdf8" strokeWidth="1" />
    <circle cx="496" cy="48" r="10" fill="#fde68a" opacity="0.9" />
    <path d="M380 54 L546 54 L546 74 L380 74 Z" fill="#0d2c49" />
    <line x1="422" y1="54" x2="422" y2="28" stroke="#e2e8f0" strokeWidth="2" />
    <path d="M422 28 L412 18 M422 28 L434 32 M422 28 L416 40" stroke="#f8fafc" strokeWidth="1.6" />
    <g>
      <rect x="14" y="86" width="126" height="50" rx="3" fill="#111c2d" stroke="#0ea5e9" strokeWidth="0.8" />
      <rect x="149" y="86" width="126" height="50" rx="3" fill="#111c2d" stroke="#f59e0b" strokeWidth="0.8" />
      <rect x="284" y="86" width="126" height="50" rx="3" fill="#111c2d" stroke="#10b981" strokeWidth="0.8" />
      <rect x="419" y="86" width="127" height="50" rx="3" fill="#111c2d" stroke="#8b5cf6" strokeWidth="0.8" />
    </g>
    <g fontFamily="Arial, sans-serif" fontWeight="700">
      <text x="24" y="102" fill="#94a3b8" fontSize="7">CLEAN OUTPUT</text>
      <text x="24" y="124" fill="#38bdf8" fontSize="16">18,468</text>
      <text x="159" y="102" fill="#94a3b8" fontSize="7">CAPACITY FACTOR</text>
      <text x="159" y="124" fill="#fcd34d" fontSize="16">36.3%</text>
      <text x="294" y="102" fill="#94a3b8" fontSize="7">CO₂ AVOIDED</text>
      <text x="294" y="124" fill="#34d399" fontSize="16">8,311 kt</text>
      <text x="429" y="102" fill="#94a3b8" fontSize="7">RELIABILITY</text>
      <text x="429" y="124" fill="#c4b5fd" fontSize="16">99.3%</text>
    </g>
    <rect x="14" y="148" width="532" height="52" rx="3" fill="#0f172a" stroke="#1e293b" />
    <rect x="128" y="158" width="320" height="32" rx="2" fill="url(#hgHeat)" opacity="0.88" />
    <g fontFamily="Arial, sans-serif" fontSize="8" fill="#e2e8f0" fontWeight="700">
      <text x="24" y="177">REGIONAL HEATMAP</text>
    </g>
    <path d="M460 182 L476 172 L492 178 L508 164 L530 168" fill="none" stroke="#38bdf8" strokeWidth="1.8" />
    <rect x="14" y="212" width="260" height="94" rx="3" fill="#111c2d" stroke="#1e293b" />
    <g>
      <rect x="36" y="256" width="24" height="36" fill="#0ea5e9" />
      <rect x="36" y="236" width="24" height="20" fill="#f59e0b" />
      <rect x="76" y="246" width="24" height="46" fill="#0ea5e9" />
      <rect x="76" y="226" width="24" height="20" fill="#10b981" />
      <rect x="116" y="252" width="24" height="40" fill="#0ea5e9" />
      <rect x="116" y="230" width="24" height="22" fill="#f59e0b" />
      <rect x="156" y="260" width="24" height="32" fill="#0ea5e9" />
      <rect x="156" y="224" width="24" height="36" fill="#f59e0b" />
      <rect x="196" y="250" width="24" height="42" fill="#0ea5e9" />
      <rect x="196" y="234" width="24" height="16" fill="#10b981" />
    </g>
    <rect x="286" y="212" width="260" height="94" rx="3" fill="#111c2d" stroke="#1e293b" />
    <path d="M306 274 L350 264 L394 244 L438 234 L482 248 L526 238" fill="none" stroke="#0ea5e9" strokeWidth="2.4" />
    <path d="M306 258 L350 250 L394 252 L438 242 L482 238 L526 226" fill="none" stroke="#f59e0b" strokeWidth="2.2" />
  </svg>;
}
