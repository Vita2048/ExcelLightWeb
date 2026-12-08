import { useEffect, useId, useRef, useState } from 'react';
import {
  formatEmailTarget,
  formatInternalLocation,
  isValidCellReferenceInput,
  isValidHyperlinkTarget,
  parseEmailTarget,
  splitLocationSheetAndRef,
  type CellHyperlink,
} from '../../core/hyperlink';
import type { SheetDocument, WorkbookName } from '../../core/workbook';
import { ordinalNameKey } from '../../core/workbook-validation';
import { DialogActions, ModalDialog } from '../dialogs';

export type HyperlinkTab = 'web' | 'document' | 'email';

export interface HyperlinkDialogResult {
  readonly target?: string;
  readonly location?: string;
  readonly tooltip?: string;
  readonly displayText?: string;
}

export interface HyperlinkDialogProps {
  readonly sheets: readonly SheetDocument[];
  readonly activeSheetId: string;
  readonly definedNames: readonly WorkbookName[];
  readonly initialDisplayText: string;
  readonly displayTextDisabled: boolean;
  readonly existingLink?: CellHyperlink;
  readonly onSubmit: (result: HyperlinkDialogResult) => string | void;
  readonly onRemove?: () => void;
  readonly onCancel: () => void;
}

function GlobeIcon() {
  return (
    <svg width="24" height="24" viewBox="0 0 24 24" aria-hidden="true">
      <circle cx="12" cy="12" r="9" fill="none" stroke="currentColor" strokeWidth="1.6" />
      <ellipse cx="12" cy="12" rx="4.2" ry="9" fill="none" stroke="currentColor" strokeWidth="1.5" />
      <path d="M3.5 9 H20.5 M3.5 15 H20.5 M12 3 V21" fill="none" stroke="currentColor" strokeWidth="1.4" />
    </svg>
  );
}

function DocumentIcon() {
  return (
    <svg width="24" height="24" viewBox="0 0 24 24" aria-hidden="true">
      <path d="M6 3 H14.5 L18.5 7 V21 H6 Z" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinejoin="round" />
      <path d="M14 3 V7.5 H18.5 M9 12 H15.5 M9 15.5 H15.5" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}

function EmailIcon() {
  return (
    <svg width="24" height="24" viewBox="0 0 24 24" aria-hidden="true">
      <rect x="3" y="5.5" width="18" height="13" rx="1.8" fill="none" stroke="currentColor" strokeWidth="1.6" />
      <path d="M3.8 6.5 L12 13 L20.2 6.5" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}

function TreeTwist({ expanded }: { readonly expanded: boolean }) {
  return (
    <svg width="10" height="10" viewBox="0 0 10 10" aria-hidden="true" className="hyperlink-tree-twist">
      {expanded
        ? <path d="M2 3.5 L5 7 L8 3.5 Z" fill="currentColor" />
        : <path d="M3.5 2 L7 5 L3.5 8 Z" fill="currentColor" />}
    </svg>
  );
}

export function HyperlinkDialog({
  sheets,
  activeSheetId,
  definedNames,
  initialDisplayText,
  displayTextDisabled,
  existingLink,
  onSubmit,
  onRemove,
  onCancel,
}: HyperlinkDialogProps) {
  const titleId = useId();
  const displayInputId = useId();
  const addressInputId = useId();
  const cellRefInputId = useId();
  const emailInputId = useId();
  const subjectInputId = useId();
  const screenTipInputId = useId();

  const validDefinedNames = definedNames.filter(n => !n.isTable && !n.area.invalid);
  const activeSheet = sheets.find(s => s.id === activeSheetId) ?? sheets[0]!;

  const initialEmail = existingLink?.target ? parseEmailTarget(existingLink.target) : undefined;
  const initialTab: HyperlinkTab = initialEmail
    ? 'email'
    : existingLink?.location && !existingLink.target
      ? 'document'
      : 'web';

  const initialLocationState = (() => {
    if (!existingLink?.location) {
      return { sheetName: activeSheet.name, ref: 'A1', definedName: undefined as string | undefined };
    }
    const loc = existingLink.location.trim();
    if (!loc.includes('!')) {
      const matchedName = validDefinedNames.find(n => ordinalNameKey(n.name) === ordinalNameKey(loc));
      if (matchedName) {
        return { sheetName: activeSheet.name, ref: 'A1', definedName: matchedName.name };
      }
    }
    const split = splitLocationSheetAndRef(loc);
    if (split) {
      const matchedSheet = split.sheetName
        ? sheets.find(s => ordinalNameKey(s.name) === ordinalNameKey(split.sheetName!))
        : activeSheet;
      return {
        sheetName: matchedSheet?.name ?? split.sheetName ?? activeSheet.name,
        ref: split.ref || 'A1',
        definedName: undefined as string | undefined,
      };
    }
    return { sheetName: activeSheet.name, ref: 'A1', definedName: undefined as string | undefined };
  })();

  const existingDefaultText = existingLink ? (existingLink.target ?? existingLink.location ?? '') : undefined;
  const initialDisplayTextAuto = !displayTextDisabled && (
    initialDisplayText === '' ||
    (existingDefaultText !== undefined && initialDisplayText === existingDefaultText)
  );

  const [tab, setTab] = useState<HyperlinkTab>(initialTab);
  const [displayText, setDisplayText] = useState(displayTextDisabled ? '' : initialDisplayText);
  const [displayTextAuto, setDisplayTextAuto] = useState(initialDisplayTextAuto);
  const [tooltip, setTooltip] = useState(existingLink?.tooltip ?? '');
  const [address, setAddress] = useState(initialTab === 'web' ? (existingLink?.target ?? '') : '');
  const [cellRef, setCellRef] = useState(initialLocationState.ref);
  const [selectedSheetName, setSelectedSheetName] = useState(initialLocationState.sheetName);
  const [selectedDefinedName, setSelectedDefinedName] = useState<string | undefined>(initialLocationState.definedName);
  const [cellRefExpanded, setCellRefExpanded] = useState(true);
  const [namesExpanded, setNamesExpanded] = useState(validDefinedNames.length > 0);
  const [email, setEmail] = useState(initialEmail?.email ?? '');
  const [subject, setSubject] = useState(initialEmail?.subject ?? '');
  const [error, setError] = useState<string | undefined>(undefined);

  const [screenTipOpen, setScreenTipOpen] = useState(false);
  const [screenTipDraft, setScreenTipDraft] = useState(tooltip);

  const addressRef = useRef<HTMLInputElement>(null);
  const cellRefInputRef = useRef<HTMLInputElement>(null);
  const emailRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (screenTipOpen) return;
    if (tab === 'web') addressRef.current?.focus();
    else if (tab === 'document') {
      if (!selectedDefinedName) cellRefInputRef.current?.focus();
    } else {
      emailRef.current?.focus();
    }
  }, [tab, screenTipOpen]);

  function computeDefaultDisplayText(
    activeTab: HyperlinkTab,
    addr: string,
    sheetName: string,
    ref: string,
    defName: string | undefined,
    mail: string,
    subj: string,
  ): string {
    if (activeTab === 'web') return addr.trim();
    if (activeTab === 'document') {
      if (defName) return defName;
      const trimmedRef = ref.trim();
      return trimmedRef ? formatInternalLocation(sheetName, trimmedRef) : '';
    }
    const trimmedMail = mail.trim();
    return trimmedMail ? (formatEmailTarget(trimmedMail, subj) ?? trimmedMail) : '';
  }

  function handleTabChange(next: HyperlinkTab) {
    setTab(next);
    setError(undefined);
    if (!displayTextDisabled && displayTextAuto) {
      setDisplayText(computeDefaultDisplayText(next, address, selectedSheetName, cellRef, selectedDefinedName, email, subject));
    }
  }

  function handleConfirm() {
    setError(undefined);
    const trimmedTooltip = tooltip.trim();
    const displayArg = displayTextDisabled ? undefined : displayText;

    if (tab === 'web') {
      const trimmedAddress = address.trim();
      if (!trimmedAddress) {
        setError('Enter a web address starting with http:// or https://.');
        return;
      }
      if (!/^https?:\/\//iu.test(trimmedAddress) || !isValidHyperlinkTarget(trimmedAddress)) {
        setError('Enter a valid web address starting with http:// or https://.');
        return;
      }
      const message = onSubmit({
        target: trimmedAddress,
        ...(trimmedTooltip ? { tooltip: trimmedTooltip } : {}),
        ...(displayArg !== undefined ? { displayText: displayArg } : {}),
      });
      if (message) setError(message);
      return;
    }

    if (tab === 'document') {
      if (selectedDefinedName) {
        const message = onSubmit({
          location: selectedDefinedName,
          ...(trimmedTooltip ? { tooltip: trimmedTooltip } : {}),
          ...(displayArg !== undefined ? { displayText: displayArg } : {}),
        });
        if (message) setError(message);
        return;
      }
      const trimmedRef = cellRef.trim();
      if (!trimmedRef || !isValidCellReferenceInput(trimmedRef)) {
        setError('Enter a valid cell or range reference such as A1 or B2:D10.');
        return;
      }
      const location = formatInternalLocation(selectedSheetName, trimmedRef);
      const message = onSubmit({
        location,
        ...(trimmedTooltip ? { tooltip: trimmedTooltip } : {}),
        ...(displayArg !== undefined ? { displayText: displayArg } : {}),
      });
      if (message) setError(message);
      return;
    }

    const trimmedEmail = email.trim();
    if (!trimmedEmail) {
      setError('Enter an e-mail address.');
      return;
    }
    const mailto = formatEmailTarget(trimmedEmail, subject);
    if (!mailto || !isValidHyperlinkTarget(mailto)) {
      setError('Enter a valid e-mail address.');
      return;
    }
    const message = onSubmit({
      target: mailto,
      ...(trimmedTooltip ? { tooltip: trimmedTooltip } : {}),
      ...(displayArg !== undefined ? { displayText: displayArg } : {}),
    });
    if (message) setError(message);
  }

  const title = existingLink ? 'Edit Hyperlink' : 'Insert Hyperlink';

  return (
    <>
      <ModalDialog
        title={title}
        titleId={titleId}
        size="lg"
        className="hyperlink-dialog"
        suspended={screenTipOpen}
        onSubmit={event => {
          event.preventDefault();
          handleConfirm();
        }}
        onCancel={onCancel}
        footer={
          <DialogActions
            confirmLabel="OK"
            onCancel={onCancel}
            leftSlot={existingLink && onRemove ? (
              <button type="button" className="hyperlink-remove-btn" onClick={onRemove}>
                Remove Link
              </button>
            ) : undefined}
          />
        }
      >
        <div className="hyperlink-top-row">
          <label htmlFor={displayInputId}>Text to display:</label>
          <input
            id={displayInputId}
            type="text"
            value={displayTextDisabled ? '' : displayText}
            placeholder={displayTextDisabled ? '<<Selection in Document>>' : undefined}
            disabled={displayTextDisabled}
            onChange={event => {
              const nextValue = event.currentTarget.value;
              setDisplayText(nextValue);
              setDisplayTextAuto(nextValue === '');
            }}
          />
          <button
            type="button"
            className="hyperlink-screentip-btn"
            onClick={() => {
              setScreenTipDraft(tooltip);
              setScreenTipOpen(true);
            }}
          >
            ScreenTip...
          </button>
        </div>

        <div className="hyperlink-main">
          <div className="hyperlink-nav-col">
            <span className="hyperlink-section-label" id={`${titleId}-link-to`}>Link to:</span>
            <div className="hyperlink-link-to" role="tablist" aria-labelledby={`${titleId}-link-to`} aria-orientation="vertical">
              <button
                type="button"
                role="tab"
                aria-selected={tab === 'web'}
                className={tab === 'web' ? 'active' : undefined}
                onClick={() => handleTabChange('web')}
              >
                <GlobeIcon />
                <span>Existing File or Web Page</span>
              </button>
              <button
                type="button"
                role="tab"
                aria-selected={tab === 'document'}
                className={tab === 'document' ? 'active' : undefined}
                onClick={() => handleTabChange('document')}
              >
                <DocumentIcon />
                <span>Place in This Document</span>
              </button>
              <button
                type="button"
                role="tab"
                aria-selected={tab === 'email'}
                className={tab === 'email' ? 'active' : undefined}
                onClick={() => handleTabChange('email')}
              >
                <EmailIcon />
                <span>E-mail Address</span>
              </button>
            </div>
          </div>

          <div className="hyperlink-pane" role="tabpanel">
            {tab === 'web' && (
              <div className="hyperlink-pane-fields">
                <label htmlFor={addressInputId}>Address:</label>
                <input
                  id={addressInputId}
                  ref={addressRef}
                  type="url"
                  placeholder="https://"
                  value={address}
                  onChange={event => {
                    const nextAddress = event.currentTarget.value;
                    setAddress(nextAddress);
                    if (!displayTextDisabled && displayTextAuto) {
                      setDisplayText(computeDefaultDisplayText('web', nextAddress, selectedSheetName, cellRef, selectedDefinedName, email, subject));
                    }
                    if (error) setError(undefined);
                  }}
                />
                <p className="hyperlink-help-text">
                  Type a web address such as https://example.com. Addresses without http or https cannot be opened from the browser.
                </p>
              </div>
            )}

            {tab === 'document' && (
              <div className="hyperlink-pane-fields">
                <label htmlFor={cellRefInputId}>Type the cell reference:</label>
                <input
                  id={cellRefInputId}
                  ref={cellRefInputRef}
                  type="text"
                  value={cellRef}
                  disabled={Boolean(selectedDefinedName)}
                  onChange={event => {
                    const nextRef = event.currentTarget.value;
                    setCellRef(nextRef);
                    if (!displayTextDisabled && displayTextAuto) {
                      setDisplayText(computeDefaultDisplayText('document', address, selectedSheetName, nextRef, selectedDefinedName, email, subject));
                    }
                    if (error) setError(undefined);
                  }}
                />
                <span className="hyperlink-section-label">Or select a place in this document:</span>
                <div className="hyperlink-tree" role="tree" aria-label="Or select a place in this document">
                  <div
                    role="treeitem"
                    aria-expanded={cellRefExpanded}
                    aria-selected={false}
                    className="hyperlink-tree-group"
                  >
                    <button
                      type="button"
                      className="hyperlink-tree-row hyperlink-tree-root"
                      onClick={() => setCellRefExpanded(prev => !prev)}
                    >
                      <TreeTwist expanded={cellRefExpanded} />
                      <span>Cell Reference</span>
                    </button>
                    {cellRefExpanded && (
                      <div role="group" className="hyperlink-tree-children">
                        {sheets.map(sheet => {
                          const isSelected = !selectedDefinedName && ordinalNameKey(selectedSheetName) === ordinalNameKey(sheet.name);
                          return (
                            <button
                              key={sheet.id}
                              type="button"
                              role="treeitem"
                              aria-selected={isSelected}
                              className={`hyperlink-tree-row hyperlink-tree-leaf${isSelected ? ' selected' : ''}`}
                              onClick={() => {
                                setSelectedDefinedName(undefined);
                                setSelectedSheetName(sheet.name);
                                if (!displayTextDisabled && displayTextAuto) {
                                  setDisplayText(computeDefaultDisplayText('document', address, sheet.name, cellRef, undefined, email, subject));
                                }
                                if (error) setError(undefined);
                              }}
                            >
                              {sheet.name}
                            </button>
                          );
                        })}
                      </div>
                    )}
                  </div>

                  <div
                    role="treeitem"
                    aria-expanded={namesExpanded}
                    aria-selected={false}
                    className="hyperlink-tree-group"
                  >
                    <button
                      type="button"
                      className="hyperlink-tree-row hyperlink-tree-root"
                      onClick={() => setNamesExpanded(prev => !prev)}
                    >
                      <TreeTwist expanded={namesExpanded} />
                      <span>Defined Names</span>
                    </button>
                    {namesExpanded && validDefinedNames.length > 0 && (
                      <div role="group" className="hyperlink-tree-children">
                        {validDefinedNames.map(entry => {
                          const isSelected = selectedDefinedName !== undefined &&
                            ordinalNameKey(selectedDefinedName) === ordinalNameKey(entry.name);
                          return (
                            <button
                              key={entry.id}
                              type="button"
                              role="treeitem"
                              aria-selected={isSelected}
                              className={`hyperlink-tree-row hyperlink-tree-leaf${isSelected ? ' selected' : ''}`}
                              onClick={() => {
                                setSelectedDefinedName(entry.name);
                                if (!displayTextDisabled && displayTextAuto) {
                                  setDisplayText(computeDefaultDisplayText('document', address, selectedSheetName, cellRef, entry.name, email, subject));
                                }
                                if (error) setError(undefined);
                              }}
                            >
                              {entry.name}
                            </button>
                          );
                        })}
                      </div>
                    )}
                  </div>
                </div>
              </div>
            )}

            {tab === 'email' && (
              <div className="hyperlink-pane-fields">
                <label htmlFor={emailInputId}>E-mail address:</label>
                <input
                  id={emailInputId}
                  ref={emailRef}
                  type="email"
                  placeholder="someone@example.com"
                  value={email}
                  onChange={event => {
                    const nextEmail = event.currentTarget.value;
                    setEmail(nextEmail);
                    if (!displayTextDisabled && displayTextAuto) {
                      setDisplayText(computeDefaultDisplayText('email', address, selectedSheetName, cellRef, selectedDefinedName, nextEmail, subject));
                    }
                    if (error) setError(undefined);
                  }}
                />
                <label htmlFor={subjectInputId}>Subject:</label>
                <input
                  id={subjectInputId}
                  type="text"
                  value={subject}
                  onChange={event => {
                    const nextSubject = event.currentTarget.value;
                    setSubject(nextSubject);
                    if (!displayTextDisabled && displayTextAuto) {
                      setDisplayText(computeDefaultDisplayText('email', address, selectedSheetName, cellRef, selectedDefinedName, email, nextSubject));
                    }
                  }}
                />
              </div>
            )}

            {error && <p className="hyperlink-error" role="alert">{error}</p>}
          </div>
        </div>
      </ModalDialog>

      {screenTipOpen && (
        <ModalDialog
          title="Set Hyperlink ScreenTip"
          size="sm"
          className="hyperlink-screentip-dialog"
          onSubmit={event => {
            event.preventDefault();
            setTooltip(screenTipDraft.trim());
            setScreenTipOpen(false);
          }}
          onCancel={() => setScreenTipOpen(false)}
          footer={<DialogActions confirmLabel="OK" onCancel={() => setScreenTipOpen(false)} />}
        >
          <div className="hyperlink-screentip-body">
            <label htmlFor={screenTipInputId}>ScreenTip text:</label>
            <input
              id={screenTipInputId}
              type="text"
              maxLength={255}
              autoFocus
              value={screenTipDraft}
              onChange={event => setScreenTipDraft(event.currentTarget.value)}
            />
          </div>
        </ModalDialog>
      )}
    </>
  );
}

export function OpenHyperlinkDialog({
  target,
  onConfirm,
  onCancel,
}: {
  readonly target: string;
  readonly onConfirm: () => void;
  readonly onCancel: () => void;
}) {
  const isMail = target.toLowerCase().startsWith('mailto:');
  return (
    <ModalDialog
      title="Open Hyperlink"
      size="md"
      className="open-hyperlink-dialog"
      onSubmit={event => {
        event.preventDefault();
        onConfirm();
      }}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="Open Link" onCancel={onCancel} />}
    >
      <p className="open-hyperlink-warning">
        {isMail
          ? 'Do you want to open your mail application for this address?'
          : 'Do you want to open this external web address in a new browser tab?'}
      </p>
      <div className="open-hyperlink-target" role="region" aria-label="Hyperlink destination">
        {target}
      </div>
    </ModalDialog>
  );
}
