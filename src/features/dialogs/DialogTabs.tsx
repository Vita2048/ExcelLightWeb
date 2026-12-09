import { useId, type KeyboardEvent } from 'react';

export interface DialogTabItem<T extends string = string> {
  readonly id: T;
  readonly label: string;
  readonly controls?: string;
  readonly tabId?: string;
  readonly disabled?: boolean;
  readonly title?: string;
}

export interface DialogTabsProps<T extends string = string> {
  readonly tabs: readonly DialogTabItem<T>[];
  readonly activeTab: T;
  readonly ariaLabel: string;
  readonly inline?: boolean;
  readonly className?: string;
  readonly onSelect: (tab: T) => void;
}

/** Accessible tab strip with ArrowLeft/ArrowRight/Home/End keyboard navigation for modal dialogs. */
export function DialogTabs<T extends string = string>({
  tabs,
  activeTab,
  ariaLabel,
  inline = false,
  className,
  onSelect,
}: DialogTabsProps<T>) {
  const baseId = useId();
  const enabledTabs = tabs.filter(item => !item.disabled);
  const classes = [
    'el-dialog-tabs',
    inline ? 'el-dialog-tabs-inline' : '',
    className ?? '',
  ].filter(Boolean).join(' ');

  function tabElementId(item: DialogTabItem<T>) {
    return item.tabId ?? `${baseId}-${item.id}`;
  }

  function handleKeyDown(event: KeyboardEvent<HTMLButtonElement>, item: DialogTabItem<T>) {
    if (enabledTabs.length <= 1) return;
    const index = enabledTabs.findIndex(entry => entry.id === item.id);
    if (index < 0) return;
    const last = enabledTabs.length - 1;
    const nextIndex =
      event.key === 'ArrowLeft' ? (index + last) % enabledTabs.length :
      event.key === 'ArrowRight' ? (index + 1) % enabledTabs.length :
      event.key === 'Home' ? 0 :
      event.key === 'End' ? last :
      -1;
    if (nextIndex < 0) return;
    event.preventDefault();
    const nextItem = enabledTabs[nextIndex]!;
    onSelect(nextItem.id);
    document.getElementById(tabElementId(nextItem))?.focus();
  }

  return (
    <div className={classes} role="tablist" aria-label={ariaLabel}>
      {tabs.map(item => {
        const selected = !item.disabled && activeTab === item.id;
        return (
          <button
            key={item.id}
            type="button"
            role="tab"
            id={tabElementId(item)}
            aria-selected={selected}
            aria-controls={item.disabled ? undefined : item.controls}
            tabIndex={selected ? 0 : -1}
            disabled={item.disabled}
            title={item.title}
            onClick={() => {
              if (!item.disabled) onSelect(item.id);
            }}
            onKeyDown={event => handleKeyDown(event, item)}
          >
            {item.label}
          </button>
        );
      })}
    </div>
  );
}
