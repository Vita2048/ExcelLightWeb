import { useCallback, useRef, useState, type ChangeEvent } from 'react';
import { defaultRecentShapeIds, type ShapeGalleryItem } from '../../core/shape-geometry';
import { RibbonFlyout } from '../shell/RibbonFlyout';
import { ShapesGallery } from './ShapesGallery';

export type PictureInsertMode = 'inCell' | 'overCells';

function PicturesIcon() {
  return (
    <svg className="ribbon-glyph" width={30} height={30} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="2.5" y="4" width="19" height="16" rx="1.5" fill="#18202c" stroke="#c8d0dc" strokeWidth="1.3" />
      <circle cx="16.5" cy="8.5" r="1.7" fill="#f3c14b" />
      <path d="M4 18.5 L9.5 11.5 L13.5 16 L16.2 13.2 L20 18.5 Z" fill="#1d74d8" />
    </svg>
  );
}

function PlaceInCellIcon() {
  return (
    <svg className="ribbon-glyph" width={20} height={20} viewBox="0 0 24 24" aria-hidden="true">
      <path d="M2 3 H22 V21 H2 Z M8 3 V21 M16 3 V21 M2 9 H22 M2 15 H22" fill="none" stroke="#8f98a6" strokeWidth="1.2" />
      <rect x="5" y="6" width="14" height="12" rx="1" fill="#18202c" stroke="#d4d8df" strokeWidth="1.2" />
      <circle cx="15" cy="9.5" r="1.3" fill="#f3c14b" />
      <path d="M6.2 16.8 L10 12 L13 15 L15 13 L17.8 16.8 Z" fill="#1d74d8" />
    </svg>
  );
}

function PlaceOverCellsIcon() {
  return (
    <svg className="ribbon-glyph" width={20} height={20} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="3" y="5" width="18" height="14" rx="1.5" fill="#18202c" stroke="#c8d0dc" strokeWidth="1.3" />
      <circle cx="16" cy="9" r="1.5" fill="#f3c14b" />
      <path d="M4.5 17.5 L9.5 11.5 L13 15 L15.5 12.8 L19.5 17.5 Z" fill="#1d74d8" />
    </svg>
  );
}

function ShapesIcon() {
  return (
    <svg className="ribbon-glyph" width={30} height={30} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="3" y="3" width="12" height="12" fill="#2b7be9" stroke="#8dc2ff" strokeWidth="1.2" />
      <circle cx="14.5" cy="14.5" r="6" fill="#20242c" stroke="#d4d8df" strokeWidth="1.4" />
    </svg>
  );
}

export function InsertIllustrationsRibbon({
  onSelectPictureFile,
  onSelectShapeTool,
  activeShapeToolId,
  onFocusGrid,
  disabled,
}: {
  readonly onSelectPictureFile: (file: File, mode: PictureInsertMode) => void;
  readonly onSelectShapeTool?: (item: ShapeGalleryItem) => void;
  readonly activeShapeToolId?: string;
  readonly onFocusGrid?: () => void;
  readonly disabled?: boolean;
}) {
  const inputRef = useRef<HTMLInputElement>(null);
  const shapesButtonRef = useRef<HTMLButtonElement>(null);
  const pendingModeRef = useRef<PictureInsertMode>('overCells');
  const [shapesOpen, setShapesOpen] = useState(false);
  const [recentShapeIds, setRecentShapeIds] = useState<readonly string[]>(defaultRecentShapeIds);

  function openPicker(mode: PictureInsertMode) {
    pendingModeRef.current = mode;
    inputRef.current?.click();
  }

  function handleChange(event: ChangeEvent<HTMLInputElement>) {
    const file = event.currentTarget.files?.[0];
    event.currentTarget.value = '';
    if (file) {
      onSelectPictureFile(file, pendingModeRef.current);
    } else {
      onFocusGrid?.();
    }
  }

  const handleCloseGallery = useCallback((restoreFocus = false) => {
    setShapesOpen(false);
    if (restoreFocus) {
      shapesButtonRef.current?.focus({ preventScroll: true });
    }
  }, []);

  function handlePickShape(item: ShapeGalleryItem) {
    setShapesOpen(false);
    setRecentShapeIds(prev => [item.id, ...prev.filter(id => id !== item.id)].slice(0, 17));
    onSelectShapeTool?.(item);
    onFocusGrid?.();
  }

  return (
    <fieldset disabled={disabled}>
      <legend>Illustrations</legend>
      <input
        ref={inputRef}
        type="file"
        hidden
        style={{ display: 'none' }}
        accept="image/png,image/jpeg,image/webp,image/svg+xml,.png,.jpg,.jpeg,.webp,.svg"
        aria-label="Choose picture file"
        data-testid="insert-picture-file-input"
        tabIndex={-1}
        onChange={handleChange}
      />
      <RibbonFlyout
        label="Pictures"
        iconNode={<PicturesIcon />}
        large
        items={[
          {
            label: 'Place in Cell',
            iconNode: <PlaceInCellIcon />,
            select: () => openPicker('inCell'),
          },
          {
            label: 'Place over Cells',
            iconNode: <PlaceOverCellsIcon />,
            select: () => openPicker('overCells'),
          },
        ]}
      />
      <button
        ref={shapesButtonRef}
        type="button"
        className="ribbon-command ribbon-large"
        aria-label="Shapes"
        aria-haspopup="menu"
        aria-expanded={shapesOpen}
        aria-pressed={activeShapeToolId !== undefined && activeShapeToolId !== 'textBox'}
        onClick={() => setShapesOpen(open => !open)}
      >
        <ShapesIcon />
        <span>Shapes</span>
        <span className="ribbon-chevron" aria-hidden="true" />
      </button>
      {shapesOpen && (
        <ShapesGallery
          anchorRef={shapesButtonRef}
          recentIds={recentShapeIds}
          onSelect={handlePickShape}
          onClose={handleCloseGallery}
        />
      )}
    </fieldset>
  );
}
