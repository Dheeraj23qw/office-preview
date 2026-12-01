import { useEffect, useState } from 'react';
import type { ValidatedDocument } from '../core/types.ts';
import { FileBadge, IconClose, IconPlus } from './Icons.tsx';

export interface DocumentTab {
  id: string;
  doc: ValidatedDocument;
}

interface Props {
  tabs: DocumentTab[];
  activeId: string | null;
  onSelect: (id: string) => void;
  onClose: (id: string) => void;
  onCloseOthers: (id: string) => void;
  onCloseAll: () => void;
  onNewTab: () => void;
}

export function TabBar({ tabs, activeId, onSelect, onClose, onCloseOthers, onCloseAll, onNewTab }: Props) {
  const [menu, setMenu] = useState<{ tabId: string; x: number; y: number } | null>(null);

  useEffect(() => {
    if (!menu) return;
    const closeMenu = () => setMenu(null);
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setMenu(null);
    };
    window.addEventListener('click', closeMenu);
    window.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('click', closeMenu);
      window.removeEventListener('keydown', onKey);
    };
  }, [menu]);

  if (tabs.length === 0) return null;

  return (
    <div className="tab-bar" data-testid="tab-bar">
      <div className="tab-strip" role="tablist" aria-label="Open documents">
        {tabs.map((tab) => {
          const active = tab.id === activeId;
          return (
            <div
              key={tab.id}
              className={`doc-tab${active ? ' active' : ''}`}
              role="tab"
              aria-selected={active}
              data-testid={`doc-tab-${tab.id}`}
              onClick={() => onSelect(tab.id)}
              onContextMenu={(e) => {
                e.preventDefault();
                setMenu({ tabId: tab.id, x: e.clientX, y: e.clientY });
              }}
              title={`${tab.doc.file.name} (right-click for tab actions)`}
            >
              <FileBadge kind={tab.doc.kind} />
              <span className="doc-tab-name">{tab.doc.file.name}</span>
              <button
                type="button"
                className="doc-tab-close"
                aria-label={`Close ${tab.doc.file.name}`}
                data-testid={`close-tab-${tab.id}`}
                onClick={(e) => {
                  e.stopPropagation();
                  onClose(tab.id);
                }}
              >
                <IconClose size={13} />
              </button>
            </div>
          );
        })}
        <button
          type="button"
          className={`doc-tab-new${activeId === null ? ' active' : ''}`}
          onClick={onNewTab}
          title="Open another document"
          aria-label="Open another document"
          data-testid="new-tab-btn"
        >
          <IconPlus size={15} />
        </button>
      </div>
      {tabs.length > 1 && (
        <button type="button" className="tab-bar-clear" onClick={onCloseAll} data-testid="close-all-tabs">
          Close all
        </button>
      )}
      {menu && (
        <div
          className="tab-context-menu"
          style={{ left: menu.x, top: menu.y }}
          role="menu"
          data-testid="tab-context-menu"
          onClick={(e) => e.stopPropagation()}
        >
          <button
            type="button"
            role="menuitem"
            data-testid="menu-close-tab"
            onClick={() => {
              onClose(menu.tabId);
              setMenu(null);
            }}
          >
            Close tab
          </button>
          <button
            type="button"
            role="menuitem"
            disabled={tabs.length <= 1}
            data-testid="menu-close-others"
            onClick={() => {
              onCloseOthers(menu.tabId);
              setMenu(null);
            }}
          >
            Close other tabs
          </button>
          <button
            type="button"
            role="menuitem"
            data-testid="menu-close-all"
            onClick={() => {
              onCloseAll();
              setMenu(null);
            }}
          >
            Close all tabs
          </button>
        </div>
      )}
    </div>
  );
}
