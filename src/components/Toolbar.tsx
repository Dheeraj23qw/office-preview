import type { ReactNode } from 'react';
import type { ZoomApi } from '../hooks/useZoom.ts';
import { ZOOM } from '../config.ts';
import { IconMinus, IconPlus } from './Icons.tsx';

export function Toolbar({ children, label }: { children: ReactNode; label: string }) {
  return (
    <div className="toolbar" role="toolbar" aria-label={label}>
      {children}
    </div>
  );
}

export function ToolbarGroup({ children }: { children: ReactNode }) {
  return <div className="toolbar-group">{children}</div>;
}

export function ToolButton(props: { label: string; onClick: () => void; disabled?: boolean; active?: boolean; children: ReactNode; testId?: string }) {
  return (
    <button type="button" className={`tool-btn${props.active ? ' active' : ''}`} onClick={props.onClick} disabled={props.disabled} title={props.label} aria-label={props.label} data-testid={props.testId}>
      {props.children}
    </button>
  );
}

export function ZoomControls({ api, extra }: { api: ZoomApi; extra?: ReactNode }) {
  return (
    <ToolbarGroup>
      <ToolButton label="Zoom out" onClick={api.zoomOut} disabled={api.zoom <= ZOOM.min} testId="zoom-out">
        <IconMinus />
      </ToolButton>
      <button type="button" className="zoom-value" onClick={api.reset} title="Reset zoom to 100%" data-testid="zoom-value">
        {Math.round(api.zoom * 100)}%
      </button>
      <ToolButton label="Zoom in" onClick={api.zoomIn} disabled={api.zoom >= ZOOM.max} testId="zoom-in">
        <IconPlus />
      </ToolButton>
      {extra}
    </ToolbarGroup>
  );
}
