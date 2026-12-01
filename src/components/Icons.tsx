/** Small inline icon set (no icon-font dependency). */
type P = { size?: number };
const base = (size = 16) => ({ width: size, height: size, viewBox: '0 0 24 24', fill: 'none', stroke: 'currentColor', strokeWidth: 2, strokeLinecap: 'round' as const, strokeLinejoin: 'round' as const, 'aria-hidden': true });

export const IconPlus = ({ size }: P) => <svg {...base(size)}><path d="M12 5v14M5 12h14" /></svg>;
export const IconMinus = ({ size }: P) => <svg {...base(size)}><path d="M5 12h14" /></svg>;
export const IconLeft = ({ size }: P) => <svg {...base(size)}><path d="m15 18-6-6 6-6" /></svg>;
export const IconRight = ({ size }: P) => <svg {...base(size)}><path d="m9 18 6-6-6-6" /></svg>;
export const IconClose = ({ size }: P) => <svg {...base(size)}><path d="M18 6 6 18M6 6l12 12" /></svg>;
export const IconExpand = ({ size }: P) => <svg {...base(size)}><path d="M8 3H5a2 2 0 0 0-2 2v3M21 8V5a2 2 0 0 0-2-2h-3M3 16v3a2 2 0 0 0 2 2h3M16 21h3a2 2 0 0 0 2-2v-3" /></svg>;
export const IconShrink = ({ size }: P) => <svg {...base(size)}><path d="M8 3v3a2 2 0 0 1-2 2H3M21 8h-3a2 2 0 0 1-2-2V3M3 16h3a2 2 0 0 1 2 2v3M16 21v-3a2 2 0 0 1 2-2h3" /></svg>;
export const IconUpload = ({ size }: P) => <svg {...base(size)}><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4M17 8l-5-5-5 5M12 3v12" /></svg>;
export const IconAlert = ({ size }: P) => <svg {...base(size)}><path d="M10.3 3.9 1.8 18a2 2 0 0 0 1.7 3h17a2 2 0 0 0 1.7-3L13.7 3.9a2 2 0 0 0-3.4 0zM12 9v4M12 17h.01" /></svg>;
export const IconShield = ({ size }: P) => <svg {...base(size)}><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z" /></svg>;
export const IconFit = ({ size }: P) => <svg {...base(size)}><path d="M21 3 14 10M3 21l7-7M14 3h7v7M10 21H3v-7" /></svg>;
export const IconThumbs = ({ size }: P) => <svg {...base(size)}><rect x="3" y="3" width="7" height="7" rx="1" /><rect x="14" y="3" width="7" height="7" rx="1" /><rect x="3" y="14" width="7" height="7" rx="1" /><rect x="14" y="14" width="7" height="7" rx="1" /></svg>;

export function FileBadge({ kind }: { kind: 'docx' | 'pptx' | 'xlsx' }) {
  const label = { docx: 'W', pptx: 'P', xlsx: 'X' }[kind];
  return <span className={`file-badge ${kind}`} aria-hidden>{label}</span>;
}
