import { useRef, useState, type DragEvent } from 'react';
import { LIMITS } from '../config.ts';
import { ACCEPTED_EXTENSIONS, OOXML_MIME, formatBytes } from '../core/detect.ts';
import { FileBadge, IconShield, IconUpload } from './Icons.tsx';

const ACCEPT = [...Object.values(ACCEPTED_EXTENSIONS), ...Object.values(OOXML_MIME)].join(',');

export function UploadZone({ onFile }: { onFile: (file: File) => void }) {
  const input = useRef<HTMLInputElement>(null);
  const [over, setOver] = useState(false);
  const [multi, setMulti] = useState(false);

  const take = (files: FileList | null) => {
    if (!files || files.length === 0) return;
    setMulti(files.length > 1);
    onFile(files[0]);
  };
  const onDrop = (e: DragEvent) => {
    e.preventDefault();
    setOver(false);
    take(e.dataTransfer.files);
  };

  return (
    <div className="upload-wrap">
      <div
        className={`dropzone${over ? ' over' : ''}`}
        onDragOver={(e) => { e.preventDefault(); e.dataTransfer.dropEffect = 'copy'; setOver(true); }}
        onDragLeave={(e) => { if (e.currentTarget === e.target) setOver(false); }}
        onDrop={onDrop}
        onClick={() => input.current?.click()}
        onKeyDown={(e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); input.current?.click(); } }}
        role="button"
        tabIndex={0}
        aria-label="Upload an Office document: drop a file here or press Enter to browse"
        data-testid="dropzone"
      >
        <div className="drop-icon"><IconUpload size={30} /></div>
        <h2>Drop a document to preview</h2>
        <p>
          or <span className="link">browse your files</span>
        </p>
        <div className="formats">
          <span><FileBadge kind="docx" /> Word .docx</span>
          <span><FileBadge kind="pptx" /> PowerPoint .pptx</span>
          <span><FileBadge kind="xlsx" /> Excel .xlsx</span>
        </div>
        <small className="muted">Up to {formatBytes(LIMITS.maxFileBytes)} · macro-enabled and legacy formats are rejected</small>
        <input
          ref={input}
          type="file"
          accept={ACCEPT}
          hidden
          data-testid="file-input"
          onChange={(e) => { take(e.target.files); e.target.value = ''; }}
        />
      </div>
      {multi && <p className="muted center">Only the first file was opened. This viewer shows one document at a time.</p>}
      <p className="privacy">
        <IconShield size={14} /> Documents are processed entirely in your browser. Nothing is uploaded, and macros and scripts are never executed.
      </p>
    </div>
  );
}
