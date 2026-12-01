# Known Technical Limitations

1. **Client-Side Only**: Rendering fidelity is determined by browser HTML/SVG/CSS engines rather than a server-side LibreOffice or Microsoft Office rendering pipeline.
2. **Size & Resource Caps**:
   - Maximum file size: `50 MB` (`LIMITS.maxFileBytes`).
   - Maximum cells per worksheet: `6,000,000` (`LIMITS.maxCellsPerSheet`).
   - Maximum ZIP entries: `10,000`; maximum uncompressed package total: `250 MB`; render timeout: `90s`.
   - IndexedDB local reopen cache skips storing file blobs larger than `25 MB` (metadata is still recorded and marked `Unavailable` for reopen).
3. **DOCX (`docx-preview`)**:
   - No automatic text-reflow pagination; pagination follows explicit page breaks and Word-saved `<w:lastRenderedPageBreak/>`.
   - Embedded DOCX charts (`<c:chart>` / ChartEx) and legacy vector images (`.wmf`, `.emf`, `.pict`) are not rendered.
   - Extreme table nesting (e.g. `real-world/deep-table-cell.docx` with 5,000 nested `<w:tbl>` elements) hits JS call-stack recursion limits and is caught cleanly as `RENDER_FAILED`.
   - `altChunk` HTML is intentionally disabled (`renderAltChunks: false`).
4. **PPTX (`@aiden0z/pptx-renderer`)**:
   - Animations, transitions, audio, and video are not played; `pdfjs: false` disables EMF-to-PDF fallback.
   - Built-in PowerPoint table theme fills have limited fidelity (`table-with-theme.pptx`).
   - On narrow mobile viewports (`375x812`), PPTX fit-mode scaling may clip right-hand slide content when the stage container is narrower than the unscaled slide wrapper.
5. **XLSX (Custom Worker + `SheetGrid`)**:
   - Charts render as structured dashed placeholders (type + title) rather than live chart canvases.
   - Drawing shapes (`sp`/`grpSp`) and conditional formatting rules (data bars, color scales, icon sets) are not rendered.
   - Formulas without cached `<v>` values display raw `=FORMULA` text rather than evaluating Excel functions client-side.
   - Legacy binary `.xls`, `.xlsb`, and macro-enabled `.xlsm` files are rejected.
