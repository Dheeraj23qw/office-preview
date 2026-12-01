# Technical Comparison

## Format Engine Choices

| Format | Chosen Engine | Alternatives Considered | Rationale |
|---|---|---|---|
| **DOCX** | `docx-preview` (`^0.4.1`) | `mammoth` (HTML semantic export), server LibreOffice PDF | `docx-preview` preserves page-like sections, tables, headers/footers, inline images, and styling directly in browser DOM (`21.63 kB` gzipped lazy chunk). `mammoth` drops layout/pagination fidelity. |
| **PPTX** | `@aiden0z/pptx-renderer` (`^1.4.0`) | `pptxtojson` + custom canvas/SVG renderer, server LibreOffice PDF | Built-in slide scaling, shapes, ECharts-based charts, `externalMedia: 'block'`, `RECOMMENDED_ZIP_LIMITS`, and lazy slide/thumbnail rendering (`362.07 kB` gzipped lazy chunk). |
| **XLSX** | Custom streaming Web Worker (`fflate` + `numfmt`) + `SheetGrid.tsx` | SheetJS CE `sheet_to_html`, ExcelJS, Handsontable | `sheet_to_html` creates millions of DOM nodes on large sheets and freezes the main thread. Our streaming worker + virtualized grid renders 300k-row (3M-cell) sheets with ~220–420 visible `.xg-cell` DOM nodes and 100.0% value parity vs SheetJS CE across all 14 non-large test workbooks. |

## Client-Side vs. Server-Side Trade-Off

- **Chosen (Client-Side)**: Zero backend infrastructure, zero document exfiltration risk (`Local only`), instant local file opening, ~81.80 kB gzipped initial shell.
- **Trade-Off**: Fidelity is bounded by browser HTML/SVG/CSS engines (no DOCX ChartEx/WMF/EMF rendering, no XLSX client-side formula evaluation when cached `<v>` is missing, no XLSX chart rendering beyond structured placeholders).
