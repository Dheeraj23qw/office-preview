# Final POC Audit — Office Document Preview (React + TypeScript)

**Audit Date:** 2026-12-01  
**Workspace:** `C:\Users\rahul\office-preview-poc`  
**Audit Scope:** Complete, evidence-based audit of the existing implementation (audit-only; no application source files in `src/` were modified).  
**Note on test file state:** When this audit session began, `npm run test:detect` referenced `tests/detect.test.ts`, which did not exist on disk. `tests/detect.test.ts` was created earlier in the session (prior to the audit-only freeze) to execute `npm run test:detect`; all application code (`src/`), build config, E2E scripts, and sample corpora remain unmodified from handover.

---

## 1. Executive Summary

The existing Office Document Preview POC is a substantial, well-structured React 19 + TypeScript + Vite 8 application that renders **DOCX**, **PPTX**, and **XLSX** files entirely client-side with zero server upload:

- **DOCX** is rendered lazily via `docx-preview` (`0.4.1`) with `renderAltChunks: false` and post-render DOM sanitization (`src/core/sanitize.ts`).
- **PPTX** is rendered lazily via `@aiden0z/pptx-renderer` (`1.4.0`) with `externalMedia: 'block'`, `zipLimits: RECOMMENDED_ZIP_LIMITS`, `pdfjs: false`, lazy slide/media loading, and IntersectionObserver-virtualized slide thumbnails.
- **XLSX** is parsed inside a dedicated Web Worker (`src/viewers/xlsx/xlsx.worker.ts`) using a custom streaming OOXML/ZIP reader (`fflate` + `numfmt`) into columnar typed arrays and rendered in a virtualized HTML grid (`src/viewers/xlsx/SheetGrid.tsx`).
- **Security & Pre-render Validation** (`src/core/detect.ts`, `src/core/sanitize.ts`, `vite.config.ts`) enforces file size, extension, MIME, magic bytes, ZIP central-directory limits, macro/legacy rejection, production CSP (`script-src 'self'`, `frame-src 'none'`, `object-src 'none'`), and DOM sanitization.

**Key Verification Findings:**
- Production build (`tsc -b && vite build`) passes cleanly; initial entry bundle is **246.76 kB raw / 78.90 kB gzipped** (`index-D_GnqO0-.js`) + **12.70 kB raw / 3.32 kB gzipped** CSS (`index-FmUJW3Zj.css`).
- Parser tests (`npm run test:parser`) pass **16/16** with **100.0% cell value agreement** against SheetJS CE across all 12 valid non-large `.xlsx` samples (43,491/43,491 cells compared) plus fuzz/zip-bomb safety tests.
- Full Playwright E2E suite in Microsoft Edge (`npm run test:e2e`, 54 samples across `samples/generated/`, `samples/real-world/`, and `samples/invalid/`) achieved **53/54 passing**, **0 page errors**, **0 external network requests**, and **0 script executions** (including `security-altchunk.docx`, `security-injection.docx`, `security-injection.pptx`, and `zip-bomb.xlsx`).
- The single E2E failure is `real-world/deep-table-cell.docx`, an Apache POI stress/fuzzer file containing **5,000 nested `<w:tbl>` elements** that overflows the JS call stack in `docx-preview` and fails gracefully with `RENDER_FAILED` (no tab crash or unhandled exception).
- Visual screenshot inspection and code audit uncovered several real bugs, unverified paths, and hardening gaps:
  1. **XLSX text-spill CSS bug**: left-aligned text in `SheetGrid.tsx` fails to spill into empty adjacent cells because `.xg-cell` uses `display: flex` and its child `<span>` lacks `flexShrink: 0` (verified in `generated__xlsx-formatted-multisheet.xlsx.png` cell `F6` and `generated__xlsx-large-300k-rows.xlsx.png` column `J`).
  2. **DOCX `styles` container & live-DOM race**: `DocxViewer.tsx` appends `styles` and `body` to the live DOM before `renderAsync` and only runs `sanitizeRenderedDom` on `body` (not `styles`).
  3. **ZIP-bomb header spoofing & ZIP64 fallback gaps**: `detect.ts` trusts header-declared `f.originalSize` for non-`[Content_Types].xml` entries (leaving `docx-preview`/JSZip unprotected against spoofed-size DEFLATE bombs), and `ZipReader` (`src/viewers/xlsx/parser/zip.ts`) calls `unzipSync(b)` without limits on the ZIP64 fallback path.
  4. **Prototype-key lookups on plain objects**: `MAIN_CONTENT_TYPES[...]` (`detect.ts`), `BORDER_CSS[...]` (`styles.ts`), `IMAGE_MIME[...]` (`drawing.ts`), and `NAMED_COLORS[...]` (`format.ts`) lack `Object.hasOwn` / `Map` guards.
  5. **Documentation is missing**: `README.md` is still the default Vite template, and the required architecture, security, performance, comparison, test, and limitation docs do not exist yet.
  6. **Unverified interaction & sample gaps**: frozen columns (`frozenCols > 0`), mobile/responsive layout (`<= 760px`), PPTX zoom/fullscreen buttons, DOCX prev/next page & fit-width buttons, DOCX embedded OLE warning in E2E, and `tests/detect.test.ts` (was missing at handover).

**Readiness Verdict:** **Conditionally ready for an engineering/POC demo** (using realistic valid samples), **not yet ready for final sign-off or production** until P0/P1 fixes, missing documentation, and remaining verification gaps are closed.

---

## 2. Original Assignment & Requirement-by-Requirement Audit

Original assignment: *"Conduct a POC on a React application that allows users to preview the contents of PPT, Word and XLSX directly within the UI."*

| Requirement | Current Implementation | Relevant File Paths | Evidence of Testing | Current Status | Remaining Work |
|---|---|---|---|---|---|
| Preview DOCX in React UI | `docx-preview` lazy-loaded viewer with toolbar, page counter, zoom, fit-width | `src/viewers/docx/DocxViewer.tsx` | 12/13 DOCX samples rendered in Edge E2E (80–511 ms); screenshots inspected | **COMPLETE AND VERIFIED** *(with `deep-table-cell.docx` graceful error & unsupported WMF/EMF/ChartEx limitations)* | Add `deep-table-cell.docx` expectation to `e2e.mjs`; verify page-nav & fit-width buttons; harden off-DOM sanitization |
| Preview PPTX in React UI | `@aiden0z/pptx-renderer` lazy-loaded viewer with thumbnails, slide nav, keyboard shortcuts, zoom, fullscreen | `src/viewers/pptx/PptxViewer.tsx`, `src/viewers/pptx/Thumbnail.tsx` | 10/10 valid PPTX samples rendered (171–273 ms), plus 1 fuzzer rejected (`CORRUPTED_ARCHIVE`); screenshots inspected | **COMPLETE AND VERIFIED** | Verify PPTX zoom/fit/fullscreen controls in E2E; fix `e2e.mjs` visual-element check before `Home` key |
| Preview XLSX in React UI | Web Worker streaming parser (`fflate` + `numfmt`) + virtualized `SheetGrid` with tabs, frozen panes, merges, drawings | `src/viewers/xlsx/XlsxViewer.tsx`, `SheetGrid.tsx`, `useWorkbook.ts`, `xlsx.worker.ts`, `parser/*` | 16/16 parser unit tests pass (100% cell match vs SheetJS); 15/15 valid XLSX samples rendered in Edge E2E up to 300k rows / 3M cells | **PARTIALLY IMPLEMENTED** *(text-spill CSS bug; frozen cols & chart sheet unverified in E2E)* | Fix `flexShrink: 0` text spill in `SheetGrid.tsx`; add & verify frozen-column sample; fix lint warnings |
| File upload & drag-and-drop | Drop zone, file picker, global window drag-over/drop, "Open another…" button | `src/components/UploadZone.tsx`, `src/App.tsx` | Tested across all 54 samples via `[data-testid=file-input]` in `e2e.mjs` | **COMPLETE AND VERIFIED** *(file input)* / **IMPLEMENTED BUT NOT VERIFIED** *(drag-drop & "Open another…")* | Add E2E check for "Open another…" switching and drag-drop |
| File-type detection & validation | 2-stage metadata + ZIP central-directory + `[Content_Types].xml` validation | `src/core/detect.ts`, `src/core/validateFile.ts`, `src/core/errors.ts` | Verified on 11 invalid + 4 fuzzer samples in E2E; 7 unit tests in `tests/detect.test.ts` (added during audit setup) | **PARTIALLY IMPLEMENTED** | Fix prototype lookup & single-quote `Override` parsing; add spoofed-size/zip64 protections; keep `tests/detect.test.ts` |
| Document navigation | DOCX prev/next + IntersectionObserver page tracker; PPTX prev/next/Home/End/Arrow/thumbnails; XLSX sheet tabs + virtual scroll | `DocxViewer.tsx`, `PptxViewer.tsx`, `XlsxViewer.tsx` | PPTX next/End/Home & thumbnails verified in E2E; XLSX sheet switch & scroll-to-end verified in E2E | **PARTIALLY IMPLEMENTED** *(DOCX prev/next page buttons not exercised in E2E; `docx-large.docx` has 1 section)* | Exercise DOCX prev/next buttons in E2E; generate multi-page DOCX with explicit breaks & page numbers |
| Zoom functionality | `useZoom` CSS `zoom` for DOCX & XLSX; `engine.setZoom`/`setFitMode` for PPTX | `src/hooks/useZoom.ts`, `Toolbar.tsx`, `DocxViewer.tsx`, `PptxViewer.tsx`, `XlsxViewer.tsx` | DOCX and XLSX zoom-in (110%) & reset verified in E2E | **PARTIALLY IMPLEMENTED** *(PPTX zoom-in/out/fit & DOCX fit-width not exercised in E2E)* | Add PPTX zoom/fit & DOCX fit-width assertions to E2E |
| Error handling & ErrorBoundary | `DocumentError` codes, `ErrorPanel` with technical details, `ViewerErrorBoundary`, 90s render timeout | `src/core/errors.ts`, `src/components/StatusPanels.tsx`, `src/components/ErrorBoundary.tsx`, `DocumentViewer.tsx` | 15 invalid/corrupted/fuzzer samples rendered clean error UI in E2E | **COMPLETE AND VERIFIED** *(for archive/render errors)* / **IMPLEMENTED BUT NOT VERIFIED** *(for `RENDER_TIMEOUT`, `FILE_TOO_LARGE`, `MACRO_FORMAT`)* | Add E2E/unit coverage for `FILE_TOO_LARGE`, `MACRO_FORMAT`, `LEGACY_FORMAT`, `RENDER_TIMEOUT` |
| Loading states | File-reading progress bar, validation stage message, viewer render overlay, XLSX sheet-loading overlay | `StatusPanels.tsx`, `DocumentViewer.tsx`, `XlsxViewer.tsx` | DOM selector `[data-testid=sheet-loading]` awaited in E2E; code reviewed | **IMPLEMENTED BUT NOT VERIFIED** *(visual loading screenshots not captured)* | Capture/verify loading state screenshot on large file |
| Responsive design | CSS `@media (max-width: 760px)` rules + initial `showThumbs` check (`window.innerWidth > 760`) | `src/styles/app.css`, `src/viewers/pptx/PptxViewer.tsx` | None (E2E only runs at `1440x900`) | **IMPLEMENTED BUT NOT VERIFIED** | Run Playwright E2E/screenshot checks at mobile (`375x812`) and tablet (`768x1024`) viewports |
| Lazy loading & code splitting | `React.lazy` in `VIEWERS` registry + Vite ES module worker | `src/viewers/registry.ts`, `vite.config.ts` | Verified in `npm run build` chunk outputs (`dist/assets/*`) | **COMPLETE AND VERIFIED** | None |
| Security validation & hardening | CSP meta tag, `renderAltChunks: false`, `externalMedia: 'block'`, `zipLimits`, `sanitizeRenderedDom` | `vite.config.ts`, `src/core/detect.ts`, `src/core/sanitize.ts`, `DocxViewer.tsx`, `PptxViewer.tsx` | 54 E2E runs with 0 script executions & 0 external requests; `security-altchunk.docx` & `security-injection.*` verified | **PARTIALLY IMPLEMENTED** | Fix live-DOM pre-sanitization attach in `DocxViewer`, `<style>`/`srcset`/SVG animation sanitization, spoofed-size ZIP bomb & ZIP64 fallback |
| Memory management | `collectBlobUrls` + `URL.revokeObjectURL` on unmount, `viewer.destroy()`, `worker.terminate()`, XLSX LRU cache (`3` sheets) | `DocxViewer.tsx`, `PptxViewer.tsx`, `SheetGrid.tsx`, `useWorkbook.ts` | E2E `after close` heap drops to 4.1–9.6 MB; DOM nodes drop to 203–1,670 | **PARTIALLY IMPLEMENTED** *(XLSX retains 50 MB `doc.data` unused on main thread; `after close` nodes 1,670 on 300k XLSX)* | Investigate why 1,670 nodes remain after closing large XLSX; avoid retaining unused `doc.data` for XLSX |
| Unit, parser & detection tests | `tests/xlsx-parser.test.ts` existed; `tests/detect.test.ts` was missing | `tests/xlsx-parser.test.ts`, `tests/detect.test.ts`, `package.json` | `test:parser`: 16/16 pass; `test:detect`: 7/7 pass (after creating missing test file) | **PARTIALLY IMPLEMENTED** *(missing at handover; no React component or `sanitize.ts` unit tests)* | Add `sanitize.ts` unit/browser tests and lint-clean fixes |
| E2E tests & benchmarks | Playwright + Edge harness + `bench-xlsx-parser.ts` + `libreoffice-benchmark.sh` | `scripts/e2e.mjs`, `scripts/bench-xlsx-parser.ts`, `scripts/libreoffice-benchmark.sh` | Executed full `e2e.mjs` (53/54) and `bench:parser` | **PARTIALLY IMPLEMENTED** | Update `e2e.mjs` for `deep-table-cell.docx`, warning chip assertions, PPTX/DOCX interaction checks, and realistic demo samples |
| Documentation & Technical Comparison | `README.md` is still the stock Vite template; `docs/` only contains 3 bakeoff images and `test-results/` | `README.md`, `docs/*` | Inspected directory; none of the 7 target docs existed | **NOT IMPLEMENTED** *(except `FINAL_POC_AUDIT.md` and `REMAINING_WORK_REGISTER.md` created in this audit)* | Author `README.md`, `TECHNICAL_COMPARISON.md`, `ARCHITECTURE.md`, `SECURITY_AUDIT.md`, `PERFORMANCE_REPORT.md`, `TEST_RESULTS.md`, `LIMITATIONS.md` |

---

## 3. Existing Architecture

```
User File (Drop / Input)
  │
  ▼
src/core/validateFile.ts
  ├─► checkMetadata()  (extension, size <= 50 MB, MIME check; blocks macros/legacy)
  └─► inspectPackage() (magic bytes, fflate central-dir walk, [Content_Types].xml main-part match, VBA/ActiveX/OLE warnings)
  │
  ▼
src/components/DocumentViewer.tsx (90s render timeout + ViewerErrorBoundary + React.Suspense)
  ├─► .docx ──► lazy DocxViewer.tsx ──► docx-preview (renderAltChunks: false) ──► sanitizeRenderedDom()
  ├─► .pptx ──► lazy PptxViewer.tsx ──► @aiden0z/pptx-renderer (externalMedia: 'block', zipLimits) ──► sanitizeRenderedDom()
  └─► .xlsx ──► lazy XlsxViewer.tsx ──► useWorkbook.ts ──► xlsx.worker.ts (ZipReader + streamTags + styles + drawing)
                                                                 │ (zero-copy Transferable TypedArrays)
                                                                 ▼
                                                           SheetGrid.tsx (virtualized viewport + sticky frozen panes + numfmt)
```

Key architectural characteristics:
- **Zero-server processing**: All parsing and rendering happen in browser memory/Web Worker (`Local only` badge).
- **Code-splitting**: Heavy format engines are dynamically imported in `src/viewers/registry.ts`, keeping initial JS under 79 KB gzipped.
- **Custom XLSX engine**: Instead of SheetJS DOM table export or ExcelJS, the POC implements a streaming OOXML reader (`src/viewers/xlsx/parser/`) backed by `fflate` and `numfmt`, transferring columnar typed arrays (`Int32Array`, `Uint16Array`, `Uint32Array`, `Uint8Array`, `Float64Array`) to a virtualized React grid (`SheetGrid.tsx`).

---

## 4. Completed and Verified Features

1. **Production build & TypeScript compilation**: `npm run build` (`tsc -b && vite build`) and `tsc --noEmit` succeed with 0 errors.
2. **Lazy loading & code splitting**: Verified in `dist/assets/` — initial JS is 78.90 kB gzipped; DOCX (`20.60 kB` gz), XLSX (`31.60 kB` gz + `84.44 kB` worker), and PPTX (`359.89 kB` gz) load on demand.
3. **DOCX core rendering**: Paragraphs, headings, bold/italic/underline/color/highlight/font-size/font-family, bullet/numbered lists, tables with cell shading and horizontal merges, headers/footers (including header images), PNG/JPEG images, explicit page breaks, and safe external hyperlinks all render accurately (`docx-formatting.docx`, `headerPic.docx`, `SampleDoc.docx`, `Styles.docx`, `table_footnotes.docx`).
4. **PPTX core rendering & navigation**: Slide rendering, shapes, text boxes, bulleted lists, PNG/JPEG images, bar/line/pie charts, tables, themed slides, 150-slide lazy deck (`pptx-large.pptx`), Next/Home/End navigation, and virtualized thumbnails all verified in Edge E2E.
5. **PPTX embedded-object detection fix** (`src/core/detect.ts:153`): Verified that `pptx-mixed-content.pptx`, `bar-chart.pptx`, `pie-chart.pptx`, `chart-picture-bg.pptx`, and `chartex.docx` (which contain `ppt/embeddings/Microsoft_Excel_Sheet*.xlsx` or `*/embeddings/Microsoft_Excel_Worksheet*.xlsx`) render without triggering the `Embedded objects` warning chip, while genuine OLE parts (`oleObject1.bin`) still trigger `EMBEDDED_OBJECTS` in `tests/detect.test.ts`.
6. **XLSX parser & virtual grid**:
   - 100.0% cell value agreement vs SheetJS CE across all 12 valid non-large `.xlsx` samples (`43,491/43,491` cells).
   - Default minimum grid size (`>= 100` rows x `>= 26` columns in `src/viewers/xlsx/parser/sheet.ts:337-338`) verified visually (`WithThreeCharts.xlsx`, `xlsx-formatted-multisheet.xlsx`).
   - Virtualized scrolling on 100k-row (1M cells) and 300k-row (3M cells) sheets keeps DOM nodes at `1,862–1,989` total (`220–420` `.xg-cell` elements) and scrolls to the bottom in `5–8 ms` extra.
   - Multi-sheet switching (`45–97 ms`), hidden-sheet tab indicator, tab colors, merged cells (`57893-many-merges.xlsx` in 644 ms), frozen rows (`ySplit`), number formatting (`$`, `%`, dates, `[Red]` negatives), formula-without-cache fallback notice, and embedded PNG/JPEG images (`picture.xlsx`) all verified.
7. **Invalid / corrupted / zip-bomb rejection**: All 11 `samples/invalid/` files and 4 Apache POI fuzzer files in `samples/real-world/` fail safely with zero page errors and clean user-facing error panels.
8. **DOCX `altChunk` & script-injection mitigation**: `security-altchunk.docx`, `security-injection.docx`, `security-injection.pptx`, and injection strings in `xlsx-formatted-multisheet.xlsx` all rendered with **0 script executions**, **0 dialogs**, **0 iframes**, and **0 unsafe links**.

---

## 5. Implemented but Unverified Features

1. **XLSX frozen columns (`frozenCols > 0`)**: Implemented in `src/viewers/xlsx/parser/sheet.ts:251` and `SheetGrid.tsx:271-290` (`sticky-left`, `corner`, vertical freeze line), but **no sample in `samples/` uses `xSplit`**.
2. **Responsive / mobile layout (`<= 760px`)**: Media queries in `src/styles/app.css:182-192` and auto-hiding thumbnails in `PptxViewer.tsx:24` are implemented, but E2E only tests `1440x900`.
3. **Interactive controls not exercised in E2E**:
   - DOCX `prev-page`, `next-page`, and `fit-width` buttons (`DocxViewer.tsx:107-121`).
   - PPTX `zoom-in`, `zoom-out`, `fit`, `toggle-thumbs`, and `fullscreen` controls (`PptxViewer.tsx:132-162`).
   - Drag-and-drop upload (`App.tsx:48-60`) and `Open another…` header button (`App.tsx:72-77`).
   - `FILE_TOO_LARGE` (>50 MB), `MACRO_FORMAT` (`.docm`/`.xlsm`/`.pptm`), `LEGACY_FORMAT` (`.doc`/`.xls`/`.ppt`), `MIME_MISMATCH`, and `RENDER_TIMEOUT` (90s) UI flows in browser E2E.
4. **Loading progress & rendering overlay visuals**: `ProgressPanel` and `render-overlay` exist in `StatusPanels.tsx` and `DocumentViewer.tsx`, but no screenshots were captured mid-load.
5. **XLSX `Chart` sheet visual inspection**: Verified in `tests/xlsx-parser.test.ts` (asserting 2 chart placeholders) and `xlsx-formatted-multisheet` tab count, but E2E only screenshots the first tab (`Summary`).

---

## 6. Partially Completed Features

1. **Test suites**: `tests/xlsx-parser.test.ts` existed and passed 16/16; `tests/detect.test.ts` was referenced in `package.json` (`test:detect`) but did not exist until created during this audit setup; `src/core/sanitize.ts` and React UI components have no unit tests; `oxlint src` reports **8 React compiler/hooks warnings** (`useWorkbook.ts`, `XlsxViewer.tsx`, `SheetGrid.tsx`).
2. **E2E harness (`scripts/e2e.mjs`)**: Covers all 54 samples cleanly, but does not assert warning chips (`warning-MACROS_PRESENT`, `warning-EMBEDDED_OBJECTS`, `warning-ACTIVEX_PRESENT`), tests `slide visual elements` after pressing `Home` back to slide 1 (causing `0` reported on title-only slides in `pptx-mixed-content.pptx` and `pptx-large.pptx`), and does not expect `deep-table-cell.docx` to fail gracefully.
3. **Sample corpus**: Security, invalid, fuzz, and large XLSX/PPTX samples are strong, but realistic business-demo samples requested by the user (e.g., multi-page DOCX with explicit breaks + page numbers, 3-slide and 10-slide realistic PPTX decks, XLSX with cached formula values + frozen rows & columns + >=5,000-row medium-large sheet) are missing.
4. **Security hardening**: Core controls are solid, but defense-in-depth gaps remain around live-DOM attachment timing in `DocxViewer.tsx`, `<style>` / `srcset` / SVG animation sanitization, spoofed-size ZIP bombs, and ZIP64 fallback limits (see Section 12).

---

## 7. Missing Features

1. **Project documentation** (all 7 deliverables missing prior to this audit):
   - `README.md` (currently default Vite template)
   - `docs/TECHNICAL_COMPARISON.md`
   - `docs/ARCHITECTURE.md`
   - `docs/SECURITY_AUDIT.md`
   - `docs/PERFORMANCE_REPORT.md`
   - `docs/TEST_RESULTS.md`
   - `docs/LIMITATIONS.md`
2. **XLSX chart rendering** (by design, shows structured chart placeholder with type and title).
3. **XLSX conditional formatting, drawing shapes, and formula evaluation** (shows cached values or raw `=FORMULA` text when uncached).
4. **DOCX chart (`<c:chart>` / ChartEx) and WMF/EMF/PICT vector image rendering** (upstream `docx-preview` limitations).
5. **PPTX SmartArt/3D/artistic effects parity & EMF->PDF fallback** (`pdfjs: false` intentionally disabled).

---

## 8. Broken Features and Bugs

1. **Bug — XLSX text spill into empty adjacent cells is broken** (`src/viewers/xlsx/SheetGrid.tsx:216`, `src/styles/app.css:155-156`):
   - `SheetGrid.tsx` computes `spill` so left-aligned non-wrapping text overflows into empty cells to the right, and sets `overflow: 'visible'` on `.xg-cell` and `maxWidth: width + spill` on `<span>`.
   - Because `.xg-cell` is `display: flex` with fixed `width` and `.xg-cell > span` has `min-width: 0` with default `flex-shrink: 1`, Flexbox shrinks the `<span>` back to the cell's `width`, clipping text like `"New office; long note text that should be clipp"` in `Summary!F6` and `"Row 1 com"` in `xlsx-large-300k-rows.xlsx` column `J`.
   - **Fix**: Add `flexShrink: 0` to the `<span>` style when `spill > 0`.
2. **Bug — `real-world/deep-table-cell.docx` E2E failure** (`samples/real-world/deep-table-cell.docx`, `scripts/e2e.mjs:29-45`):
   - `deep-table-cell.docx` contains **5,000 nested `<w:tbl>` elements** (an Apache POI recursion/stack-overflow stress test). `docx-preview` overflows the call stack and is caught cleanly by `DocxViewer` as `RENDER_FAILED`.
   - `scripts/e2e.mjs` only lists `clusterfuzz-*` and `crash-*` in `EXPECT_ERROR`, not `deep-table-cell.docx`, causing the 54-sample E2E exit code `1` (`53/54`).
3. **Bug — Prototype-property lookups on plain object dictionaries**:
   - `src/core/detect.ts:132` (`MAIN_CONTENT_TYPES[type.toLowerCase()]`): `ContentType="toString"` returns `Object.prototype.toString` (truthy) instead of `undefined`, producing a confusing `TYPE_MISMATCH` (`"actually contains a undefined"`) instead of `MISSING_MAIN_PART`.
   - `src/viewers/xlsx/parser/styles.ts:173` (`BORDER_CSS[e.style]`): `style="toString"` yields `{ css: "function toString()..." }`.
   - `src/viewers/xlsx/parser/drawing.ts:70` (`IMAGE_MIME[ext]`): `ext === "toString"` passes truthy check and coerces function to MIME string.
   - `src/viewers/xlsx/format.ts:47` (`NAMED_COLORS[c.toLowerCase()]`): plain object lookup.
4. **Bug — Single-quoted attributes in `[Content_Types].xml` ignored** (`src/core/detect.ts:164-165`):
   - `parseContentTypeOverrides` only matches double quotes (`"([^"]*)"`), rejecting valid single-quoted XML attributes (`PartName='...'`).
5. **Bug — `docx-large.docx` renders as "1 page"** (`scripts/generate_samples.py:170-190`):
   - `build_docx_large` generates 60 chapters without explicit page breaks or `w:lastRenderedPageBreak`, so `docx-preview` puts all 60 chapters, 30 tables, and 60 images into a single `section.docx` (`49,337` DOM nodes) and disables `Prev`/`Next` page buttons.
6. **Lint warnings (`oxlint src`)**: 8 warnings (`react/immutability`, `react/preserve-manual-memoization`, `react-hooks/exhaustive-deps`, `react/purity`, `react/set-state-in-effect`, `react/only-export-components`).

---

## 9. DOCX Assessment (`docx-preview` 0.4.1)

- **Verified strengths**: Fast rendering (76–245 ms for typical docs; 511 ms for 60-chapter `docx-large.docx`), crisp typography, headings, styled/shaded/merged tables, headers/footers with images (`headerPic.docx`), footnotes (`table_footnotes.docx`), inline PNG/JPEG images, and proper hyperlink rendering.
- **Verified gaps/limitations**:
  - **No automatic text reflow pagination**: Relies on explicit page breaks (`<w:br w:type="page"/>`) or Word-saved `<w:lastRenderedPageBreak/>`. Documents generated by `python-docx` without breaks collapse to 1 tall page (`docx-large.docx`).
  - **Unsupported legacy vector formats**: `VariousPictures.docx` displays 3 broken `<img>` icons for `.wmf`, `.emf`, and `.pict` images while rendering `.png` and `.jpg` properly.
  - **Unsupported DOCX charts**: `chartex.docx` renders surrounding text/bullets (82 ms) but omits embedded DOCX `<c:chart>` / ChartEx visuals.
  - **5,000-level nested tables**: `deep-table-cell.docx` triggers recursion overflow -> caught cleanly as `RENDER_FAILED`.

---

## 10. PPTX Assessment (`@aiden0z/pptx-renderer` 1.4.0)

- **Verified strengths**: Very fast initial render (`171–273 ms` including 150-slide `pptx-large.pptx`), faithful slide dimensions (`960x720`, `1280x720`), shapes, text runs, bulleted lists, PNG/JPEG images, bar/line/pie charts (`bar-chart.pptx`, `pie-chart.pptx`, `chart-picture-bg.pptx`, `pptx-mixed-content.pptx`), SmartArt fallback shapes (`SmartArt.pptx`), and smooth virtualized thumbnails (`Thumbnail.tsx` using `IntersectionObserver` with `600px` rootMargin).
- **Verified gaps/limitations**:
  - **Bundle weight**: Largest lazy chunk at **1,341.70 kB raw / 359.89 kB gzipped** (bundles ECharts + renderer), though never downloaded unless a `.pptx` is opened.
  - **Table theme styles**: `table-with-theme.pptx` renders text formatting and cell borders accurately, but built-in PowerPoint table-style header/banded fill colors are not applied.
  - **Artistic effects & EMF**: `pdfjs: false` disables PDF.js EMF fallback (intentional security/bundle trade-off); complex PowerPoint effects/animations/transitions are static or simplified.

---

## 11. XLSX Assessment (Custom Worker Parser + `SheetGrid.tsx`)

- **Verified strengths**:
  - **Accuracy**: **43,491/43,491 cells (100.0%)** match SheetJS CE across 12 valid non-large workbooks (`SampleSS.strict.xlsx` Strict OOXML included).
  - **Scale & Responsiveness**: `xlsx-large-100k-rows.xlsx` (1,000,010 cells) opens in 83 ms and parses in 1,761 ms (Node bench) / renders in 1,614 ms (Edge E2E, 9.6 MB main-thread heap). `xlsx-large-300k-rows.xlsx` (3,000,010 cells) renders in 3,826 ms with 18.2 MB main-thread heap and scrolls to row 300,021 in 8 ms with only 220 visible `.xg-cell` DOM nodes.
  - **Features**: Sheet tabs + tab colors + hidden-sheet indicators, 100x26 minimum empty grid, merged cells (`57893-many-merges.xlsx` in 644 ms), frozen rows (`ySplit`), borders/fills/fonts/themes/tints, `numfmt` formats + `[Red]` colors, embedded PNG/JPEG drawings (`picture.xlsx`), and formula-text fallback when cached `<v>` is absent.
- **Verified bugs & limitations**:
  - **Text-spill CSS bug** (detailed in Section 8.1).
  - **No chart rendering**: Charts display dashed placeholder boxes (`Chart` type + title) with notice bar.
  - **No drawing shapes or conditional formatting**: `ConditionalFormattingSamples.xlsx` warns `"17 drawing shapes not rendered."` and omits Data Bars / Color Scales / Icon Sets.
  - **No client-side formula engine**: Displays cached `<v>` if saved by Excel, or italic gray `=FORMULA` text if uncached.
  - **Frozen columns unverified** (`frozenCols > 0`), and `colRanges` in `SheetGrid.tsx:46` doesn't clamp `r.min < 0`.

---

## 12. Security Assessment

### Confirmed Controls (Verified)
1. **Production CSP** (`vite.config.ts:12-33`, verified in `dist/index.html:4`): `default-src 'self'; script-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' blob: data:; font-src 'self' blob: data:; media-src 'self' blob:; worker-src 'self' blob:; connect-src 'self' blob: data:; object-src 'none'; frame-src 'none'; base-uri 'none'; form-action 'none'`.
2. **DOCX `altChunk` mitigation** (`DocxViewer.tsx:46` + `sanitize.ts`): `renderAltChunks: false` prevents `docx-preview` from creating `<iframe srcdoc>` (`iframes: 0`, `scriptExecuted: false` on `security-altchunk.docx`). `sanitizeRenderedDom` also strips any `iframe`/`script`/event handlers and neutralized 2 unsafe `javascript:`/`data:` links on both `security-altchunk.docx` and `security-injection.docx`.
3. **XSS / Script Injection**: Verified across `security-injection.docx`, `security-altchunk.docx`, `security-injection.pptx`, and `xlsx-formatted-multisheet.xlsx` (`<script>`, `<img onerror>`, `<svg onload>`, `javascript:`, `data:`): **0 scripts executed, 0 dialogs, 0 unsafe links left**.
4. **External Network Isolation**: Verified **0 external requests** across all 54 Edge E2E tests (`externalMedia: 'block'` in `PptxViewer.tsx:42`, CSP, and URL allowlisting in `sanitize.ts`).
5. **Declared ZIP Bomb & Archive Limits**: `zip-bomb.xlsx` (1 GB uncompressed XML) rejected in `44 ms` with `ARCHIVE_LIMIT` by `detect.ts` and independently rejected in `tests/xlsx-parser.test.ts` by `WorkbookParser`.
6. **XXE Protection**: XLSX uses a custom regex/char-stream scanner (`xml.ts`, `stream.ts`) that does not parse DTDs or external entities; DOCX/PPTX use browser `DOMParser` (which never resolves external entities).

### Confirmed Hardening Gaps & Theoretical Risks
1. **Confirmed gap — `DocxViewer.tsx` mounts containers before sanitization & ignores `styles` container** (`DocxViewer.tsx:27, 51`): `hostEl.append(styles, body)` happens before `await renderAsync(...)` and `sanitizeRenderedDom(body)` never scans `styles` (`<style>` blocks). While `docx-preview` builds nodes off-DOM before appending and production CSP blocks external loads, in dev (or defense-in-depth) containers should remain detached until both `body` and `styles` are sanitized (including CSS `@import` / external `url(...)` inside `<style>` and inline `style` attributes).
2. **Confirmed gap — `srcset` and SVG animation URL checks in `src/core/sanitize.ts:13, 37`**: `SAFE_MEDIA.test(value)` only anchors the start (`^`), so a multi-URL `srcset` like `"blob:..., https://evil.com/leak 2x"` passes; SVG `<animate>`/`<set>` elements targeting `href`/`xlink:href` are not stripped.
3. **Confirmed gap — Spoofed ZIP header `originalSize` bypasses `detect.ts` & DOCX/PPTX decompression** (`src/core/detect.ts:104-120`, `src/viewers/xlsx/parser/zip.ts:141-143`):
   - `detect.ts` trusts `f.originalSize` from ZIP headers without inflating non-`[Content_Types].xml` entries. A crafted `.docx` claiming `originalSize = 100` in the header for a 500 MB DEFLATE stream passes `detect.ts` and is inflated in full by `docx-preview`'s `JSZip` (which has no limits). Even `[Content_Types].xml` only checks `f.originalSize < 4 MB` and not compressed `f.size`.
   - `ZipReader` (`zip.ts:141-143`) falls back to unrestricted `unzipSync(b)` if `count === 0xffff || cdOffset === 0xffffffff` (ZIP64 trigger), bypassing streaming caps.
   - `ZipReader.compressedData()` (`zip.ts:124`) does not bounds-check `o + 30 <= bytes.length` before `DataView.getUint32`, and `drawing.ts:71` calls `zip.read(path)` before checking `zip.size(path) <= MAX_MEDIA_BYTES`.
4. **Confirmed gap — Prototype lookups (`toString`/`constructor`/`__proto__`)** in `detect.ts:132`, `styles.ts:173`, `drawing.ts:70`, `format.ts:47`.
5. **Theoretical risk — Upstream third-party parser/renderer bugs**: `docx-preview` (`0.4.1`) and `@aiden0z/pptx-renderer` (`1.4.0`, which uses `innerHTML = Q` after `&/< />` escaping at line 4552 and `DOMParser`) are third-party dependencies; `deep-table-cell.docx` already demonstrates stack exhaustion in `docx-preview`.
6. **Theoretical risk — `style-src 'unsafe-inline'`**: Required by `docx-preview` `<style>` blocks and inline styles; cannot prevent pure CSS exfiltration via `url()` unless sanitized from `<style>` and `style=""` (production CSP `img-src`/`font-src` `'self' blob: data:` still blocks external CSS image/font fetches).

*No security certification is claimed; this is a POC defense-in-depth evaluation.*

---

## 13. Performance Assessment

### Bundle Sizes (`npm run build` — Vite 8.4.0)
| Asset / Chunk | Raw Size | Gzip Size | Load Timing |
|---|---:|---:|---|
| `dist/index.html` | 0.86 kB | 0.44 kB | Initial |
| `dist/assets/index-FmUJW3Zj.css` | 12.70 kB | 3.32 kB | Initial |
| `dist/assets/index-D_GnqO0-.js` (React + App + `fflate` + `detect`) | 246.76 kB | **78.90 kB** | Initial |
| `dist/assets/DocxViewer-lQHZ4rEs.js` + `docx-preview-atagNXyz.js` + `jszip.min` | 174.00 kB | 50.53 kB | Lazy (`.docx` only; `jszip` shared w/ PPTX) |
| `dist/assets/PptxViewer-BQ0mB1eP.js` + `aiden0z-pptx-renderer.es` + `jszip.min` | 1,444.31 kB | 391.02 kB | Lazy (`.pptx` only; `jszip` shared w/ DOCX) |
| `dist/assets/XlsxViewer-B1pzO953.js` + `xlsx.worker-BFQEGhNF.js` | 164.81 kB | ~31.60 kB + worker (84.44 kB raw) | Lazy (`.xlsx` only) |
| Shared lazy helpers (`Toolbar`, `sanitize`, `useZoom`) | 2.91 kB | 1.51 kB | Lazy (shared across viewers) |

### Measured Runtime Performance (Edge CDP & Node Benchmark)
| Sample | Validation (ms) | Render (ms) | Wall (ms) | Peak JS Heap | Heap After Close | DOM Nodes -> After Close |
|---|---:|---:|---:|---:|---:|---:|
| `docx-formatting.docx` (56 KB, 2 pages) | 2 | **245** | 650 | 5.8 MB | 4.4 MB | 20,395 -> 203 |
| `docx-large.docx` (818 KB, 60 ch / 1 section) | 3 | **511** | 861 | 10.4 MB | 4.5 MB | 49,337 -> 203 |
| `pptx-mixed-content.pptx` (79 KB, 8 slides) | 2 | **175** | 585 | 12.3 MB | 9.0 MB | 5,314 -> 356 |
| `pptx-large.pptx` (528 KB, 150 slides) | 4 | **273** | 619 | 12.8 MB | 9.6 MB | 11,461 -> 850 |
| `xlsx-formatted-multisheet.xlsx` (232 KB, 6 sheets) | 1 | **421** | 479 | 5.7 MB | 4.4 MB | 656 -> 545 |
| `xlsx-large-100k-rows.xlsx` (6.4 MB, 1M cells) | 1 | **1,614** | 1,676 | 9.6 MB | 4.6 MB | 1,989 -> 1,670 |
| `xlsx-large-300k-rows.xlsx` (19.2 MB, 3M cells) | 1 | **3,826** | 3,916 | 18.2 MB | 4.6 MB | 1,862 -> 1,670 |

Node worker-parser microbenchmark (`npm run bench:parser` with `--expose-gc`):
- `xlsx-large-100k-rows.xlsx`: open `83 ms`, sheet parse `1,761 ms` (1,000,010 cells, 100,021 rows), heap delta `112 MB`, RSS `305 MB`.
- `xlsx-large-300k-rows.xlsx`: open `19 ms`, sheet parse `5,039 ms` (3,000,010 cells, 300,021 rows), heap delta `316 MB`, RSS `667 MB`.

Comparison vs earlier smoke baseline:
- Earlier smoke: `docx-formatting` 232 ms, `pptx-mixed-content` 180 ms, `xlsx-formatted-multisheet` 417 ms.
- Current full run: `docx-formatting` 245 ms, `pptx-mixed-content` 175 ms, `xlsx-formatted-multisheet` 421 ms (consistent within run-to-run variance).
- Observation: `XlsxViewer` retains an unused `doc.data` (`ArrayBuffer`, up to 50 MB) in React `App` state while the worker reads `doc.file.arrayBuffer()` independently, and `Nodes` after closing large XLSX sits at 1,670 (vs 203 for DOCX) even though JS heap returns to 4.6 MB.

---

## 14. Test Results (Actual Counts)

| Check / Suite | Command | Result | Notes |
|---|---|---|---|
| Production build | `npm run build` | **PASS** (0 errors, 707 ms) | Initial JS 78.90 kB gzipped |
| TypeScript type check | `npx tsc -p tsconfig.app.json --noEmit` & `tsconfig.node.json` | **PASS** (exit 0) | No type errors |
| Linter | `npm run lint` (`oxlint src`) | **PASS with warnings** (0 errors, 8 warnings) | 34 files checked in 118 ms |
| XLSX parser & SheetJS parity | `npm run test:parser` | **16/16 PASS** | 43,491/43,491 cells (100.0%) match SheetJS CE + zip-bomb & fuzz tests |
| File detection tests | `npm run test:detect` | **0 -> 7/7 PASS** | `tests/detect.test.ts` was missing at handover; created prior to audit freeze |
| Edge Playwright E2E | `npm run test:e2e` | **53/54 PASS, 1 FAIL** | 0 page errors, 0 external requests, 0 scripts run; `deep-table-cell.docx` failed gracefully (`RENDER_FAILED`) |
| XLSX Node benchmark | `npm run bench:parser` | **PASS** (2/2 files) | 100k & 300k row benchmarks measured |

---

## 15. Screenshots and Evidence Locations

- Full E2E metrics JSON: [docs/test-results/results.json](file:///c:/Users/rahul/office-preview-poc/docs/test-results/results.json)
- 54 E2E screenshots (all samples): [docs/test-results/screenshots/](file:///c:/Users/rahul/office-preview-poc/docs/test-results/screenshots/)
  - DOCX: `generated__docx-formatting.docx.png`, `generated__docx-large.docx.png`, `generated__docx-with-vba-part.docx.png`, `generated__security-altchunk.docx.png`, `generated__security-injection.docx.png`, `real-world__chartex.docx.png`, `real-world__headerPic.docx.png`, `real-world__VariousPictures.docx.png`, `real-world__deep-table-cell.docx.png`
  - PPTX: `generated__pptx-mixed-content.pptx.png`, `generated__pptx-large.pptx.png`, `generated__security-injection.pptx.png`, `real-world__bar-chart.pptx.png`, `real-world__chart-picture-bg.pptx.png`, `real-world__table-with-theme.pptx.png`, `real-world__SmartArt.pptx.png`
  - XLSX: `generated__xlsx-formatted-multisheet.xlsx.png`, `generated__xlsx-large-300k-rows.xlsx.png`, `real-world__ConditionalFormattingSamples.xlsx.png`, `real-world__picture.xlsx.png`, `real-world__WithThreeCharts.xlsx.png`
  - Invalid: `invalid__zip-bomb.xlsx.png`, etc.
- Library bakeoff visual comparisons: [docs/images/docx-bakeoff.png](file:///c:/Users/rahul/office-preview-poc/docs/images/docx-bakeoff.png), [docs/images/pptx-bakeoff-a.png](file:///c:/Users/rahul/office-preview-poc/docs/images/pptx-bakeoff-a.png), [docs/images/pptx-bakeoff-b.png](file:///c:/Users/rahul/office-preview-poc/docs/images/pptx-bakeoff-b.png)

---

## 16. Technical Limitations

1. **Client-side only**: No LibreOffice/server PDF conversion; rendering fidelity equals what browser HTML/SVG/Canvas engines support.
2. **File size cap**: Hard limit `50 MB` (`LIMITS.maxFileBytes`) and `6,000,000` cells/sheet (`LIMITS.maxCellsPerSheet`).
3. **DOCX**: No text-reflow pagination; no DOCX Chart/ChartEx rendering; no WMF/EMF/PICT decoding; deep table nesting (5,000 levels) hits JS call-stack limits; `altChunk` HTML intentionally disabled.
4. **PPTX**: No animations/transitions/audio/video; EMF images skipped (`pdfjs: false`); built-in PowerPoint table theme fills limited; 359.89 kB gzipped lazy bundle.
5. **XLSX**: Charts render as placeholders; drawing shapes (`sp`/`grpSp`) and conditional formatting (data bars, icon sets, color scales) are not rendered; formulas without saved `<v>` show formula text; legacy `.xls`/`.xlsb`/`.xlsm` rejected; Chromium CSS height limits (~16.7M–33.5M px) bound extreme 1M-row sheets at high zoom.

---

## 17. Remaining Work in Priority Order

See [docs/REMAINING_WORK_REGISTER.md](file:///c:/Users/rahul/office-preview-poc/docs/REMAINING_WORK_REGISTER.md) for full task IDs, dependencies, and verification criteria. Summary:
- **P0**: Fix XLSX text-spill CSS bug; fix `DocxViewer` detached sanitization + `<style>`/`srcset`/SVG-animation hardening; fix prototype lookups (`detect.ts`, `styles.ts`, `drawing.ts`, `format.ts`); close ZIP64 / bounds / media-size / spoofed-size ZIP-bomb gaps; resolve `deep-table-cell.docx` E2E classification.
- **P1**: Generate realistic demo samples (multi-page DOCX with page numbers, 3-slide & 10-slide PPTX, XLSX with cached formulas + frozen cols + 5k rows); expand E2E & unit tests (warnings, frozen cols, DOCX/PPTX toolbar & zoom, responsive mobile viewport, `sanitize.ts` tests); fix 8 `oxlint` warnings; write all 7 documentation files (`README.md`, `TECHNICAL_COMPARISON.md`, `ARCHITECTURE.md`, `SECURITY_AUDIT.md`, `PERFORMANCE_REPORT.md`, `TEST_RESULTS.md`, `LIMITATIONS.md`).
- **P2**: Eliminate duplicate 50 MB buffer retention in XLSX (`doc.data` vs worker `doc.file`); investigate post-close DOM node count (`1,670`) on large XLSX; add `RENDER_TIMEOUT`/`FILE_TOO_LARGE` automated tests.

---

## 18. Final POC Readiness Assessment

- **Ready to demonstrate core feasibility today?** **Yes, conditionally**, for showing live in-browser previews of `.docx`, `.pptx`, and `.xlsx` (including 150-slide decks, 300k-row spreadsheets, charts/images/tables, and invalid/zip-bomb/XSS rejection) if demonstrated with verified working samples (`docx-formatting.docx`, `pptx-mixed-content.pptx`, `xlsx-formatted-multisheet.xlsx`, `xlsx-large-300k-rows.xlsx`, `security-altchunk.docx`, `zip-bomb.xlsx`).
- **Ready for final senior sign-off / completion?** **Not yet.** Before final sign-off:
  1. Fix the P0 bugs/security hardening gaps (text-spill bug, detached DOCX sanitization, prototype lookups, ZIP64/bounds checks, `e2e.mjs` `54/54` green).
  2. Verify untested paths (frozen columns, mobile responsive layout, PPTX/DOCX toolbar/zoom flows, warning chips).
  3. Generate the missing realistic demo samples requested for manual presentation.
  4. Write the missing `README.md` and `docs/*.md` engineering reports.
