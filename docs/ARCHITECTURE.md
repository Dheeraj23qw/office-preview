# Architecture

## High-Level Pipeline

```
User File (Drop / Input / History Reopen)
  │
  ▼
src/core/validateFile.ts
  ├─► checkMetadata()  (extension, size <= 50 MB, MIME check; blocks macros/legacy)
  └─► inspectPackage() (magic bytes, fflate central-dir walk, [Content_Types].xml, warnings)
  │
  ▼
src/App.tsx (Chrome-style TabBar + HistoryPanel + kept-alive .tab-pane containers)
  │
  ▼
src/components/DocumentViewer.tsx (90s RENDER_TIMEOUT + ViewerErrorBoundary + React.Suspense)
  ├─► .docx ──► lazy DocxViewer.tsx ──► docx-preview (off-DOM) ──► sanitizeRenderedDom()
  ├─► .pptx ──► lazy PptxViewer.tsx ──► @aiden0z/pptx-renderer ──► sanitizeRenderedDom()
  └─► .xlsx ──► lazy XlsxViewer.tsx ──► useWorkbook.ts ──► xlsx.worker.ts (fflate + numfmt)
                                                                 │ (Transferable TypedArrays)
                                                                 ▼
                                                           SheetGrid.tsx (virtualized grid)
```

## Module Layout

- **`src/core/`**:
  - `detect.ts`: Extension/MIME validation, ZIP central-directory inspection via `fflate`, `[Content_Types].xml` main-part verification, macro/ActiveX/OLE warning detection.
  - `validateFile.ts`: `FileReader` progress wrapper and validation orchestrator (drops main-thread `ArrayBuffer` for `.xlsx` since the worker reads `doc.file`).
  - `sanitize.ts`: Post-render DOM/CSS sanitizer stripping active elements, `on*` handlers, unsafe URLs/`srcset`, CSS `@import`/`url()`/`expression()`, and SVG animation attributes.
  - `history.ts`: IndexedDB (`office-preview-history`) persistence for recent documents (max 25 entries, 25 MB single-file blob cache cap, quota/permission error handling).
  - `errors.ts` & `types.ts`: Typed `DocumentError` codes and `ViewerProps` contract.
- **`src/components/`**:
  - `TabBar.tsx`: Chrome-style tab strip with active tab switching, individual close, context menu (`Close tab`, `Close other tabs`, `Close all tabs`), and `+` new-tab home button.
  - `HistoryPanel.tsx`: Recent documents list with filename search, `All`/`DOCX`/`PPTX`/`XLSX` filters, `Reopen` / `Unavailable` indicator, remove, and clear.
  - `DocumentViewer.tsx`, `Toolbar.tsx`, `StatusPanels.tsx`, `ErrorBoundary.tsx`, `UploadZone.tsx`, `Icons.tsx`.
- **`src/viewers/`**:
  - `registry.ts`: `VIEWERS` map using `lazyWithRetry` for code-split dynamic loading.
  - `docx/DocxViewer.tsx`: Off-DOM `docx-preview` rendering, `IntersectionObserver` page tracker, zoom, and fit-width.
  - `pptx/PptxViewer.tsx` & `Thumbnail.tsx`: `@aiden0z/pptx-renderer` stage, keyboard/button navigation, zoom/fit/fullscreen, and `IntersectionObserver`-virtualized thumbnails.
  - `xlsx/XlsxViewer.tsx`, `useWorkbook.ts`, `xlsx.worker.ts`, `SheetGrid.tsx`, `format.ts`, and `parser/*`: Streaming OOXML parser into columnar `TypedArray`s (`Int32Array`, `Uint16Array`, `Uint32Array`, `Uint8Array`, `Float64Array`) with LRU sheet cache (`3` sheets).
